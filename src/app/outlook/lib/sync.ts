import { execute, query, transaction } from "./db";
import { graphGet, MESSAGE_SELECT } from "./graph";
import { StagedRow, rowKey, stageDelete, stageRow, staging } from "./staging";

// Mail folders to sync. Add more well-known names if needed:
// "inbox", "sentitems", "drafts", "deleteditems", "junkemail", "archive"
export const FOLDERS = ["inbox", "sentitems", "junkemail"];

// HOW IT WORKS
// Sync only FETCHES mail from Outlook and keeps it in memory (see staging.ts).
// Nothing is written to the messages table until commitPending() runs ("Move to DB" button).

type Recipient = { emailAddress?: { name?: string; address?: string } };

const mapRecipients = (list?: Recipient[]) =>
  (list ?? []).map((r) => ({
    name: r.emailAddress?.name ?? null,
    email: r.emailAddress?.address ?? null,
  }));

const toDate = (v?: string | null) => (v ? new Date(v) : null);
const toBool = (v?: boolean | null) => (v == null ? null : !!v);

function stageMessage(mailboxId: number, folder: string, m: any) {
  // Keep the full original JSON, but without the (large) body, which already has its own column
  const { body: _omit, ...rawWithoutBody } = m;
  stageRow({
    mailbox_id: mailboxId,
    graph_id: m.id,
    internet_message_id: m.internetMessageId ?? null,
    conversation_id: m.conversationId ?? null,
    folder,
    subject: m.subject ?? null,
    from_name: m.from?.emailAddress?.name ?? null,
    from_email: m.from?.emailAddress?.address ?? null,
    to_recipients: mapRecipients(m.toRecipients),
    cc_recipients: mapRecipients(m.ccRecipients),
    bcc_recipients: mapRecipients(m.bccRecipients),
    reply_to: mapRecipients(m.replyTo),
    body_content_type: m.body?.contentType ?? null,
    body: m.body?.content ?? null,
    body_preview: m.bodyPreview ?? null,
    sent_at: toDate(m.sentDateTime),
    received_at: toDate(m.receivedDateTime),
    importance: m.importance ?? null,
    is_read: toBool(m.isRead),
    is_draft: toBool(m.isDraft),
    has_attachments: toBool(m.hasAttachments),
    categories: m.categories ?? [],
    web_link: m.webLink ?? null,
    raw: rawWithoutBody,
  });
}

const UPSERT_SQL = `INSERT INTO messages (
       mailbox_id, graph_id, internet_message_id, conversation_id, folder, subject,
       from_name, from_email, to_recipients, cc_recipients, bcc_recipients, reply_to,
       body_content_type, body, body_preview, sent_at, received_at, importance,
       is_read, is_draft, has_attachments, categories, web_link, raw
     ) VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18,$19,$20,$21,$22,$23,$24)
     ON CONFLICT (mailbox_id, graph_id) DO UPDATE SET
       folder = EXCLUDED.folder,
       subject = EXCLUDED.subject,
       from_name = EXCLUDED.from_name,
       from_email = EXCLUDED.from_email,
       to_recipients = EXCLUDED.to_recipients,
       cc_recipients = EXCLUDED.cc_recipients,
       bcc_recipients = EXCLUDED.bcc_recipients,
       reply_to = EXCLUDED.reply_to,
       body_content_type = EXCLUDED.body_content_type,
       body = EXCLUDED.body,
       body_preview = EXCLUDED.body_preview,
       importance = EXCLUDED.importance,
       is_read = EXCLUDED.is_read,
       is_draft = EXCLUDED.is_draft,
       has_attachments = EXCLUDED.has_attachments,
       categories = EXCLUDED.categories,
       web_link = EXCLUDED.web_link,
       raw = EXCLUDED.raw,
       updated_at = NOW()`;

const upsertParams = (r: StagedRow) => [
  r.mailbox_id, r.graph_id, r.internet_message_id, r.conversation_id, r.folder, r.subject,
  r.from_name, r.from_email,
  JSON.stringify(r.to_recipients), JSON.stringify(r.cc_recipients), JSON.stringify(r.bcc_recipients), JSON.stringify(r.reply_to),
  r.body_content_type, r.body, r.body_preview, r.sent_at, r.received_at, r.importance,
  r.is_read, r.is_draft, r.has_attachments, JSON.stringify(r.categories), r.web_link, JSON.stringify(r.raw),
];

// "Move to DB": save fetched emails (all, or only the given temporary ids) to PostgreSQL.
export async function commitPending(ids?: string[]) {
  const wanted = ids?.length ? new Set(ids) : null;
  const rows = [...staging.rows.entries()].filter(([, r]) => !wanted || wanted.has(r.id));
  const deletes = wanted ? [] : [...staging.deletes.entries()];

  await transaction(async (q) => {
    for (const [, r] of rows) await q(UPSERT_SQL, upsertParams(r));
    for (const [, d] of deletes) await q("DELETE FROM messages WHERE mailbox_id=$1 AND graph_id=$2", [d.mailboxId, d.graphId]);
  });

  for (const [k] of rows) staging.rows.delete(k);
  for (const [k] of deletes) staging.deletes.delete(k);

  // Save the "new mail since" bookmark only once every fetched email of that folder is in the DB,
  // otherwise unsaved emails would be skipped on the next sync.
  let savedBookmarks = 0;
  for (const [k, d] of staging.deltas) {
    const stillPending = [...staging.rows.values()].some((r) => r.mailbox_id === d.mailboxId && r.folder === d.folder);
    if (stillPending) continue;
    await execute(
      `INSERT INTO sync_state (mailbox_id, folder, delta_link) VALUES ($1,$2,$3)
       ON CONFLICT (mailbox_id, folder) DO UPDATE SET delta_link = EXCLUDED.delta_link, updated_at = NOW()`,
      [d.mailboxId, d.folder, d.deltaLink]
    );
    staging.deltas.delete(k);
    savedBookmarks++;
  }
  return { saved: rows.length, deleted: deletes.length, remaining: staging.rows.size, savedBookmarks };
}

async function syncFolder(mailboxId: number, email: string, folder: string) {
  const stateRows = await query(
    "SELECT delta_link FROM sync_state WHERE mailbox_id=$1 AND folder=$2",
    [mailboxId, folder]
  );
  const backfillDays = Number(process.env.BACKFILL_DAYS ?? 30);
  const since = new Date(Date.now() - backfillDays * 86400_000).toISOString();

  let url: string =
    stateRows[0]?.delta_link ??
    `/users/${encodeURIComponent(email)}/mailFolders/${folder}/messages/delta` +
      `?$select=${MESSAGE_SELECT}&$filter=receivedDateTime ge ${since}`;

  const headers = { Prefer: 'odata.maxpagesize=50, outlook.body-content-type="html"' };
  let count = 0;
  let deltaLink: string | undefined;

  while (url) {
    let page: any;
    try {
      page = await graphGet(url, headers);
    } catch (e: any) {
      // Expired delta token: reset and do a fresh backfill next run
      if (String(e.message).includes(" 410 ") || String(e.message).includes("SyncStateNotFound")) {
        await execute("DELETE FROM sync_state WHERE mailbox_id=$1 AND folder=$2", [mailboxId, folder]);
      }
      throw e;
    }

    for (const m of page.value ?? []) {
      if (m["@removed"]) {
        stageDelete(mailboxId, m.id);
      } else {
        stageMessage(mailboxId, folder, m);
        count++;
      }
    }

    if (page["@odata.nextLink"]) {
      url = page["@odata.nextLink"];
    } else {
      deltaLink = page["@odata.deltaLink"];
      break;
    }
  }

  // Kept in memory; written to sync_state on "Move to DB"
  if (deltaLink) staging.deltas.set(rowKey(mailboxId, folder), { mailboxId, folder, deltaLink });
  return count;
}

export type DateRange = { from: Date; to: Date }; // to is exclusive

// Fetch every message received in [from, to) for one folder. Does not touch the
// delta token, so the normal "new mail" sync keeps working afterwards.
async function syncFolderRange(mailboxId: number, email: string, folder: string, range: DateRange) {
  let url: string =
    `/users/${encodeURIComponent(email)}/mailFolders/${folder}/messages` +
    `?$select=${MESSAGE_SELECT}` +
    `&$filter=receivedDateTime ge ${range.from.toISOString()} and receivedDateTime lt ${range.to.toISOString()}` +
    `&$orderby=receivedDateTime desc&$top=50`;
  const headers = { Prefer: 'outlook.body-content-type="html"' };
  let count = 0;
  while (url) {
    const page: any = await graphGet(url, headers);
    for (const m of page.value ?? []) {
      stageMessage(mailboxId, folder, m);
      count++;
    }
    url = page["@odata.nextLink"];
  }
  return count;
}

export async function syncMailbox(mailboxId: number, range?: DateRange) {
  const mb = await query("SELECT id, email FROM mailboxes WHERE id=$1", [mailboxId]);
  if (!mb[0]) throw new Error("Mailbox not found");
  const { email } = mb[0];

  try {
    const perFolder: Record<string, number> = {};
    for (const folder of FOLDERS) {
      perFolder[folder] = range
        ? await syncFolderRange(mailboxId, email, folder, range)
        : await syncFolder(mailboxId, email, folder);
    }
    await execute("UPDATE mailboxes SET last_synced_at=NOW(), last_error=NULL WHERE id=$1", [mailboxId]);
    return { email, perFolder };
  } catch (e: any) {
    await execute("UPDATE mailboxes SET last_error=$1 WHERE id=$2", [String(e.message).slice(0, 1000), mailboxId]);
    throw e;
  }
}

export async function syncAll(range?: DateRange) {
  const rows = await query("SELECT id, email FROM mailboxes ORDER BY id");
  const results: any[] = [];
  for (const r of rows) {
    try {
      results.push({ ok: true, ...(await syncMailbox(r.id, range)) });
    } catch (e: any) {
      results.push({ ok: false, email: r.email, error: e.message });
    }
  }
  return results;
}
