// Emails fetched from Outlook but NOT yet saved to the database.
// They live in server memory until the user clicks "Move to DB" (see commitPending in sync.ts).
// Note: restarting the server clears this list (nothing is lost in Outlook; just sync again).

export type StagedRow = {
  id: string; // temporary id used by the dashboard, e.g. "p12"
  mailbox_id: number;
  graph_id: string;
  internet_message_id: string | null;
  conversation_id: string | null;
  folder: string;
  subject: string | null;
  from_name: string | null;
  from_email: string | null;
  to_recipients: { name: string | null; email: string | null }[];
  cc_recipients: { name: string | null; email: string | null }[];
  bcc_recipients: { name: string | null; email: string | null }[];
  reply_to: { name: string | null; email: string | null }[];
  body_content_type: string | null;
  body: string | null;
  body_preview: string | null;
  sent_at: Date | null;
  received_at: Date | null;
  importance: string | null;
  is_read: boolean | null;
  is_draft: boolean | null;
  has_attachments: boolean | null;
  categories: string[];
  web_link: string | null;
  raw: any;
};

type Store = {
  seq: number;
  rows: Map<string, StagedRow>; // key: `${mailbox_id}:${graph_id}`
  deletes: Map<string, { mailboxId: number; graphId: string }>; // deleted in Outlook, apply on save
  deltas: Map<string, { mailboxId: number; folder: string; deltaLink: string }>; // key: `${mailbox_id}:${folder}`
};

declare global {
  // eslint-disable-next-line no-var
  var __staging: Store | undefined;
}

export const staging: Store = (globalThis.__staging ??= { seq: 0, rows: new Map(), deletes: new Map(), deltas: new Map() });

export const rowKey = (mailboxId: number, graphId: string) => `${mailboxId}:${graphId}`;

export function stageRow(row: Omit<StagedRow, "id">) {
  const k = rowKey(row.mailbox_id, row.graph_id);
  const existing = staging.rows.get(k);
  staging.rows.set(k, { ...row, id: existing?.id ?? `p${++staging.seq}` });
  staging.deletes.delete(k);
}

export function stageDelete(mailboxId: number, graphId: string) {
  const k = rowKey(mailboxId, graphId);
  staging.rows.delete(k);
  staging.deletes.set(k, { mailboxId, graphId });
}

export function pendingCount(mailboxId: number) {
  let n = 0;
  for (const r of staging.rows.values()) if (r.mailbox_id === mailboxId) n++;
  return n;
}

export function clearMailbox(mailboxId: number) {
  for (const [k, r] of staging.rows) if (r.mailbox_id === mailboxId) staging.rows.delete(k);
  for (const [k, d] of staging.deletes) if (d.mailboxId === mailboxId) staging.deletes.delete(k);
  for (const [k, d] of staging.deltas) if (d.mailboxId === mailboxId) staging.deltas.delete(k);
}
