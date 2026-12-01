import { NextResponse } from "next/server";
import { query } from "@/app/outlook/lib/db";
import { staging } from "@/app/outlook/lib/staging";
import { commitPending } from "@/app/outlook/lib/sync";

export const dynamic = "force-dynamic";
export const maxDuration = 300;

// Emails fetched from Outlook that are NOT saved to the database yet.
// GET    /outlook/api/pending            -> list (same filters as /outlook/api/messages: mailboxId, q, read, from, to, limit)
// GET    /outlook/api/pending?id=p12     -> one email with body
// POST   /outlook/api/pending            -> "Move to DB": { ids?: string[] } (no ids = save all)
// DELETE /outlook/api/pending            -> discard without saving: { ids: string[] }

export async function GET(req: Request) {
  const sp = new URL(req.url).searchParams;
  const id = sp.get("id");
  const all = [...staging.rows.values()];

  if (id) {
    const r = all.find((x) => x.id === id);
    if (!r) return NextResponse.json(null);
    const { raw: _raw, ...rest } = r;
    return NextResponse.json(rest);
  }

  const mailboxId = sp.get("mailboxId");
  const q = sp.get("q")?.trim().toLowerCase();
  const read = sp.get("read");
  const from = sp.get("from") ? new Date(sp.get("from")!) : null;
  const to = sp.get("to") ? new Date(sp.get("to")!) : null;
  const limitParam = sp.get("limit") ?? "100";

  const recipText = (list: { name: string | null; email: string | null }[]) => list.map((x) => `${x.name ?? ""} ${x.email ?? ""}`).join(" ");
  const words = q ? q.split(/\s+/) : [];

  const folder = sp.get("folder"); // "inbox" | "sentitems" | "junkemail" | null = all folders
  const base = all
    .filter((r) => !mailboxId || r.mailbox_id === Number(mailboxId))
    .filter((r) => !folder || r.folder === folder)
    .filter((r) => !from || isNaN(+from) || (r.received_at && r.received_at >= from))
    .filter((r) => !to || isNaN(+to) || (r.received_at && r.received_at < to))
    .filter((r) => {
      if (!words.length) return true;
      const hay = [r.subject, r.from_name, r.from_email, recipText(r.to_recipients), recipText(r.cc_recipients), recipText(r.bcc_recipients), r.body_preview, r.body]
        .join(" ")
        .toLowerCase();
      return words.every((w) => hay.includes(w));
    });
  // Unseen counter ignores the Seen/Unseen filter; the list respects it
  const unseen = base.filter((r) => !r.is_read).length;
  const filtered = base.filter((r) => (read === "read" ? r.is_read === true : read === "unread" ? !r.is_read : true));

  const mbs = await query<{ id: number; email: string }>("SELECT id, email FROM mailboxes");
  const emailOf = new Map(mbs.map((m) => [m.id, m.email]));

  // Sorting: same columns as /outlook/api/messages. Empty values always go last; ties fall back to newest first.
  const first = (l: { name: string | null; email: string | null }[]) => (l[0]?.name || l[0]?.email || "").toLowerCase();
  const SORT_KEYS: Record<string, (r: (typeof filtered)[number]) => string | number | null> = {
    received: (r) => r.received_at?.getTime() ?? null,
    mailbox: (r) => (emailOf.get(r.mailbox_id) ?? "").toLowerCase(),
    from: (r) => (r.from_name || r.from_email || "").toLowerCase(),
    to: (r) => first(r.to_recipients),
    cc: (r) => first(r.cc_recipients),
    subject: (r) => (r.subject ?? "").toLowerCase(),
    status: (r) => (r.is_read ? 1 : 0), // asc = Unseen first
  };
  const keyOf = SORT_KEYS[sp.get("sort") ?? ""] ?? SORT_KEYS.received;
  const dir = sp.get("dir") === "asc" ? 1 : -1;
  const isEmpty = (v: string | number | null) => v === null || v === "";
  filtered.sort((a, b) => {
    const va = keyOf(a), vb = keyOf(b);
    if (isEmpty(va) !== isEmpty(vb)) return isEmpty(va) ? 1 : -1;
    if (!isEmpty(va) && va !== vb) return (va! < vb! ? -1 : 1) * dir;
    return (b.received_at?.getTime() ?? 0) - (a.received_at?.getTime() ?? 0);
  });

  const limit = limitParam === "all" ? filtered.length : Math.min(Math.max(Number(limitParam) || 100, 1), 100000);

  const rows = filtered.slice(0, limit).map((r) => ({
    id: r.id,
    mailbox: emailOf.get(r.mailbox_id) ?? "",
    folder: r.folder,
    subject: r.subject,
    from_name: r.from_name,
    from_email: r.from_email,
    to_recipients: r.to_recipients,
    cc_recipients: r.cc_recipients,
    received_at: r.received_at,
    has_attachments: !!r.has_attachments,
    is_read: !!r.is_read,
    body_preview: r.body_preview,
  }));
  return NextResponse.json(rows, { headers: { "X-Total-Count": String(filtered.length), "X-Unseen-Count": String(unseen) } });
}

export async function POST(req: Request) {
  const body = await req.json().catch(() => ({}));
  const ids = Array.isArray(body?.ids) ? body.ids.map(String) : undefined;
  try {
    return NextResponse.json(await commitPending(ids));
  } catch (e: any) {
    return NextResponse.json({ error: e.message }, { status: 500 });
  }
}

export async function DELETE(req: Request) {
  const body = await req.json().catch(() => ({}));
  const ids = new Set((Array.isArray(body?.ids) ? body.ids : []).map(String));
  if (!ids.size) return NextResponse.json({ error: "No ids provided" }, { status: 400 });
  let removed = 0;
  for (const [k, r] of staging.rows) {
    if (ids.has(r.id)) {
      staging.rows.delete(k);
      removed++;
    }
  }
  return NextResponse.json({ removed });
}
