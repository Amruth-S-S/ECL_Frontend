import { NextResponse } from "next/server";
import { asJson, ensureSchema, execute, query } from "@/app/outlook/lib/db";

export const dynamic = "force-dynamic";

const JSON_COLS = ["to_recipients", "cc_recipients", "bcc_recipients", "reply_to", "categories"];

function normalize(row: any) {
  for (const c of JSON_COLS) if (c in row) row[c] = asJson(row[c], []);
  if ("raw" in row) delete row.raw; // large; query the table directly if you need it
  for (const b of ["is_read", "is_draft", "has_attachments"]) if (b in row) row[b] = !!row[b];
  return row;
}

export async function GET(req: Request) {
  await ensureSchema();
  const sp = new URL(req.url).searchParams;
  const mailboxId = sp.get("mailboxId");
  const q = sp.get("q");
  const id = sp.get("id");
  const read = sp.get("read"); // "read" | "unread" | null
  const from = sp.get("from"); // ISO datetime, inclusive
  const to = sp.get("to"); // ISO datetime, exclusive
  const limitParam = sp.get("limit") ?? "100"; // number or "all"

  if (id) {
    const rows = await query("SELECT * FROM messages WHERE id=$1 AND deleted_at IS NULL", [Number(id)]);
    return NextResponse.json(rows[0] ? normalize(rows[0]) : null);
  }

  const where: string[] = ["m.deleted_at IS NULL"];
  const params: any[] = [];
  const p = (v: any) => {
    params.push(v);
    return "$" + params.length; // Postgres placeholders: $1, $2, ...
  };
  if (mailboxId) {
    where.push(`m.mailbox_id = ${p(Number(mailboxId))}`);
  }
  const folder = sp.get("folder"); // "inbox" | "sentitems" | "junkemail" | null = all folders
  if (folder) {
    where.push(`m.folder = ${p(folder)}`);
  }
  if (from && !isNaN(+new Date(from))) {
    where.push(`m.received_at >= ${p(new Date(from))}`);
  }
  if (to && !isNaN(+new Date(to))) {
    where.push(`m.received_at < ${p(new Date(to))}`);
  }
  // Seen/Unseen filter is applied separately so the unseen counter ignores it
  const readCond = read === "read" ? "m.is_read = true" : read === "unread" ? "m.is_read IS NOT TRUE" : "TRUE";
  if (q && q.trim()) {
    // Search every text field: subject, sender name/email, To/CC/BCC (names + emails),
    // preview and body. Each word must appear somewhere (any order), case-insensitive.
    const haystack = `LOWER(CONCAT_WS(' ',
      m.subject, m.from_name, m.from_email,
      m.to_recipients::text, m.cc_recipients::text, m.bcc_recipients::text,
      m.body_preview, m.body))`;
    for (const word of q.trim().toLowerCase().split(/\s+/)) {
      where.push(`${haystack} LIKE ${p(`%${word.replace(/[\\%_]/g, (c) => "\\" + c)}%`)}`);
    }
  }

  const baseWhereSql = where.join(" AND "); // every filter except Seen/Unseen
  const whereSql = `${baseWhereSql} AND ${readCond}`;
  const limit = limitParam === "all" ? null : Math.min(Math.max(Number(limitParam) || 100, 1), 100000);

  // Sorting (column names are whitelisted, never taken from the URL directly)
  const SORT_COLUMNS: Record<string, string> = {
    received: "m.received_at",
    mailbox: "LOWER(mb.email)",
    from: "LOWER(COALESCE(NULLIF(m.from_name, ''), m.from_email))",
    to: "LOWER(COALESCE(m.to_recipients->0->>'name', m.to_recipients->0->>'email'))",
    cc: "LOWER(COALESCE(m.cc_recipients->0->>'name', m.cc_recipients->0->>'email'))",
    subject: "LOWER(m.subject)",
    status: "COALESCE(m.is_read, false)", // asc = Unseen first
  };
  const sortCol = SORT_COLUMNS[sp.get("sort") ?? ""] ?? SORT_COLUMNS.received;
  const sortDir = sp.get("dir") === "asc" ? "ASC" : "DESC";
  const orderSql = `${sortCol} ${sortDir} NULLS LAST, m.received_at DESC NULLS LAST, m.id DESC`;

  const [{ total, unseen }] = await query(
    `SELECT COUNT(*) FILTER (WHERE ${readCond})::int AS total,
            COUNT(*) FILTER (WHERE m.is_read IS NOT TRUE)::int AS unseen
     FROM messages m WHERE ${baseWhereSql}`,
    params
  );

  const rows = await query(
    `SELECT m.id, mb.email AS mailbox, m.folder, m.subject, m.from_name, m.from_email,
            m.to_recipients, m.cc_recipients, m.received_at, m.has_attachments, m.is_read, m.body_preview
     FROM messages m JOIN mailboxes mb ON mb.id = m.mailbox_id
     WHERE ${whereSql}
     ORDER BY ${orderSql} ${limit ? "LIMIT " + limit : ""}`,
    params
  );
  return NextResponse.json(rows.map(normalize), { headers: { "X-Total-Count": String(total), "X-Unseen-Count": String(unseen) } });
}

// Soft delete: { "ids": [1, 2, 3] } -> sets deleted_at, the rows stay in Postgres.
// Re-syncing does not bring them back (the sync upsert never touches deleted_at).
export async function DELETE(req: Request) {
  await ensureSchema();
  const body = await req.json().catch(() => ({}));
  const ids = (Array.isArray(body?.ids) ? body.ids : []).map(Number).filter((n: number) => Number.isInteger(n) && n > 0);
  if (!ids.length) return NextResponse.json({ error: "No ids provided" }, { status: 400 });
  const removed = await execute(
    "UPDATE messages SET deleted_at = NOW() WHERE id = ANY($1::bigint[]) AND deleted_at IS NULL",
    [ids]
  );
  return NextResponse.json({ removed });
}
