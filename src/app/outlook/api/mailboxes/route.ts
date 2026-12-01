import { NextResponse } from "next/server";
import { ensureSchema, execute, query } from "@/app/outlook/lib/db";
import { graphGet } from "@/app/outlook/lib/graph";
import { clearMailbox, pendingCount } from "@/app/outlook/lib/staging";

export const dynamic = "force-dynamic";

export async function GET() {
  await ensureSchema();
  const rows = await query(
    `SELECT m.id, m.email, m.display_name, m.last_synced_at, m.last_error,
            (SELECT COUNT(*) FROM messages x WHERE x.mailbox_id = m.id AND x.deleted_at IS NULL)::int AS message_count
     FROM mailboxes m ORDER BY m.id`
  );
  // pending_count = fetched from Outlook but not saved to the DB yet ("Move to DB")
  return NextResponse.json(rows.map((r: any) => ({ ...r, pending_count: pendingCount(r.id) })));
}

// Add one or many employee emails: { "emails": ["a@company.com", "b@company.com"] }
export async function POST(req: Request) {
  const { emails } = (await req.json()) as { emails: string[] };
  const list = (emails ?? []).map((e) => e.trim().toLowerCase()).filter(Boolean);
  if (!list.length) return NextResponse.json({ error: "No emails provided" }, { status: 400 });

  const added: string[] = [];
  const failed: { email: string; error: string }[] = [];

  for (const email of list) {
    try {
      // Looks the user up in your tenant (needs User.Read.All; if not granted this step is skipped)
      let displayName: string | null = null;
      let graphId: string | null = null;
      try {
        const u = await graphGet(`/users/${encodeURIComponent(email)}?$select=id,displayName`);
        displayName = u.displayName;
        graphId = u.id;
      } catch {
        /* User.Read.All not granted: fine, mail sync will still validate access */
      }
      await execute(
        `INSERT INTO mailboxes (email, display_name, graph_user_id) VALUES ($1,$2,$3)
         ON CONFLICT (email) DO UPDATE SET display_name = COALESCE(EXCLUDED.display_name, mailboxes.display_name)`,
        [email, displayName, graphId]
      );
      added.push(email);
    } catch (e: any) {
      failed.push({ email, error: e.message });
    }
  }
  return NextResponse.json({ added, failed });
}

export async function DELETE(req: Request) {
  const id = new URL(req.url).searchParams.get("id");
  if (!id) return NextResponse.json({ error: "id required" }, { status: 400 });
  await execute("DELETE FROM mailboxes WHERE id=$1", [Number(id)]);
  clearMailbox(Number(id));
  return NextResponse.json({ ok: true });
}
