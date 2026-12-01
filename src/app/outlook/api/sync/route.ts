import { NextResponse } from "next/server";
import { DateRange, syncAll, syncMailbox } from "@/app/outlook/lib/sync";

export const dynamic = "force-dynamic";
export const maxDuration = 300;

// POST /outlook/api/sync                -> sync all mailboxes
// POST /outlook/api/sync?mailboxId=3    -> sync one mailbox
// &from=<ISO>&to=<ISO>          -> only fetch mail received in [from, to) (instead of new mail)
// Called from the dashboard button (same-origin) or from a cron job with header: x-api-key: <SYNC_API_KEY>
export async function POST(req: Request) {
  const key = req.headers.get("x-api-key");
  const sameOrigin = req.headers.get("x-requested-with") === "dashboard";
  if (!sameOrigin && key !== process.env.SYNC_API_KEY) {
    return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  }

  const sp = new URL(req.url).searchParams;
  const mailboxId = sp.get("mailboxId");
  let range: DateRange | undefined;
  if (sp.get("from") || sp.get("to")) {
    const from = new Date(sp.get("from") || "1970-01-01T00:00:00Z");
    const to = new Date(sp.get("to") || Date.now() + 86400_000);
    if (isNaN(+from) || isNaN(+to) || from >= to) {
      return NextResponse.json({ ok: false, error: "Invalid date range" }, { status: 400 });
    }
    range = { from, to };
  }
  try {
    if (mailboxId) return NextResponse.json([{ ok: true, ...(await syncMailbox(Number(mailboxId), range)) }]);
    return NextResponse.json(await syncAll(range));
  } catch (e: any) {
    return NextResponse.json({ ok: false, error: e.message }, { status: 500 });
  }
}
