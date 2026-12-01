import { NextResponse } from "next/server";
import { getSettings, runAlertCheck, saveSettings } from "@/app/outlook/lib/alerts";

export const dynamic = "force-dynamic";
export const maxDuration = 300;

// GET  /outlook/api/alerts                 -> current alert settings
// POST /outlook/api/alerts                 -> save { target_email, target_days, enabled }
// POST /outlook/api/alerts?action=send     -> check now and send the alert email if there are overdue unseen mails

export async function GET() {
  try {
    return NextResponse.json(await getSettings());
  } catch (e: any) {
    return NextResponse.json({ error: e.message }, { status: 500 });
  }
}

export async function POST(req: Request) {
  const action = new URL(req.url).searchParams.get("action");
  try {
    if (action === "send") return NextResponse.json(await runAlertCheck({ force: true }));

    const body = await req.json().catch(() => ({}));
    // One or more target emails: { target_emails: ["a@x.com", "b@y.com"] } (or a comma-separated target_email string)
    const raw: string[] = Array.isArray(body?.target_emails) ? body.target_emails : String(body?.target_email ?? "").split(/[\s,;]+/);
    const list = [...new Set(raw.map((e) => String(e).trim().toLowerCase()).filter(Boolean))];
    const invalid = list.filter((e) => !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e));
    if (invalid.length) {
      return NextResponse.json({ error: `Not a valid email: ${invalid.join(", ")}` }, { status: 400 });
    }
    const target_email = list.join(", "); // stored comma-separated; empty = no alerts
    const target_days = Number(body?.target_days);
    if (!Number.isInteger(target_days) || target_days < 1 || target_days > 3650) {
      return NextResponse.json({ error: "Target days must be a whole number from 1 to 3650" }, { status: 400 });
    }
    return NextResponse.json(await saveSettings({ target_email, target_days, enabled: body?.enabled !== false }));
  } catch (e: any) {
    return NextResponse.json({ error: e.message }, { status: 500 });
  }
}
