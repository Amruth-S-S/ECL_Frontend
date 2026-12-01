// Unseen-mail alerts.
// If the emails SAVED IN THE DATABASE include unseen ones older than "target days", send an alert email
// (from the Gmail account in EMAIL_USER / EMAIL_PASSWORD) to the target email(s).
// Uses the same data as the dashboard, so the numbers match. Read/unread status is as of the last
// "Move to DB" (sync + Move to DB again to refresh it).

import nodemailer from "nodemailer";
import { execute, query } from "./db";

export type AlertSettings = {
  target_email: string | null; // one or more addresses, comma-separated
  target_days: number;
  enabled: boolean;
  last_sent_at: string | null;
  last_checked_at: string | null;
  last_result: string | null;
};

type Overdue = { subject: string | null; from: string | null; received: string; webLink: string | null };
type MailboxResult = { email: string; count: number; capped: boolean; items: Overdue[]; error?: string };

const LIST_LIMIT = 50; // emails listed per mailbox in the alert (the count always covers all of them)
const AUTO_RESEND_HOURS = 24; // automatic alerts: at most one per day

let tableReady: Promise<void> | null = null;
function ensureTable() {
  tableReady ??= execute(`CREATE TABLE IF NOT EXISTS alert_settings (
      id              INT PRIMARY KEY DEFAULT 1 CHECK (id = 1),
      target_email    TEXT NULL,
      target_days     INT NOT NULL DEFAULT 30,
      enabled         BOOLEAN NOT NULL DEFAULT true,
      last_sent_at    TIMESTAMPTZ NULL,
      last_checked_at TIMESTAMPTZ NULL,
      last_result     TEXT NULL
    )`)
    .then(() => execute("INSERT INTO alert_settings (id) VALUES (1) ON CONFLICT (id) DO NOTHING"))
    .then(() => undefined)
    .catch((e) => {
      tableReady = null;
      throw e;
    });
  return tableReady;
}

export async function getSettings(): Promise<AlertSettings> {
  await ensureTable();
  const [row] = await query<AlertSettings>(
    "SELECT target_email, target_days, enabled, last_sent_at, last_checked_at, last_result FROM alert_settings WHERE id = 1"
  );
  return row;
}

declare global {
  // eslint-disable-next-line no-var
  var __alertSoonTimer: ReturnType<typeof setTimeout> | undefined;
}

const SOON_DELAY_MS = 2 * 60_000; // wait 2 minutes after the last change (lets you add several emails first)

// Run an automatic check shortly after settings change. Each new change restarts the wait.
function scheduleSoonCheck() {
  if (globalThis.__alertSoonTimer) clearTimeout(globalThis.__alertSoonTimer);
  globalThis.__alertSoonTimer = setTimeout(async () => {
    globalThis.__alertSoonTimer = undefined;
    try {
      const r = await runAlertCheck();
      console.log("[alerts]", r.reason);
    } catch (e: any) {
      console.error("[alerts] check failed:", e.message);
    }
  }, SOON_DELAY_MS);
}

// Saving NEW settings (different emails, days or on/off) starts fresh: the once-per-day limit is reset
// and an automatic alert goes out ~2 minutes later (if there are overdue unseen emails).
export async function saveSettings(s: { target_email: string; target_days: number; enabled: boolean }) {
  const before = await getSettings();
  const changed =
    (before.target_email ?? "") !== s.target_email || before.target_days !== s.target_days || before.enabled !== s.enabled;
  await execute(
    `UPDATE alert_settings SET target_email = $1, target_days = $2, enabled = $3${changed ? ", last_sent_at = NULL" : ""} WHERE id = 1`,
    [s.target_email, s.target_days, s.enabled]
  );
  const willSendSoon = changed && s.enabled && !!s.target_email;
  if (willSendSoon) scheduleSoonCheck();
  else if (changed && globalThis.__alertSoonTimer) {
    clearTimeout(globalThis.__alertSoonTimer); // turned off or list emptied: cancel the pending send
    globalThis.__alertSoonTimer = undefined;
  }
  return { ...(await getSettings()), changed, willSendSoon };
}

// Unseen emails SAVED IN THE DATABASE that were received more than `days` days ago, per mailbox.
// Same rules as the dashboard's "Total Unseen Mails" (not removed from the dashboard, any folder).
async function findOverdue(days: number): Promise<MailboxResult[]> {
  const cutoff = new Date(Date.now() - days * 86400_000);
  const where = "m.deleted_at IS NULL AND m.is_read IS NOT TRUE AND m.received_at <= $1";
  const counts = await query<{ id: number; email: string; count: number }>(
    `SELECT mb.id, mb.email, COUNT(m.id)::int AS count
     FROM mailboxes mb LEFT JOIN messages m ON m.mailbox_id = mb.id AND ${where}
     GROUP BY mb.id, mb.email ORDER BY mb.id`,
    [cutoff]
  );
  const results: MailboxResult[] = [];
  for (const c of counts) {
    const rows = c.count
      ? await query<{ subject: string | null; from_name: string | null; from_email: string | null; received_at: Date; web_link: string | null }>(
          `SELECT m.subject, m.from_name, m.from_email, m.received_at, m.web_link
           FROM messages m WHERE m.mailbox_id = $2 AND ${where}
           ORDER BY m.received_at ASC LIMIT ${LIST_LIMIT}`, // oldest first
          [cutoff, c.id]
        )
      : [];
    results.push({
      email: c.email,
      count: c.count,
      capped: false,
      items: rows.map((r) => ({
        subject: r.subject,
        from: r.from_name || r.from_email,
        received: new Date(r.received_at).toISOString(),
        webLink: r.web_link,
      })),
    });
  }
  return results;
}

const esc = (s: string | null) =>
  (s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);

const daysAgo = (iso: string) => Math.floor((Date.now() - new Date(iso).getTime()) / 86400_000);

function buildEmail(days: number, results: MailboxResult[], total: number) {
  const sections = results
    .filter((r) => r.count > 0)
    .map((r) => {
      const rows = r.items
        .slice(0, LIST_LIMIT)
        .map(
          (m) => `<tr>
            <td style="padding:6px 8px;border-bottom:1px solid #eee;white-space:nowrap">${new Date(m.received).toLocaleDateString("en-IN")}</td>
            <td style="padding:6px 8px;border-bottom:1px solid #eee;white-space:nowrap;color:#b45309;font-weight:600">${daysAgo(m.received)} days</td>
            <td style="padding:6px 8px;border-bottom:1px solid #eee">${esc(m.from)}</td>
            <td style="padding:6px 8px;border-bottom:1px solid #eee">${m.webLink ? `<a href="${esc(m.webLink)}">${esc(m.subject) || "(no subject)"}</a>` : esc(m.subject) || "(no subject)"}</td>
          </tr>`
        )
        .join("");
      const more = r.count > LIST_LIMIT ? `<p style="color:#666;font-size:13px">…and ${r.count - LIST_LIMIT}${r.capped ? "+" : ""} more.</p>` : "";
      return `<h3 style="margin:24px 0 8px">${esc(r.email)} — ${r.count}${r.capped ? "+" : ""} unseen</h3>
        <table style="border-collapse:collapse;width:100%;font-size:14px">
          <tr style="background:#f3f4f6;text-align:left"><th style="padding:6px 8px">Received</th><th style="padding:6px 8px">Waiting</th><th style="padding:6px 8px">From</th><th style="padding:6px 8px">Subject</th></tr>
          ${rows}
        </table>${more}`;
    })
    .join("");

  const subject = `Alert: ${total} unseen email${total === 1 ? "" : "s"} older than ${days} days`;
  const html = `<div style="font-family:Arial,sans-serif;color:#1a1d23;max-width:800px">
    <h2 style="margin:0 0 8px">Unseen mail alert</h2>
    <p style="font-size:15px">There ${total === 1 ? "is" : "are"} <b style="color:#b42318">${total} unseen email${total === 1 ? "" : "s"}</b> in the database that ${total === 1 ? "has" : "have"} not been opened for more than <b>${days} days</b>.</p>
    ${sections}
    <p style="color:#888;font-size:12px;margin-top:24px">Sent automatically by Outlook → PostgreSQL Sync.</p>
  </div>`;
  const text = `${subject}\n\n` + results.filter((r) => r.count).map((r) => `${r.email}: ${r.count}${r.capped ? "+" : ""} unseen`).join("\n");
  return { subject, html, text };
}

async function sendMail(to: string, mail: { subject: string; html: string; text: string }) {
  const user = process.env.EMAIL_USER;
  const pass = (process.env.EMAIL_PASSWORD ?? "").replace(/\s+/g, ""); // Google shows app passwords with spaces
  if (!user || !pass) throw new Error("EMAIL_USER / EMAIL_PASSWORD are not set in .env");
  const transporter = nodemailer.createTransport({ service: "gmail", auth: { user, pass } });
  await transporter.sendMail({ from: `"Outlook Sync Alerts" <${user}>`, to, ...mail });
}

// force = true: "Send now" button (ignores the once-per-day limit and the enabled switch).
export async function runAlertCheck({ force = false } = {}) {
  const s = await getSettings();
  if (!s.target_email?.trim()) return { sent: false, reason: "No target email set. Add at least one target email." };
  if (!force && !s.enabled) return { sent: false, reason: "Alerts are turned off" };
  if (!force && s.last_sent_at && Date.now() - new Date(s.last_sent_at).getTime() < AUTO_RESEND_HOURS * 3600_000) {
    return { sent: false, reason: "Already sent an alert in the last 24 hours" };
  }

  const results = await findOverdue(s.target_days);
  const total = results.reduce((n, r) => n + r.count, 0);
  const errors = results.filter((r) => r.error).map((r) => `${r.email}: ${r.error}`);

  let result: { sent: boolean; reason: string; total: number; errors: string[] };
  if (total === 0) {
    result = { sent: false, reason: `No unseen emails older than ${s.target_days} days`, total, errors };
  } else {
    await sendMail(s.target_email, buildEmail(s.target_days, results, total));
    result = { sent: true, reason: `Alert sent to ${s.target_email}: ${total} unseen email(s) older than ${s.target_days} days`, total, errors };
  }

  const summary = result.reason + (errors.length ? ` (errors: ${errors.join("; ")})` : "");
  await execute(
    `UPDATE alert_settings SET last_checked_at = NOW(), last_result = $1${result.sent ? ", last_sent_at = NOW()" : ""} WHERE id = 1`,
    [summary.slice(0, 1000)]
  );
  return result;
}
