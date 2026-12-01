// Loaded only on the Node.js server (see instrumentation.ts). Starts the automatic unseen-mail alert check:
// first check 1 minute after start, then every hour. (An alert is emailed at most once per day.)
// Alerts only run while the server (npm run dev / npm start) is running.
import { runAlertCheck } from "./app/outlook/lib/alerts";

declare global {
  // eslint-disable-next-line no-var
  var __alertTimer: ReturnType<typeof setInterval> | undefined;
}

async function check() {
  try {
    const r = await runAlertCheck();
    if (r.sent) console.log("[alerts]", r.reason);
  } catch (e: any) {
    console.error("[alerts] check failed:", e.message);
  }
}

if (!globalThis.__alertTimer) {
  setTimeout(check, 60_000);
  globalThis.__alertTimer = setInterval(check, 60 * 60_000);
}
