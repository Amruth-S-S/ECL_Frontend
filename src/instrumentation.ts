// Runs once when the Next.js server starts.
// The NEXT_RUNTIME check must stay exactly like this: Next.js removes the import from the
// Edge build, which cannot load database/email code (pg needs 'fs').
export async function register() {
  if (process.env.NEXT_RUNTIME === "nodejs") {
    await import("./instrumentation-node");
  }
}
