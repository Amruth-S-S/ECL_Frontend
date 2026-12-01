// Minimal Microsoft Graph client (app-only / client-credentials flow)

const TENANT = process.env.AZURE_TENANT_ID;
const CLIENT_ID = process.env.AZURE_CLIENT_ID;
const CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET;

let cached: { token: string; expiresAt: number } | null = null;

export async function getToken(): Promise<string> {
  if (!TENANT || !CLIENT_ID || !CLIENT_SECRET) {
    throw new Error("Missing AZURE_TENANT_ID / AZURE_CLIENT_ID / AZURE_CLIENT_SECRET in .env.local");
  }
  if (cached && cached.expiresAt > Date.now() + 60_000) return cached.token;

  const res = await fetch(`https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: CLIENT_ID,
      client_secret: CLIENT_SECRET,
      scope: "https://graph.microsoft.com/.default",
      grant_type: "client_credentials",
    }),
  });
  const json = await res.json();
  if (!res.ok) throw new Error(`Token error: ${json.error_description || JSON.stringify(json)}`);
  cached = { token: json.access_token, expiresAt: Date.now() + json.expires_in * 1000 };
  return cached.token;
}

export async function graphGet<T = any>(
  url: string,
  extraHeaders: Record<string, string> = {},
  attempt = 0
): Promise<T> {
  const full = url.startsWith("http") ? url : `https://graph.microsoft.com/v1.0${url}`;
  const token = await getToken();
  const res = await fetch(full, {
    headers: { Authorization: `Bearer ${token}`, ...extraHeaders },
  });

  // Throttled or temporary server error: wait and retry
  if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 5) {
    const retryAfter = Number(res.headers.get("Retry-After")) || 2 ** attempt;
    await new Promise((r) => setTimeout(r, retryAfter * 1000));
    return graphGet<T>(url, extraHeaders, attempt + 1);
  }
  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Graph ${res.status} for ${full.split("?")[0]}: ${text.slice(0, 500)}`);
  }
  return (await res.json()) as T;
}

export const MESSAGE_SELECT = [
  "id",
  "internetMessageId",
  "conversationId",
  "subject",
  "from",
  "toRecipients",
  "ccRecipients",
  "bccRecipients",
  "replyTo",
  "body",
  "bodyPreview",
  "sentDateTime",
  "receivedDateTime",
  "importance",
  "isRead",
  "isDraft",
  "hasAttachments",
  "categories",
  "webLink",
].join(",");
