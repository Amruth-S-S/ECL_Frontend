import { Pool, PoolConfig } from "pg";

declare global {
  // eslint-disable-next-line no-var
  var __pgPool: Pool | undefined;
}

// Connection settings: either DATABASE_URL (postgres://USER:PASSWORD@HOST:PORT/DB)
// or the separate DB_HOST / DB_PORT / DB_NAME / DB_USER / DB_PASSWORD variables.
export function pgConfig(): PoolConfig {
  const ssl = process.env.DATABASE_SSL === "false" ? undefined : { rejectUnauthorized: false };
  if (process.env.DB_HOST) {
    return {
      host: process.env.DB_HOST,
      port: Number(process.env.DB_PORT || 5432),
      database: process.env.DB_NAME,
      user: process.env.DB_USER,
      password: process.env.DB_PASSWORD,
      ssl,
    };
  }
  if (process.env.DATABASE_URL) return { connectionString: process.env.DATABASE_URL, ssl };
  throw new Error("Database is not configured. Set DB_HOST, DB_PORT, DB_NAME, DB_USER, DB_PASSWORD in .env and restart `npm run dev`.");
}

// Pool is created lazily (on first query) and only cached once credentials exist,
// so a pool built without credentials never gets stuck in the dev-server cache.
function getPool(): Pool {
  if (globalThis.__pgPool) return globalThis.__pgPool;
  const p = new Pool({ ...pgConfig(), max: 5 });
  globalThis.__pgPool = p;
  return p;
}

// Run a query with $1, $2... placeholders and return the rows.
export async function query<T = any>(sql: string, params: any[] = []): Promise<T[]> {
  const res = await getPool().query(sql, params);
  return res.rows as T[];
}

// Same, but returns the number of affected rows (UPDATE / DELETE).
export async function execute(sql: string, params: any[] = []): Promise<number> {
  const res = await getPool().query(sql, params);
  return res.rowCount ?? 0;
}

// Run several queries on one connection inside BEGIN/COMMIT (ROLLBACK on error).
export async function transaction<T>(fn: (q: (sql: string, params?: any[]) => Promise<number>) => Promise<T>): Promise<T> {
  const client = await getPool().connect();
  try {
    await client.query("BEGIN");
    const result = await fn(async (sql, params = []) => (await client.query(sql, params)).rowCount ?? 0);
    await client.query("COMMIT");
    return result;
  } catch (e) {
    await client.query("ROLLBACK").catch(() => {});
    throw e;
  } finally {
    client.release();
  }
}

// ─── mail_data: flat, prompt-friendly copy of every email of every mailbox ───
// One row per (not removed) message: mailbox email, plain-text From/To/CC,
// subject, dates and the body as plain text (HTML stripped). Postgres
// triggers on `messages` keep it in sync automatically on every insert,
// update and delete — whoever writes to `messages` (sync, Move to DB, Remove).
// Soft-deleted messages (deleted_at set) are removed from mail_data.

// Column list + the matching value expressions; `r` is the row alias
// ("NEW" inside the trigger, "m" in the backfill).
const MAIL_DATA_COLS = `id, mailbox_id, mailbox_email, folder, conversation_id, subject,
  from_name, from_email, to_recipients, cc_recipients, sent_at, received_at,
  is_read, has_attachments, importance, body_text, updated_at`;
const mailDataValues = (r: string) => `${r}.id, ${r}.mailbox_id,
  (SELECT mb.email FROM mailboxes mb WHERE mb.id = ${r}.mailbox_id),
  ${r}.folder, ${r}.conversation_id, ${r}.subject, ${r}.from_name, ${r}.from_email,
  mail_recipients_text(${r}.to_recipients), mail_recipients_text(${r}.cc_recipients),
  ${r}.sent_at, ${r}.received_at, ${r}.is_read, ${r}.has_attachments, ${r}.importance,
  CASE WHEN ${r}.body_content_type ILIKE 'html' THEN mail_html_to_text(${r}.body) ELSE ${r}.body END,
  NOW()`;
const MAIL_DATA_UPDATE = `mailbox_id = EXCLUDED.mailbox_id, mailbox_email = EXCLUDED.mailbox_email,
  folder = EXCLUDED.folder, conversation_id = EXCLUDED.conversation_id, subject = EXCLUDED.subject,
  from_name = EXCLUDED.from_name, from_email = EXCLUDED.from_email,
  to_recipients = EXCLUDED.to_recipients, cc_recipients = EXCLUDED.cc_recipients,
  sent_at = EXCLUDED.sent_at, received_at = EXCLUDED.received_at, is_read = EXCLUDED.is_read,
  has_attachments = EXCLUDED.has_attachments, importance = EXCLUDED.importance,
  body_text = EXCLUDED.body_text, updated_at = NOW()`;

export const MAIL_DATA_DDL = [
  `CREATE TABLE IF NOT EXISTS mail_data (
     id               BIGINT PRIMARY KEY,          -- same id as messages.id
     mailbox_id       INTEGER,
     mailbox_email    TEXT,                        -- which mailbox the email belongs to
     folder           TEXT,
     conversation_id  TEXT,
     subject          TEXT,
     from_name        TEXT,
     from_email       TEXT,
     to_recipients    TEXT,                        -- "Name <email>, Name <email>"
     cc_recipients    TEXT,
     sent_at          TIMESTAMPTZ,
     received_at      TIMESTAMPTZ,
     is_read          BOOLEAN,
     has_attachments  BOOLEAN,
     importance       TEXT,
     body_text        TEXT,                        -- body as plain text (HTML stripped)
     updated_at       TIMESTAMPTZ DEFAULT NOW()
   )`,
  `CREATE INDEX IF NOT EXISTS mail_data_mailbox_received_idx ON mail_data (mailbox_email, received_at DESC)`,
  `CREATE INDEX IF NOT EXISTS mail_data_received_idx ON mail_data (received_at DESC)`,

  // JSONB [{name,email},...] -> "Name <email>, email"
  `CREATE OR REPLACE FUNCTION mail_recipients_text(j JSONB) RETURNS TEXT
   LANGUAGE sql IMMUTABLE AS $f$
     SELECT string_agg(COALESCE(NULLIF(e->>'name', '') || ' <' || (e->>'email') || '>', e->>'email'), ', ')
     FROM jsonb_array_elements(CASE WHEN jsonb_typeof(j) = 'array' THEN j ELSE '[]'::jsonb END) e
   $f$`,

  // Rough HTML -> plain text: drop <style>/<script>, tags and common entities, collapse spaces.
  `CREATE OR REPLACE FUNCTION mail_html_to_text(h TEXT) RETURNS TEXT
   LANGUAGE sql IMMUTABLE AS $f$
     SELECT btrim(regexp_replace(regexp_replace(
       replace(replace(replace(replace(replace(replace(
         regexp_replace(
           regexp_replace(
             regexp_replace(coalesce(h, ''), '<(style|script)[^>]*?>.*?</(style|script)>', ' ', 'gi'),
             '<br\\s*/?>|</p>|</div>|</tr>|</li>', E'\\n', 'gi'),
           '<[^>]+>', ' ', 'g'),
         '&nbsp;', ' '), '&amp;', '&'), '&lt;', '<'), '&gt;', '>'), '&quot;', '"'), '&#39;', ''''),
       '[ \\t\\r\\f]+', ' ', 'g'),
       '\\s*\\n\\s*', E'\\n', 'g'), E' \\n')
   $f$`,

  `CREATE OR REPLACE FUNCTION sync_mail_data() RETURNS TRIGGER
   LANGUAGE plpgsql AS $f$
   BEGIN
     IF TG_OP = 'DELETE' THEN
       DELETE FROM mail_data WHERE id = OLD.id;
       RETURN OLD;
     END IF;
     IF NEW.deleted_at IS NOT NULL THEN
       DELETE FROM mail_data WHERE id = NEW.id;
       RETURN NEW;
     END IF;
     INSERT INTO mail_data (${MAIL_DATA_COLS}) VALUES (${mailDataValues("NEW")})
     ON CONFLICT (id) DO UPDATE SET ${MAIL_DATA_UPDATE};
     RETURN NEW;
   END
   $f$`,

  `DROP TRIGGER IF EXISTS messages_sync_mail_data ON messages`,
  `CREATE TRIGGER messages_sync_mail_data
     AFTER INSERT OR UPDATE OR DELETE ON messages
     FOR EACH ROW EXECUTE FUNCTION sync_mail_data()`,

  // Backfill / repair: copy every existing (not removed) message, drop rows
  // whose message is gone or removed. Safe to re-run.
  `INSERT INTO mail_data (${MAIL_DATA_COLS})
     SELECT ${mailDataValues("m")} FROM messages m WHERE m.deleted_at IS NULL
   ON CONFLICT (id) DO UPDATE SET ${MAIL_DATA_UPDATE}`,
  `DELETE FROM mail_data d WHERE NOT EXISTS
     (SELECT 1 FROM messages m WHERE m.id = d.id AND m.deleted_at IS NULL)`,
];

// One-time migration (per server start): adds messages.deleted_at (soft delete)
// if the table predates it, and creates/refreshes mail_data + its sync trigger.
let schemaReady: Promise<void> | null = null;
export function ensureSchema(): Promise<void> {
  if (!schemaReady) {
    schemaReady = transaction(async (q) => {
      // Serialise across server instances so two can't redefine the trigger at once.
      await q("SELECT pg_advisory_xact_lock(784512)");
      await q("ALTER TABLE messages ADD COLUMN IF NOT EXISTS deleted_at TIMESTAMPTZ NULL");
      for (const sql of MAIL_DATA_DDL) await q(sql);
    })
      .then(() => undefined)
      .catch((e) => {
        schemaReady = null; // retry on next request
        throw e;
      });
  }
  return schemaReady;
}

// JSONB columns come back parsed already; this also tolerates plain strings.
export function asJson<T>(v: unknown, fallback: T): T {
  if (v == null) return fallback;
  if (typeof v === "string") {
    try {
      return JSON.parse(v) as T;
    } catch {
      return fallback;
    }
  }
  return v as T;
}
