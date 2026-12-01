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

// One-time migration: adds messages.deleted_at (soft delete) if the table predates it.
let schemaReady: Promise<void> | null = null;
export function ensureSchema(): Promise<void> {
  if (!schemaReady) {
    schemaReady = execute("ALTER TABLE messages ADD COLUMN IF NOT EXISTS deleted_at TIMESTAMPTZ NULL")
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
