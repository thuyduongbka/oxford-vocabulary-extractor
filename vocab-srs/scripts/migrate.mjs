// Applies new files in supabase/migrations to the database in DATABASE_URL.
// Runs before `next build`. On Vercel it only touches the database for production
// deploys, so preview builds never change real data. Run by hand with `npm run migrate`.
import { readdir, readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pg from "pg";

const dir = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "supabase", "migrations");
const url = process.env.DATABASE_URL;
const onVercel = Boolean(process.env.VERCEL);
const production = process.env.VERCEL_ENV === "production";

if (onVercel && !production) {
  console.log(`[migrate] ${process.env.VERCEL_ENV} build: skipped`);
  process.exit(0);
}
if (!url) {
  if (production) {
    // Shipping code that expects tables the database lacks breaks the app; stop the deploy instead.
    console.error("[migrate] DATABASE_URL is not set for Production. Add it in Vercel → Settings → Environment Variables.");
    process.exit(1);
  }
  console.log("[migrate] no DATABASE_URL: skipped");
  process.exit(0);
}

const files = (await readdir(dir)).filter((f) => /^\d+_.+\.sql$/.test(f)).sort();
const local = /@(localhost|127[.]0[.]0[.]1)[:/]/.test(url);
// Supabase signs its certificate with its own CA; the connection is still encrypted.
const conn = new URL(url);
conn.searchParams.delete("sslmode");
const db = new pg.Client({ connectionString: conn.href, ssl: local ? false : { rejectUnauthorized: false } });

try {
  await db.connect();
  // One deploy at a time: a second build waits here until the first has finished.
  await db.query("select pg_advisory_lock(727274)");
  await db.query(`create table if not exists schema_migrations (
    name text primary key,
    applied_at timestamptz not null default now()
  )`);
  await db.query("alter table schema_migrations enable row level security");
  const done = new Set((await db.query("select name from schema_migrations")).rows.map((r) => r.name));
  const todo = files.filter((f) => !done.has(f));
  if (todo.length === 0) console.log(`[migrate] up to date (${files.length} migrations)`);
  for (const f of todo) {
    const text = await readFile(path.join(dir, f), "utf8");
    try {
      await db.query("begin");
      await db.query(text);
      await db.query("insert into schema_migrations (name) values ($1)", [f]);
      await db.query("commit");
    } catch (e) {
      await db.query("rollback");
      throw new Error(`${f}: ${e.message}`);
    }
    console.log(`[migrate] applied ${f}`);
  }
} catch (e) {
  console.error(`[migrate] failed: ${e.message}`);
  process.exitCode = 1;
} finally {
  await db.end();
}
