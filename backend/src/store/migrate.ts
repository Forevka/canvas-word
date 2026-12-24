// Applies sql/migrations in order. The repository's docker-compose uses Flyway for the
// same files; a database it has set up is recognised and continued from there.
import { existsSync } from "node:fs";
import { readdir, readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import type { Pool } from "pg";

/** Beside dist/ in the package, and two levels above this file in the repository. */
const DIR = ["../sql/migrations", "../../sql/migrations"].map((p) => fileURLToPath(new URL(p, import.meta.url))).find(existsSync);

export interface Migration {
  version: number;
  file: string;
}

export async function listMigrations(): Promise<Migration[]> {
  if (!DIR) throw new Error("the SQL migrations are missing from this installation");
  return (await readdir(DIR))
    .map((file) => ({ version: Number(/^V(\d+)__.+\.sql$/.exec(file)?.[1]), file }))
    .filter((m) => m.version > 0)
    .sort((a, b) => a.version - b.version);
}

/** Bring the database up to date. Safe to run from several processes at once, and when
 *  there is nothing to do. Returns the files applied. */
export async function migrate(pool: Pool): Promise<string[]> {
  const client = await pool.connect();
  const applied: string[] = [];
  try {
    await client.query("SELECT pg_advisory_lock(hashtext('cw_migrations'))");
    await client.query(
      "CREATE TABLE IF NOT EXISTS cw_migrations (version int PRIMARY KEY, file text NOT NULL, applied_at timestamptz NOT NULL DEFAULT now())",
    );
    const done = new Set((await client.query<{ version: number }>("SELECT version FROM cw_migrations")).rows.map((r) => r.version));
    const flyway = await client.query("SELECT to_regclass('flyway_schema_history') AS t");
    if (flyway.rows[0].t) {
      const rows = await client.query<{ version: string }>("SELECT version FROM flyway_schema_history WHERE success AND version IS NOT NULL");
      for (const r of rows.rows) done.add(Number(r.version));
    }
    for (const m of await listMigrations()) {
      if (done.has(m.version)) continue;
      const sql = await readFile(`${DIR}/${m.file}`, "utf8");
      await client.query("BEGIN");
      try {
        await client.query(sql);
        await client.query("INSERT INTO cw_migrations (version, file) VALUES ($1, $2)", [m.version, m.file]);
        await client.query("COMMIT");
      } catch (e) {
        await client.query("ROLLBACK");
        throw new Error(`migration ${m.file} failed: ${e instanceof Error ? e.message : String(e)}`, { cause: e });
      }
      applied.push(m.file);
    }
  } finally {
    await client.query("SELECT pg_advisory_unlock(hashtext('cw_migrations'))").catch(() => undefined);
    client.release();
  }
  return applied;
}
