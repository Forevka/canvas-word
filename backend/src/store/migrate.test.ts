// Each case gets a database of its own.
import { randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import { Pool } from "pg";
import { afterAll, afterEach, describe, expect, it } from "vitest";
import { createPool, DATABASE_URL } from "../db";
import { listMigrations, migrate } from "./migrate";

const root = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await root.query("SELECT 1").then(() => true, () => false));
const made: Array<{ name: string; pool: Pool }> = [];
const fresh = async (): Promise<Pool> => {
  const name = `cw_${randomUUID().replaceAll("-", "")}`;
  await root.query(`CREATE DATABASE ${name}`);
  const url = new URL(DATABASE_URL);
  url.pathname = `/${name}`;
  const pool = new Pool({ connectionString: url.href });
  made.push({ name, pool });
  return pool;
};
afterEach(async () => {
  for (const { name, pool } of made.splice(0)) {
    await pool.end();
    await root.query(`DROP DATABASE ${name}`);
  }
});
afterAll(() => root.end());

describe.runIf(dbUp)("migrate", () => {
  it("sets up an empty database once, however many processes start together", async () => {
    const pool = await fresh();
    const all = (await listMigrations()).map((m) => m.file);
    const runs = await Promise.all([migrate(pool), migrate(pool), migrate(pool)]);
    expect(runs.flat()).toEqual(all);
    expect(await migrate(pool)).toEqual([]);
  });

  it("continues where Flyway stopped", async () => {
    const pool = await fresh();
    const [first, ...rest] = await listMigrations();
    await pool.query(await readFile(new URL(`../../sql/migrations/${first!.file}`, import.meta.url), "utf8"));
    await pool.query("CREATE TABLE flyway_schema_history (version text, success boolean)");
    await pool.query("INSERT INTO flyway_schema_history VALUES ('1', true), ('2', false)");
    expect(await migrate(pool)).toEqual(rest.map((m) => m.file));
  });
});
