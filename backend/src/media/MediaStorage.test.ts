// S3 against a real server: set S3_TEST_ENDPOINT, with the credentials testkey/testsecret.
import { randomUUID } from "node:crypto";
import { AwsClient } from "aws4fetch";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { createPool } from "../db";
import { PgChangeStore } from "../store/ChangeStore";
import { mediaKey, S3MediaStorage, type MediaStorage } from "./MediaStorage";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
afterAll(() => pool.end());

class Bucket extends Map<string, Uint8Array> {
  storage: MediaStorage = {
    put: async (k, b) => void this.set(k, b),
    get: async (k) => this.get(k) ?? null,
    delete: async (k) => void this.delete(k),
  };
}
const bytes = (s: string): Uint8Array => new TextEncoder().encode(s);

it("a namespace can't choose where in the bucket it lands", () => {
  for (const ns of ["..", ".", "a/b", "a/../b", "x?y#z", "ü"]) {
    const path = new URL(`http://s3/bucket/${mediaKey(ns, "h").split("/").map(encodeURIComponent).join("/")}`).pathname;
    expect(path).toMatch(/^\/bucket\/[^/]+\/h$/);
  }
  expect(new Set(["..", "%2E%2E", "%2e%2e"].map((ns) => mediaKey(ns, "h"))).size).toBe(3);
});

describe.runIf(dbUp)("PgChangeStore with media storage", () => {
  it("keeps bytes outside Postgres, and still reads what is inside", async () => {
    const namespace = `m-${randomUUID()}`;
    const bucket = new Bucket();
    const before = new PgChangeStore(pool, { namespace });
    const after = new PgChangeStore(pool, { namespace, media: bucket.storage });
    await before.putMedia({ hash: "old", mime: "image/png", bytes: bytes("old") });
    expect(await after.putMedia({ hash: "new", mime: "image/gif", bytes: bytes("new") })).toBe(true);
    expect(await after.putMedia({ hash: "new", mime: "image/gif", bytes: bytes("new") })).toBe(false);
    expect([...bucket.keys()]).toEqual([mediaKey(namespace, "new")]);
    for (const [hash, mime] of [["old", "image/png"], ["new", "image/gif"]] as const) {
      expect(await after.getMedia(hash)).toEqual({ hash, mime, bytes: bytes(hash) });
    }
    await expect(before.getMedia("new")).rejects.toThrow("object storage");
    expect((await after.usage()).mediaBytes).toBe(6);
  });
});

const endpoint = process.env.S3_TEST_ENDPOINT;
describe.runIf(endpoint)("S3MediaStorage", () => {
  const keys = { accessKeyId: "testkey", secretAccessKey: "testsecret" };
  const s3 = new S3MediaStorage({ endpoint: endpoint!, bucket: "cw-test", ...keys });
  beforeAll(async () => {
    await new AwsClient({ ...keys, service: "s3", region: "auto" }).fetch(`${endpoint}/cw-test`, { method: "PUT" });
  });

  it("stores, reads and deletes", async () => {
    const body = crypto.getRandomValues(new Uint8Array(60_000));
    for (const ns of [randomUUID(), "..", "a b/ü?#%"]) {
      const key = mediaKey(ns, randomUUID());
      expect(await s3.get(key)).toBeNull();
      await s3.put(key, body, "image/png");
      expect(await s3.get(key)).toEqual(body);
      await s3.delete(key);
      expect(await s3.get(key)).toBeNull();
      await s3.delete(key); // nothing left to delete is fine
    }
  });

  it("reports what the service refuses", async () => {
    const wrong = new S3MediaStorage({ endpoint: endpoint!, bucket: "cw-test", ...keys, secretAccessKey: "no" });
    await expect(wrong.put("a/b", bytes("x"), "image/png")).rejects.toThrow("answered 403");
  });
});
