// Entry point (tsx src/server.ts) — the only place that touches a real Postgres
// pool and binds a port. The app itself is assembled in app.ts; tests import
// createApp from there with their own store.
import { createApp } from "./app";
import { PORT, RETENTION_DAYS } from "./config";
import { createPool } from "./db";
import { PgChangeStore } from "./store/ChangeStore";

const pool = createPool();
const store = new PgChangeStore(pool);
const { app } = await createApp(store);
await app.listen({ port: PORT, host: "0.0.0.0" });
console.log(`[cw-backend] listening on http://localhost:${PORT} (ws: /ws?doc=<id>)`);

for (const signal of ["SIGTERM", "SIGINT"] as const) {
  process.once(signal, () => {
    void app.close().then(() => pool.end()).finally(() => process.exit(0));
  });
}

if (RETENTION_DAYS > 0) {
  const purge = async (): Promise<void> => {
    try {
      const n = await store.purgeIdleDocuments(Date.now() - RETENTION_DAYS * 86_400_000);
      if (n > 0) console.log(`[cw-backend] deleted ${n} document(s) untouched for ${RETENTION_DAYS} days`);
    } catch (e) {
      console.error("[cw-backend] retention purge failed", e);
    }
  };
  void purge();
  setInterval(() => void purge(), 6 * 60 * 60 * 1000).unref();
}
