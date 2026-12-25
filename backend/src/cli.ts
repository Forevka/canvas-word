#!/usr/bin/env node
// wordcanvas-server [start | migrate | move-media] — the server configured entirely by
// environment variables (see env.example). Programs that need more call createApp.
import { createApp } from "./app";
import { PORT } from "./config";
import { createPool } from "./db";
import { maintenanceFromEnv, startMaintenance } from "./maintenance";
import { S3MediaStorage, type MediaStorage } from "./media/MediaStorage";
import { RedisRooms } from "./realtime/RedisRooms";
import { PgChangeStore } from "./store/ChangeStore";
import { migrate } from "./store/migrate";

const { env } = process;
const log = (message: string): void => console.log(`[cw-server] ${message}`);

/** Object storage if S3_BUCKET is set; Postgres otherwise. */
function mediaFromEnv(): MediaStorage | undefined {
  if (!env.S3_BUCKET) return undefined;
  const need = (name: string): string => {
    if (!env[name]) throw new Error(`S3_BUCKET is set, so ${name} is needed too`);
    return env[name];
  };
  return new S3MediaStorage({
    bucket: env.S3_BUCKET,
    endpoint: need("S3_ENDPOINT"),
    accessKeyId: need("S3_ACCESS_KEY_ID"),
    secretAccessKey: need("S3_SECRET_ACCESS_KEY"),
    ...(env.S3_REGION ? { region: env.S3_REGION } : {}),
    ...(env.S3_PREFIX ? { prefix: env.S3_PREFIX } : {}),
  });
}

const pool = createPool();
// A connection that breaks while idle is replaced; without a listener it ends the process.
pool.on("error", (e) => console.error("[cw-server] database:", e.message));

async function applyMigrations(): Promise<void> {
  const applied = await migrate(pool);
  log(applied.length > 0 ? `applied ${applied.join(", ")}` : "the database is up to date");
}

async function start(): Promise<void> {
  const maintenance = maintenanceFromEnv(env);
  const media = mediaFromEnv();
  if (env.MIGRATE_ON_START === "1") await applyMigrations();
  const created = await createApp(new PgChangeStore(pool, media ? { media } : {}), {
    ...(env.REDIS_URL ? { rooms: new RedisRooms(env.REDIS_URL, env.REDIS_PREFIX ? { prefix: env.REDIS_PREFIX } : {}) } : {}),
    ...(env.BLOCK_PRIVATE_URLS === "1" ? { fetch: (await import("./http/publicFetch")).publicFetch } : {}),
  });
  await created.app.listen({ port: PORT, host: "0.0.0.0" });
  log(`listening on http://localhost:${PORT} (ws: /ws?doc=<id>)`);
  const stop = startMaintenance(created, maintenance);
  for (const signal of ["SIGTERM", "SIGINT"] as const) {
    process.once(signal, () => {
      stop();
      void created.app.close().then(() => pool.end()).finally(() => process.exit(0));
    });
  }
}

const commands: Record<string, () => Promise<void>> = {
  start,
  migrate: async () => {
    await applyMigrations();
    await pool.end();
  },
  "move-media": async () => {
    const media = mediaFromEnv();
    if (!media) throw new Error("set S3_BUCKET and the other S3_ variables first");
    const moved = await new PgChangeStore(pool, { media }).moveMedia((n) => n % 100 === 0 && log(`moved ${n} images`));
    log(`moved ${moved} images; run VACUUM FULL media to give the space back`);
    await pool.end();
  },
};
const command = commands[process.argv[2] ?? "start"];
if (!command) {
  console.error(`usage: wordcanvas-server [${Object.keys(commands).join(" | ")}]`);
  process.exit(2);
}
command().catch((e: unknown) => {
  console.error("[cw-server]", e instanceof Error ? e.message : e);
  process.exit(1);
});
