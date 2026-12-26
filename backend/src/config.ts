// Centralised environment configuration — read once at module load so the rest
// of the codebase never touches process.env directly.

/** HTTP port for the collaboration server. */
export const PORT = Number(process.env.BACKEND_PORT ?? 8787);

/** Uploads are token-guarded by default; set UPLOAD_PUBLIC=1 for anonymous upload. */
export const UPLOAD_REQUIRES_AUTH = process.env.UPLOAD_PUBLIC !== "1";

// Bodies have no fixed ceiling in this collaboration server: a base snapshot or a
// media blob can be large. Keep a generous limit (overridable) instead of Fastify's
// 1MB default — the raw http server it replaced had no limit at all.
export const BODY_LIMIT = Number(process.env.BACKEND_BODY_LIMIT ?? 256 * 1024 * 1024);

/** Largest WebSocket message. Edits are small and images travel over HTTP; this only
 *  has to fit a big paste. */
export const WS_MAX_PAYLOAD = Number(process.env.WS_MAX_PAYLOAD ?? 16 * 1024 * 1024);

/** How often to check that quiet connections are still there. */
export const WS_HEARTBEAT_MS = Number(process.env.WS_HEARTBEAT_MS ?? 30_000);

/** How long connections may take to end when the server stops, once everything is stored. */
export const CLOSE_GRACE_MS = 5_000;
/** The same for those with a request that is still being answered, such as a long PDF. Docker
 *  and others kill a process after a while, often 30 seconds. */
export const CLOSE_LIMIT_MS = 20_000;
