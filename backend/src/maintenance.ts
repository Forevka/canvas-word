// Deleting what is no longer wanted, every few hours. Several processes may do it at
// once: each row is only deleted by one of them.
import { WS_CLOSE } from "@cw/shared";
import type { AppContext } from "./context";
import type { DocumentRef } from "./store/ChangeStore";

const DAY_MS = 86_400_000;

export interface MaintenanceOptions {
  /** Delete documents nobody touched for this many days. 0, the default, keeps them. */
  retentionDays?: number;
  /** Delete documents for good after this many days in the trash. Default 30; 0 keeps them. */
  trashDays?: number;
  everyMs?: number;
}

/** DOCUMENT_RETENTION_DAYS and TRASH_RETENTION_DAYS. */
export function maintenanceFromEnv(env: NodeJS.ProcessEnv): MaintenanceOptions {
  const days = (name: string, fallback: number): number => {
    const n = env[name] ? Number(env[name]) : fallback;
    // A typo here would delete documents, so refuse to guess.
    if (!Number.isInteger(n) || n < 0) throw new Error(`${name} must be a whole number of days, not "${env[name]}"`);
    return n;
  };
  return { retentionDays: days("DOCUMENT_RETENTION_DAYS", 0), trashDays: days("TRASH_RETENTION_DAYS", 30) };
}

/** Clean up once. Returns how many documents were deleted. */
export async function runMaintenance({ store, bcast, emit }: Pick<AppContext, "store" | "bcast" | "emit">, opts: MaintenanceOptions = {}): Promise<number> {
  const { retentionDays = 0, trashDays = 30 } = opts;
  const now = Date.now();
  let count = 0;
  /** Told right away: if the next step fails, nobody could say later what was deleted. */
  const gone = (deleted: DocumentRef[]): void => {
    for (const { namespace, docId } of deleted) {
      bcast.evict(namespace, docId, WS_CLOSE.NotFound);
      emit({ type: "document.deleted", namespace, docId });
    }
    count += deleted.length;
  };
  if (retentionDays > 0) gone(await store.purgeIdleDocuments(now - retentionDays * DAY_MS));
  if (trashDays > 0) gone(await store.purgeTrash(now - trashDays * DAY_MS));
  await store.purgeLeftovers(now - 30 * DAY_MS);
  return count;
}

/** Clean up now and every few hours. Returns a function that stops it. */
export function startMaintenance(ctx: Pick<AppContext, "store" | "bcast" | "emit">, opts: MaintenanceOptions = {}): () => void {
  const run = (): void =>
    void runMaintenance(ctx, opts).then(
      (n) => n > 0 && console.log(`[cw-server] deleted ${n} document(s) past their time`),
      (e: unknown) => console.error("[cw-server] maintenance failed", e),
    );
  run();
  const timer = setInterval(run, opts.everyMs ?? 6 * 60 * 60 * 1000);
  timer.unref();
  return () => clearInterval(timer);
}
