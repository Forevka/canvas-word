// Shared dependencies handed to every route module — the seam that keeps the HTTP
// handlers (presentation) decoupled from how data, realtime, and webhooks are wired
// together in the composition root (app.ts).
import type { Access } from "./auth/access";
import type { Cursors } from "./auth/cursor";
import type { Emit } from "./events";
import type { Broadcaster } from "./realtime/Broadcaster";
import type { Documents } from "./realtime/documents";
import type { Report } from "./report";
import type { ChangeStore } from "./store/ChangeStore";
import type { WebhookDispatcher } from "./webhooks/dispatcher";

export interface AppContext {
  /** Bound to the default namespace; handlers use `store.scoped(…)`. */
  store: ChangeStore;
  access: Access;
  cursors: Cursors;
  bcast: Broadcaster;
  documents: Documents;
  dispatcher: WebhookDispatcher;
  emit: Emit;
  report: Report;
  /** Reaches URLs that callers supply (webhooks, fonts). */
  fetch: typeof fetch;
  /** How often an open socket's credential is checked again. 0: never. */
  recheckMs: number;
  /** The oldest version of the protocol an editor may speak. */
  minProtocol: number;
}
