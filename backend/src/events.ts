// What happened on the server, for whoever runs it: metering, audit, analytics. Facts
// only; what they mean (a bill, a limit, an alert) is the listener's business.
import { randomUUID } from "node:crypto";
import type { Role } from "./auth/access";
import { logged, type Report } from "./report";

interface Happened {
  /** Unique, so that a listener can store an event twice without counting it twice. */
  id: string;
  /** Epoch ms. */
  at: number;
  namespace: string;
  docId: string;
}

export type ServerEvent =
  /** Someone has the document open. `sessionId` names this one connection. */
  | (Happened & { type: "session.opened"; sessionId: string; role: Role; userId?: string })
  /** Their rights in it changed while it was open, by another token or by `restrict`. */
  | (Happened & { type: "session.role"; sessionId: string; role: Role; userId?: string })
  /** Not sent if the process is killed; a listener should give sessions a longest life. */
  | (Happened & { type: "session.closed"; sessionId: string; userId?: string; durationMs: number; changes: number })
  | (Happened & { type: "document.created"; userId?: string })
  /** A Word file took its place, as this version. `before` is the id of a named version of what there was. No
   *  webhooks are sent for comments and suggestions that came with the file, so this is what tells of them. */
  | (Happened & { type: "document.replaced"; version: number; before: string; userId?: string })
  /** Moved to the trash, taken out of it, or gone for good. */
  | (Happened & { type: "document.trashed" | "document.restored" | "document.deleted" })
  | (Happened & { type: "export.completed"; format: "docx" | "pdf"; bytes: number; durationMs: number })
  /** An image this namespace did not have yet, stored for a document. For how much is
   *  stored in all, ask the store's usage(): it also knows images of an upload that failed
   *  halfway, and those sent to an open server's /media. */
  | (Happened & { type: "media.stored"; hash: string; bytes: number });

export type ServerEventListener = (event: ServerEvent) => void | Promise<void>;

type Unstamped<E> = E extends ServerEvent ? Omit<E, "id" | "at"> : never;
export type Emit = (event: Unstamped<ServerEvent>) => void;

/** A listener can't slow down or break what it listens to. */
export const emitter =
  (listener: ServerEventListener | undefined, report: Report = logged): Emit =>
  (event) => {
    if (!listener) return;
    void (async () => listener({ id: randomUUID(), at: Date.now(), ...event } as ServerEvent))().catch((e: unknown) =>
      report("onEvent failed", e),
    );
  };
