// Which failures are the edit's own fault. An editor sends again what the server failed to store,
// for as long as the tab is open, and gives up what the server refused. So what can never be
// stored has to be refused, and everything that may work later must not be.

/** A request the server understood and won't carry out. `cause` is there if that wasn't
 *  foreseen, so that whoever runs the server should hear of it. */
export class RefusedError extends Error {
  constructor(
    readonly statusCode: 400 | 404 | 409,
    message: string,
    options?: ErrorOptions,
  ) {
    super(message, options);
  }
}

/** It was meant for the document as it was before. `version` and `tag` are what it has now. */
export class VersionError extends RefusedError {
  constructor(
    readonly version: number,
    readonly tag: string,
  ) {
    super(409, "the document was changed meanwhile");
  }
}

/** Nothing is wrong with what was asked; it may work later. The message is for whoever asked. */
export class BusyError extends Error {
  readonly statusCode = 503;
}

/** Shown to people, in the middle of a sentence. */
const impossible = (cause: unknown): RefusedError => new RefusedError(400, "it can't be stored", { cause });

const outOfMemory = (e: unknown): boolean => /memory|allocat|string length|string longer/i.test(String((e as { message?: unknown } | null)?.message));

/** What is stored can't be read. Whoever sends something meanwhile can't help that, and it may
 *  be put right. */
export class UnreadableError extends Error {
  readonly statusCode = 500;
}

/** Run our own code on what is stored, together with what somebody sent. If it fails, that is
 *  the fault of what they sent only if `alone`, which leaves out what is stored, fails too. */
export function withStored<T>(work: () => T, alone: () => unknown = () => undefined): T {
  try {
    return work();
  } catch (e) {
    if (!outOfMemory(e)) {
      try {
        alone();
      } catch {
        throw impossible(e);
      }
    }
    throw new UnreadableError("what is stored can't be read", { cause: e });
  }
}

/** Whether Postgres refused the values themselves: they don't fit their type (class 22), are
 *  too large or too deep (54), or one is missing (23502). */
const refusesContent = (e: unknown): boolean => /^(22|54)...$|^23502$/.test(String((e as { code?: unknown } | null)?.code));

/** Remembers which errors came out of a store, to tell them from those of our own code. */
export class StoreFailures {
  private readonly seen = new WeakSet<object>();

  watch<S extends object>(store: S): S {
    const failed = (e: unknown): never => {
      if (e && typeof e === "object") this.seen.add(e);
      throw e;
    };
    return new Proxy(store, {
      get: (target, key) => {
        const member: unknown = Reflect.get(target, key, target);
        if (typeof member !== "function") return member;
        return (...args: unknown[]): unknown => {
          const result: unknown = member.apply(target, args);
          return result instanceof Promise ? result.catch(failed) : result;
        };
      },
    });
  }

  /** What to answer: that it is refused, or null if it is worth trying again. */
  refusal(e: unknown): Error | null {
    const status = (e as { statusCode?: unknown } | null)?.statusCode;
    if (typeof status === "number") return status < 500 ? (e as Error) : null;
    if (e && typeof e === "object" && this.seen.has(e)) return refusesContent(e) ? impossible(e) : null;
    return outOfMemory(e) ? null : impossible(e);
  }
}
