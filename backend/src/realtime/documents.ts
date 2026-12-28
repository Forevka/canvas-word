// The one way a change, a comment or a suggestion gets into a document, whichever
// transport brought it: checked, stored, and broadcast. Changes are broadcast in the
// order the store gave them.
import { randomUUID } from "node:crypto";
import { isDeepStrictEqual } from "node:util";
import type { WebSocket } from "ws";
import {
  blockExists, canCite, commentsIn, definitionOps, isPossibleOp, locateParagraph, mappersOf, mapReviewOpAnchors, needsTable, onTopOf, placeBlocks, putsBack,
  replayingWithReview, serializeDocument, textsKept, textsReplaced, transformOps, withoutLeftovers,
  type Change, type CommentThread, type Document, type LaterVersion, type Op, type ReviewLayer, type ReviewOp, type ReviewOpEnvelope, type Suggestion,
} from "@cw/shared";
import { allows, type Principal } from "../auth/access";
import { authoriseChange, authoriseReviewOp, deletedComments, DeletedError, ForbiddenError, mediaIdsIn } from "../auth/authorship";
import type { ChangeStore } from "../store/ChangeStore";
import { threadsBefore } from "../store/earlierPlaces";
import { checkpoint, CHECKPOINT_EVERY, CHECKPOINT_OPS, documentTag, loadDocument, loadTagged, loadWithReview, type LoadedDocument } from "../store/history";
import { BusyError, RefusedError, StoreFailures, VersionError, withStored } from "../store/refused";
import { storable } from "../store/storable";
import { inTurns, pause } from "../store/turns";
import { logged, type Report } from "../report";
import type { WebhookDispatcher } from "../webhooks/dispatcher";
import type { Broadcaster } from "./Broadcaster";

/** Reject what could never have come from an editor, of any version. Whether an op fits the
 *  document isn't checked: one that doesn't does nothing (see shared tryApplyEdit). */
function validate(change: Change): void {
  const ok =
    typeof change.id === "string" && change.id.length > 0 && change.id.length <= 200 &&
    typeof change.siteId === "string" &&
    Number.isInteger(change.baseVersion) && change.baseVersion >= 0 &&
    Array.isArray(change.ops) &&
    change.ops.every((op) => op !== null && typeof op === "object" && typeof op.type === "string" && isPossibleOp(op));
  if (!ok) throw new RefusedError(400, "malformed change");
}

/** Only a version that the server restores says what it left of the text before. */
const asTheirs = (change: Change): Change => ({
  ...change,
  ops: change.ops.map((op) => (op.type === "setDocument" ? { type: op.type, doc: op.doc } : op)),
});

/** Documents whose last checkpoint is remembered. For others only the regular ones count. */
const REMEMBERED = 1_000;
/** How many changes a late comment is moved past before others get their turn. */
const STRETCH = 100;

/** The siteId of a version that takes the place of all there is: an earlier one, or a file. */
const RESTORED = "server";
const BEFORE = "Before restoring";
const BEFORE_FILE = "Before replacing it with a Word file";
/** So long is looked for the places that comments had, and so long while others wait for it. */
const SEARCH_MS = 60_000;
const SEARCH_HELD_MS = 5_000;
/** So often is it tried to store such a version. The last time, other servers have to wait. */
const RESTORE_TRIES = 4;
/** How many documents with a long history are restored at a time. */
const LONG_ONES = 2;

const NOTHING = { blocks: [] } as unknown as Document;

const busy = (what: string): string => `Others are changing this document right now. Nothing was ${what}, try again in a moment.`;

const failures = new StoreFailures();

type Reviewed = LoadedDocument & { review: ReviewLayer };

/** The threads that aren't in that version, and whose place there isn't known either. */
function unplaced(then: Reviewed, now: Reviewed, places: ReadonlyMap<string, CommentThread>): CommentThread[] {
  const known = new Set(then.review.threads.map((t) => t.id));
  return now.review.threads.filter((t) => !known.has(t.id) && !places.has(t.id));
}

/** Every comment where its words are in that version: later ones at `places`. */
function threadsBack(then: Reviewed, now: ReviewLayer, places: ReadonlyMap<string, CommentThread>): CommentThread[] {
  const known = new Map(then.review.threads.map((t) => [t.id, t]));
  return now.threads.map(({ lost: _, ...t }) => {
    const { anchor, lost } = known.get(t.id) ?? places.get(t.id)!;
    return { ...t, anchor, ...(lost ? { lost } : {}) };
  });
}

/** What makes the suggestions of `now` these, and adds the threads that are new or not as they were. */
function reviewOps(now: ReviewLayer, suggestions: readonly Suggestion[], threads: readonly CommentThread[]): ReviewOp[] {
  const wanted = new Set(suggestions.map((s) => s.id));
  const present = new Map<string, Suggestion | CommentThread>([...now.suggestions, ...now.threads].map((x) => [x.id, x]));
  const isNew = (x: Suggestion | CommentThread): boolean => !isDeepStrictEqual(present.get(x.id), x);
  return [
    ...now.suggestions.filter((s) => !wanted.has(s.id)).map(({ id }): ReviewOp => ({ type: "removeSuggestion", id })),
    ...suggestions.filter(isNew).map((s): ReviewOp => ({ type: "addSuggestion", s })),
    ...threads.filter(isNew).map((t): ReviewOp => ({ type: "addThread", t })),
  ];
}

/** A version that was stored in the place of all there was. */
interface Placed {
  change: Change;
  before: string;
  review: ReviewOpEnvelope[];
  suggestion: ReviewOpEnvelope | undefined;
}

export class Documents {
  /** The last queued work per document, for its changes and for its comments. */
  private readonly queues = new Map<string, Promise<unknown>>();
  /** Per document, the last checkpoint written here and the ops stored here since. */
  private readonly since = new Map<string, { version: number; ops: number }>();
  private longRestores = 0;

  constructor(
    private readonly store: ChangeStore,
    private readonly bcast: Broadcaster,
    private readonly dispatcher: WebhookDispatcher,
    private readonly report: Report = logged,
  ) {}

  /** Store a change and send it to the room. `repeated` means it was stored before:
   *  the room has seen it, and only its sender still needs the confirmation. Throws an error
   *  with a status below 500 for what will never be stored, however often it is sent. */
  async submit(docId: string, p: Principal, change: Change): Promise<{ change: Change; repeated: boolean }> {
    const store = failures.watch(this.store.scoped(p.namespace));
    try {
      return await this.submitInTurn(store, docId, p, change);
    } catch (e) {
      const refusal = failures.refusal(e);
      if (!refusal) throw e;
      // It may have been stored before, and only the confirmation got lost. Since then the
      // rights, the document or this server may have changed.
      const stored = await this.storedBefore(store, docId, change);
      if (!stored) throw refusal;
      return { change: stored, repeated: true };
    }
  }

  private async storedBefore(store: ChangeStore, docId: string, { id, baseVersion }: Change): Promise<Change | undefined> {
    if (typeof id !== "string" || !Number.isSafeInteger(baseVersion) || baseVersion < 0) return undefined;
    for (let at = baseVersion, more = true; more; at += STRETCH) {
      const changes = await store.getChanges(docId, at, at + STRETCH);
      const found = changes.find((c) => c.id === id);
      if (found) return found;
      more = changes.length === STRETCH;
    }
    return undefined;
  }

  private submitInTurn(store: ChangeStore, docId: string, p: Principal, change: Change): Promise<{ change: Change; repeated: boolean }> {
    return this.inOrder(docId, async () => {
      validate(change);
      const checked = authoriseChange(p, storable(asTheirs(change)));
      const head = await store.getHead(docId);
      if (head !== null && change.baseVersion > head) {
        throw new RefusedError(409, "the change was made on a version this server does not have");
      }
      // Whoever may not see the history doesn't have the sources of deleted citations. If they
      // need one all the same, as in a list of all sources, everybody has to get it.
      if (p.history === false && change.ops.some(canCite)) {
        const now = await loadDocument(store, docId);
        const ops = (now ? withStored(() => definitionOps(now.doc, change.ops), () => definitionOps(NOTHING, change.ops)) : []).filter((op) => op.type === "setSource");
        if (now && ops.length > 0) {
          const lost = await store.appendChange(docId, { id: randomUUID(), docId, baseVersion: now.version, siteId: "server", origin: "command", ts: Date.now(), ops });
          this.bcast.publish(p.namespace, docId, lost);
          this.countTowardsCheckpoint(store, docId, lost);
        }
      }
      const accepted = await store.appendChange(docId, await this.placed(store, docId, checked));
      const repeated = head !== null && accepted.seq! < head;
      // It is in the log now, so the room hears of it whatever happens next.
      if (!repeated) {
        this.bcast.publish(p.namespace, docId, accepted);
        this.dispatcher.onChange(docId, p.namespace, accepted.userId);
        this.countTowardsCheckpoint(store, docId, accepted);
      }
      // Clients of an open server upload images outside any document; connect them here.
      // On a resend too: the first attempt may have failed at exactly this point.
      if (p.open) {
        await store.linkMedia(docId, mediaIdsIn(accepted.ops)).catch((e: unknown) => {
          if (!failures.refusal(e)) throw e;
          this.report("could not note the images of an edit", e); // no such image can exist
        });
      }
      return { change: accepted, repeated };
    });
  }

  /** Make the document what it was at a version, with the suggestions there were then: the text
   *  alone doesn't tell what is only suggested. Comments stay. `named` is the id of the named
   *  version that is meant. What there was before is a named version afterwards, `before`: later
   *  suggestions are only there. Null if there is no such version. */
  async restore(docId: string, p: Principal, version: number, named?: string): Promise<{ version: number; before: string } | null> {
    const store = failures.watch(this.store.scoped(p.namespace));
    try {
      return await this.inOrder(`${docId} restore`, async () => {
        const meant = named === undefined ? undefined : await store.getNamedVersion(docId, named, version);
        if (meant === null) return null;
        // That version stays as it is, unless an older suggestion arrives late.
        let loaded: { then: Reviewed; lastReviewOp: number } | undefined;
        const load = async (from: ChangeStore) => {
          const now = await loadWithReview(from, docId);
          if (now && loaded?.lastReviewOp !== now.lastReviewOp) {
            const then = await loadWithReview(from, docId, version, meant?.lastOp);
            loaded = then ? { then, lastReviewOp: now.lastReviewOp } : undefined;
          }
          await pause();
          return now && loaded ? { then: loaded.then, now } : null;
        };
        // Meanwhile the document goes on being edited. Who comments then is asked for in a second round.
        const places = new Map<string, CommentThread>();
        for (let round = 0; round < 2; round++) {
          const both = await load(store);
          if (!both) return null;
          const { then, now } = both;
          if (!(await this.findPlaces(store, docId, then, now, places))) break;
        }
        return this.inPlace(store, docId, p, "restored", async (on) => {
          const both = await load(on);
          if (!both) return null;
          const { then, now } = both;
          await this.findPlaces(on, docId, then, now, places, true);
          return this.restoreOnce(on, docId, p, then, now, places, meant?.name);
        });
      });
    } catch (e) {
      throw failures.refusal(e) ?? e;
    }
  }

  /** Put what a Word file says in the place of the document, as a new version. `read` makes that version from
   *  the document as it is; it takes a while, and what others do meanwhile is carried over. With `ifTag`
   *  a VersionError is thrown if the document has another tag (documentTag) when this is stored. What there was before is
   *  a named version afterwards, `before`. Without `before` the file said nothing new, and nothing was stored.
   *  `tag` is that of what is there then, before anybody changes it again. Null if there is no such document. */
  async replace(docId: string, p: Principal, read: (now: Reviewed) => Promise<LaterVersion>, ifTag?: string): Promise<{ version: number; tag: string; before?: string } | null> {
    const store = failures.watch(this.store.scoped(p.namespace));
    const load = async (from: ChangeStore) => {
      const now = await loadTagged(from, docId);
      if (now && ifTag !== undefined && now.tag !== ifTag) throw new VersionError(now.version, now.tag);
      await pause();
      return now;
    };
    return this.inOrder(`${docId} restore`, async () => {
      for (let round = 0; round < RESTORE_TRIES; round++) {
        const was = await load(store);
        if (!was) return null;
        const later = await read(was);
        await pause();
        /** The tag of what was stored. What others do right after it isn't in there. */
        let tagOf = async (): Promise<string> => was.tag;
        try {
          const done = await this.inPlace(store, docId, p, "replaced", async (on) => {
            const now = await load(on);
            if (!now) return null;
            if (now.created !== was.created) return "outdated"; // deleted and made again with the same id
            const placed = await this.replaceOnce(on, docId, p, was, later, now);
            tagOf = async () => {
              if (typeof placed === "string" || !("change" in placed)) return now.tag;
              const { review } = await inTurns(replayingWithReview(docId, serializeDocument(now.doc), now.version, [placed.change], placed.review, { layer: now.review, version: now.version }));
              return documentTag(docId, now.created, { version: now.version + 1, review });
            };
            return placed;
          });
          if (done !== "outdated") return done && { ...done, tag: await tagOf() };
        } catch (e) {
          throw failures.refusal(e) ?? e;
        }
      }
      throw new BusyError(busy("replaced"));
    });
  }

  private async replaceOnce(store: ChangeStore, docId: string, p: Principal, was: Reviewed, later: LaterVersion, now: Reviewed & { lastReviewOp: number; created: string | undefined }) {
    const edits = now.version > was.version ? (await store.getChanges(docId, was.version, now.version)).flatMap((c) => c.ops) : [];
    if (edits.some((op) => op.type === "setDocument")) return "outdated"; // another version was restored meanwhile
    const next = withStored(() => onTopOf(later, was, now, edits));
    await pause();
    const threads = commentsIn(next, now, next.threads.length > 0 ? await deletedComments(store, docId, now.review) : []);
    if (next.same && isDeepStrictEqual(threads, now.review.threads)) return { version: now.version };
    await pause();
    const doc = withoutLeftovers(next.doc, next.suggestions, true);
    const replaced = textsReplaced(now.doc, doc);
    await pause();
    return this.placeOnce(store, docId, p, now, doc, replaced, reviewOps(now.review, next.suggestions, threads), BEFORE_FILE);
  }

  /** Runs `attempt` until no other process has stored something meanwhile, and tells everybody what it stored. */
  private inPlace<T>(store: ChangeStore, docId: string, p: Principal, what: string, attempt: (on: ChangeStore) => Promise<Placed | "changed" | T>): Promise<{ version: number; before: string } | T> {
    return this.inOrder(docId, () => this.inOrder(`${docId} review`, async () => {
      for (let tries = 1; tries <= RESTORE_TRIES; tries++) {
        const done = tries < RESTORE_TRIES ? await attempt(store) : await this.inOrder(" held", () => store.held(docId, attempt));
        if (done === "changed") continue;
        return typeof done === "object" && done !== null && "change" in done ? this.tellPlaced(store, docId, p, done as Placed) : (done as T);
      }
      throw new BusyError(busy(what));
    }));
  }

  /** Adds to `places` where the comments that are later than `then` were at that version, and
   *  says whether there were any to add. */
  private async findPlaces(store: ChangeStore, docId: string, then: Reviewed, now: Reviewed, places: Map<string, CommentThread>, held = false): Promise<boolean> {
    const later = unplaced(then, now, places);
    if (later.length === 0) return false;
    const work = () => threadsBefore(store, docId, later, now.version, then, Date.now() + (held ? SEARCH_HELD_MS : SEARCH_MS));
    const long = !held && now.version - then.version > CHECKPOINT_EVERY;
    for (const t of await (long ? this.inOrder(` long ${this.longRestores++ % LONG_ONES}`, work) : work())) places.set(t.id, t);
    return true;
  }

  private async restoreOnce(store: ChangeStore, docId: string, p: Principal, then: Reviewed, now: Reviewed & { lastReviewOp: number }, places: ReadonlyMap<string, CommentThread>, name: string | undefined) {
    // Everybody who has the document open gets all of it, also who may not see its history.
    // To lose a source would be worse than to show one.
    const back = withoutLeftovers(then.doc, then.review.suggestions, true);
    await pause();
    const replaced = textsReplaced(now.doc, then.doc);
    await pause();
    const review = withStored(() => reviewOps(now.review, then.review.suggestions, threadsBack(then, now.review, places)));
    return this.placeOnce(store, docId, p, now, back, replaced, review, name && !name.startsWith(BEFORE) ? `${BEFORE} \u201c${name}\u201d` : `${BEFORE} an earlier version`);
  }

  /** Store `next` in the place of `now`, and `now` as a version with this name. `replaced`: the paragraphs and
   *  tables that say something else. */
  private async placeOnce(store: ChangeStore, docId: string, p: Principal, now: Reviewed & { lastReviewOp: number; created?: string | undefined }, next: Document, replaced: string[], ops: readonly ReviewOp[], name: string): Promise<Placed | "changed"> {
    const { doc } = serializeDocument(next);
    await pause();
    const kept = textsKept(now.doc, next, replaced);
    await pause();
    const change = authoriseChange(p, {
      id: randomUUID(), docId, baseVersion: now.version, siteId: RESTORED, origin: "command", ts: Date.now(),
      ops: [{ type: "setDocument", doc, replaced, kept }],
    });
    // What a file brings was done elsewhere, by whom only the file says: it isn't the doing of who sends it,
    // now or when their suggestions are counted later. `document.replaced` tells of it.
    const fromFile = name === BEFORE_FILE;
    const review = ops.map((op): ReviewOpEnvelope => ({ id: randomUUID(), op, dependsOnSeq: now.version + 1, ...(p.user && !fromFile ? { author: p.user } : {}) }));
    const suggestion = fromFile ? undefined : review.find(({ op }) => /Suggestion$/.test(op.type));
    if (suggestion) await this.dispatcher.beforeSuggestion(docId, p.namespace, suggestion, store);
    if (p.user) await store.upsertUser(p.user);
    const done = await store.appendWithReview(docId, change, review, now.lastReviewOp, { name, ...(p.user ? { createdBy: p.user.id } : {}) }, now.created);
    return done ? { ...done, review, suggestion } : "changed"; // another process was faster
  }

  private tellPlaced(store: ChangeStore, docId: string, p: Principal, { change, before, review, suggestion }: Placed): { version: number; before: string } {
    this.bcast.publish(p.namespace, docId, change);
    for (const env of review) this.bcast.publishReview(p.namespace, docId, env);
    this.dispatcher.onChange(docId, p.namespace, change.userId);
    if (suggestion) this.dispatcher.onSuggestion(docId, p.namespace, suggestion);
    this.countTowardsCheckpoint(store, docId, change);
    return { version: change.seq! + 1, before };
  }

  /** The change on top of the newest version, if it puts something in and others have changed the
   *  document meanwhile. Only the document tells at which index the neighbours of a block are now,
   *  whether somebody else has put the same back, and which row an older editor means. */
  private async placed(store: ChangeStore, docId: string, change: Change): Promise<Change> {
    if (!change.ops.some(putsBack)) return change;
    if (change.baseVersion >= ((await store.getHead(docId)) ?? 0) && !change.ops.some(needsTable)) return change;
    const now = await loadDocument(store, docId);
    if (!now) return change;
    const since = (await store.getChanges(docId, change.baseVersion, now.version)).flatMap((c) => c.ops);
    const ops = withStored(
      () => placeBlocks(now.doc, transformOps(change.ops, since, "right")),
      () => placeBlocks(NOTHING, transformOps(change.ops, change.ops, "right")),
    );
    return { ...change, baseVersion: now.version, ops };
  }

  private countTowardsCheckpoint(store: ChangeStore, docId: string, { seq, ops }: Change): void {
    const { version = 0, ops: before = 0 } = this.since.get(docId) ?? {};
    const due = before + ops.length >= CHECKPOINT_OPS || (seq! + 1) % CHECKPOINT_EVERY === 0;
    this.remember(docId, version, due ? 0 : before + ops.length);
    // Before the next change, or a burst of large ones would be replayed over and over.
    if (due) void this.inOrder(docId, async () => this.remember(docId, (await checkpoint(store, docId)) ?? version, 0));
  }

  private remember(docId: string, version: number, ops: number): void {
    this.since.delete(docId); // so that the first one is the longest untouched
    this.since.set(docId, { version, ops });
    if (this.since.size > REMEMBERED) this.since.delete(this.since.keys().next().value!);
  }

  /** Store an op on a comment or suggestion, and tell the room (except the sender, who has
   *  it) and the webhooks. One that was stored before is not told again. One at a time, so
   *  that nobody replies to a thread that is just being deleted. */
  async review(docId: string, p: Principal, env: ReviewOpEnvelope, sender?: WebSocket): Promise<void> {
    const store = failures.watch(this.store.scoped(p.namespace));
    try {
      await this.reviewInTurn(store, docId, p, env, sender);
    } catch (e) {
      const refusal = failures.refusal(e);
      if (!refusal) throw e;
      if (!env.id || !(await store.getReviewOps(docId)).some((known) => known.id === env.id)) throw refusal;
    }
  }

  private async reviewInTurn(store: ChangeStore, docId: string, p: Principal, env: ReviewOpEnvelope, sender?: WebSocket): Promise<void> {
    if (!allows(p, "comment")) throw new ForbiddenError("your role cannot comment");
    if (typeof env.op?.type !== "string" || !isPossibleOp(env.op)) throw new RefusedError(400, "malformed comment or suggestion");
    let op = storable(env.id ? env : { ...env, id: randomUUID() }); // events refer to the id
    // Somebody who was away for a day may have many of these, and each takes a while. Nobody
    // else waits for that, and only one of a document is worked on.
    if (!(op.dependsOnSeq >= (await this.recent(store, docId)))) {
      op = await this.inOrder(`${docId} late`, async () => this.upToDate(store, docId, (await authoriseReviewOp(store, docId, p, op)).env));
    }
    return this.inOrder(`${docId} review`, () => this.reviewNow(store, docId, p, op, sender));
  }

  private async reviewNow(store: ChangeStore, docId: string, p: Principal, env: ReviewOpEnvelope, sender?: WebSocket): Promise<void> {
    const { env: checked, seen } = await authoriseReviewOp(store, docId, p, env);
    const head = (await store.getHead(docId)) ?? 0;
    const review = await this.upToDate(store, docId, checked);
    const suggestion = /Suggestion$/.test(review.op.type);
    if (suggestion) await this.dispatcher.beforeSuggestion(docId, p.namespace, review);
    const stored = await store.appendReviewOp(docId, review, seen, suggestion ? head : undefined);
    if (stored === null) return this.reviewNow(store, docId, p, env, sender); // another process was faster
    if (!stored) return;
    this.bcast.publishReview(p.namespace, docId, review, sender);
    if (suggestion) this.dispatcher.onSuggestion(docId, p.namespace, review);
    else void this.dispatcher.onReviewOp(docId, p.namespace, review);
  }

  /** An op from before the last checkpoint, moved to where its text is now. As it is,
   *  everybody who opens the document would have to replay all changes since. What somebody
   *  decided about a suggestion before a version was restored, or a file put in, is refused: that
   *  has brought back the suggestion along with its text, and they have to see it again. */
  private async upToDate(store: ChangeStore, docId: string, env: ReviewOpEnvelope): Promise<ReviewOpEnvelope> {
    if (/Suggestion$/.test(env.op.type) && (await this.restoredSince(store, docId, env.dependsOnSeq))) {
      throw new DeletedError("Another version took the place of this one meanwhile.");
    }
    const from = await this.recent(store, docId);
    if (env.dependsOnSeq >= from) return env;
    let { op } = env;
    if (op.type !== "addSuggestion" && op.type !== "addThread" && op.type !== "growSuggestion") return { ...env, dependsOnSeq: from };
    let at = env.dependsOnSeq;
    for (let more = true; more; ) {
      const changes = await store.getChanges(docId, at, at + STRETCH);
      withStored(
        () => {
          for (const m of mappersOf(changes.flatMap((c) => c.ops))) op = mapReviewOpAnchors(op, m) as typeof op;
        },
        () => mapReviewOpAnchors(op, ({ blockId, offset }) => ({ blockId, offset })),
      );
      at += changes.length;
      more = changes.length === STRETCH;
    }
    const ends = op.type === "growSuggestion" ? [op.end] : Object.values(op.type === "addThread" ? op.t.anchor : op.s.anchor);
    const now = await loadDocument(store, docId);
    if (now && !ends.every((p) => locateParagraph(now.doc, p.blockId) || blockExists(now.doc, p.blockId))) {
      // A resend was stored while its text was still there.
      if (!(await store.getReviewOps(docId)).some((known) => known.id === env.id)) throw new DeletedError("The text this belongs to was deleted.");
    }
    return { ...env, op, dependsOnSeq: at };
  }

  private async restoredSince(store: ChangeStore, docId: string, version: number): Promise<boolean> {
    const head = (await store.getHead(docId)) ?? 0;
    for (let at = version; at < head; at += STRETCH) {
      const changes = await store.getChanges(docId, at, at + STRETCH);
      if (changes.some((c) => c.siteId === RESTORED && c.ops.some((op) => op.type === "setDocument"))) return true;
    }
    return false;
  }

  /** The version of the last checkpoint, as far as is known here. */
  private async recent(store: ChangeStore, docId: string): Promise<number> {
    const head = (await store.getHead(docId)) ?? 0;
    return Math.max(Math.min(this.since.get(docId)?.version ?? 0, head), head - (head % CHECKPOINT_EVERY));
  }

  /** Run work on one document at a time. Without this, two changes stored one after
   *  the other could be broadcast the other way round. */
  private inOrder<T>(key: string, work: () => Promise<T>): Promise<T> {
    const run = (this.queues.get(key) ?? Promise.resolve()).then(work, work);
    const settled = run.catch(() => undefined).finally(() => {
      if (this.queues.get(key) === settled) this.queues.delete(key);
    });
    this.queues.set(key, settled);
    return run;
  }

  /** Resolves when everything accepted so far is stored. */
  async idle(): Promise<void> {
    await Promise.all(this.queues.values());
  }
}
