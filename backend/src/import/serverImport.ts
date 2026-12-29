// Server-side .docx import: parse an uploaded file into the document model on the
// backend (the import pipeline is pure / Node-safe) and persist it as a new
// document, so a caller can immediately open WordCanvas({ docId }) for review, or as
// the next version of one that exists.
//
// Media bridge: runImport with { collectMediaBytes } stamps each ImageBlock with a
// synthetic src ("cw-media:N") and hands back the raw bytes. We content-address
// the bytes into the media table (same sha256 the client uses) and swap each
// block's src for its mediaId — the portable handle serializeDocument keeps.

import { randomUUID } from "node:crypto";
import {
  deserializeDocument, emptyReview, forEachImage, forEachReviewImage, mediaIdForBytes, serializeDocument, soundDocument,
  type Document, type ImageSource, type LaterVersion, type ReviewLayer, type UserInfo,
} from "@cw/shared";
import type { Principal } from "../auth/access";
import { mediaIdsIn } from "../auth/authorship";
import { writeDoc } from "../export/serverExport";
import { cleanTitle } from "../http/headers";
import { FileRefusedError, files, JobError, JobRefused } from "../isolate/pool";
import type { Documents } from "../realtime/documents";
import { logged, type Report } from "../report";
import type { ChangeStore } from "../store/ChangeStore";
import { BusyError } from "../store/refused";

export interface UploadResult {
  docId: string;
  version: number;
  warnings: { code: string; message: string; /** With "changes-accepted": how many, and where. */ count?: number; places?: { place: string; count: number }[] }[];
}

/** A .docx as a document. Its images go by their content, and are in `media` until they are stored. */
interface ReadFile {
  doc: Document;
  review: ReviewLayer;
  media: Map<string, { mime: string; bytes: Uint8Array }>;
  warnings: UploadResult["warnings"];
}

async function readDocx(bytes: Uint8Array, tracked: "keep" | "accept"): Promise<ReadFile> {
  const result = await files.import(bytes, tracked === "keep");
  const review = (result.review as ReviewLayer | undefined) ?? emptyReview("local"); // the package's own types leave some of it open
  const media: ReadFile["media"] = new Map();
  const srcToMediaId = new Map<string, string>();
  for (const m of result.media) {
    const hash = await mediaIdForBytes(m.bytes);
    media.set(hash, m);
    srcToMediaId.set(m.src, hash);
  }
  // Rewrite blocks: synthetic src -> mediaId; serialize then drops the src.
  const file = (img: ImageSource): void => {
    const mediaId = srcToMediaId.get(img.src);
    if (mediaId) {
      img.mediaId = mediaId;
      img.src = "";
    }
  };
  forEachImage(result.doc, file);
  forEachReviewImage(review, file);
  return { doc: result.doc, review, media, warnings: result.warnings };
}

/** Store each image once (content-addressed). */
async function storeImages(store: ChangeStore, media: ReadFile["media"], onStored?: (hash: string, bytes: number) => void): Promise<void> {
  for (const [hash, { mime, bytes }] of media) {
    if (await store.putMedia({ hash, mime, bytes })) onStored?.(hash, bytes.byteLength);
  }
}

export async function parseAndStore(
  bytes: Uint8Array,
  filename: string | undefined,
  store: ChangeStore,
  user?: UserInfo,
  /** Told about each image the namespace did not have yet. */
  onStored?: (hash: string, bytes: number) => void,
  /** "accept" takes tracked changes as made and leaves comments out. By default they
   *  become suggestions and comments. */
  tracked: "keep" | "accept" = "keep",
): Promise<UploadResult> {
  const { doc, review, media, warnings } = await readDocx(bytes, tracked);
  await storeImages(store, media, onStored);

  if (user) await store.upsertUser(user);
  const snapshot = serializeDocument(soundDocument(doc));
  const title = filename ? cleanTitle(stripExt(filename)) : undefined;
  const created = await store.createDocument(snapshot, {
    ...(user?.id ? { createdBy: user.id } : {}),
    ...(title ? { title } : {}),
    media: [...media.keys()],
    ...(review.suggestions.length > 0 || review.threads.length > 0 ? { review } : {}),
  });
  return { docId: created.docId, version: created.version, warnings };
}

export interface ReplaceOptions {
  /** As for parseAndStore: whether the file's tracked changes and comments are read. */
  tracked?: "keep" | "accept";
  /** Only if the document and its suggestions are still what they were when it was exported with this `tag`
   *  (see exportDoc). Otherwise a VersionError is thrown. */
  ifTag?: string;
  onStored?: (hash: string, bytes: number) => void;
  /** Fetches the document's own fonts (see exportDoc). */
  fetcher?: typeof fetch;
  report?: Report;
}

export interface ReplaceResult {
  docId: string;
  version: number;
  /** Of what was stored, for `ifTag` with the next form of this file. Only if this one came with `ifTag`: otherwise
   *  what people wrote while it was read is in the document, but not in the file. */
  tag: string;
  /** False if the file says what the document says. Then nothing was stored. */
  changed: boolean;
  /** The id of a named version of what there was before. */
  before?: string;
  warnings: UploadResult["warnings"];
}

/** Put a .docx in the place of a document, as its next version. Null if there is no such document. */
export async function replaceWithDocx(store: ChangeStore, documents: Documents, docId: string, p: Principal, bytes: Uint8Array, opts: ReplaceOptions = {}): Promise<ReplaceResult | null> {
  const { tracked = "keep", ifTag, onStored, fetcher, report = logged } = opts;
  let file: ReadFile | undefined;
  const read = async (was: { doc: Document; review: ReviewLayer }): Promise<LaterVersion> => {
    file ??= await readDocx(bytes, tracked);
    // The file has the changes as made, so it is held against the document with them made.
    const now = tracked === "keep" ? was : await files.bake(was.doc, was.review, "accept");
    const own = await asFile(now);
    const later = await files.later(now, file, own, randomUUID());
    const used = new Set(mediaIdsIn([later.doc, later.suggestions]));
    const added = new Map([...file.media].filter(([hash]) => used.has(hash) && !own.media.has(hash)));
    await storeImages(store, added, onStored);
    await store.linkMedia(docId, [...added.keys()]);
    return { ...later, same: later.same && now.review.suggestions.length === was.review.suggestions.length };
  };
  /** What the document reads back as from a file: what is missing then isn't missing because somebody deleted it.
   *  Without that, all that a file can't hold would be lost, so then nothing is replaced. */
  const asFile = async (now: { doc: Document; review: ReviewLayer }): Promise<ReadFile> => {
    try {
      const copy = { doc: deserializeDocument(serializeDocument(now.doc)), review: structuredClone(now.review) };
      return await readDocx((await writeDoc(docId, copy, "docx", store, "keep", fetcher)).bytes, tracked);
    } catch (e) {
      if (e instanceof FileRefusedError && e.statusCode === 503) throw e; // busy
      report("could not tell what a Word file leaves out of a document", e);
      // Only what a worker itself says of the document would be the same another time.
      if (e instanceof JobError || e instanceof JobRefused) throw new FileRefusedError("this document can't be written as a Word file, so there is no telling what was changed in this one; nothing was replaced");
      throw new BusyError("could not hold the file against the document, try again in a minute; nothing was replaced", { cause: e });
    }
  };
  const done = await documents.replace(docId, p, read, ifTag);
  return done && { docId, version: done.version, tag: done.tag, changed: done.before !== undefined, ...(done.before !== undefined ? { before: done.before } : {}), warnings: file!.warnings };
}

/** "report.docx" -> "report"; tolerant of paths and missing extensions. */
function stripExt(name: string): string {
  const slash = Math.max(name.lastIndexOf("/"), name.lastIndexOf("\\"));
  const base = slash >= 0 ? name.slice(slash + 1) : name;
  const dot = base.lastIndexOf(".");
  return dot > 0 ? base.slice(0, dot) : base;
}
