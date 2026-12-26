// Online document operations: publish a local document to the backend (so it gets a
// server doc id + becomes shareable), load/join an existing one, and move
// content-addressed images between clients. Reuses @cw/shared serialization and the
// session media store.

import { collectMediaIds, forEachReviewImage, partMarks, PROTOCOL_VERSION, serializeDocument, soundDocument, soundReview, type Change, type Document, type ImageBlock, type Op, type ReviewLayer, type UserInfo } from "@cw/shared";
import { mediaStore, mediaUrl, rehydrateDocMedia } from "../media/store";
import type { Backend } from "./backend";
import { uuid } from "../app/uuid";
import type { Large } from "./SyncClient";

/** Max media transfers in flight at once. They share one HTTP/2 connection and each
 *  costs a roughly fixed server round-trip independent of payload size, so a small
 *  pool collapses N serial round-trips into a few parallel waves. */
const MEDIA_CONCURRENCY = 6;
/** For one image, or a document that is sent: they can be large, and the line slow. */
const MEDIA_TIMEOUT_MS = 120_000;

/** Run `work` over `items`, a few at a time. */
async function pooled<T>(items: T[], work: (item: T) => Promise<void>): Promise<void> {
  let next = 0;
  const worker = async (): Promise<void> => {
    while (next < items.length) await work(items[next++]!);
  };
  await Promise.all(Array.from({ length: Math.min(MEDIA_CONCURRENCY, items.length) }, worker));
}

/** gzip a UTF-8 string via the platform CompressionStream (no JS deflate lib).
 *  The document snapshot is large, repetitive JSON that shrinks ~8×, turning the
 *  POST /docs upload from hundreds of KB into tens. */
async function gzipText(text: string): Promise<ArrayBuffer> {
  const stream = new Blob([text]).stream().pipeThrough(new CompressionStream("gzip"));
  return new Response(stream).arrayBuffer();
}

/** Upload images this session holds; ids it has no bytes for are skipped. */
export async function uploadMedia(backend: Backend, docId: string, mediaIds: Iterable<string>): Promise<void> {
  await pooled([...mediaIds], async (id) => {
    const blob = mediaStore().get(id);
    if (!blob) return;
    await backend.request(docId, backend.mediaPath(docId, id), {
      method: "PUT",
      headers: { "content-type": blob.mime },
      body: new Uint8Array(blob.bytes),
      signal: AbortSignal.timeout(MEDIA_TIMEOUT_MS),
    });
  });
}

/** Fetch images into the session store. One that can't be fetched stays blank
 *  rather than failing the document. */
export async function downloadMedia(backend: Backend, docId: string, mediaIds: Iterable<string>): Promise<void> {
  await pooled([...mediaIds], async (id) => {
    try {
      const res = await backend.request(docId, backend.mediaPath(docId, id), { signal: AbortSignal.timeout(MEDIA_TIMEOUT_MS) });
      const mime = res.headers.get("content-type") ?? "application/octet-stream";
      mediaStore().put({ mediaId: id, mime, bytes: new Uint8Array(await res.arrayBuffer()) });
    } catch (e) {
      console.warn(`[collab] image ${id} could not be loaded`, e);
    }
  });
}

/** Publish a local document: create the server document from the snapshot, then
 *  upload its images, attributed to `user` (the creator). With tokens the editor
 *  picks the id, so the host can decide about it before anything is stored. */
export async function publishDocument(
  backend: Backend,
  doc: Document,
  user?: UserInfo,
): Promise<{ docId: string; version: number; cursor?: string }> {
  const chosen = backend.usesTokens ? uuid() : undefined;
  const body = await gzipText(JSON.stringify({ snapshot: serializeDocument(doc), docId: chosen, createdBy: user?.id, user }));
  const res = await backend.request(
    chosen ?? "",
    "/docs",
    { method: "POST", headers: { "content-type": "application/json", "content-encoding": "gzip" }, body, signal: AbortSignal.timeout(MEDIA_TIMEOUT_MS) },
    { create: true },
  );
  const created = (await res.json()) as { docId: string; version: number; cursor?: string };
  await uploadMedia(backend, created.docId, collectMediaIds(doc));
  return created;
}

export type DocumentRole = "read" | "comment" | "write";

/** What the server keeps from this user, whatever their role. */
export interface DocumentRights {
  /** Earlier versions, and who edited when. */
  history: boolean;
  comments: boolean;
}
/** The server mentions only what is missing, and an older one nothing. */
export const rightsIn = (msg: Partial<DocumentRights>): DocumentRights => ({ history: msg.history !== false, comments: msg.comments !== false });

/** Load the server's current document (snapshot + replayed log) and fetch any
 *  media this client doesn't already have, so images render for a joiner. */
export async function loadCollabDocument(
  backend: Backend,
  docId: string,
): Promise<{ doc: Document; version: number; role: DocumentRole; rights: DocumentRights; cursor?: string | undefined }> {
  const res = await backend.request(docId, `/docs/${encodeURIComponent(docId)}/document`, {}, { loads: "document" });
  // `role` is absent on servers that predate permissions.
  const payload = (await res.json()) as { doc: Document; version: number; role?: DocumentRole; cursor?: string } & Partial<DocumentRights>;
  payload.doc = soundDocument(payload.doc);
  // Changes stored by older clients can carry another session's blob: URL.
  walkImages(payload.doc, (img) => {
    if (img.src.startsWith("blob:")) img.src = "";
  });
  const missing = rehydrateDocMedia(payload.doc);
  if (missing.length > 0) {
    await downloadMedia(backend, docId, missing);
    rehydrateDocMedia(payload.doc); // fill the blanks we just fetched
  }
  return { doc: partMarks(payload.doc), version: payload.version, role: payload.role ?? "write", rights: rightsIn(payload), cursor: payload.cursor };
}

/** The changes committed since `version`, in order. `cursor` came with the document, and
 *  shows a server that keeps the history to itself that we had it at that version. */
export async function fetchChanges(backend: Backend, docId: string, version: number, cursor?: string): Promise<Change[]> {
  const query = `since=${version}&protocol=${PROTOCOL_VERSION}${cursor ? `&cursor=${encodeURIComponent(cursor)}` : ""}`;
  const res = await backend.request(docId, `/docs/${encodeURIComponent(docId)}/changes?${query}`);
  return ((await res.json()) as { changes: Change[] }).changes;
}

/** Send an edit or a comment that is too large for a socket. */
export async function postLarge(backend: Backend, docId: string, what: Large): Promise<Change | undefined> {
  const [path, body] = "change" in what ? ["changes", what.change] : ["review/ops", what.review];
  const res = await backend.request(docId, `/docs/${encodeURIComponent(docId)}/${path}`, {
    method: "POST",
    headers: { "content-type": "application/json", "content-encoding": "gzip" },
    body: await gzipText(JSON.stringify(body)),
    signal: AbortSignal.timeout(MEDIA_TIMEOUT_MS),
  });
  return "change" in what ? ((await res.json()) as Change) : undefined;
}

/** The document's review overlay (track changes + comments), anchored to the
 *  server's document at `version`. */
export async function loadCollabReview(backend: Backend, docId: string): Promise<{ layer: ReviewLayer; version: number }> {
  const res = await backend.request(docId, `/docs/${encodeURIComponent(docId)}/review`);
  const loaded = (await res.json()) as { layer: ReviewLayer; version: number };
  loaded.layer = soundReview(loaded.layer);
  // Rejecting a deletion brings its images back, so they are needed too.
  const missing = new Set<string>();
  const fill = (img: ImageBlock): void => {
    if (img.src !== "" && !img.src.startsWith("blob:")) return;
    img.src = img.externalSrc ?? (img.mediaId && mediaUrl(img.mediaId)) ?? "";
    if (!img.src && img.mediaId) missing.add(img.mediaId);
  };
  forEachReviewImage(loaded.layer, fill);
  if (missing.size > 0) {
    await downloadMedia(backend, docId, [...missing]);
    forEachReviewImage(loaded.layer, fill);
  }
  return loaded;
}

// ---- images inside ops --------------------------------------------------------

interface ImageRef {
  mediaId: string;
  src: string;
}
/** Visit every embedded image anywhere in a JSON-shaped value (ops nest whole
 *  blocks, tables and shapes). */
function walkImages(value: unknown, visit: (img: ImageRef) => void): void {
  if (!value || typeof value !== "object") return;
  const o = value as Partial<ImageRef>;
  if (typeof o.mediaId === "string" && typeof o.src === "string") visit(o as ImageRef);
  for (const child of Object.values(value)) walkImages(child, visit);
}

export function mediaIdsInOps(ops: Op[]): Set<string> {
  const ids = new Set<string>();
  walkImages(ops, (img) => ids.add(img.mediaId));
  return ids;
}

/** Ops as they may leave this session: an image's `src` is a blob: URL that means
 *  nothing elsewhere, so only its mediaId travels. */
export function portableOps(ops: Op[]): Op[] {
  if (mediaIdsInOps(ops).size === 0) return ops;
  const copy = structuredClone(ops);
  walkImages(copy, (img) => (img.src = ""));
  return copy;
}

/** Point images in received ops at this session's own copies. Mutates `ops`. */
export function localiseOps(ops: Op[]): void {
  walkImages(ops, (img) => (img.src = mediaUrl(img.mediaId) ?? ""));
}
