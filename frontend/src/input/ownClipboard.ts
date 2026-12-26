// The clipboard between two editors: a part of the document with its notes, comments,
// suggestions, bookmarks and sources. It has a type of its own, which other programs and web
// pages don't look for: they must not get comments, or text that was suggested to go.
// Any page can write this type, so what is read is checked like a document from anywhere.

import {
  base64ToBytes, bytesToBase64, byParagraph, forEachImage, forEachReviewImage, serializeDocument, soundDocument, soundReview, untangled,
  type Document, type Excerpt, type ImageSource, type ReviewLayer,
} from "@cw/shared";
import { isHuge } from "../media/imageSize";
import { mediaStore, mediaUrl, registerMediaBytes } from "../media/store";

export const OWN_TYPE = "application/x-wordcanvas";

/** What is copied, for other programs and for an editor like this one. */
export interface Copied {
  html: string;
  text: string;
  own: string | null;
}

export function putOn(data: DataTransfer | null, { html, text, own }: Copied): void {
  data?.setData("text/html", html);
  data?.setData("text/plain", text);
  if (own) data?.setData(OWN_TYPE, own);
}

/** The last that was copied on this page. The menu's Paste can't read our type. */
let last: Copied | null = null;
export const remember = (copied: Copied): void => void (last = copied);
const lines = (text: string): string => text.replace(/\r\n?/g, "\n");
export const recall = (text: string | null): string | null => (last?.text && text && lines(last.text) === lines(text) ? last.own : null);

const VERSION = 1;
/** Pictures over this stay behind, except where the editor has them anyway. */
const MAX_MEDIA = 24 * 1024 * 1024;
const MAX_CLIP = 64 * 1024 * 1024;

interface ReadClip {
  excerpt: Excerpt;
  /** The document it comes from. */
  from: string;
  /** Its pictures, not checked yet. */
  media: unknown;
}

/** What the pictures of the document and of its suggestions point to. */
const everyImage = (doc: Document, review: ReviewLayer, fn: (img: ImageSource) => void): void => {
  forEachImage(doc, fn);
  forEachReviewImage(review, fn);
};

export function imagesOf({ doc, review }: Excerpt): ImageSource[] {
  const images: ImageSource[] = [];
  everyImage(doc, review, (img) => images.push(img));
  return images;
}

export function writeOwn({ doc, review, whole, cut }: Excerpt, from: string): string {
  const copy = { doc: serializeDocument(doc).doc, review: structuredClone(review) };
  const media: Record<string, { mime: string; data: string }> = {};
  let size = 0;
  everyImage(copy.doc, copy.review, (img) => {
    const stored = img.mediaId ? mediaStore().get(img.mediaId) : undefined;
    if (!img.src.startsWith("data:")) img.src = "";
    if (!stored || media[img.mediaId!] || size + stored.bytes.length > MAX_MEDIA) return;
    size += stored.bytes.length;
    media[img.mediaId!] = { mime: stored.mime, data: bytesToBase64(stored.bytes) };
  });
  return JSON.stringify({ v: VERSION, from, ...copy, ...(whole ? { whole } : {}), ...(cut ? { cut } : {}), media });
}

/** Null for anything else, and for one from an editor that is newer than this one. */
export function readOwn(data: string): ReadClip | null {
  if (data.length > MAX_CLIP) return null;
  try {
    const { v, from, doc: model, review: layer, whole, cut, media } = JSON.parse(data) as Record<string, unknown>;
    if (v !== VERSION || typeof from !== "string") return null;
    const doc = soundDocument(model as Document);
    const review = untangled(byParagraph(doc, soundReview(layer as ReviewLayer)));
    return { from, excerpt: { doc, review, ...(whole === true ? { whole } : {}), ...(cut === true ? { cut } : {}) }, media };
  } catch {
    return null;
  }
}

/** Get the pictures ready to be shown. Those that aren't there are left out of the document;
 *  returns how many. An address isn't kept, unless `known` has it: with it, any page could
 *  have the editor send a request somewhere. */
export async function storeOwn({ excerpt, media }: ReadClip, known: Document): Promise<number> {
  const addresses = new Set<string>();
  forEachImage(known, (img) => img.externalSrc && addresses.add(img.externalSrc));
  const missing = new Set<ImageSource>();
  for (const img of imagesOf(excerpt)) {
    const { mediaId, src } = img;
    if (img.externalSrc && !addresses.has(img.externalSrc)) delete img.externalSrc;
    img.src = "";
    if (!mediaId || !mediaStore().has(mediaId)) {
      const [, type, base64] = /^data:([^;,]*);base64,(.*)$/s.exec(src) ?? [];
      const sent = mediaId && isRecord(media) && Object.hasOwn(media, mediaId) ? media[mediaId] : { mime: type, data: base64 };
      if (isRecord(sent) && typeof sent.data === "string" && typeof sent.mime === "string" && /^image\/[\w.+-]+$/.test(sent.mime)) {
        try {
          const bytes = new Uint8Array(base64ToBytes(sent.data));
          if (!isHuge(bytes)) img.mediaId = await registerMediaBytes(bytes, sent.mime);
        } catch { /* not base64 */ }
      }
    }
    img.src = (img.mediaId && mediaUrl(img.mediaId)) || img.externalSrc || "";
    if (!img.src) missing.add(img);
  }
  if (missing.size > 0) {
    const kept = <B extends Document["blocks"][number]>(blocks: B[]): B[] => blocks.filter((b) => b.kind !== "image" || !missing.has(b)).map((b) =>
      b.kind === "table" ? { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: kept(c.blocks) })) })) } : b);
    excerpt.doc = { ...excerpt.doc, blocks: kept(excerpt.doc.blocks) };
    // What a suggestion would put back has to be whole.
    const suggestions = excerpt.review.suggestions.filter((s) => {
      let whole = true;
      forEachReviewImage({ ...excerpt.review, suggestions: [s] }, (img) => (whole &&= !missing.has(img)));
      return whole;
    });
    excerpt.review = { ...excerpt.review, suggestions };
  }
  return missing.size;
}

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null && !Array.isArray(v);
