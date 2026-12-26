// Embedded media → blob: URLs. Created where the pipeline runs (worker or
// Node — both have Blob/createObjectURL); the URLs are plain strings that
// survive structured clone and are valid on the main thread (same origin).
//
// Each part (document, header1, …) has its OWN rels, so media stores are
// created per part; the pipeline aggregates the URLs for ImportResult.mediaUrls.

import { strFromU8 } from "fflate";
import type { CarriedPart } from "@cw/shared";
import { PartReader } from "./carry";
import { isHuge } from "../../media/imageSize";
import { oldPicture } from "../../media/oldPictures";
import type { Relationships } from "./relationships";
import { WarningSink, type MediaCollector } from "./types";
import type { Archive } from "./zip";

export interface MediaStore {
  /** blob: URL for an image relationship, or undefined if missing/unsupported. */
  resolve(relId: string): string | undefined;
  /** The external URL of a linked ("Link to File") image (r:link → a
   *  TargetMode="External", http(s) rel), or undefined for embedded/local/missing
   *  rels. The portable handle the model keeps in ImageBlock.externalSrc. */
  externalUrl(relId: string): string | undefined;
  /** What an object refers to, by relationship id, or undefined if it can't be kept. */
  partsFor(xml: string): Record<string, CarriedPart> | undefined;
  /** Every URL this store created — for ImportResult.mediaUrls (caller revokes). */
  urls(): string[];
}

/** What browsers show. Of other kinds, those that `oldPicture` knows are kept as they are. */
const CONTENT_TYPES: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  webp: "image/webp",
  svg: "image/svg+xml",
};

/** Browsers and Word show a picture of any other kind whatever its file is called. */
export const isSvg = (bytes: Uint8Array): boolean => /^(?:\xEF\xBB\xBF)?\s*<(?:svg|(?:\?xml|!)[^]*<svg)\b/.test(strFromU8(bytes.subarray(0, 4096), true));

export function createMediaStore(
  archive: Archive,
  rels: Relationships,
  warnings: WarningSink,
  collect?: MediaCollector,
  reader: PartReader = new PartReader(archive),
): MediaStore {
  const byTarget = new Map<string, string | undefined>(); // same image referenced twice → one URL
  const created: string[] = [];

  return {
    partsFor(xml) {
      const parts: Record<string, CarriedPart> = {};
      for (const [, id] of xml.matchAll(/\br:[a-z]+="([^"]+)"/gi)) {
        const rel = rels.get(id!);
        const part = rel && !rel.external ? reader.read(rel.target, rel.type) : undefined;
        if (!part) return undefined;
        parts[id!] = part;
      }
      return parts;
    },
    resolve(relId) {
      const rel = rels.get(relId);
      if (!rel) {
        warnings.add("media-missing", "An image reference had no matching relationship — skipped.");
        return undefined;
      }
      if (byTarget.has(rel.target)) return byTarget.get(rel.target);

      // Linked ("Link to File") images: the target IS the source. Browsers can
      // load http(s) directly; file:/local paths are unreachable from a page.
      if (rel.external) {
        const loadable = /^https?:\/\//i.test(rel.target);
        if (!loadable) {
          warnings.add(
            "media-external-unreachable",
            "Linked images pointing at local files can't be loaded in the browser — skipped.",
          );
        } else {
          warnings.add("media-external", "Linked (external) images load from their original URL.");
        }
        const src = loadable ? rel.target : undefined;
        byTarget.set(rel.target, src);
        return src;
      }

      let url: string | undefined;
      const ext = rel.target.slice(rel.target.lastIndexOf(".") + 1).toLowerCase();
      const bytes = archive.part(rel.target);
      const old = bytes && oldPicture(bytes);
      let contentType = old?.contentType ?? CONTENT_TYPES[ext];
      if (old) warnings.add("media-kept", "Some pictures are of a kind that can't be shown here, such as EMF or WMF. They stay in the document and are there again in Word.");
      if (!contentType) {
        warnings.add(
          "media-unsupported",
          `Some images use formats browsers can't display (.${ext}, typically metafiles) — skipped.`,
        );
      } else {
        if (!bytes) {
          warnings.add("media-missing", "An image reference had no matching relationship — skipped.");
        } else if (isHuge(bytes)) {
          warnings.add("media-too-large", "Some images have too many pixels to be shown, and were left out.");
        } else {
          if (isSvg(bytes)) contentType = CONTENT_TYPES.svg!;
          if (collect) {
            // Node/backend path: hand the bytes to the collector (which the
            // caller content-addresses) and use the synthetic src it returns —
            // no blob: URL (createObjectURL isn't reliably available off-browser).
            url = collect.add(bytes, contentType);
          } else {
            url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: contentType }));
            created.push(url);
          }
        }
      }
      byTarget.set(rel.target, url);
      return url;
    },
    externalUrl(relId) {
      const rel = rels.get(relId);
      // Only http(s) linked images are loadable in a page (and re-emittable as a
      // live link); local file: targets are unreachable, so resolve() skipped
      // them and there is no URL to carry.
      return rel?.external && /^https?:\/\//i.test(rel.target) ? rel.target : undefined;
    },
    urls: () => [...created],
  };
}

/** No-op store for parts without rels. */
export const EMPTY_MEDIA: MediaStore = { partsFor: () => undefined, resolve: () => undefined, externalUrl: () => undefined, urls: () => [] };
