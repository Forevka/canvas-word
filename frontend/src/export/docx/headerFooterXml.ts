// A header/footer part (w:hdr / w:ftr) — same block content as the body.

import type { Block } from "@cw/shared";
import { emitBlocks, type PartCtx } from "./documentXml";
import { el, WML_NS, XML_DECL } from "./xmlWrite";

/** `watermark` is the run of a watermark, which goes into the first paragraph. */
export function headerFooterXml(blocks: Block[], kind: "header" | "footer", ctx: PartCtx, watermark?: string): string {
  const root = kind === "header" ? "w:hdr" : "w:ftr";
  const holder = watermark ? blocks.find((b) => b.kind === "paragraph") : undefined;
  if (watermark && holder) ctx = { ...ctx, lead: { blockId: holder.id, xml: watermark } };
  const body = (blocks.length > 0 ? emitBlocks(blocks, 0, ctx) : watermark ? "" : el("w:p")) + (watermark && !holder ? el("w:p", undefined, watermark) : "");
  return XML_DECL + el(root, WML_NS, body);
}
