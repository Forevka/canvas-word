import type { Document } from "@cw/shared";
import { textOfRuns } from "@cw/shared";
import { parse, isElementNode, type TNode } from "txml/txml";
import { headingLevelOf } from "../../a11y/mirror";

export interface DocumentProperties {
  title?: string;
  author?: string;
  subject?: string;
  keywords?: string;
}

const FIELDS: Record<string, keyof DocumentProperties> = { title: "title", creator: "author", subject: "subject", keywords: "keywords" };

/** What a Word file says about itself (File ▸ Info in Word). */
export function propertiesOf(doc: Document): DocumentProperties {
  const xml = doc.parts?.find((p) => p.path === "docProps/core.xml")?.text;
  const out: DocumentProperties = {};
  if (!xml) return out;
  const visit = (n: TNode): void => {
    const key = FIELDS[n.tagName.replace(/^.*:/, "")];
    const text = key && n.children.filter((c): c is string => typeof c === "string").join("").trim();
    if (key && text) out[key] = text;
    for (const c of n.children) if (isElementNode(c)) visit(c);
  };
  try {
    for (const n of parse(xml, { decodeEntities: true })) if (isElementNode(n)) visit(n);
  } catch {
    // The rest of the document is fine without them.
  }
  return out;
}

/** The first paragraph with the Title style, or else the first heading. */
export function headlineOf(doc: Document): string | undefined {
  let heading: string | undefined;
  for (const b of doc.blocks) {
    if (b.kind !== "paragraph") continue;
    const level = headingLevelOf(doc, b.style.namedStyle);
    if (level === null) continue;
    const text = textOfRuns(b.runs).replace(/\s+/g, " ").trim();
    if (!text) continue;
    if (level === 0) return text;
    heading ??= text;
  }
  return heading;
}
