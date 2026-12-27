// A document as a reader sees it: what fields say (references.ts), and the lists of sources
// written out. Not for .docx, which has the list as a field, nor for comparing.

import { bibliographyParagraphs, deriveCitations, isBibliography, revisionWith } from "./citations/derive";
import type { Block, Document } from "./model/document";
import { resolveReferences, type References, type StruckText } from "./references";
import { soundDocument } from "./sound";

export interface DisplayDocument extends References {
  /** The paragraphs of the lists of sources, and the block that each stands for. */
  entries: ReadonlyMap<string, string>;
}

const cache = new WeakMap<Document, DisplayDocument>();
const struckCache = new WeakMap<StruckText, WeakMap<Document, DisplayDocument>>();

/** `struck` is what is suggested to go: the document has it, but what refers to it doesn't. */
export function displayDocument(doc: Document, struck?: StruckText): DisplayDocument {
  let known = struck ? struckCache.get(struck) : cache;
  if (!known) struckCache.set(struck!, (known = new WeakMap()));
  let d = known.get(doc);
  if (!d) known.set(doc, (d = display(doc, struck)));
  return d;
}

function display(given: Document, struck: StruckText | undefined): DisplayDocument {
  const model = soundDocument(given);
  const references = resolveReferences(model, struck);
  const entries = new Map<string, string>();
  /** The same list again if there is none in it: layout goes by that. */
  const written = (blocks: Block[]): Block[] => {
    let changed = false;
    const out = blocks.flatMap((b): Block[] => {
      if (isBibliography(b)) {
        changed = true;
        const list = bibliographyParagraphs(model, b, deriveCitations(model));
        for (const p of list) entries.set(p.id, b.id);
        return list;
      }
      if (b.kind !== "table") return [b];
      const mark: (string | number)[] = [];
      const rows = b.rows.map((row) => {
        const cells = row.cells.map((cell) => {
          const inside = written(cell.blocks);
          if (inside === cell.blocks) return cell;
          mark.push(...inside.map((x) => x.revision));
          return { ...cell, blocks: inside };
        });
        return cells.some((c, i) => c !== row.cells[i]) ? { ...row, cells } : row;
      });
      if (mark.length === 0) return [b];
      changed = true;
      return [{ ...b, rows, revision: revisionWith(b.revision, mark.join()) }];
    });
    return changed ? out : blocks;
  };
  const blocks = written(references.doc.blocks);
  return { ...references, doc: blocks === references.doc.blocks ? references.doc : { ...references.doc, blocks }, entries };
}
