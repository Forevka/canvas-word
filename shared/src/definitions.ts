// What text points to by id. Notes, fields, content controls and lists of captions are kept
// next to the text (`Document.footnotes` and so on). Deleting the text leaves them there,
// unseen, so that undo brings them back. Whoever may not see what a document once said gets
// it without them (`withoutLeftovers`), so an edit that points to one again has to bring it
// along (`definitionOps`).

import type { Document } from "./model/document";
import type { Op } from "./model/ops";

const KINDS = ["footnotes", "endnotes", "fields", "sdts", "tocs"] as const;
type Kind = (typeof KINDS)[number];
type Ids = Record<Kind, Set<string>>;

/** What `value` points to, and what that points to in turn: a note can have fields. */
function idsIn(value: unknown, doc: Document): Ids {
  const ids: Ids = { footnotes: new Set(), endnotes: new Set(), fields: new Set(), sdts: new Set(), tocs: new Set() };
  const add = (kind: Kind, id: unknown): void => {
    if (typeof id !== "string" || ids[kind].has(id)) return;
    ids[kind].add(id);
    visit(definition(doc, kind, id));
  };
  const visit = (v: unknown): void => {
    if (!v || typeof v !== "object") return;
    for (const [key, child] of Object.entries(v)) {
      if (key === "footnoteRef") add("footnotes", child);
      else if (key === "endnoteRef") add("endnotes", child);
      else if (key === "fieldId") add("fields", child);
      else if (key === "tocId") add("tocs", child);
      else if ((key === "sdtPath" || key === "newSdtPath") && Array.isArray(child)) for (const id of child) add("sdts", id);
      else visit(child);
    }
  };
  visit(value);
  return ids;
}

const definition = (doc: Document, kind: Kind, id: string): unknown => {
  const all = doc[kind];
  return all && Object.hasOwn(all, id) ? all[id] : undefined;
};

/** The document without definitions that neither it nor `others` point to. */
export function withoutLeftovers(doc: Document, others?: unknown): Document {
  if (!KINDS.some((kind) => doc[kind])) return doc;
  const used = idsIn([doc.blocks, doc.section, others], doc);
  const kept: Document = { ...doc };
  for (const kind of KINDS) {
    if (!doc[kind]) continue;
    const left = Object.entries(doc[kind]).filter(([id]) => used[kind].has(id));
    if (left.length > 0) Object.assign(kept, { [kind]: Object.fromEntries(left) });
    else delete kept[kind];
  }
  return kept;
}

/** What has to go before `edits` so that everybody has what they point to: definitions that
 *  are in `doc`, the document before them, while nothing in it points there. */
export function definitionOps(doc: Document, edits: unknown): Op[] {
  const wanted = idsIn(edits, doc);
  if (KINDS.every((kind) => wanted[kind].size === 0)) return [];
  const known = idsIn([doc.blocks, doc.section], doc);
  const lost = <K extends Kind, D = NonNullable<Document[K]>[string]>(kind: K, op: (id: string, def: D) => Op): Op[] =>
    [...wanted[kind]].flatMap((id) => {
      const def = known[kind].has(id) ? undefined : definition(doc, kind, id);
      return def === undefined ? [] : [op(id, def as D)];
    });
  return [
    ...lost("footnotes", (noteId, paras) => ({ type: "setFootnote", noteId, paras })),
    ...lost("endnotes", (noteId, paras) => ({ type: "setEndnote", noteId, paras })),
    ...lost("fields", (id, def) => ({ type: "setField", id, def })),
    ...lost("sdts", (id, props) => ({ type: "setSdtProps", id, props })),
    ...lost("tocs", (tocId, { instruction }) => ({ type: "setTocInstruction", tocId, instruction })),
  ];
}
