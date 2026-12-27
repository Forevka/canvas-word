// What text points to by id. Notes, fields, content controls and lists of captions are kept
// next to the text (`Document.footnotes` and so on). Deleting the text leaves them there,
// unseen, so that undo brings them back. Whoever may not see what a document once said gets
// it without them (`withoutLeftovers`), so an edit that points to one again has to bring it
// along (`definitionOps`). A source is such a definition if it came with a citation. Others are
// part of the document whether cited or not: people collect sources and cite them later.

import { isBibliography, listsAll } from "./citations/derive";
import { itemsOf } from "./citations/clean";
import type { Block, Document, FieldSpec } from "./model/document";
import type { Op } from "./model/ops";

const KINDS = ["footnotes", "endnotes", "fields", "sdts", "tocs", "sources"] as const;
type Kind = (typeof KINDS)[number];
type Ids = Record<Kind, Set<string>>;

/** What `value` points to, and what that points to in turn: a note can have fields, and a
 *  citation has sources. Among edits, one of a field that isn't in use (`inUse`) counts for
 *  nothing: merging two sources also changes citations that were deleted. */
function idsIn(value: unknown, doc: Document, inUse?: () => Ids, lists = true): Ids {
  const ids: Ids = { footnotes: new Set(), endnotes: new Set(), fields: new Set(), sdts: new Set(), tocs: new Set(), sources: new Set() };
  let fieldEdits: Extract<Op, { type: "setField" }>[] = [];
  /** Found, and not looked into yet. A list, since notes can lead to notes without end. */
  const found: unknown[] = [];
  const add = (kind: Kind, id: unknown): void => {
    if (typeof id !== "string" || ids[kind].has(id)) return;
    ids[kind].add(id);
    found.push(definition(doc, kind, id));
  };
  const follow = (v: unknown): void => {
    visit(v);
    while (found.length > 0) visit(found.pop());
  };
  const visit = (v: unknown): void => {
    if (!v || typeof v !== "object") return;
    const it = v as Block | Op | FieldSpec;
    if ("type" in it) {
      if (it.type === "setDocument") return; // all there is, for everybody
      if (it.type === "setField" && inUse) return void fieldEdits.push(it);
      if (it.type === "CITATION") for (const { tag } of itemsOf(it)) add("sources", tag);
      if (it.type === "setCustomBlockData" && listsAll(it) && doc.blocks.some((b) => b.id === it.blockId && isBibliography(b))) addAllSources();
    } else if (isBibliography(it) && listsAll(it)) addAllSources();
    for (const [key, child] of Object.entries(v)) {
      if (key === "footnoteRef") add("footnotes", child);
      else if (key === "endnoteRef") add("endnotes", child);
      else if (key === "fieldId") add("fields", child);
      else if (key === "tocId") add("tocs", child);
      else if (key === "objectRef") add("sdts", child);
      else if ((key === "sdtPath" || key === "newSdtPath") && Array.isArray(child)) for (const id of child) add("sdts", id);
      else visit(child);
    }
  };
  const addAllSources = (): void => void (lists && Object.keys(doc.sources ?? {}).forEach((tag) => add("sources", tag)));
  follow(value);
  for (let more = true; more; ) {
    const [now, later]: [typeof fieldEdits, typeof fieldEdits] = [[], []];
    for (const op of fieldEdits) (ids.fields.has(op.id) || inUse!().fields.has(op.id) ? now : later).push(op);
    fieldEdits = later;
    for (const op of now) follow(op.def);
    more = now.length > 0;
  }
  return ids;
}

/** What the text of the document points to, and the sources that were added for themselves. */
function idsInUse(doc: Document, others?: unknown): Ids {
  const ids = idsIn([doc.blocks, doc.section], doc);
  // A list of all sources that only a suggestion has isn't shown, so it gives none away.
  const more = idsIn(others, doc, undefined, false);
  for (const kind of KINDS) for (const id of more[kind]) ids[kind].add(id);
  for (const [tag, s] of Object.entries(doc.sources ?? {})) if (s?.withCitation !== true) ids.sources.add(tag);
  return ids;
}

const definition = (doc: Document, kind: Kind, id: string): unknown => {
  const all = doc[kind];
  return all && Object.hasOwn(all, id) ? all[id] : undefined;
};

/** The definitions that `value` points to. */
export function definitionsFor(doc: Document, value: unknown): Pick<Document, Kind> {
  const ids = idsIn(value, doc);
  const found = KINDS.map((kind) => [kind, [...ids[kind]].flatMap((id) => {
    const def = definition(doc, kind, id);
    return def === undefined ? [] : [[id, def]];
  })] as const);
  return Object.fromEntries(found.filter(([, all]) => all.length > 0).map(([kind, all]) => [kind, Object.fromEntries(all)]));
}

/** The document without definitions that neither it nor `others` point to. `allSources`: but
 *  with every source, for somebody who may see them: a list of sources is work of its own. */
export function withoutLeftovers(doc: Document, others?: unknown, allSources = false): Document {
  if (!KINDS.some((kind) => doc[kind])) return doc;
  const used = idsInUse(doc, others);
  const kept: Document = { ...doc };
  for (const kind of KINDS) {
    if (!doc[kind] || (allSources && kind === "sources")) continue;
    const left = Object.entries(doc[kind]).filter(([id]) => used[kind].has(id));
    if (left.length > 0) Object.assign(kept, { [kind]: Object.fromEntries(left) });
    else delete kept[kind];
  }
  return kept;
}

/** Whether an edit can be the first to need a source. */
export const canCite = (op: Op): boolean => op.type === "setField" || op.type === "setCustomBlockData" || (op.type === "insertBlock" && !!op.block && isBibliography(op.block));

/** What has to go before `edits` so that everybody has what they point to: definitions that
 *  are in `doc`, the document before them, while nothing in it points there. */
export function definitionOps(doc: Document, edits: unknown): Op[] {
  let inUse: Ids | undefined;
  const known = (): Ids => (inUse ??= idsInUse(doc));
  const wanted = idsIn(edits, doc, known);
  const lost = <K extends Kind, D = NonNullable<Document[K]>[string]>(kind: K, op: (id: string, def: D) => Op): Op[] =>
    [...wanted[kind]].flatMap((id) => {
      const def = definition(doc, kind, id);
      return def === undefined || known()[kind].has(id) ? [] : [op(id, def as D)];
    });
  return [
    ...lost("footnotes", (noteId, paras) => ({ type: "setFootnote", noteId, paras })),
    ...lost("endnotes", (noteId, paras) => ({ type: "setEndnote", noteId, paras })),
    ...lost("fields", (id, def) => ({ type: "setField", id, def })),
    ...lost("sdts", (id, props) => ({ type: "setSdtProps", id, props })),
    ...lost("tocs", (tocId, { instruction }) => ({ type: "setTocList", tocId, instruction })),
    ...lost("sources", (tag, source) => ({ type: "setSource", tag, source, lost: true })),
  ];
}
