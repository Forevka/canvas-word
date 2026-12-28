// A document, what a file of it reads back as, and a file that was changed since: `now`, `own` and
// `file`, with the same ids. What says the same in the last two stays as the document has it, so
// that what a Word file can't hold isn't lost with everything that somebody wrote in Word.

import { stretchesIn } from "../kept";
import type { CharStyle, Document, Paragraph, Run } from "../model/document";
import { normalizeRuns } from "../model/ops";
import { textOfRuns } from "../model/text";
import { blocksIn } from "./pair";

type Json = Record<string, unknown>;
const isObject = (v: unknown): v is Json => typeof v === "object" && v !== null && !Array.isArray(v);

/** Whether two values say the same. `revision` counts edits and says nothing. */
export function same(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true;
  if (Array.isArray(a) || Array.isArray(b)) return Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((x, i) => same(x, b[i]));
  if (!isObject(a) || !isObject(b)) return false;
  for (const k in a) if (k !== "revision" && !same(a[k], b[k])) return false;
  for (const k in b) if (k !== "revision" && b[k] !== undefined && a[k] === undefined) return false;
  return true;
}

/** Definitions by id. Those that nothing points to are dropped afterwards (withoutLeftovers). */
const DEFINITIONS = ["footnotes", "endnotes", "sdts", "fields", "tocs"];
/** That doesn't go for these. */
const STYLES = ["lists", "tableStyles"];
/** What belongs together: half of it from one and half from the other would be wrong. */
const WHOLE = new Set(["fields", "equation", "watermark", "data", "list", "tocEntry", "anchor", "geometry"]);

const isRun = (v: unknown): v is Run => isObject(v) && typeof v.text === "string" && isObject(v.style) && v.id === undefined;

/** A row has no id of its own: it goes by its cells. */
const rowOf = (cellId: string): string => `row of ${cellId}`;

class Merging {
  private readonly nodes: Record<"now" | "own" | "file", Map<string, unknown>>;
  /** How much comparing of texts is left to do. */
  private readonly left = { cells: 20_000_000 };

  constructor(private readonly now: Document, private readonly own: Document, private readonly file: Document) {
    const of = (doc: Document): Map<string, unknown> => {
      const found = new Map<string, unknown>();
      for (const b of blocksIn(doc)) {
        found.set(b.id, b);
        if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) found.set(c.id, c).set(rowOf(c.id), r);
      }
      return found;
    };
    this.nodes = { now: of(now), own: of(own), file: of(file) };
  }

  /** `others`: what else will point to definitions. */
  document(others: unknown): Document {
    const { now, own, file } = this;
    const out = new Map<string, unknown>();
    /** Definitions to have if they are pointed to. */
    const spare: [kind: string, id: string, def: unknown][] = [];
    for (const key of new Set([...Object.keys(file), ...Object.keys(now)]) as Set<keyof Document>) {
      const three = [now[key], own[key], file[key]] as const;
      if (key === "bookmarks" || key === "sources" || DEFINITIONS.includes(key) || STYLES.includes(key)) {
        const all = new Map<string, unknown>();
        const [n, o, f] = three.map((x) => (x ?? {}) as Json) as [Json, Json, Json];
        for (const id of new Set([...Object.keys(f), ...Object.keys(n)])) {
          const has = [n, o, f].map((x) => Object.hasOwn(x, id));
          if (has[0] && has[1] && has[2]) all.set(id, this.merge(n[id], o[id], f[id], WHOLE.has(key)));
          // One that nothing uses would be another one each time, because Word writes it its own way.
          else if (key === "lists" && !has[0]) spare.push([key, id, f[id]]);
          else if (has[2] && !(has[1] && same(o[id], f[id]))) all.set(id, f[id]);
          else if (key === "sources" || key === "bookmarks") {
            // A file can hold them, so one that it doesn't have was deleted there. But this one was lost on the way there.
            if (has[0] && !has[1]) all.set(id, n[id]);
          } else if (has[0]) all.set(id, n[id]);
          else if (STYLES.includes(key)) spare.push([key, id, f[id]]);
          else all.set(id, f[id]);
        }
        if (all.size > 0) out.set(key, Object.fromEntries(all));
      } else {
        const value = this.merge(...three, WHOLE.has(key));
        if (value !== undefined) out.set(key, value);
      }
    }
    const doc = Object.fromEntries(out) as unknown as Document;
    this.styles(doc);
    this.define(doc as unknown as Json, spare, others);
    this.bookmarks(doc);
    return doc;
  }

  private merge(now: unknown, own: unknown, file: unknown, whole = false): unknown {
    if (same(own, file) || same(now, file)) return now;
    if (whole) return file;
    if (Array.isArray(now) && Array.isArray(own) && Array.isArray(file)) return this.items(now, own, file);
    if (!isObject(now) || !isObject(own) || !isObject(file)) return file;
    const keys = [...new Set([...Object.keys(file), ...Object.keys(now)])];
    const [n, o, f] = [now, own, file].map((x) => (key: string) => (Object.hasOwn(x, key) ? x[key] : undefined)) as [(key: string) => unknown, (key: string) => unknown, (key: string) => unknown];
    const merged = keys.map((key) => [key, key === "revision" ? n(key) : this.merge(n(key), o(key), f(key), WHOLE.has(key))] as const);
    return Object.fromEntries(merged.filter(([, value]) => value !== undefined));
  }

  /** Runs have no ids: they go by their characters. Word says something of its own about every run (its language),
   *  and that doesn't make the rest of the style another. New text is like what it was written behind. */
  private runs(now: Run[], own: Run[], file: Run[]): Run[] {
    const [was, is] = [textOfRuns(own), textOfRuns(file)];
    if (textOfRuns(now) !== was) return file;
    const style = (n: CharStyle, o: CharStyle, f: CharStyle): CharStyle => this.merge(n, o, f) as CharStyle;
    const oneForOne = now.length === file.length && own.length === file.length && file.every((r, i) => r.text === own[i]!.text && r.text === now[i]!.text);
    if (oneForOne || (was === "" && now.length === 1 && own.length === 1 && file.length === 1)) return file.map((r, i) => ({ ...r, style: style(now[i]!.style, own[i]!.style, r.style) }));
    if (was === "" || [now, own, file].some((runs) => runs.some((r) => r.text === ""))) return file;
    const [n, o, f] = [now, own, file].map((runs) => runs.flatMap((r) => Array<CharStyle>(r.text.length).fill(r.style))) as [CharStyle[], CharStyle[], CharStyle[]];
    const kept = was === is ? [{ was: 0, is: 0, length: is.length }] : stretchesIn(was, is, this.left);
    if (kept.length === 0) return file;
    const from = new Map<number, number>();
    for (const s of kept) for (let i = 0; i < s.length; i++) from.set(s.is + i, s.was + i);
    const out: { run: Run; of: readonly unknown[] }[] = [];
    let beside = kept[0]!.was;
    for (let i = 0; i < is.length; i++) {
      const at = from.get(i);
      beside = at ?? beside;
      const of = [n[beside], o[beside], f[i], at === undefined];
      const last = out.at(-1);
      // The second half of an emoji stays with the first.
      if (last && (/[\uDC00-\uDFFF]/.test(is[i]!) || of.every((x, k) => x === last.of[k]))) {
        last.run.text += is[i];
        continue;
      }
      const both = style(n[beside]!, o[beside]!, f[i]!);
      out.push({ of, run: { text: is[i]!, style: at === undefined ? (Object.fromEntries(Object.entries(both).filter(([key]) => Object.hasOwn(f[i]!, key))) as unknown as CharStyle) : both } });
    }
    return normalizeRuns(out.map((x) => x.run), file[0]!.style);
  }

  /** What an item of a list goes by. For a row that is the first cell that the document knows. */
  private readonly keyOf = (v: unknown): string | undefined => {
    if (!isObject(v)) return undefined;
    if (Array.isArray(v.cells)) {
      const ids = (v.cells as { id: string }[]).map((c) => c.id);
      return rowOf(ids.find((id) => this.nodes.now.has(id)) ?? ids[0] ?? "");
    }
    const key = v.id ?? v.path ?? (isObject(v.shape) ? v.shape.id : v.uri && v.name);
    return typeof key === "string" ? key : undefined;
  };

  private items(now: readonly unknown[], own: readonly unknown[], file: readonly unknown[]): unknown {
    const keyed = [now, own, file].map((list) => new Map(list.map((x) => [this.keyOf(x), x])));
    if ([now, own, file].every((list) => list.length > 0 && list.every(isRun))) return this.runs(now as Run[], own as Run[], file as Run[]);
    if (keyed.some((m, i) => m.has(undefined) || m.size !== [now, own, file][i]!.length)) return file;
    const [n, o] = keyed as [Map<string, unknown>, Map<string, unknown>];
    const out = file.filter((x) => !this.isStandIn(x)).map((x) => {
      const key = this.keyOf(x)!;
      const [mine, theirs] = [n.get(key) ?? this.nodes.now.get(key), o.get(key) ?? this.nodes.own.get(key)];
      return mine === undefined || theirs === undefined ? x : this.merge(mine, theirs, x);
    });
    return this.withLost(now, out);
  }

  /** An empty paragraph that the file only has because we wrote one for what it can't hold. Word gives it an id
   *  and a language, so only what somebody can have done to it counts. */
  private isStandIn(x: unknown): boolean {
    if (!isObject(x) || x.kind !== "paragraph" || this.nodes.now.has(x.id as string)) return false;
    const [ours, theirs] = [this.nodes.own.get(x.id as string), x] as unknown as [Paragraph | undefined, Paragraph];
    const look = ({ style: { carried: _, ...rest } }: Paragraph): unknown => rest;
    return ours?.kind === "paragraph" && textOfRuns(ours.runs) === "" && textOfRuns(theirs.runs) === "" && same(look(ours), look(theirs));
  }

  /** Objects of the host's own that no Word file can hold, and pictures that aren't there, go behind what they
   *  were behind, or before what they were before, if that is there. */
  private withLost(now: readonly unknown[], items: unknown[]): unknown[] {
    const isLost = (x: unknown): boolean => isObject(x) && (x.kind === "custom" || x.kind === "image") && !this.nodes.own.has(x.id as string) && !this.nodes.file.has(x.id as string);
    now.forEach((x, i) => {
      if (!isLost(x)) return;
      const at = (k: number): number => (k in now ? items.findIndex((y) => this.keyOf(y) === this.keyOf(now[k])) : -1);
      let next = i + 1;
      while (next in now && isLost(now[next])) next++;
      const [behind, before] = [at(i - 1), at(next)];
      if (behind >= 0) items.splice(behind + 1, 0, x);
      else if (before >= 0) items.splice(before, 0, x);
    });
    return items;
  }

  private styles(doc: Document): void {
    const sheet = doc.stylesheet;
    const known = new Set([this.own.stylesheet, sheet].flatMap((x) => x?.styles.map((s) => s.id) ?? []));
    const lost = this.now.stylesheet?.styles.filter((s) => !known.has(s.id)) ?? [];
    if (!sheet || lost.length === 0) return;
    const used = pointedTo([doc.blocks, doc.section, doc.footnotes, doc.endnotes, sheet.styles]);
    const kept = lost.filter((s) => used.has(s.id));
    if (kept.length > 0) doc.stylesheet = { ...sheet, styles: [...sheet.styles, ...kept] };
  }

  /** Adds those of `spare` that something points to, and what those point to in turn. */
  private define(out: Json, spare: readonly [kind: string, id: string, def: unknown][], others: unknown): void {
    let left = spare;
    let used = pointedTo(left.length > 0 ? [Object.values(out), others] : []);
    while (left.length > 0) {
      const wanted = left.filter(([, id]) => used.has(id));
      if (wanted.length === 0) return;
      for (const [kind, id, def] of wanted) out[kind] = { ...(out[kind] as Json | undefined), [id]: def };
      left = left.filter((x) => !wanted.includes(x));
      used = pointedTo(wanted.map(([, , def]) => def));
    }
  }

  /** A bookmark whose paragraph is gone goes with it, unless the file has it. */
  private bookmarks(doc: Document): void {
    if (!doc.bookmarks) return;
    const there = new Set([...blocksIn(doc)].map((b) => b.id));
    const left = Object.entries(doc.bookmarks).filter(([, r]) => there.has(r.start.blockId) && there.has(r.end.blockId));
    if (left.length > 0) doc.bookmarks = Object.fromEntries(left);
    else delete doc.bookmarks;
  }
}

/** Every string in a value that could be an id. The text of runs is left out. */
function pointedTo(value: unknown, into = new Set<string>()): Set<string> {
  if (typeof value === "string") into.add(value);
  else if (Array.isArray(value)) for (const v of value) pointedTo(v, into);
  else if (isObject(value)) for (const [k, v] of Object.entries(value)) if (k !== "text" || typeof v !== "string") pointedTo(v, into);
  return into;
}

/** What `file` makes of `now`, where `own` is what `now` reads back as from a file. */
export const mergeFile = (now: Document, own: Document, file: Document, others: unknown): Document => new Merging(now, own, file).document(others);

/** Whether nothing was changed. Lists and styles that only `now` has don't count: nothing uses them. */
export function saysTheSame(now: Document, then: Document): boolean {
  return [...new Set([...Object.keys(now), ...Object.keys(then)])].every((k) => {
    const [a, b] = [now, then].map((d) => (d as unknown as Json)[k]);
    return STYLES.includes(k) ? Object.entries((b ?? {}) as Json).every(([id, def]) => same((a as Json | undefined)?.[id], def)) : same(a, b);
  });
}

