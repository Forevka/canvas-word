// Test helper: opens and saves a reviewed document several times, and says what is in it each time.
import { bakeReview, shownSuggestions, textOfRuns, type Block, type Document, type Paragraph, type ReviewLayer } from "@cw/shared";
import { runExport } from "./exportReview";
import { runImport } from "./importReview";
import { storiesOf } from "./stories";

function* paragraphs(blocks: readonly Block[]): Generator<Paragraph> {
  for (const b of blocks) {
    if (b.kind === "paragraph") yield b;
    else if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) yield* paragraphs(c.blocks);
  }
}
const read = (blocks: readonly Block[]): string[] => [...paragraphs(blocks)].map((p) => `${p.style.namedStyle ?? ""}|${p.runs.map((r) => (r.style.bold ? `*${r.text}*` : r.text)).join("").replace(/\*\*/g, "")}`);

/** What a reader sees of the changes, without ids: who changed what and when, what the document
 *  says with and without all of it, and what comments and bookmarks are about. */
export function content(doc: Document, review: ReviewLayer): Record<string, string[]> {
  const order = [...paragraphs(storiesOf(doc).flat())];
  const between = (a: { blockId: string; offset: number }, b: { blockId: string; offset: number }): string => {
    const [i, j] = [a, b].map((x) => order.findIndex((p) => p.id === x.blockId)) as [number, number];
    return i < 0 || j < 0 ? "?" : order.slice(i, j + 1).map((p, k) => textOfRuns(p.runs).slice(k === 0 ? a.offset : 0, i + k === j ? b.offset : undefined)).join("/");
  };
  const text = review.suggestions.filter((s) => s.kind !== "structural").map((s) => `${s.kind} "${between(s.anchor.start, s.anchor.end)}" ${s.author.firstName} ${s.createdAt}`);
  const groups = new Map<string, Set<string>>();
  for (const s of review.suggestions) if (s.kind === "structural") {
    const key = s.groupId ?? s.id;
    groups.set(key, (groups.get(key) ?? new Set([`${s.author.firstName} ${s.createdAt}`])).add(s.structural!.op.type));
  }
  // How a paragraph looks that is joined with another is a part of that.
  const structure = [...groups.values()].map((g) => [...g].filter((x) => g.size === 2 || x !== "setParaStyle").sort().join(" "));
  return {
    text: text.sort(), structure: structure.sort(), shown: [String(new Set(shownSuggestions(doc, review).map((s) => s.groupId ?? s.id)).size)],
    accepted: read(bakeReview(doc, review, "accept").blocks), rejected: read(bakeReview(doc, review, "reject").blocks),
    elsewhere: (["accept", "reject"] as const).flatMap((how) => read(storiesOf(bakeReview(doc, review, how)).slice(1).flat())),
    comments: review.threads.map((t) => `${between(t.anchor.start, t.anchor.end)}: ${t.comments.map((c) => c.author.firstName).join()} ${t.status}`).sort(),
    bookmarks: Object.entries(doc.bookmarks ?? {}).map(([name, b]) => `${name}: ${between(b.start, b.end)}`).sort(),
  };
}

/** The content as it is opened first, and again each time it was saved, with the warnings. */
export async function rounds(bytes: Uint8Array, times = 3): Promise<{ content: Record<string, string[]>; warnings: string[] }[]> {
  const out = [];
  for (let i = 0; i <= times; i++) {
    const { doc, review, warnings, media } = runImport(bytes, undefined, { tracked: true, collectMediaBytes: true });
    const saved = await runExport(doc, "docx", Object.fromEntries(media.map((m) => [m.src, m.bytes])), undefined, undefined, review!);
    out.push({ content: content(doc, review!), warnings: [...warnings.map((w) => `read ${w.code}`), ...saved.warnings.map((w) => `written ${w.code}`)] });
    bytes = saved.bytes;
  }
  return out;
}
