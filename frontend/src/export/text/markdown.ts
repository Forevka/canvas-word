// A document as Markdown (CommonMark with the tables, footnotes and $maths$ that GitHub
// and most editors know). Pictures are left out but for their description: Markdown can
// only point at files.

import type { Block, CharStyle, Document, Run, TableBlock } from "@cw/shared";
import { buildTableGrid } from "@cw/shared";
import { headingLevelOf } from "../../a11y/mirror";
import { mathToLatex } from "../../mathml/toLatex";
import { byLink, isContents, isRule, read, shapeText, visibleRuns, withoutPageNumber, type Reading } from "./common";

export function documentToMarkdown(doc: Document): string {
  const reading = read(doc);
  const parts = blocksToMarkdown(doc, doc.blocks, reading);
  for (const n of reading.notes) {
    parts.push({ text: `[^${n.label}]: ${n.paragraphs.map((p) => inline(visibleRuns(p), reading)).join("\n\n    ")}` });
  }
  return `${join(parts)}\n`;
}

interface Part {
  text: string;
  /** Items of a list stand on lines that follow each other. */
  item?: string;
}

const join = (parts: Part[]): string =>
  parts.map((p, i) => (i === 0 ? "" : p.item !== undefined && parts[i - 1]!.item === p.item ? "\n" : "\n\n") + p.text).join("");

function blocksToMarkdown(doc: Document, blocks: Block[], reading: Reading): Part[] {
  /** How far the text of an item stands in, by level: a deeper item has to stand under it. */
  const indents: number[] = [];
  return blocks.flatMap((b): Part[] => {
    if (b.kind === "table") return [{ text: table(b, reading) }];
    if (b.kind === "equation") return [{ text: `$$\n${mathToLatex(b.equation.root)}\n$$` }];
    if (b.kind === "image") return b.alt ? [{ text: `*[${escape(b.alt)}]*` }] : [];
    if (b.kind === "shape") return blocksToMarkdown(doc, shapeText(b), reading);
    if (b.kind !== "paragraph") return [];
    if (isRule(b)) return [{ text: "---" }];
    const marker = reading.markers.get(b.id);
    if (isContents(b)) {
      const level = b.style.tocEntry!.level;
      return [{ text: `${"  ".repeat(Math.min(8, Math.max(0, level - 1)))}- ${inline(withoutPageNumber(visibleRuns(b)).map((r) => ({ ...r, style: { ...r.style, link: undefined } })), reading)}`, item: "contents" }];
    }
    const text = inline(visibleRuns(b), reading);
    const heading = headingLevelOf(doc, b.style.namedStyle);
    if (text.trim() === "" && !marker) return [];
    if (heading !== null) return [{ text: `${"#".repeat(Math.min(6, Math.max(1, heading)))} ${inline(visibleRuns(b), reading, { bold: true }).replace(/\\\n/g, " ")}` }];
    if (!marker) return [{ text: b.style.indentLeftPx >= 24 && b.style.indentRightPx ? `> ${text.replace(/\n/g, "\n> ")}` : lineStart(text) }];
    // Only digits number a list in Markdown, whatever they look like here.
    const sign = marker.format === "bullet" ? "-" : `${marker.number}${marker.text.endsWith(")") ? ")" : "."}`;
    const pad = indents[marker.level - 1] ?? 0;
    indents.length = marker.level;
    indents[marker.level] = pad + sign.length + 1;
    return [{ text: `${" ".repeat(pad)}${sign} ${lineStart(text).replace(/\n/g, `\n${" ".repeat(pad + sign.length + 1)}`)}`, item: marker.listId }];
  });
}

function table(t: TableBlock, reading: Reading): string {
  const grid = buildTableGrid(t);
  const rows = grid.slots.map((row, ri) =>
    Array.from({ length: grid.cols }, (_, ci) => {
      const slot = row[ci];
      if (!slot || slot.originRow !== ri || slot.originCol !== ci) return "";
      return cellText(slot.cell.blocks, reading);
    }),
  );
  if (rows.length === 0) return "";
  const line = (cells: string[]): string => `| ${cells.join(" | ")} |`;
  return [line(rows[0]!), line(rows[0]!.map(() => "---")), ...rows.slice(1).map(line)].join("\n");
}

const cellText = (blocks: Block[], reading: Reading): string =>
  blocks
    .flatMap((b): string[] => {
      if (b.kind === "paragraph") return [`${reading.markers.get(b.id) ? `${reading.markers.get(b.id)!.text} ` : ""}${inline(visibleRuns(b), reading)}`];
      if (b.kind === "table") return b.rows.map((r) => r.cells.map((c) => cellText(c.blocks, reading)).join(" "));
      if (b.kind === "equation") return [`$${mathToLatex(b.equation.root)}$`];
      return b.kind === "image" && b.alt ? [`*[${escape(b.alt)}]*`] : [];
    })
    .filter((s) => s.trim() !== "")
    .join("<br>")
    .replace(/\\\n/g, "<br>")
    .replace(/\|/g, "\\|");

/** Characters that would mean something. An underscore within a word doesn't. */
const escape = (text: string): string => text.replace(/[\\`*[\]<>~$]|(?<![\p{L}\p{N}])_|_(?![\p{L}\p{N}])/gu, "\\$&");
/** What would make a line a heading, a quote or an item. */
const lineStart = (text: string): string => text.replace(/^(\s*)([#+-](?=\s|$)|-(?=--)|=(?==))/, "$1\\$2").replace(/^(\s*\d+)([.)])(?=\s|$)/, "$1\\$2");

const isCode = (s: CharStyle): boolean => /consolas|courier|monospace|\bmono\b/i.test(s.fontFamily);

interface Look {
  bold: boolean;
  italic: boolean;
  strike: boolean;
  underline: boolean;
  code: boolean;
  align: string;
}

const inline = (runs: Run[], reading: Reading, base: { bold?: boolean } = {}): string =>
  byLink(runs)
    .map(({ link, runs: part }) => {
      if (!link || link.startsWith("#")) return pieces(part, reading, base, false);
      if (part.map((r) => r.text).join("") === link) return `<${link}>`;
      return `[${pieces(part, reading, base, true)}](${/[\s()]/.test(link) ? `<${link}>` : link})`;
    })
    .join("");

function pieces(runs: Run[], reading: Reading, base: { bold?: boolean }, linked: boolean): string {
  const out: { text: string; look: Look | null }[] = [];
  for (const r of runs) {
    const { style: s } = r;
    const note = reading.noteOf(r);
    if (s.equation || note) {
      out.push({ text: s.equation ? `$${mathToLatex(s.equation.root)}$` : `[^${note!.label}]`, look: null });
      continue;
    }
    const look: Look = {
      bold: s.bold && !base.bold,
      italic: s.italic,
      strike: s.strikethrough || s.doubleStrikethrough === true,
      underline: s.underline && !linked,
      code: isCode(s),
      align: s.verticalAlign ?? "",
    };
    const last = out.at(-1);
    const text = r.text.replace(/\t/g, " ");
    // Runs that look the same are one, so that "**a****b**" isn't written.
    if (last?.look && JSON.stringify(last.look) === JSON.stringify(look)) last.text += text;
    else out.push({ text, look });
  }
  return out.map(({ text, look }) => (look ? dress(text, look) : text)).join("");
}

function dress(text: string, look: Look): string {
  // Signs have to touch the word, so spaces go outside.
  const core = text.trim();
  const start = text.length - text.trimStart().length;
  const breaks = (s: string): string => s.replace(/ +\v?|\v/g, (blank) => (blank.endsWith("\v") ? "\\\n" : blank));
  if (!core) return breaks(text);
  let out: string;
  if (look.code) {
    const ticks = core.includes("`") ? "``" : "`";
    out = `${ticks}${ticks.length > 1 ? " " : ""}${core.replace(/\v/g, " ")}${ticks.length > 1 ? " " : ""}${ticks}`;
  } else out = breaks(escape(core));
  if (look.align) out = look.align === "super" ? `<sup>${out}</sup>` : `<sub>${out}</sub>`;
  if (look.underline) out = `<u>${out}</u>`;
  if (look.strike) out = `~~${out}~~`;
  if (look.italic) out = `*${out}*`;
  if (look.bold) out = `**${out}**`;
  return breaks(text.slice(0, start)) + out + breaks(text.slice(start + core.length));
}
