// A document as plain text: what somebody would type if there were only letters.

import type { Block, Document, Paragraph } from "@cw/shared";
import { mathToLatex } from "../../mathml/toLatex";
import { byLink, isRule, read, shapeText, visibleRuns, type Reading } from "./common";

export function documentToText(doc: Document): string {
  const reading = read(doc);
  const lines = blockLines(doc.blocks, reading);
  if (reading.notes.length > 0) {
    lines.push("");
    for (const n of reading.notes) lines.push(`[${n.label}] ${n.paragraphs.map((p) => textOf(p, reading)).join("\n    ")}`);
  }
  return `${lines.join("\n").replace(/\n+$/, "")}\n`;
}

function blockLines(blocks: Block[], reading: Reading): string[] {
  return blocks.flatMap((b): string[] => {
    if (b.kind === "paragraph") return [isRule(b) ? "-".repeat(40) : line(b, reading)];
    if (b.kind === "table") {
      // Tabs between the cells, which a spreadsheet takes apart again.
      return b.rows.map((r) => r.cells.map((c) => blockLines(c.blocks, reading).join(" ").replace(/\s*[\n\t]\s*/g, " ") + "\t".repeat((c.colSpan ?? 1) - 1)).join("\t"));
    }
    if (b.kind === "equation") return [mathToLatex(b.equation.root)];
    if (b.kind === "image") return b.alt ? [`[${b.alt}]`] : [];
    return b.kind === "shape" ? blockLines(shapeText(b), reading) : [];
  });
}

function line(p: Paragraph, reading: Reading): string {
  const marker = reading.markers.get(p.id);
  return (marker ? `${"  ".repeat(marker.level)}${marker.text} ` : "") + textOf(p, reading);
}

const bare = (address: string): string => address.replace(/^(mailto:|tel:|https?:\/\/)/i, "").replace(/\/$/, "");

function textOf(p: Paragraph, reading: Reading): string {
  return byLink(visibleRuns(p))
    .map(({ link, runs }) => {
      const text = runs
        .map((r) => {
          if (r.style.equation) return mathToLatex(r.style.equation.root);
          const note = reading.noteOf(r);
          return note ? `[${note.label}]` : r.text.replace(/\v/g, "\n");
        })
        .join("");
      return !link || link.startsWith("#") || bare(link) === bare(text) ? text : `${text} (${link.replace(/^mailto:/i, "")})`;
    })
    .join("");
}
