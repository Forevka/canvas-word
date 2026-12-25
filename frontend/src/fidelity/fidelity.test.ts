// How much of a Word file is left after opening and saving it. The scores are written down in
// scores.json; a lower one fails. After an improvement, or to see what is lost:
//
//   FIDELITY=update npx vitest run src/fidelity     write the scores and docs/FIDELITY.md
//   FIDELITY=show npx vitest run src/fidelity       list what is lost
//   FIDELITY_FILES=a.docx,b.docx npx vitest run src/fidelity     the same for your own files
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { runExport } from "../export/pipeline";
import { runImport } from "../import/docx/pipeline";
import { CORPUS } from "./corpus";
import { percent, score, type Score } from "./score";
import scores from "./scores.json";

const mode = process.env.FIDELITY;
const now: Record<string, number> = {};
const lost = new Map<string, number>();

async function measure(name: string, original: Uint8Array): Promise<Score> {
  const { doc, media } = runImport(original, undefined, { collectMediaBytes: true });
  const stored = JSON.parse(JSON.stringify(doc)) as typeof doc; // as it is kept and shared
  const saved = await runExport(stored, "docx", Object.fromEntries(media.map((m) => [m.src, m.bytes])));
  if (process.env.FIDELITY_OUT) {
    mkdirSync(process.env.FIDELITY_OUT, { recursive: true });
    writeFileSync(join(process.env.FIDELITY_OUT, `${name.replace(/\W+/g, "-")}.docx`), saved.bytes);
  }
  return score(original, saved.bytes);
}
const report = (name: string, s: Score): void => {
  console.log(`${name}: ${percent(s).toFixed(1)} %`);
  for (const [what, instead] of s.detail) console.log(`   ${what.replace("\t", " ")}${instead.length ? `   instead: ${instead.join(" | ")}` : ""}`);
};

describe("a file from Word, opened and saved", () => {
  it.each(Object.entries(CORPUS))("%s", async (name, make) => {
    const s = await measure(name, make());
    now[name] = Math.floor(percent(s) * 10) / 10;
    for (const [k, n] of s.lost) lost.set(k, (lost.get(k) ?? 0) + n);
    if (mode === "show") report(name, s);
    if (mode !== "update") expect(now[name], "less of the file survives than before; FIDELITY=show lists what is lost").toBeGreaterThanOrEqual((scores as Record<string, number>)[name] ?? 0);
  });

  for (const file of process.env.FIDELITY_FILES?.split(",") ?? []) it(basename(file), async () => report(basename(file), await measure(basename(file), new Uint8Array(readFileSync(file)))));
});

afterAll(() => {
  if (mode !== "update") return;
  writeFileSync(new URL("./scores.json", import.meta.url), `${JSON.stringify(now, null, 2)}\n`);
  const mean = Object.values(now).reduce((a, b) => a + b, 0) / Object.keys(now).length;
  writeFileSync(new URL("../../../docs/FIDELITY.md", import.meta.url), `# How much of a Word file survives

Made by \`FIDELITY=update npx vitest run src/fidelity\` in \`frontend/\`. CI fails when a score drops.

Each file is opened and saved without a change. Then every element of the original is looked for in the result, with
its attributes. Revision ids, spelling marks and the like don't count. **On average ${mean.toFixed(1)} % is still there.**

| File | Survives |
|---|---:|
${Object.entries(now).map(([name, n]) => `| ${name} | ${n.toFixed(1)} % |`).join("\n")}

What is lost, most frequent first:

${[...lost].sort((a, b) => b[1] - a[1]).map(([k, n]) => `- \`${k}\` (${+n.toFixed(1)})`).join("\n")}

This is strict in one way: something written differently counts as lost, even if it looks the same. And it says nothing
in another: how the pages look compared with Word. That needs Word, see [the open points](https://github.com/Forevka/canvas-word/issues/273).

The files are our own, written the way Word writes them (\`frontend/src/fidelity/corpus.ts\`), and what they showed has
been fixed. **Expect less from a file nobody has looked at.** To measure yours, which stay on your computer:

\`\`\`bash
FIDELITY_FILES=/path/to/report.docx,/path/to/contract.docx npx vitest run src/fidelity
\`\`\`
`);
});
