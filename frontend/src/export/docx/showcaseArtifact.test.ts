// Exports the showcase document (`sampleDoc()`, exactly what the offline example
// ships) so CI can validate it against the real OOXML schema with the Open XML SDK —
// the check our importer-only round-trip tests cannot perform, since our importer is
// lenient and order-independent while Word is strict (issue #180 / #193 / #195).
//
// In a normal run this is just a cheap smoke test. When OOXML_OUT is set (the CI
// `ooxml-validate` job), it also writes the .docx to that path for tools/OoxmlValidate, and
// a document with something in every place beside it, without and with comments and suggestions.
import { describe, expect, it } from "vitest";
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { writeDocx } from "./writeDocx";
import { everyPlace, everyReview } from "../../everyPlace";
import { PNG_1PX } from "../../import/docx/fixture";
import { sampleDoc } from "../../model/sampleDoc";
import { runExport } from "../../review/ooxml/exportReview";

describe("showcase docx artifact", () => {
  it("exports non-empty bytes (and writes them to OOXML_OUT for external SDK validation)", async () => {
    const { bytes } = writeDocx(sampleDoc());
    expect(bytes.length).toBeGreaterThan(1000);
    const out = process.env.OOXML_OUT;
    if (!out) return;
    writeFileSync(out, bytes);
    const every = everyPlace();
    const pictures = Object.fromEntries([...JSON.stringify(every).matchAll(/"src":"([^"]+)"/g)].map((m) => [m[1]!, PNG_1PX]));
    writeFileSync(join(dirname(out), "every-place.docx"), writeDocx(every, pictures).bytes);
    writeFileSync(join(dirname(out), "every-place-reviewed.docx"), (await runExport(every, "docx", pictures, undefined, undefined, everyReview())).bytes);
  });
});
