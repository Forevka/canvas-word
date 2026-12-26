// Makes the letters of a mail merge: in the export worker, or on the page if the document
// has blocks that only the page can draw.

import { zipSync, type Zippable } from "fflate";
import { combineLetters, fillDocument, type Document } from "@cw/shared";
import { renderPdfOf } from "../export/pdf/renderPdf";
import { layoutOptions, runExport, type CjkExportConfig } from "../export/pipeline";
import type { ExportFormat, ExportResult, ExportWarning, ImageBytes, LettersJob } from "../export/types";
import type { CustomFontPayload } from "../fonts/customRegistry";

export interface MakeLettersOptions {
  images?: ImageBytes | undefined;
  fonts?: CustomFontPayload | undefined;
  cjk?: CjkExportConfig | undefined;
  onLetter?: (done: number) => void | Promise<void>;
}

export async function makeLetters(doc: Document, format: ExportFormat, job: LettersJob, o: MakeLettersOptions = {}): Promise<ExportResult> {
  const letter = (n: number): Document => fillDocument(doc, job.fields, job.rows[n]!, n);
  if (job.names) {
    const files: Zippable = {};
    const warnings = new Map<string, ExportWarning>();
    for (let n = 0; n < job.rows.length; n++) {
      const file = await runExport(letter(n), format, o.images, o.fonts, o.cjk);
      files[job.names[n]!] = [file.bytes, { level: 0 }]; // they are compressed as they are
      for (const w of file.warnings) if (!warnings.has(w.code)) warnings.set(w.code, w);
      await o.onLetter?.(n + 1);
    }
    return { bytes: zipSync(files), warnings: [...warnings.values()] };
  }
  function* letters(): Generator<Document> {
    for (let n = 0; n < job.rows.length; n++) yield letter(n);
  }
  if (format === "pdf") {
    return renderPdfOf(letters(), { images: o.images ?? {}, cjk: layoutOptions(o.cjk), ...(o.fonts ? { fonts: o.fonts } : {}), ...(o.onLetter ? { onDocument: o.onLetter } : {}) });
  }
  return runExport(combineLetters(letters())!, format, o.images, o.fonts, o.cjk);
}
