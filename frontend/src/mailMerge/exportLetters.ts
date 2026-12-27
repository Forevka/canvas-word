// Letters as a file, made in a worker of their own so that they can be called off.

import type { Document } from "@cw/shared";
import { bundledFonts, cjkMoreFor, hasRenderableCustomBlock, newExportWorker, resolveFonts, resolveImages } from "../export/exportDocument";
import type { ExportFormat, ExportResult, FromExportWorker, LettersJob, ToExportWorker } from "../export/types";
import type { ResolvedFontsConfig } from "../fonts/customRegistry";

export interface ExportLettersOptions {
  fonts?: ResolvedFontsConfig | undefined;
  cjk?: { locale?: string; fallbackFont?: string } | undefined;
  signal: AbortSignal;
  onLetter(done: number): void;
}

export async function exportLetters(doc: Document, format: ExportFormat, job: LettersJob, o: ExportLettersOptions): Promise<ExportResult> {
  const [{ images }, fonts] = await Promise.all([resolveImages(doc, undefined, format), resolveFonts(o.fonts)]);
  o.signal.throwIfAborted();
  if (format === "pdf" && hasRenderableCustomBlock(doc)) {
    await import("../export/shared/workerGlobals");
    const { makeLetters } = await import("./makeLetters");
    return makeLetters(doc, format, job, {
      images, fonts, cjk: o.cjk,
      onLetter: async (done) => {
        o.onLetter(done);
        await new Promise((resolve) => setTimeout(resolve)); // lets the page do something between two letters
        o.signal.throwIfAborted();
      },
    });
  }
  const { bundled } = await bundledFonts();
  const more = o.cjk?.fallbackFont === "" ? {} : await cjkMoreFor(bundled, [doc, job]);
  o.signal.throwIfAborted();
  const worker = newExportWorker();
  try {
    return await new Promise<ExportResult>((resolve, reject) => {
      o.signal.addEventListener("abort", () => reject(o.signal.reason as Error), { once: true });
      worker.onerror = (e) => reject(new Error(e.message));
      worker.onmessage = (e: MessageEvent<FromExportWorker>) => {
        const msg = e.data;
        if (msg.type === "letters") o.onLetter(msg.done);
        else if (msg.type === "done") resolve({ bytes: msg.bytes, warnings: msg.warnings });
        else if (msg.type === "error") reject(new Error(msg.message));
      };
      const msg: ToExportWorker = { id: 0, doc, format, images, bundled: { ...bundled, ...more }, letters: job, ...(fonts ? { fonts } : {}), ...(o.cjk ? { cjk: o.cjk } : {}) };
      worker.postMessage(msg);
    });
  } finally {
    worker.terminate();
  }
}
