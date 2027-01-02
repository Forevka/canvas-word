// Compare two documents and show the result. Loaded when it is first asked for.

import type { Document } from "@cw/shared";
import type { exportDocument } from "../export/exportDocument";
import type { CompareResult } from "../app/runtime";
import { compareInWorker } from "./compare";
import { openCompareView, type CompareViewDeps } from "./compareView";
import { say } from "../texts/en/compare";

export interface Version {
  doc: Document;
  name: string;
  /** Who changes are by in the Word file, which isn't in the language of the interface. */
  author?: string;
}

export interface OpenComparisonDeps extends Pick<CompareViewDeps, "root" | "surfaces" | "mount"> {
  /** Aborted when the editor is destroyed. */
  signal: AbortSignal;
  busy(label: string): { done(): void };
  /** As a file with these tracked changes in it. */
  toDocx(doc: Document, compared: NonNullable<Parameters<typeof exportDocument>[5]>): Promise<Blob>;
  save(file: Blob): void;
  onError(message: string): void;
  onClosed(): void;
}

export async function openComparison(d: OpenComparisonDeps, before: Version, after: Version): Promise<CompareResult> {
  const show = async (from: Version, to: Version): Promise<CompareResult> => {
    const busy = d.busy(say("compare.comparing"));
    try {
      const comparison = await compareInWorker(from.doc, to.doc, d.signal);
      const { changes, marks, doc } = comparison;
      const exportDocx = (): Promise<Blob> => d.toDocx(doc, { changes, marks, author: { id: "compared", firstName: to.author ?? to.name, lastName: "" }, at: Date.now() });
      let swapped = false;
      const view = openCompareView({
        ...d,
        comparison,
        before: from.name,
        after: to.name,
        download: () => exportDocx().then(d.save, (e: unknown) => d.onError(say("compare.notSaved", { why: e instanceof Error ? e.message : String(e) }))),
        swap: () => {
          swapped = true;
          view.close();
          show(to, from).then((r) => (current = r), (e: unknown) => d.onError(say("compare.notCompared", { why: e instanceof Error ? e.message : String(e) })));
        },
        onClose: () => {
          if (!swapped) d.onClosed();
        },
      });
      return { changes, exportDocx, close: view.close };
    } finally {
      busy.done();
    }
  };
  let current = await show(before, after);
  return { ...current, close: () => current.close() };
}
