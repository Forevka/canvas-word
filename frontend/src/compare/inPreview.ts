// What was changed between two versions, marked in the text of a preview. Loaded when it is first asked for.

import type { DocSelection, Document } from "@cw/shared";
import type { Editor } from "../index";
import { compareInWorker } from "./compare";
import { drawComparison, type ComparisonDrawing } from "./draw";

export async function changesBetween(
  before: Document, after: Document, signal: AbortSignal,
  mount: (host: HTMLElement, doc: Document, onSelectionChange?: (selection: DocSelection | null) => void) => Editor,
): Promise<{ count: number; mount(host: HTMLElement): () => void }> {
  const comparison = await compareInWorker(before, after, signal);
  return {
    count: comparison.changes.length,
    mount: (host) => {
      const editor = mount(host, comparison.doc);
      let places: ComparisonDrawing["places"] = [];
      editor.drawReview((tree) => {
        const drawing = drawComparison(comparison, tree);
        places = drawing.places;
        return drawing.decorations;
      });
      const first = places.find((p) => p !== undefined);
      if (first) editor.revealRect(first);
      return () => editor.destroy();
    },
  };
}
