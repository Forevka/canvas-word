// The names of what is only passed on in a document, such as a chart. The document has them in English.
import { say } from "./en/canvas";

const KINDS = {
  Chart: "canvas.objectChart", SmartArt: "canvas.objectSmartArt", Formula: "canvas.objectFormula", Table: "canvas.objectTable", Document: "canvas.objectDocument",
  Slides: "canvas.objectSlides", Drawing: "canvas.objectDrawing", Picture: "canvas.objectPicture", File: "canvas.objectFile", Object: "canvas.objectObject",
} as const;

/** "Chart (Excel)" in the language of the interface. */
export const objectName = (label: string): string =>
  label.replace(/^\w+(?= \(.*\)$|$)/, (kind) => (Object.hasOwn(KINDS, kind) ? say(KINDS[kind as keyof typeof KINDS]) : kind));
