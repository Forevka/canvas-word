import { reader } from "../texts";
import { common } from "./common";

export const paragraph = {
  "paragraph.between": "Between",
  "paragraph.paragraph": "Paragraph",
  "paragraph.close": "Close (Esc)",
  "paragraph.borders": "Borders",
  "paragraph.color": "Color",
  "paragraph.style": "Style",
  "paragraph.shading": "Shading (fill)",
  "paragraph.fill": "Fill",
  "paragraph.fillColour": "Fill colour",
  "paragraph.spacingLineBreaks": "Spacing & line breaks",
  "paragraph.multiple": "Multiple",
  "paragraph.atLeast": "At least",
  "paragraph.exactly": "Exactly",
  "paragraph.lineSpacing": "Line spacing",
  "paragraph.at": "At",
  "paragraph.baseline": "Baseline",
  "paragraph.verticalAlignment": "Vertical alignment",
  "paragraph.contextualSpacing": "Contextual spacing",
  "paragraph.widowOrphanControl": "Widow/orphan control",
  "paragraph.mirrorIndents": "Mirror indents",
  "paragraph.suppressLineNumbers": "Suppress line numbers",
  "paragraph.adjustRightIndent": "Adjust right indent",
  "paragraph.widthPx": "Width (px)",
  "paragraph.atPx": "At (px)",
} as const;

export const say = reader({ ...common, ...paragraph });
