// What values of Word's attributes are in our model. The editor reads w:docDefaults with them too.
import type { ParaStyle, UnderlineStyle } from "@cw/shared";

/** Fold the full OOXML w:u/@w:val vocabulary onto the small set the model paints.
 *  Heavy/long variants collapse onto their base; "single"/"words"/unknown ⇒
 *  undefined (a plain solid underline — the model's default). */
export const UNDERLINE_STYLE_MAP: Record<string, UnderlineStyle> = {
  double: "double",
  thick: "thick",
  dotted: "dotted",
  dottedHeavy: "dotted",
  dash: "dash",
  dashedHeavy: "dash",
  dashLong: "dash",
  dashLongHeavy: "dash",
  dotDash: "dotDash",
  dashDotHeavy: "dotDash",
  dotDotDash: "dotDotDash",
  dashDotDotHeavy: "dotDotDash",
  wave: "wave",
  wavyHeavy: "wave",
  wavyDouble: "wave",
};

/** w:jc. */
export const JC_MAP: Record<string, ParaStyle["align"]> = {
  left: "left",
  start: "left",
  center: "center",
  right: "right",
  end: "right",
  both: "justify",
  distribute: "justify",
  thaiDistribute: "justify",
  lowKashida: "justify",
  mediumKashida: "justify",
  highKashida: "justify",
};
