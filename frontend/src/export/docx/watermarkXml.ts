// A watermark the way Word's own command writes it: VML in a header. Word finds it again by
// the shape's name, so that its "Remove Watermark" works.

import type { SectionProps, Watermark } from "@cw/shared";
import { watermarkSize } from "../../layout/watermark";
import { el } from "./xmlWrite";

const TEXT_TYPE =
  '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>';
const PICTURE_TYPE =
  '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>';

const pt = (px: number): string => `${Math.round(px * 0.75 * 100) / 100}pt`;

/** The run that holds it; `n` sets it apart from those of other headers, `picture` is its
 *  relationship id. */
export function watermarkRunXml(w: Watermark, section: SectionProps, n: number, picture?: string): string {
  const number = 357476640 + n;
  const size = w.kind === "text" ? watermarkSize(w, section) : { width: w.widthPx, height: w.heightPx };
  const style =
    `position:absolute;margin-left:0;margin-top:0;width:${pt(w.widthPx ?? size.width)};height:${pt(w.heightPx ?? size.height)};` +
    (w.kind === "text" && w.diagonal ? "rotation:315;" : "") +
    "z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin";
  const shape = (type: string, id: string, attrs: Record<string, string>, inner: string): string =>
    el("v:shape", { id, "o:spid": `_x0000_s${2048 + n}`, type, style, "o:allowincell": "f", ...attrs }, `${inner}<w10:wrap anchorx="margin" anchory="margin"/>`);
  if (w.kind === "picture") {
    const pale = w.washout ? { gain: "19661f", blacklevel: "22938f" } : {};
    return pict(PICTURE_TYPE + shape("#_x0000_t75", `WordPictureWatermark${number}`, {}, el("v:imagedata", { "r:id": picture ?? "", "o:title": "", ...pale })));
  }
  const font =
    `font-family:"${w.fontFamily.split(",")[0]!.replace(/["';]/g, "").trim()}";font-size:${w.fontSizePx ? pt(w.fontSizePx) : "1pt"}` +
    (w.bold ? ";font-weight:bold" : "") + (w.italic ? ";font-style:italic" : "");
  const fill = w.semitransparent ? el("v:fill", { opacity: ".5" }) : "";
  return pict(TEXT_TYPE + shape("#_x0000_t136", `PowerPlusWaterMarkObject${number}`, { fillcolor: w.color, stroked: "f" }, fill + el("v:textpath", { style: font, string: w.text })));
}

const pict = (vml: string): string => `<w:r><w:rPr><w:noProof/></w:rPr><w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word">${vml}</w:pict></w:r>`;
