// How large the canvases of the pages may be. Safari on an iPhone leaves a canvas blank that has
// more than 16.7 million pixels (67 million since iOS 18), and one that comes when all canvases
// together have used up the memory it has for them. Other browsers have higher limits, but the
// memory is taken there too: four bytes for each pixel.

/** Never more in one canvas. */
export const MOST_PIXELS = 2 ** 24;
/** A page up to this size is one sharp canvas: A4 at 100% on a phone with 3 pixels to a point. */
const PAGE_PIXELS = 2 ** 23;
/** What a larger one gets, to be seen while scrolling, before the sharp part is there. */
const COARSE_PIXELS = 2 ** 22;
/** For the pages of an editor together, without those sharp parts. */
export const ALL_PIXELS = 2 ** 25;

/** A part of a page, in px of the document. */
export interface Area {
  x: number;
  y: number;
  width: number;
  height: number;
}

/** The sharp part of a page that is too large to be sharp as a whole. */
export interface Detail {
  area: Area;
  /** Canvas pixels to a px of the document. */
  scale: number;
  /** The scale it should have. Lower only on a screen with more pixels than one canvas may have. */
  wanted: number;
}

/** Canvas pixels to a px of the document for a canvas with all of a page. `sharp` if that fits. */
export const coarseScale = (width: number, height: number, sharp: number): number =>
  width * height * sharp * sharp <= PAGE_PIXELS ? sharp : Math.min(sharp, Math.sqrt(COARSE_PIXELS / (width * height)));

/** What to paint sharply when `seen` is seen: that, and as much around it as fits, so that not
 *  every bit of scrolling paints anew. */
export function detailOf(seen: Area, pageWidth: number, pageHeight: number, sharp: number): Detail {
  const around = (part: number, scale: number): Area => {
    // On whole pixels, or the text would be blurred.
    const down = (v: number): number => Math.floor(Math.max(0, v) * scale) / scale;
    const up = (v: number, most: number): number => Math.min(Math.round(most * scale), Math.ceil(v * scale)) / scale;
    const [x, y] = [down(seen.x - seen.width * part), down(seen.y - seen.height * part)];
    return { x, y, width: up(seen.x + seen.width * (1 + part), pageWidth) - x, height: up(seen.y + seen.height * (1 + part), pageHeight) - y };
  };
  const pixels = (a: Area, scale: number): number => Math.round(a.width * scale) * Math.round(a.height * scale);
  for (const part of [0.5, 0.25, 0.1]) {
    const area = around(part, sharp);
    if (pixels(area, sharp) <= (part === 0.1 ? MOST_PIXELS : PAGE_PIXELS)) return { area, scale: sharp, wanted: sharp };
  }
  let scale = sharp;
  let area = around(0, scale);
  while (pixels(area, scale) > MOST_PIXELS) {
    scale *= 0.95;
    area = around(0, scale);
  }
  return { area, scale, wanted: sharp };
}

/** Is `seen` in it, and as sharp as it can be? Where less is seen than before, that can be sharper. */
export const holds = ({ area, scale, wanted }: Detail, seen: Area, sharp: number): boolean => {
  const near = 1 / sharp; // rounding
  return (
    wanted === sharp && (scale === sharp || seen.width * seen.height * (scale * 1.1) ** 2 > MOST_PIXELS) && seen.x >= area.x - near && seen.y >= area.y - near && seen.x + seen.width <= area.x + area.width + near && seen.y + seen.height <= area.y + area.height + near
  );
};
