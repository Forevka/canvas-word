// Headers and footers that name what is on their page (STYLEREF: the chapter's name).
//
// Which heading a page shows is known when all pages are laid out, but how tall its header is
// has to be known before that. If each page left the room that its own header takes, a chapter
// name on two lines could push the next heading off the page, which takes the name with it, and
// so on for ever. So every page of a section leaves the room that the longest name in it takes,
// which follows from the document alone.

import { continuesPage, type Block, type PageReferences, type ResolvedSection, type SectionProps, type ShownRange } from "@cw/shared";
import type { Page, PlacedBlock } from "./layoutTree";

type BandKind = "header" | "footer";

export interface PagedBands {
  /** A header as it can read in a section, where it is tallest. */
  tallest(band: Block[], sections: ResolvedSection[], props: SectionProps): Block[][];
  /** Tells where everything is. */
  place(pages: readonly Page[]): void;
  /** Did each one that there is in the document turn up? Not if only the beginning is laid out, and
   *  the first heading comes later: a page before it shows that one. */
  found(): boolean;
  /** A header as it reads on a page. */
  on(page: Page, kind: BandKind, band: Block[]): Block[];
  /** Where that differs from the model. */
  ranges(page: Page, kind: BandKind): ReadonlyMap<string, ShownRange[]> | undefined;
}

/** How many of the longest texts are measured: one with fewer letters can be the wider one. */
const MEASURED = 8;

export function pagedBands(refs: PageReferences): PagedBands {
  const shown = new Map<Page, { [K in BandKind]?: ReadonlyMap<string, ShownRange[]> }>();
  /** By target and page index: the first and the last of its places there. */
  let first: number[][] = [];
  let last: number[][] = [];

  return {
    tallest(band, sections, props) {
      const from = sections.findIndex((s) => s.props === props);
      let to = from;
      while (continuesPage(sections, to + 1)) to++; // what goes on below is on the same page
      const longest = refs.targets.map((places) => {
        const before = places.findIndex((t) => t.section >= from) - 1;
        const start = before === -2 ? places.length - 1 : Math.max(0, before);
        const all: number[] = [];
        for (let k = start; k < places.length && (k === start || places[k]!.section <= to); k++) all.push(k);
        return all.sort((a, b) => places[b]!.length - places[a]!.length).slice(0, MEASURED);
      });
      const count = Math.max(1, ...longest.map((all) => all.length));
      return [...new Set(Array.from({ length: count }, (_, i) => refs.read(band, (target) => longest[target]![Math.min(i, longest[target]!.length - 1)] ?? -1).blocks))];
    },

    place(pages) {
      const wanted = new Map<string, { target: number; index: number; offset: number }[]>();
      refs.targets.forEach((places, target) => places.forEach(({ blockId, offset }, index) => {
        const here = wanted.get(blockId);
        if (here) here.push({ target, index, offset });
        else wanted.set(blockId, [{ target, index, offset }]);
      }));
      const none = (): number[][] => refs.targets.map(() => new Array<number>(pages.length).fill(-1));
      first = none();
      last = none();
      const visit = (blocks: readonly PlacedBlock[], page: number): void => {
        for (const b of blocks) {
          const here = wanted.get(b.blockId);
          // A paragraph that goes on overleaf, and a heading row that is repeated there, are where they begin.
          const rest = here?.filter(({ target, index, offset }) => {
            if (offset > 0 && !b.lines.some((l) => l.fragments.some((f) => f.endOffset > offset))) return true;
            const [a, z] = [first[target]!, last[target]!];
            a[page] = a[page]! < 0 ? index : Math.min(a[page]!, index);
            z[page] = Math.max(z[page]!, index);
            return false;
          });
          if (rest) wanted.set(b.blockId, rest);
          if (b.table) for (const row of b.table.rows) for (const cell of row.cells) visit(cell.blocks, page);
          if (b.shape?.text) visit(b.shape.text.blocks, page);
        }
      };
      pages.forEach((page, i) => visit(page.blocks, i));
      first.forEach((a, target) => {
        const z = last[target]!;
        let now = a.find((k) => k >= 0) ?? -1; // before the first one, that
        for (let i = 0; i < pages.length; i++) {
          if (a[i]! < 0) a[i] = z[i] = now;
          now = z[i]!;
        }
      });
    },

    found: () => refs.targets.every((places, target) => places.length === 0 || first[target]![0]! >= 0),

    on(page, kind, band) {
      const { blocks, ranges } = refs.read(band, (target, atEnd) => (atEnd ? last : first)[target]![page.index]!);
      shown.set(page, { ...shown.get(page), [kind]: ranges });
      return blocks;
    },

    ranges: (page, kind) => shown.get(page)?.[kind],
  };
}
