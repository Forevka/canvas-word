// Section resolution — pure model logic (no layout, no DOM). A section-break
// paragraph TERMINATES a section (OOXML sectPr placement); blocks after the
// last break belong to `doc.section`. Absent patch fields inherit from
// `doc.section` ("link to previous"). Lives in the shared core so both the
// layout engine and the document query API resolve sections the same way.

import type { Document, SectionBreakType, SectionPatch, SectionProps } from "./document";
import { BAND_CONTAINERS } from "./document";
import { PAGE_NUMBER_FORMATS } from "./lists";

/** As many columns as Word allows. */
const MAX_COLUMNS = 45;
/** Larger than any sheet of paper, and what a PDF can hold. */
const MAX_PAGE_PX = 19200;
const MAX_NUMBER = 2 ** 31 - 1;

/** `v` between two bounds, or `other` if it is no number at all. */
export const bounded = (v: unknown, low: number, high: number, other: number): number =>
  typeof v === "number" && !Number.isNaN(v) ? Math.min(high, Math.max(low, v)) : other;

/** The section with numbers that can be laid out and written. A file or somebody else's
 *  change may say anything, such as a billion columns. */
export function soundSection(s: SectionProps): SectionProps {
  const width = bounded(s.pageWidthPx, 1, MAX_PAGE_PX, 816);
  const height = bounded(s.pageHeightPx, 1, MAX_PAGE_PX, 1056);
  const { top, right, bottom, left } = s.marginPx;
  const out: SectionProps = {
    ...s,
    pageWidthPx: width,
    pageHeightPx: height,
    marginPx: {
      top: bounded(top, -height, height, 0),
      right: bounded(right, -width, width, 0),
      bottom: bounded(bottom, -height, height, 0),
      left: bounded(left, -width, width, 0),
    },
  };
  if (s.columns) {
    const { count, gapPx, cols } = s.columns;
    const n = Math.floor(bounded(count, 1, MAX_COLUMNS, 1));
    // The columns keep some width, however far apart they are said to be.
    const text = Math.max(n, width - out.marginPx.left - out.marginPx.right);
    out.columns = { ...s.columns, count: n, gapPx: n > 1 ? bounded(gapPx, 0, (text - n) / (n - 1), 0) : bounded(gapPx, 0, width, 0) };
    if (cols?.length === n) out.columns.cols = cols.map((c) => ({ widthPx: bounded(c.widthPx, 1, width, 1), spaceAfterPx: bounded(c.spaceAfterPx, 0, width, 0) }));
    else delete out.columns.cols;
  }
  if (s.pageNumberStart !== undefined) out.pageNumberStart = Math.round(bounded(s.pageNumberStart, -MAX_NUMBER, MAX_NUMBER, 1));
  if (s.pageNumberFormat !== undefined && !Object.hasOwn(PAGE_NUMBER_FORMATS, s.pageNumberFormat)) delete out.pageNumberFormat;
  for (const key of ["headerDistancePx", "footerDistancePx"] as const) if (s[key] !== undefined) out[key] = bounded(s[key], -height, height, 48);
  if (s.lineNumbering) {
    const { countBy, start, distancePx } = s.lineNumbering;
    out.lineNumbering = {
      ...s.lineNumbering,
      ...(countBy !== undefined ? { countBy: Math.round(bounded(countBy, 1, MAX_NUMBER, 1)) } : {}),
      ...(start !== undefined ? { start: Math.round(bounded(start, -MAX_NUMBER, MAX_NUMBER, 1)) } : {}),
      ...(distancePx !== undefined ? { distancePx: bounded(distancePx, -width, width, 0) } : {}),
    };
  }
  return out;
}

export function effectiveSection(base: SectionProps, patch: SectionPatch): SectionProps {
  const out: SectionProps = {
    pageWidthPx: patch.pageWidthPx ?? base.pageWidthPx,
    pageHeightPx: patch.pageHeightPx ?? base.pageHeightPx,
    marginPx: patch.marginPx ?? base.marginPx,
  };
  // columns: undefined = inherit, null = explicitly single-column
  const columns = patch.columns === undefined ? base.columns : (patch.columns ?? undefined);
  if (columns) out.columns = columns;
  // page-number restart and format are a section's OWN properties — never inherited
  if (patch.pageNumberStart !== undefined) out.pageNumberStart = patch.pageNumberStart;
  if (patch.pageNumberFormat !== undefined) out.pageNumberFormat = patch.pageNumberFormat;
  // Band distances inherit from the document section (the report sets them once).
  const headerDist = patch.headerDistancePx ?? base.headerDistancePx;
  if (headerDist !== undefined) out.headerDistancePx = headerDist;
  const footerDist = patch.footerDistancePx ?? base.footerDistancePx;
  if (footerDist !== undefined) out.footerDistancePx = footerDist;
  // Page fill & borders inherit from the document section unless overridden.
  const pageColorHex = patch.pageColorHex ?? base.pageColorHex;
  if (pageColorHex !== undefined) out.pageColorHex = pageColorHex;
  const pageBorders = patch.pageBorders ?? base.pageBorders;
  if (pageBorders !== undefined) out.pageBorders = pageBorders;
  // Line numbering is a section's OWN property (like page-number restart): a
  // section either declares its own w:lnNumType or has none — it never inherits.
  if (patch.lineNumbering !== undefined) out.lineNumbering = patch.lineNumbering;
  for (const key of BAND_CONTAINERS) {
    const blocks = patch[key] ?? base[key];
    if (blocks) out[key] = blocks;
  }
  return out;
}

export interface ResolvedSection {
  /** 0-based position of this section within the document's section list. */
  index: number;
  props: SectionProps;
  /** Index (inclusive) of this section's FIRST top-level block. */
  startBlock: number;
  /** Index (inclusive) of this section's LAST top-level block. */
  endBlock: number;
  /** The OOXML w:type that governs how THIS section's first page begins
   *  ("nextPage"/"evenPage"/"oddPage"/"continuous"). Read when the engine starts the section. */
  breakType: SectionBreakType;
}

/** Whether two sections can share a page: a continuous break to another paper size or
 *  orientation has to start a new one. */
export function sameSheet(a: SectionProps, b: SectionProps): boolean {
  return Math.abs(a.pageWidthPx - b.pageWidthPx) < 1 && Math.abs(a.pageHeightPx - b.pageHeightPx) < 1;
}

/** Whether a section goes on below the one before it, on the same page. */
export function continuesPage(sections: ResolvedSection[], index: number): boolean {
  const prev = sections[index - 1];
  const next = sections[index];
  return prev !== undefined && next !== undefined && next.breakType === "continuous" && sameSheet(prev.props, next.props);
}

export function resolveSections(doc: Document): ResolvedSection[] {
  const out: ResolvedSection[] = [];
  let startBlock = 0;
  for (let i = 0; i < doc.blocks.length; i++) {
    const b = doc.blocks[i]!;
    if (b.kind === "paragraph" && b.style.sectionBreak) {
      out.push({
        index: out.length,
        props: soundSection(effectiveSection(doc.section, b.style.sectionBreak.props)),
        startBlock,
        endBlock: i,
        breakType: b.style.sectionBreak.type,
      });
      startBlock = i + 1;
    }
  }
  // The trailing body section keeps its own start type (even/odd parity), so a
  // document whose final section begins on a parity page is honored, not flattened.
  out.push({
    index: out.length,
    props: soundSection(doc.section),
    startBlock,
    endBlock: doc.blocks.length - 1,
    breakType: doc.section.breakType ?? "nextPage",
  });
  return out;
}
