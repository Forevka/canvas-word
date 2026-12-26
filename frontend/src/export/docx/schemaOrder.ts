// OOXML enforces a strict xsd:sequence on the children of every property element
// (w:pPr, w:rPr, w:tcPr, w:sectPr, …). The importer is order-independent and lenient
// consumers (Google Docs, LibreOffice) don't care, but Word validates against the
// schema and rejects the whole document on the FIRST out-of-order child ("Word
// experienced an error trying to open the file"). See issue #180.
//
// Rather than hand-order every push in the serializers (fragile — a future field
// added in the wrong spot silently re-breaks Word), each serializer collects its
// child elements in any convenient order and runs the list through `orderChildren`
// with the canonical order for its container. One authoritative table per type.

/** Leading element name (`w:spacing`, `w15:docId`) of a serialized child. Each child
 *  passed to `orderChildren` must be exactly ONE top-level element, so this reads the
 *  opening tag only — nested descendants are ignored. */
function tagOf(elementXml: string): string {
  const m = /^<([\w]+:[\w]+)/.exec(elementXml);
  return m ? m[1]! : "";
}

/** Stably reorder serialized child elements to the schema sequence in `order`.
 *  Elements sharing a tag keep their insertion order (e.g. the default/first/even
 *  header references); an unrecognized tag sorts to the end, preserving order. */
export function orderChildren(children: string[], order: readonly string[]): string[] {
  const rank = new Map(order.map((t, i) => [t, i]));
  return children
    .map((c, i) => ({ c, i, r: rank.get(tagOf(c)) ?? Number.MAX_SAFE_INTEGER }))
    .sort((a, b) => a.r - b.r || a.i - b.i)
    .map((x) => x.c);
}

// --- Canonical child sequences (ECMA-376 / ISO-29500). Only the elements the
// exporter can emit need to be listed, but the full sequence is kept so the tables
// double as documentation and tolerate future additions. ---

/** CT_PPr — paragraph properties (w:pPr). */
export const PPR_ORDER = [
  "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr", "w:widowControl",
  "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd", "w:tabs", "w:suppressAutoHyphens",
  "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
  "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
  "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
  "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
] as const;

/** CT_RPr / EG_RPrBase — run properties (w:rPr). */
export const RPR_ORDER = [
  "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike",
  "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid",
  "w:vanish", "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs",
  "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs",
  "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath", "w:rPrChange",
] as const;

/** CT_TblPr — table properties (w:tblPr). */
export const TBLPR_ORDER = [
  "w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual", "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW",
  "w:jc", "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
  "w:tblCaption", "w:tblDescription", "w:tblPrChange",
] as const;

/** CT_Style. */
export const STYLE_ORDER = [
  "w:name", "w:aliases", "w:basedOn", "w:next", "w:link", "w:autoRedefine", "w:hidden", "w:uiPriority", "w:semiHidden",
  "w:unhideWhenUsed", "w:qFormat", "w:locked", "w:personal", "w:personalCompose", "w:personalReply", "w:rsid", "w:pPr",
  "w:rPr", "w:tblPr", "w:trPr", "w:tcPr", "w:tblStylePr",
] as const;

/** CT_Lvl — one level of a list. */
export const LVL_ORDER = [
  "w:start", "w:numFmt", "w:lvlRestart", "w:pStyle", "w:isLgl", "w:suff", "w:lvlText", "w:lvlPicBulletId", "w:legacy",
  "w:lvlJc", "w:pPr", "w:rPr",
] as const;

/** CT_Settings, as far as the exporter writes it. */
export const SETTINGS_ORDER = [
  "w:view", "w:zoom", "w:displayBackgroundShape", "w:mirrorMargins", "w:gutterAtTop", "w:hideSpellingErrors",
  "w:hideGrammaticalErrors", "w:documentProtection", "w:defaultTabStop", "w:autoHyphenation", "w:consecutiveHyphenLimit",
  "w:hyphenationZone", "w:doNotHyphenateCaps", "w:defaultTableStyle", "w:evenAndOddHeaders", "w:bookFoldRevPrinting",
  "w:bookFoldPrinting", "w:bookFoldPrintingSheets", "w:drawingGridHorizontalSpacing", "w:drawingGridVerticalSpacing",
  "w:displayHorizontalDrawingGridEvery", "w:displayVerticalDrawingGridEvery", "w:noPunctuationKerning", "w:characterSpacingControl",
  "w:strictFirstAndLastChars", "w:updateFields", "w:footnotePr", "w:endnotePr", "w:compat", "w:docVars", "w:themeFontLang", "w:clrSchemeMapping", "w:doNotAutoCompressPictures",
  "w:decimalSymbol", "w:listSeparator", "w14:docId", "w15:docId",
] as const;

/** CT_Compat. */
export const COMPAT_ORDER = [
  "w:useSingleBorderforContiguousCells", "w:wpJustification", "w:noTabHangInd", "w:noLeading", "w:spaceForUL",
  "w:noColumnBalance", "w:balanceSingleByteDoubleByteWidth", "w:noExtraLineSpacing", "w:doNotLeaveBackslashAlone",
  "w:ulTrailSpace", "w:doNotExpandShiftReturn", "w:spacingInWholePoints", "w:lineWrapLikeWord6",
  "w:printBodyTextBeforeHeader", "w:printColBlack", "w:wpSpaceWidth", "w:showBreaksInFrames", "w:subFontBySize",
  "w:suppressBottomSpacing", "w:suppressTopSpacing", "w:suppressSpacingAtTopOfPage", "w:suppressTopSpacingWP",
  "w:suppressSpBfAfterPgBrk", "w:swapBordersFacingPages", "w:convMailMergeEsc", "w:truncateFontHeightsLikeWP6",
  "w:mwSmallCaps", "w:usePrinterMetrics", "w:doNotSuppressParagraphBorders", "w:wrapTrailSpaces",
  "w:footnoteLayoutLikeWW8", "w:shapeLayoutLikeWW8", "w:alignTablesRowByRow", "w:forgetLastTabAlignment",
  "w:adjustLineHeightInTable", "w:autoSpaceLikeWord95", "w:noSpaceRaiseLower", "w:doNotUseHTMLParagraphAutoSpacing",
  "w:layoutRawTableWidth", "w:layoutTableRowsApart", "w:useWord97LineBreakRules", "w:doNotBreakWrappedTables",
  "w:doNotSnapToGridInCell", "w:selectFldWithFirstOrLastChar", "w:applyBreakingRules", "w:doNotWrapTextWithPunct",
  "w:doNotUseEastAsianBreakRules", "w:useWord2002TableStyleRules", "w:growAutofit", "w:useFELayout",
  "w:useNormalStyleForList", "w:doNotUseIndentAsNumberingTabStop", "w:useAltKinsokuLineBreakRules",
  "w:allowSpaceOfSameStyleInTable", "w:doNotSuppressIndentation", "w:doNotAutofitConstrainedTables",
  "w:autofitToFirstFixedWidthCell", "w:underlineTabInNumList", "w:displayHangulFixedWidth",
  "w:splitPgBreakAndParaMark", "w:doNotVertAlignCellWithSp", "w:doNotBreakConstrainedForcedTable",
  "w:doNotVertAlignInTxbx", "w:useAnsiKerningPairs", "w:cachedColBalance", "w:compatSetting",
] as const;

/** CT_TcPr — table-cell properties (w:tcPr). */
export const TCPR_ORDER = [
  "w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders", "w:shd", "w:noWrap",
  "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark", "w:cellIns", "w:cellDel",
  "w:cellMerge", "w:tcPrChange",
] as const;

/** CT_SectPr — section properties (w:sectPr). The header/footer references form an
 *  unbounded leading choice, so they sort ahead of everything else. */
export const SECTPR_ORDER = [
  "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr", "w:type", "w:pgSz",
  "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType", "w:cols", "w:formProt",
  "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
  "w:printerSettings", "w:sectPrChange",
] as const;
