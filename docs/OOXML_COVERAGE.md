# OOXML coverage

A living map of which **WordprocessingML** (`.docx`) elements and attributes the
import → model → export pipeline round-trips. It is the companion to the lossy-mapping
table in [IMPORT.md](IMPORT.md): that table explains _policy_ for the hard gaps; this
tree is the _element-by-element_ inventory.

**Keep it current.** Whenever you add support for an element, change how one is decoded/
emitted, or deliberately drop one, update the matching line here in the same PR. New
round-trip work (e.g. #62, #147, #161, #167) should leave this file reflecting reality.

## Legend

| Mark | Meaning |
|---|---|
| ✅ | **Covered** — decoded on import and re-emitted on export (round-trips) |
| 🔷 | **Round-trip only** — preserved byte-for-byte but has no layout/paint effect in our model |
| ⚠️ | **Partial** — some attributes/children covered, others dropped (see note) |
| 📦 | **Kept** — not understood, shown or editable, but written back as it was (`import/docx/carry.ts`) |
| ❌ | **Dropped** — silently lost on import (candidate for a future fidelity PR) |
| 🚫 | **Out of scope** — intentionally not modeled (documented decision) |

"Round-trip only" (🔷) still counts as covered — it survives a save/reopen; it just
doesn't change layout (our model implements no behavior for it). ❌ is the actionable
category — the same class as issues #161/#167/#168.

Primary decoders: `frontend/src/import/docx/props.ts` (`decodeRunProps`, `decodeParaProps`),
`frontend/src/import/docx/documentParser.ts` (run/paragraph/table content),
`frontend/src/import/docx/mapToModel.ts` (IR → model). Exporters:
`frontend/src/export/docx/documentXml.ts` and `styleProps.ts`.

---

## `w:r` → `w:rPr` (run properties)

```
w:rPr
├─ w:rStyle ................................ ✅ CharStyle.charStyleId
├─ w:b (bold) ............................. ✅
├─ w:bCs (complex-script bold) ............ ⚠️ written like w:b, not read on its own
├─ w:i (italic) ........................... ✅
├─ w:iCs (complex-script italic) .......... ⚠️ written like w:i, not read on its own
├─ w:caps ................................. ✅
├─ w:smallCaps ............................ ✅
├─ w:strike ............................... ✅ CharStyle.strikethrough
├─ w:dstrike (double strike) .............. ✅ doubleStrikethrough
├─ w:outline .............................. 🔷 outline
├─ w:shadow ............................... 🔷 shadow
├─ w:emboss ............................... 🔷 emboss
├─ w:imprint .............................. 🔷 imprint
├─ w:noProof .............................. ✅ CharStyle.noProof (left out of spellcheck)
├─ w:snapToGrid ........................... 🔷 snapToGrid (inter-character; #161)
├─ w:vanish ............................... ✅ hidden (preserved, never painted); text that is hidden under a mark that isn't takes an empty line (markShown)
├─ w:specVanish ........................... ❌
├─ w:color ................................ ✅ @w:val + @w:themeColor/@w:themeTint/@w:themeShade
├─ w:spacing (char tracking) .............. ✅ letterSpacingPx
├─ w:w (width scaling %) .................. ✅ widthScalePct
├─ w:kern (kerning threshold) ............. ✅ kerningMinPx, on in new documents; text without it isn't kerned and has no ligatures, as in Word (w14:ligatures isn't drawn)
├─ w:position (baseline shift) ............ ✅ positionPx
├─ w:sz ................................... ✅ fontSizePx
├─ w:szCs (complex-script size) ........... ⚠️ export emits (= w:sz); import ignores a divergent value
├─ w:highlight ............................ ✅ incl. explicit "none" clear (#155)
├─ w:shd (character shading) .............. ✅ as a highlight in that colour; the highlight of a style is written as shading
├─ w:u (underline) ........................ ✅ @w:val style + @w:color + @w:themeColor
├─ w:em (emphasis mark) ................... ✅ emphasisMark
├─ w:bdr (run border) ..................... ✅ runBorder (reuses CellBorder)
├─ w:rFonts .............................. ✅ @w:ascii/@w:hAnsi/@w:cs/@w:eastAsia + *Theme
├─ w:vertAlign (super/sub) ................ ✅ verticalAlign
├─ w:rtl .................................. ✅ rtl (explicit w:rtl="0" kept)
├─ w:lang (@val/@eastAsia/@bidi) .......... ✅ CharStyle.lang (run + style + docDefaults; #168)
├─ w:effect (text animation) .............. ❌  (legacy blink/shimmer)
├─ w:fitText .............................. 🔷 fitTextPx
├─ w:eastAsianLayout (combine/vert) ....... ❌
└─ w:oMath (inline equation) .............. ✅ CharStyle.equation (MathML)
```

### `w:r` run content (decoded in `documentParser.ts`)

```
w:r
├─ w:t (text) ............................. ✅
├─ w:tab .................................. ✅ laid out at w:tabs stops
├─ w:br (@w:type) ......................... ✅ page/column → break; line break → "\v" in the text; @w:clear dropped. A page break that nothing follows in its paragraph ends the page before (pageBreakOnly), and is written as w:br again
├─ w:cr ................................... ✅ line break, written as w:br
├─ w:sym (symbol glyph) ................... ✅ symbol {font,char}; font set so it paints
├─ w:drawing (inline/anchor image) ........ ✅ see Drawing section; w:pPr/w:spacing of its paragraph ↔ spacing of the block
├─ w:fldChar / w:instrText ................ ✅ complex fields — see Fields
├─ w:footnoteReference .................... ✅ footnoteRef; w:customMarkFollows → noteMark (the rest of the run is the mark, up to a page break or another note). Written once for each note
├─ w:endnoteReference ..................... ✅ endnoteRef
├─ w:noBreakHyphen ........................ ⚠️ treated as a normal hyphen
├─ w:softHyphen ........................... ⚠️ dropped (invisible)
├─ w:ptab (absolute-position tab) ......... ❌
├─ w:ruby (phonetic guide) ................ ⚠️ in brackets behind its text, with a warning
├─ w:object (OLE) ......................... 📦 in its line; ActiveX (w:control) ❌ with a warning
└─ w:pict (legacy VML) ..................... ✅ picture (v:imagedata) + drawn shape/text box → ShapeBlock (import-only; #218)
```

Line breaks differ from Word in two ways. In justified text Word stretches the line before one, unless the file has
`w:doNotExpandShiftReturn`; here it stays as it is, always. And a cross-reference to a heading with one has a space there,
until Word updates the field: then it has the break. Tables of contents have a space in both.

---

## `w:p` → `w:pPr` (paragraph properties)

```
w:pPr
├─ w:pStyle ............................... ✅ namedStyle (via style cascade)
├─ w:keepNext ............................. ✅ keepWithNext
├─ w:keepLines ............................ ✅ keepLinesTogether
├─ w:pageBreakBefore ...................... ✅ pageBreakBefore, also of a style; `w:val="0"` where the paragraph has none although its style has
├─ w:widowControl ......................... ✅ widowControl (honored by pagination)
├─ w:suppressLineNumbers .................. 🔷 suppressLineNumbers
├─ w:suppressAutoHyphens .................. 🔷 suppressAutoHyphens (#161)
├─ w:kinsoku .............................. 🔷 kinsoku (#161)
├─ w:overflowPunct ........................ 🔷 overflowPunct (#161)
├─ w:snapToGrid ........................... 🔷 snapToGrid (inter-line; #161)
├─ w:wordWrap ............................. 🔷 wordWrap (#167)
├─ w:topLinePunct ......................... 🔷 topLinePunct (#167)
├─ w:autoSpaceDE .......................... 🔷 autoSpaceDE (#167)
├─ w:autoSpaceDN .......................... 🔷 autoSpaceDN (#167)
├─ w:mirrorIndents ........................ 🔷 mirrorIndents
├─ w:adjustRightInd ....................... 🔷 adjustRightInd
├─ w:contextualSpacing .................... ✅ contextualSpacing
├─ w:numPr (w:numId + w:ilvl) ............. ✅ list; numId=0 = explicit clear (#152)
├─ w:pBdr (all edges + between) ........... ✅ borders with w:space, one box for neighbours that have the same; empty w:pBdr = explicit clear (#153)
├─ w:shd (paragraph shading) .............. ✅ shading; empty w:shd = explicit clear (#147)
├─ w:tabs ................................. ✅ pos/val/leader; "clear" kept (#154); "bar" skipped ⚠️
├─ w:spacing ............................. ✅ before/after/line/lineRule + before/afterAutospacing (#160), "0" too; between two paragraphs the larger counts
├─ w:ind ................................. ✅ left/right/firstLine/hanging (+ start/end)
├─ w:jc (alignment) ....................... ✅ incl. start/end/both/distribute aliases
├─ w:textAlignment (vertical in line) ..... ⚠️ textAlignment (kept; sizes that differ in a line stay on one baseline)
├─ w:outlineLvl ........................... ✅ outlineLevel (drives TOC/heading detection)
├─ w:bidi (RTL paragraph) ................. ✅ direction (explicit w:bidi="0" kept)
├─ w:sectPr (section on paragraph) ........ ✅ see Sections
├─ w:rPr (paragraph-mark run props) ....... ✅ markRunProps
├─ w:framePr (text frame) ................. 📦
├─ w:textboxTightWrap ..................... 📦
├─ w:cnfStyle (conditional table fmt) ..... 📦
├─ w:divId (HTML div) ..................... ❌
└─ w:suppressOverlap ...................... 📦
```

`w:p` attributes: `@w14:paraId` / `@w14:textId` (Word's persistent paragraph ids) are
preserved verbatim → `Paragraph.paraId`/`.textId` and re-emitted (export de-dups so a
copy/paste clone never repeats an id; new paragraphs emit none). `@w:rsidR`/`@w:rsidP`/…
(revision-save ids) are dropped 🚫.

---

## Tables — `w:tbl`

Decoded in `documentParser.ts` (`parseTable`/`parseCell`/`parseRowProps`).

```
w:tbl
├─ w:tblGrid/w:gridCol @w:w ............... ✅ colFractions, and 📦 as read
├─ w:tblPr
│  ├─ w:tblStyle ......................... ✅
│  ├─ w:tblLook (first/last row/col, bands) ✅
│  ├─ w:tblBorders ....................... ⚠️ @val/@sz/@color per edge; @space/@themeColor dropped
│  ├─ w:shd .............................. ✅
│  ├─ w:tblCellMar ....................... ✅ (top/right/bottom/left/start/end @w:w), also of the table style; "Normal Table" has Word's own
│  ├─ w:tblLayout (@w:type) .............. ✅ none, and no width: autofit
│  ├─ w:tblW (@w:type dxa/pct, @w:w) ..... ✅ also wider than the text; none with fixed columns: that of the grid
│  ├─ w:jc (table alignment) ............. ✅
│  ├─ w:tblInd (dxa) ..................... ✅ also of the table style; below compatibility mode 15 the indent of the text
│  ├─ w:bidiVisual ....................... ✅
│  ├─ w:tblOverlap ....................... ✅
│  ├─ w:tblCaption ....................... ✅
│  ├─ w:tblDescription ................... ✅
│  ├─ w:tblCellSpacing ................... 📦
│  ├─ w:tblStyleRow/ColBandSize .......... ❌ at instance level (✅ on table *styles*)
│  ├─ w:tblpPr (floating position) ....... 📦
│  └─ w:tblHeader (on tblPr) ............. ❌
├─ w:tr → w:tblPrEx (unlike its table) ... ✅ lines and padding, in its cells; the rest 📦
├─ w:tr → w:trPr
│  ├─ w:trHeight (@val + @hRule) ......... ✅ (auto dropped)
│  ├─ w:cantSplit ....................... ✅
│  ├─ w:tblHeader ....................... ✅
│  ├─ w:jc (row alignment) .............. 📦
│  ├─ w:tblCellSpacing .................. 📦
│  └─ w:cnfStyle ........................ ❌
└─ w:tc → w:tcPr
   ├─ w:gridSpan ........................ ✅ colSpan
   ├─ w:vMerge .......................... ✅ rowSpan
   ├─ w:tcBorders ....................... ⚠️ (as w:tblBorders — @space/@themeColor dropped)
   ├─ w:shd ............................. ✅
   ├─ w:tcMar ........................... ✅
   ├─ w:tcW (dxa/pct) ................... ✅ with fixed columns before the grid; with autofit what the cell wants, its longest word at least, and in percent its share of the table
   ├─ w:vAlign (center/bottom) .......... ✅ (top = default)
   ├─ w:textDirection ................... ✅
   ├─ w:noWrap .......................... ✅
   ├─ w:tcFitText ....................... ✅
   ├─ w:hideMark ........................ ✅
   └─ w:cnfStyle ........................ ❌
```

---

## Sections — `w:sectPr`

Decoded in `documentParser.ts` (`parseSection`) and `props.ts` (mid-document breaks on `w:pPr/w:sectPr`).

```
w:sectPr
├─ w:pgSz (@w:w/@w:h) .................... ✅  (@w:orient dropped)
├─ w:pgMar (t/r/b/l/header/footer) ...... ✅  (@w:gutter dropped)
├─ w:headerReference / w:footerReference . ✅ default/first/even (first via titlePg, even via settings); written for every section, read from the last one
├─ w:titlePg ............................ ✅
├─ w:cols (@num/@space/@sep + per-col) ... ✅
├─ w:pgBorders (offsetFrom + 4 edges) .... ⚠️ @val/@sz/@space/@color; @themeColor/@frame/@display dropped
├─ w:pgNumType .......................... ✅ @start, @fmt decimal/roman/letters (other formats and @chapStyle/@chapSep 📦)
├─ w:lnNumType (countBy/start/dist/restart) ✅
├─ w:type (section break kind) .......... ✅ continuous/nextPage/evenPage/oddPage; 📦 nextColumn (laid out as nextPage)
├─ w:vAlign (vertical page alignment) .... 📦
├─ w:docGrid ............................ 📦
├─ w:paperSrc ........................... 📦
├─ w:formProt ........................... 📦
├─ w:textDirection (section) ............ 📦
├─ w:bidi (section) ..................... 📦
├─ w:rtlGutter .......................... 📦
└─ w:endnotePr / w:footnotePr ........... 📦
```

> **See also #162** (open): `w:sectPr` continuation inheritance across sections.

---

## Numbering — `numbering.xml`

Decoded in `numbering.ts`.

```
w:numbering
├─ w:abstractNum (@w:abstractNumId) ...... ✅
├─ w:num (@w:numId → abstractNumId) ...... ✅
│  └─ w:lvlOverride (+ w:startOverride) .. ✅
└─ w:lvl
   ├─ w:numFmt .......................... ✅
   ├─ w:lvlText ......................... ✅
   ├─ w:start ........................... ✅
   ├─ w:ilvl ............................ ✅
   ├─ w:pPr ............................. ⚠️ only w:ind (left/start/hanging/firstLine)
   ├─ w:rPr ............................. ✅ (via decodeRunProps)
   ├─ w:lvlJc ........................... 📦
   ├─ w:suff ............................ ✅ with "space" and "nothing" the text goes on right behind the number; kept as it was, no command changes it
   ├─ w:isLgl ........................... 📦
   ├─ w:lvlRestart ...................... 📦
   ├─ w:pStyle (level-linked style) ..... ✅ with w:numPr of the style: numbered headings
   └─ w:legacy .......................... 📦
w:numStyleLink / w:styleLink ............ ❌ (numStyleLink-only defs skipped)
```

---

## Styles — `styles.xml`

Decoded in `styles.ts`.

```
w:styles
├─ w:docDefaults (w:rPrDefault/w:pPrDefault) ✅
└─ w:style (@styleId, @type para/char/table/num)
   ├─ w:name .......................... ✅
   ├─ w:basedOn ....................... ✅ (chains resolved, cycle-guarded)
   ├─ w:rPr / w:pPr ................... ✅ text says only what differs from them (`export/docx/ownLook.ts`)
   ├─ w:default (@w:default) .......... ✅
   ├─ table: w:tblPr/w:tblBorders ..... ✅
   ├─ table: w:tblPr/w:shd ............ ✅
   ├─ table: w:tblStyleRow/ColBandSize  ✅
   ├─ w:tblStylePr (conditional bands)  ✅ @type + band rPr/pPr/tcBorders/tcShd (band trPr/tblPr dropped)
   ├─ w:next .......................... 📦
   ├─ w:link .......................... 📦
   ├─ w:uiPriority .................... 📦
   ├─ w:semiHidden / w:unhideWhenUsed . 📦
   ├─ w:qFormat ....................... 📦
   └─ w:aliases/@autoRedefine/@hidden/@locked/@rsid ❌
```

---

## Fields

Decoded in `documentParser.ts` (`handleFldChar`, `fldSimple`) + `@cw/shared` field parser.

```
Complex field (w:fldChar begin/separate/end + w:instrText) ✅
w:fldSimple (@w:instr) .................. ✅
Recognized as first-class field objects:
├─ PAGE / NUMPAGES ...................... ✅ (live {page}/{pages} tokens in headers/footers)
├─ DATE / TIME ......................... ✅
├─ IF .................................. ✅
├─ TOC ................................. ✅ (instruction + PAGEREF/HYPERLINK anchors → TOC entries; saved ones point only to `_Toc…` bookmarks, as Word deletes what they point to when it updates the table)
├─ MERGEFIELD .......................... ✅ (shown as «Name»; also within IF, filled in by the Mailings tab)
├─ SECTIONPAGES ........................ ✅ ({sectionpages} token in headers/footers)
├─ TOC \c (list of figures) ............. ✅ any number of them (`Document.tocs`) beside the table of contents
├─ REF / PAGEREF / NOTEREF .............. ✅ \h \r \n \p; follow the target; `_Toc…` anchors stay TOC entries
├─ SEQ (caption number) ................. ✅ \*, \s and \r; numbered at layout. Others (\h, …) import as text
│                                            Between it and STYLEREF \s any separator ("2-1", "2.1"), which is plain text
├─ STYLEREF ............................. ✅ \l \n \r \w \p \s; any style, also a heading's name in another language;
│                                            in a header or footer each page's own. With \t it keeps its last result
├─ HYPERLINK "address" [\l "place"] .... ✅ a link in the body and in notes, saved as w:hyperlink (its tip, \o, is lost); in a header
│                                            or footer it is kept as a field
└─ HYPERLINK \l ........................ ✅ (anchor extraction; the "#name" in-document link the hyperlink UI writes)
Fields that are only kept (isCustomFieldInstruction), wherever they stand:
├─ ADDIN (Zotero, Mendeley, EndNote) .... 📦 on exactly the text they held, with `w:fldData` and nested fields;
│                                            one of several paragraphs (a bibliography) with where it begins and ends
├─ LINK, INCLUDETEXT, DATABASE .......... 📦 likewise, also around tables. INCLUDEPICTURE too, if its picture is on
│                                            the computer; from elsewhere only the picture stays. DDE and DDEAUTO are
│                                            saved as what they show, with a warning (`field-as-text`)
└─ the host's own (`resolveField`) ...... 📦 likewise; "Update Field" replaces what they hold
Form fields of Word's older kind (`import/docx/formFields.ts`), wherever they stand. That a document is
protected for filling in forms stays in the file, but the editor doesn't enforce it:
├─ FORMCHECKBOX / FORMDROPDOWN .......... ✅ inline content controls that can be ticked and chosen from; saved as
│                                            the same field, its `w:ffData` kept but for what is ticked or chosen.
│                                            A list with text that is none of its entries is saved as text, with a
│                                            warning (`form-field-text`)
├─ FORMTEXT ............................. ✅ likewise, also over several paragraphs; empty, it shows Word's five blanks.
│                                            Type, format and greatest length are kept, and not enforced here
└─ in another field, or around a table .. ⚠️ what it shows, as text, with a warning (`form-fields`)
Other instructions (AUTHOR, FILENAME, DOCPROPERTY, LISTNUM, …):
   → stays a field with its last result, or without one if it had none (LISTNUM, EQ, SYMBOL, MACROBUTTON:
     Word works those out itself), and nothing is typed into it.  📦 Text, if it was locked in Word, its
     instruction has braces of its own (`MACROBUTTON None {Name}`), a part of its result is a tracked change
     or in a content control, or the result has several paragraphs (INDEX, TOA).  ⚠️ A PAGEREF is one too, but in our tables of contents only behind other
     text, such as the number of a chapter.
```

---

## Content controls — `w:sdt` (block + inline)

Decoded in `documentParser.ts` (`parseSdtPr`); nesting via `sdtPath`.

```
w:sdtPr
├─ w:alias ............................. ✅
├─ w:tag ............................... ✅
├─ w:text (→ plainText) ................ ✅
├─ w:dropDownList / w:comboBox (+listItem) ✅
├─ w:date (+ w:dateFormat) ............. ✅
├─ w14:checkbox (+ w14:checked) ........ ✅
│   └─ w14:checkedState / w14:uncheckedState ✅ (glyph font + code point preserved)
├─ w:showingPlcHdr ..................... ✅
├─ w:lock (@w:val) ..................... ✅
├─ w:id ................................ ⚠️ fresh internal id minted (original not kept)
├─ w:placeholder (docPart ref) ......... ❌ (only the showingPlcHdr flag kept)
├─ w:dataBinding ....................... 📦
├─ w:picture ........................... ❌ (treated as richText)
├─ w:group ............................. ❌ (unwrapped)
├─ w:citation / w:bibliography ......... ✅ see Sources and citations
└─ w:richText/docPartObj/equation ...... ❌ (default richText / unwrap)
```

One in the text that has nothing in it takes no room, as in Word, and is saved without content again: a hidden space holds its place
(`holdsEmptySdt`). A bookmark or a comment that begins or ends within one for plain text is put around all of it.

Word doesn't open a file in which one for plain text, a choice, a date or a box to tick, or one with a `w:dataBinding`, has
more than one paragraph, another control, a picture, a note, a comment or a bookmark around some of its text in it, nor (but
for boxes) a link, a field, an equation or a symbol. Such a control is written as rich text without its binding, with a warning (`control-as-rich-text`). Long tags and names, controls in one another and repeated
ids don't matter to it.

---

## Sources and citations

Read in `import/docx/sources.ts` and `documentParser.ts`, written in `export/docx/sourcesXml.ts` and `documentXml.ts`.

```
customXml/item*.xml, b:Sources
├─ @SelectedStyle/@StyleName/@Version .. ✅ → citationSettings; as they were until another style is chosen
├─ b:Source ............................ ✅ → Document.sources, by b:Tag; b:Guid kept
│   ├─ b:SourceType .................... ✅ Word's types without one of ours (film, interview, art…) are "other"
│   ├─ b:Author, b:Editor, b:Translator  ✅ people and b:Corporate; other roles 📦
│   └─ fields we don't show ............ 📦 with their source
└─ a second or an empty b:Sources ...... 📦
CITATION tag \p \v \n \y \t \f \s \m \l  ✅ one citation; in text, notes, headers and footers, in w:sdt or not
BIBLIOGRAPHY ........................... ✅ the list, worked out by us; without b:Sources it stays text. Word lists uncited sources too when it updates the field
```

- The part is written once: it is taken out of what is carried as custom XML.
- A numbered list by the alphabet (`citationSettings.order`) is said by the document variable `WordCanvas.SourceOrder`, which
  Word keeps. Word has no such list, so the fields are locked, see below.
- CITATION and BIBLIOGRAPHY are locked (`w:fldLock="true"` on the `begin` mark) where Word can't make the same: in ДСТУ always, in the
  other numbered styles when they go by the alphabet. Unlocked, Word puts (Smith, 2018) in the place of [6] and takes the numbers off the list as
  soon as it updates its fields (F9, or a new citation). Locked, both stay as they were saved, also when another citation is added or
  another style is chosen in Word. Seen in real Word. A citation added there isn't locked and shows as Word writes it, (Зима, 2019), until the file is opened
  here. Ctrl+Shift+F11 unlocks the selected fields. All other styles stay open.
- The document variable `WordCanvas.Sources` says `locked` if the locks are ours: they go when another style is chosen, here or in Word. Without it
  a lock is somebody's, and is kept (`FieldDef.locked`, and `locked` in the data of the list). A server up to 0.5 drops that mark.
- The same variable says `uk` if pages in ДСТУ are "с. 12". Word marks text that says nothing of its language with its own, and without this an
  English mark would turn them into "p. 12".
- Word has no Vancouver and no ДСТУ. Its ISO 690 (numerical) and GOST styles stand in, under our style's name, so the
  file comes back with the right one. For Vancouver, Word shows its own style once its fields are updated; for ДСТУ they are locked.
- Word knows APA 6 and MLA 7, so there an update also changes a few details ("Reed, Voss, & Lind" for "Reed et al.").
- Word lists every source of the document when it updates the list. Ours has only the cited ones unless told otherwise;
  the control's tag (`cited-only`) says so for the way back.
- A document stored by a version that only carried Word's list keeps it as a part. It is read when the document is saved
  as `.docx` with sources or a style of its own, not when it is opened, so until then its sources can't be cited.
- Word has one field for an ISBN and a number. If a source has both, the ISBN is written and the number is lost.
- Leaving out the author is written with `\n \t`: with `\n` alone Word puts the title in its place.

---

## Drawing / images

Decoded in `documentParser.ts` (`parseDrawing`, `parseVmlPict`).

```
w:drawing → wp:inline / wp:anchor → a:blip @r:embed ✅
├─ a:blip @r:link (linked / "Link to File") ✅ (external URL → ImageBlock.externalSrc; export re-emits r:link + TargetMode="External"; local file: paths skipped)
├─ wp:extent (@cx/@cy) ................. ✅
├─ wp:effectExtent (@t/@b) ............. ✅ inline: room in the line (spacing.effectAbovePx/effectBelowPx); @l/@r dropped
├─ pic:spPr a:xfrm @rot (rotation) ..... ✅ ImageBlock.rotation (degrees ↔ 60000ths; paint-only, rotates the bitmap about center) (#236)
├─ a:srcRect (crop l/t/r/b) ............ ✅
├─ wrap: square/tight/through → square . ✅
├─ wrap: none (floating) + positionH/V . ✅ (@relativeFrom, align/posOffset, behindDoc, decorative)
│   └─ wp14 pct position (pctPosH/VOffset) ⚠️ percentage dropped; mc:Fallback wp:posOffset recovered (#188)
├─ wp14:anchorId / wp14:editId (drawing id) ✅ ImageBlock.drawingId (preserved verbatim; export de-dups) (#188)
├─ wp14 relative size (sizeRelH/V, pctWidth/Height) ❌ (absolute wp:extent kept)
├─ wrap: topAndBottom / overlapping ..... ⚠️ demoted to inline flow (warning)
├─ mc:AlternateContent (Choice/Fallback) ✅ (run-level: Choice preferred; inside positionH/V: Fallback recovered)
└─ VML w:pict → v:shape/v:imagedata @r:id ✅ picture + drawn shape/text box (see VML shapes below)
w:object (OLE) .......................... 📦 a labelled box (warning); linked or too large: its picture
Charts (c:chart) ........................ 📦
Watermark (VML in the headers) .......... ✅ text + picture → `Document.watermark`, one for the document
VML drawing canvas / grouped / WordArt .. 🚫 skipped (pict-skipped warning)
```

### Drawing shapes (DrawingML wps:wsp) — issue #206

Preset drawing shapes round-trip as bare DrawingML (no VML / `mc:AlternateContent`).
Decoded in `documentParser.ts` (`parseShapeWsp`), emitted by `shapeParagraphXml`.

```
w:drawing → wp:inline / wp:anchor → a:graphicData @uri=…/wordprocessingShape → wps:wsp ✅ ShapeBlock
├─ wps:spPr / a:prstGeom @prst .......... ✅ rect/roundRect/ellipse/triangle/diamond/right|leftArrow/line/pentagon/hexagon/star5/parallelogram/trapezoid/up|downArrow; other presets → rect + warning
├─ a:custGeom / a:pathLst / a:path ...... ✅ freeform geometry → geometry.custom (moveTo/lnTo/cubicBezTo/close; normalized 0–1 path); arc/quadBez/extra sub-paths → custom-path-simplified warning (Part 7, #220)
├─ wp:extent (@cx/@cy) → widthPx/heightPx ✅
├─ a:solidFill / a:noFill (shape fill) .. ✅ hex color / explicit none (absent = default)
├─ a:gradFill (shape fill) .............. 🔷 drawn in the color between its stops, written back as a gradient
├─ a:ln (@w + a:solidFill / a:noFill) ... ✅ solid outline (point width) / explicit none
│   └─ a:prstDash (@val) ................ ✅ solid/dash/dot/dashDot/lgDash
├─ wp14:anchorId / wp14:editId .......... ✅ ShapeBlock.drawingId (preserved verbatim; export de-dups)
├─ a:avLst / a:gd (adjust handles) ...... ✅ raw guide values (name → `val N`) round-trip via geometry.adjust and are drawn (not those of star and pentagon). Saved are all handles of the preset in order, or none, as Word opens nothing else; a formula gives way to the usual value
├─ a:xfrm @rot (rotation) ............... ✅ ShapeBlock.rotation (degrees ↔ 60000ths)
├─ wps:txbx / w:txbxContent (text body) . ✅ ShapeBlock.text — paragraph flow, editable caret-in-box + round-trip (Part 6 / #219)
├─ wp:anchor + wp:wrapSquare (float) .... ✅ ShapeBlock.wrap="square" — text flows beside; center floats mid-column with text on both sides (Part 4, #217; center #232)
├─ wp:anchor + wp:wrapNone (behind/front) ✅ ShapeBlock.anchor {behind, offsetX/Y, relFromH/V, z} (Part 4)
└─ @relativeHeight / @behindDoc (z-order) ✅ shared z-space with images; bring-to-front / send-to-back

Grouped shapes (issue #221, Part 8):
a:graphicData @uri=…/wordprocessingGroup → wpg:wgp ✅ ShapeBlock.group (a shape that draws its children)
├─ wpg:grpSpPr / a:xfrm a:off/a:ext ..... ✅ the group box (widthPx/heightPx) — one selectable/resizable object
├─ a:chOff / a:chExt (child coord space) . ✅ ShapeGroup.childOffset/childExtent — children map through it (resize scales members)
├─ wps:wsp (member shapes) .............. ✅ ShapeGroupChild {xPx, yPx, shape} — each with its own a:xfrm off/ext, geometry/fill/stroke/text
└─ wpg:grpSp (nested group) ............. ✅ recursive — a member may itself be a group
```

> **Drawing shapes are fully supported** (issue #206, Parts 1–9; fidelity #232): the
> preset gallery, freeform custom geometry, solid/no fill, outline colour/width/dash,
> rotation (geometry **and** text body rotate together), **editable** text boxes,
> square wrap at any alignment (a centered square shape floats mid-column with text
> wrapping on both sides), absolute behind/in-front float + z-order, and
> grouped/nested-group drawings are authorable from the editor surfaces (ribbon,
> floating toolbar, right-click), the JS `DocumentBuilder`, and the C# builder, and
> round-trip to `.docx` **losslessly**. See [SHAPES_PLAN.md](./SHAPES_PLAN.md) for the
> delivered plan.

### Legacy VML shapes (w:pict) — issue #218 (import-only)

Pre-DrawingML (Word 2003-era) documents draw shapes with `w:pict` → VML, not
`w:drawing` → `wps:wsp`. These are parsed **read-only** into the same `ShapeBlock`
model (`parseVmlShape` in `documentParser.ts`); there is **no VML writer** — a
VML-sourced shape **re-exports as modern DrawingML `wps`** (the intentional
VML→DrawingML normalization). Word wraps modern shapes in
`mc:AlternateContent` (a DrawingML `mc:Choice` + a VML `mc:Fallback`); the importer
prefers `mc:Choice`, so this path only fires for genuinely legacy content.

```
w:pict → …                                  (import-only → DrawingML on re-export)
├─ v:rect / v:oval / v:roundrect / v:line .. ✅ → preset rect/ellipse/roundRect/line
├─ v:shape @o:spt | @type="#_x0000_tNNN" ... ✅ MSO shape-type → preset (unknown → rect box)
├─ @style width/height (pt/px/in/cm/mm/pc) . ✅ → widthPx/heightPx; v:line box from @from/@to
├─ @fillcolor / filled ..................... ✅ hex / named / "#hex [idx]" → fill; off (f/false/0/no/off) → none
├─ @strokecolor / @strokeweight / stroked .. ✅ solid outline (pt); off → none; bare shape → default black 0.75pt border
├─ v:textbox → w:txbxContent ............... ✅ → ShapeBlock.text (paragraph flow, like the wps path)
├─ v:group / multiple shapes in one w:pict . ⚠️ flattened to the first shape (vml-group-flattened warning)
└─ absolute style position / w10:wrap ...... ✅ → read as the wp:anchor that Word writes for it now (`vmlAnchor`)
```

---

> SVG images can't be decoded by pdfkit for PDF/DOCX export yet — see **#116** (open).

---

## Math (OMML — `m:` namespace)

```
m:oMath (inline) ........................ ✅ CharStyle.equation (MathML AST)
m:oMathPara (display) ................... ✅ EquationBlock, wrapped in a w:p (#193); w:pPr/w:spacing of that ↔ EquationBlock.spacing. Beside text, a tab, a list number, or in an inline control or link it is inline, as in Word
m:eqArr (& and #) ....................... ✅ MathMatrix.equations: "aligned" | "numbered" (the equation in the middle, its number at the margin)
m:oMathParaPr/m:jc (alignment) .......... ✅ EquationBlock.align
m:func .................................. ✅ U+2061 between the name and what it is applied to
m:nary/m:naryPr/m:limLoc ................ ✅ MathNary.around, where the limits aren't in the usual place
size of an equation ..................... ✅ EquationBlock.scale (display), fontSizePx (inline) ↔ w:sz of every m:r and m:ctrlPr; none = that of the paragraph's style, as in Word
```

---

## Notes — `footnotes.xml` / `endnotes.xml`

```
w:footnote / w:endnote bodies ........... ✅ (separator/continuation pseudo-notes skipped)
w:footnoteReference / w:endnoteReference . ✅ (id markers); raised unless its style or w:vertAlign says otherwise
w:footnoteRef / w:endnoteRef ............ ✅ number painted by engine (marker skipped by design); text before it in its paragraph → noteMark on that text, written before it again. Never inside a control that holds only text: behind it, or the control is written as rich text
Tables inside notes ..................... ❌ (paragraphs only, warning)
w:footnotePr / w:endnotePr (numFmt/start/restart/pos) 📦 shown as 1, 2, 3; a new file says so for endnotes, which Word counts i, ii, iii otherwise
```

---

## Bookmarks / comments / revisions

```
w:bookmarkStart / w:bookmarkEnd ......... ✅ block + inline (offsets); _GoBack/_Toc filtered
w:ins / w:del (text, line break) ........ ✅ suggestions with author and date, both ways ¹
w:ins / w:del (paragraph mark) .......... ✅ structural suggestions ¹
w:ins / w:del (table row, whole table) .. ✅ structural suggestions ¹ (accepting a deleted row in Word also drops the text of a merged cell that begins in it; here it stays)
w:rPrChange (run formatting) ............ ✅ format suggestions ¹
w:moveFrom / w:moveTo ................... ⚠️ a deletion and an insertion; the link between them is lost ¹ (written by Compare)
w:comment* / w:commentRange* ............ ✅ threads with replies and resolved state, both ways ¹
w16du:dateUtc / w16cex:dateUtc .......... ✅ when changes and comments were made, in UTC; without it w:date is read as UTC
w:pPrChange (paragraph formatting) ...... ✅ structural suggestions, both ways ¹ (accepted in a row that came or went)
w:tblPrChange / w:sectPrChange … ........ ⚠️ accepted, with a warning
w:cellIns / w:cellDel / w:cellMerge ..... ⚠️ accepted, with a warning
w:smartTag .............................. ⚠️ unwrapped
w:proofErr .............................. ⚠️ ignored
```

---

## Settings & other parts

```
settings.xml
├─ w:evenAndOddHeaders ................... ✅
├─ w:defaultTabStop .................... ✅ (non-default only)
├─ w:compat/w:compatSetting ............ ✅ (round-tripped verbatim)
├─ w:compat/w:doNotUseHTMLParagraphAutoSpacing ✅ sumParagraphSpacing (space after and before added up)
├─ w:compat/w:splitPgBreakAndParaMark .. ⚠️ heeded on import below compatibilityMode 15, as in Word; the page break is then written as w:pageBreakBefore
├─ w15:docId / w14:docId ............... ✅ (document identity: a GUID, or 8 hex digits; one of another form is left out)
├─ w:zoom/w:documentProtection/hyphenation/w:docVars/w:themeFontLang … 📦
│  └─ w:docVar WordCanvas.WordGoal ...... ✅ (the goal for the word count; Word keeps it)
└─ w:proofState/w:trackRevisions/w:mailMerge … ❌
w:document/w:background @w:color ........ ✅ page fill (VML/gradient/image fill dropped)
theme1.xml (font/color scheme) .......... ✅ resolved, and 📦
Glossary (word/glossary/*) .............. ❌
Custom XML (customXml/*, w:dataBinding) . 📦 (b:Sources ✅)
docProps/core|app|custom.xml (metadata) . 📦
word/webextensions/* (panes of add-ins) .. 📦 Mendeley Cite keeps its settings there
webSettings.xml / fontTable.xml ......... 📦 (not with embedded fonts)
```

---

## Cross-cutting notes

- **Borders** (`borders.ts`) decode only `@w:val`, `@w:sz`, `@w:color` per edge — `@w:space` and
  `@w:themeColor` are dropped for table/cell/paragraph/run borders (page borders additionally read
  `@w:space`). Line styles collapse to single/double/dashed/dotted (thick/wave/3-D → plain single).
- **Shading** (`decodeShdFill`) reads `@w:fill` (+ `@w:val`/`@w:color` for pattern approximation);
  other pattern types are approximated by color or cleared.
- ¹ **Tracked changes and comments** go through an adapter around the importer and the writer
  (`frontend/src/review/ooxml`), in the body, headers, footers, notes and text boxes. In headers of earlier sections,
  tables within tables (but for changes of text) and text boxes in tables or groups changes are accepted, with a warning,
  as nothing can be edited there. Images inside a tracked change are accepted too: added ones stay, removed ones go
  (but not those in a removed table row, which come back with it). On the way out, changes in paragraphs with content controls (other than form fields) and in
  generated tables of contents are left out, with a warning. `importDocx(file)` without `{ tracked: true }` accepts all
  changes and leaves comments out.
- **Intentionally out of scope**: showing or editing OLE objects (they are kept), and, never imported,
  the VML drawing canvas / grouped / WordArt shapes other than watermarks (legacy VML **preset shapes & text
  boxes** *are* imported read-only — issue #218), and the glossary document.
- **Page starts that differ from Word's**, seen in long reports and not solved yet:
  - A paragraph whose text is hidden but whose mark isn't takes an empty line in Word and no room here
    (`isHiddenLayoutSkip`). With a line for it, 10 pages instead of 17 started differently in one report, and 3 instead
    of 5 in another, but the reports grew from 85 pages to 87 (Word: 81) and from 42 to 43 (Word: 41).
  - Most of the other pages that start differently start inside a table. The reason isn't known, and should be found first.
- 📦 has limits: parts of more than 2 MB in all are dropped with a warning, and macros always.
- **Custom blocks** (`registerBlockType`, `CustomBlock`) have no native OOXML: `.docx` export is
  lossy by default — an empty placeholder `w:p` plus a `custom-block-dropped` warning; a registered
  type may supply `toOOXML(data)` to control its DOCX output. There is no import round-trip (a custom
  block never originates from a `.docx`). **PDF export DOES render them** — the block's `paint` is
  replayed through a Canvas2D→pdfkit vector shim, headlessly (only an unregistered type, or a
  `pdf: "raster"` block, still reserves space + warns `custom-block-not-rendered`).

---

## Actionable gaps (❌ that are modelable round-trip fidelity)

Same class as #161/#167 — candidates for future small PRs:

- Run complex-script pairs read on their own: `w:bCs`, `w:iCs`, divergent `w:szCs`.
- Border `@w:space` / `@w:themeColor`; theme colours, which are written as plain ones.
- Laying out what is only kept 📦: floating tables, the document grid, vertical alignment, drop caps, the gutter.

[FIDELITY.md](./FIDELITY.md) lists what files lose, most frequent first.

> This list is the working backlog; promote an item to a GitHub issue before taking it on.

