# How much of a Word file survives

Made by `FIDELITY=update npx vitest run src/fidelity` in `frontend/`. CI fails when a score drops.

Each file is opened and saved without a change. Then every element of the original is looked for in the result, with
its attributes. Revision ids, spelling marks and the like don't count. **On average 97.5 % is still there.**

| File | Survives |
|---|---:|
| report: headings, contents, headers, footnotes | 94.3 % |
| contract: numbered clauses | 98.4 % |
| tables: merged, floating, repeated headings | 95.3 % |
| brochure: columns, sections, page layout | 98.7 % |
| text: formatting of characters and paragraphs | 98.4 % |
| form: content controls, custom XML, properties | 99.1 % |
| figures: a chart and a picture | 98.4 % |

What is lost, most frequent first:

- `footer text` (10)
- `styles w:color` (7)
- `document w:gridCol` (3)
- `numbering w:rFonts` (1)
- `document w:tblLook` (1)
- `document w:tcW` (1)
- `numbering w:lvlText` (0.5)
- `document w:vMerge` (0.5)
- `document w:type` (0.5)
- `document w:rFonts` (0.5)
- `document w:bottom` (0.5)
- `document wp:docPr` (0.5)
- `document pic:cNvPr` (0.5)

This is strict in one way: something written differently counts as lost, even if it looks the same. And it says nothing
in another: how the pages look compared with Word. That needs Word, see [the open points](https://github.com/Forevka/canvas-word/issues/273).

The files are our own, written the way Word writes them (`frontend/src/fidelity/corpus.ts`), and what they showed has
been fixed. **Expect less from a file nobody has looked at.** To measure yours, which stay on your computer:

```bash
FIDELITY_FILES=/path/to/report.docx,/path/to/contract.docx npx vitest run src/fidelity
```
