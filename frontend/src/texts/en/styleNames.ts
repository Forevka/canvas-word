// The styles that every Word file has. The document keeps their English names; people see them as Word shows them in their language.
import { reader } from "../texts";
import { common } from "./common";

export const styleNames = {
  "styleNames.normal": "Normal",
  "styleNames.title": "Title",
  "styleNames.subtitle": "Subtitle",
  "styleNames.heading {number}": "Heading {number}",
  "styleNames.quote": "Quote",
  "styleNames.intense quote": "Intense Quote",
  "styleNames.code": "Code",
  "styleNames.no spacing": "No Spacing",
  "styleNames.list paragraph": "List Paragraph",
  "styleNames.caption": "Caption",
  "styleNames.strong": "Strong",
  "styleNames.emphasis": "Emphasis",
  "styleNames.subtle emphasis": "Subtle Emphasis",
  "styleNames.intense emphasis": "Intense Emphasis",
  "styleNames.subtle reference": "Subtle Reference",
  "styleNames.intense reference": "Intense Reference",
  "styleNames.book title": "Book Title",
  "styleNames.header": "Header",
  "styleNames.footer": "Footer",
  "styleNames.footnote text": "Footnote Text",
  "styleNames.footnote reference": "Footnote Reference",
  "styleNames.endnote text": "Endnote Text",
  "styleNames.endnote reference": "Endnote Reference",
  "styleNames.hyperlink": "Hyperlink",
  "styleNames.toc {number}": "TOC {number}",
  "styleNames.toc heading": "TOC Heading",
  "styleNames.table of figures": "Table of Figures",
  "styleNames.bibliography": "Bibliography",
  "styleNames.body text": "Body Text",
  "styleNames.default paragraph font": "Default Paragraph Font",
  "styleNames.normal table": "Normal Table",
  "styleNames.table grid": "Table Grid",
  "styleNames.placeholder text": "Placeholder Text",
  "styleNames.annotation text": "Annotation Text",
} as const;

export const say = reader({ ...common, ...styleNames });
