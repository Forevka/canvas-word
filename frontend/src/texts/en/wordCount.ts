import { reader } from "../texts";
import { common } from "./common";

export const wordCount = {
  "wordCount.wordCount": "Word count",
  "wordCount.selection": "Selection",
  "wordCount.document": "Document",
  "wordCount.countAlso": "Count also",
  "wordCount.goal": "Goal",
  "wordCount.goalInWords": "Goal, in words",
  "wordCount.pages": "Pages",
  "wordCount.words": "Words",
  "wordCount.charsNoSpaces": "Characters (no spaces)",
  "wordCount.chars": "Characters (with spaces)",
  "wordCount.paragraphs": "Paragraphs",
  "wordCount.lines": "Lines",
  "wordCount.notes": "Text boxes, footnotes and endnotes",
  "wordCount.headersFooters": "Headers and footers",
  "wordCount.tables": "Tables",
  "wordCount.captions": "Captions",
  "wordCount.bibliography": "Bibliography",
  "wordCount.goalUnit": "words",
} as const;

export const say = reader({ ...common, ...wordCount });
