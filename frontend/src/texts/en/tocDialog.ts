import { reader } from "../texts";
import { common } from "./common";

export const tocDialog = {
  "tocDialog.tableOfContentsFieldOptions": "Table of contents — field options",
  "tocDialog.buildFromHeadingLevels": "Build from heading levels (\\o)",
  "tocDialog.fromLevel": "From level",
  "tocDialog.toLevel": "To level",
  "tocDialog.levels": "Levels",
  "tocDialog.headingLevels": "Heading levels",
  "tocDialog.includeParagraphsWithADirectOutline": "Include paragraphs with a direct outline level (\\u)",
  "tocDialog.makeEntriesHyperlinksToTheirHeading": "Make entries hyperlinks to their heading (\\h)",
  "tocDialog.hideLeaderPageNumbersInWeb": "Hide leader & page numbers in web view (\\z)",
  "tocDialog.options": "Options",
  "tocDialog.tab": "tab (default)",
  "tocDialog.labelPageNumberSeparator": "Label / page-number separator",
  "tocDialog.labelPageNumberSeparator2": "Label / page-number separator (\\p)",
  "tocDialog.fieldInstruction": "Field instruction",
  "tocDialog.to": "to",
} as const;

export const say = reader({ ...common, ...tocDialog });
