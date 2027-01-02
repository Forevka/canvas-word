import { reader } from "../texts";
import { common } from "./common";

export const styleManager = {
  "styleManager.paragraphStyles": "Paragraph styles",
  "styleManager.characterStyles": "Character styles",
  "styleManager.listStyles": "List styles",
  "styleManager.tableStyles": "Table styles",
  "styleManager.manageStyles": "Manage Styles",
  "styleManager.preview": "Preview",
  "styleManager.new": "New ▾",
  "styleManager.mergeDuplicates": "Merge duplicates",
  "styleManager.collapseStylesThatAreIdentical": "Collapse styles that are identical except for their name",
  "styleManager.sample": "Sample",
  "styleManager.normalText": "Normal text, ",
  "styleManager.styledSample": "styled sample",
  "styleManager.normalText2": ", normal text.",
  "styleManager.theQuickBrownFoxJumpsOver": "The quick brown fox jumps over the lazy dog. 0123456789",
  "styleManager.duplicate": "Duplicate",
  "styleManager.setAsDefault": "Set as default",
  "styleManager.noneYet": "None yet",
  "styleManager.mergeDuplicates2": "Merge duplicates ({count})",
  "styleManager.paragraphStyle": "Paragraph style",
  "styleManager.characterStyle": "Character style",
  "styleManager.listStyle": "List style",
  "styleManager.tableStyle": "Table style",
  "styleManager.modify": "Modify",
  "styleManager.default": "default",
  "styleManager.bullets": "bullets",
  "styleManager.numbers": "numbers",
  "styleManager.multilevel": "multilevel",
} as const;

export const say = reader({ ...common, ...styleManager });
