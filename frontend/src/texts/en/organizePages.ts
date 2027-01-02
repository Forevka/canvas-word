import { reader } from "../texts";
import { common } from "./common";

export const organizePages = {
  "organizePages.organizePages": "Organize Pages",
  "organizePages.dragAPageToReorderOr": "Drag a page to reorder, or focus one and press Ctrl+Arrow keys to move it. Linked pages (no break between them) move together. Double-click a page to jump to it.",
  "organizePages.documentPages": "Document pages",
  "organizePages.thisDocumentHasNoPagesTo": "This document has no pages to organize.",
  "organizePages.pages": "Pages {first}–{last}",
  "organizePages.page": "Page {page}",
  "organizePages.pageAlone": "Page",
  "organizePages.useCtrlPlusArrowKeysTo": "{label}. Use Ctrl plus arrow keys to move it.",
  "organizePages.deleteThesePages": "Delete these pages",
  "organizePages.deleteThisPage": "Delete this page",
  "organizePages.thesePagesHaveNoBreakBetween": "These pages have no break between them, so they move together.",
} as const;

export const say = reader({ ...common, ...organizePages });
