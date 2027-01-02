import { reader } from "../texts";
import { common } from "./common";
import { find } from "./find";
import { messages } from "./messages";
import { panels } from "./panels";
import { ribbon } from "./ribbon";
import { settings } from "./settings";
import { shapes } from "./shapes";
import { status } from "./status";

// What the editor itself says, outside of its dialogs.
export const app = {
  "app.outdatedContents": "The table of contents is out of date: the document has changed since.",
  "app.outdatedList": "The list of figures or tables is out of date: the document has changed since.",
  "app.outdatedLists": "The lists of figures or tables are out of date: the document has changed since.",
  "app.outdatedContentsAndList": "The table of contents and the list of figures or tables are out of date: the document has changed since.",
  "app.outdatedContentsAndLists": "The table of contents and the lists of figures or tables are out of date: the document has changed since.",
  "app.outdatedContentsInPdf": "The table of contents is out of date in this document, and so in the PDF.",
  "app.outdatedListInPdf": "The list of figures or tables is out of date in this document, and so in the PDF.",
  "app.outdatedListsInPdf": "The lists of figures or tables are out of date in this document, and so in the PDF.",
  "app.outdatedContentsAndListInPdf": "The table of contents and the list of figures or tables are out of date in this document, and so in the PDF.",
  "app.outdatedContentsAndListsInPdf": "The table of contents and the lists of figures or tables are out of date in this document, and so in the PDF.",
  "app.newLinesAreSuggestions": "New lines in the contents are suggestions for now. They will be in the PDF once they are accepted.",
  "app.notAllUpdated": "Not everything in the contents could be updated.",
} as const;

// What editorApp.ts reads.
const all = { ...common, ...find, ...messages, ...panels, ...ribbon, ...settings, ...shapes, ...status, ...app };

export const say = reader(all);

/** A text with nothing to fill in. */
export type Label = { [K in keyof typeof all]: (typeof all)[K] extends string ? ((typeof all)[K] extends `${string}{${string}` ? never : K) : never }[keyof typeof all];
/** What ids are made from, as they are the same in every language. */
export const inEnglish = (label: Label): string => all[label];
