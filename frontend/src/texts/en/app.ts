import { reader } from "../texts";
import { common } from "./common";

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

export const say = reader({ ...common, ...app });
