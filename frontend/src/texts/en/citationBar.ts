import { reader } from "../texts";
import { common } from "./common";

export const citationBar = {
  "citationBar.citation": "Citation",
  "citationBar.listOfSources": "List of sources",
  "citationBar.editTip": "Change the pages, add a source or leave out the author",
  "citationBar.openSource": "Open source",
  "citationBar.openSourceTip": "See and correct what is known of this source",
  "citationBar.removeThisCitation": "Remove this citation",
  "citationBar.listOnlyCitedSources": "List only cited sources",
  "citationBar.listAllSources": "List all sources",
  "citationBar.listCitedTip": "Leave out the sources that the text doesn't cite",
  "citationBar.listAllTip": "Also list the sources that the text doesn't cite",
  "citationBar.sources": "Sources",
  "citationBar.openTheDocumentsSources": "Open the document's sources",
  "citationBar.removeThisList": "Remove this list",
} as const;

export const say = reader({ ...common, ...citationBar });
