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
  "citationBar.numberByTheAlphabet": "Number by the alphabet",
  "citationBar.byAlphabetTip": "Sort the list by the alphabet; the numbers in the text follow",
  "citationBar.numberAsCited": "Number as cited",
  "citationBar.asCitedTip": "Sort the list in the order in which the text cites the sources",
  "citationBar.sources": "Sources",
  "citationBar.openTheDocumentsSources": "Open the document's sources",
  "citationBar.removeThisList": "Remove this list",
} as const;

export const say = reader({ ...common, ...citationBar });
