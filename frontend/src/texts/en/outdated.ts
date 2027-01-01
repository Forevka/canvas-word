import { reader } from "../texts";
import { common } from "./common";

export const outdated = {
  "outdated.updateBeforeThePdfIsMade": "Update before the PDF is made?",
  "outdated.leaveAsItIs": "Leave as it is",
  "outdated.updateContents": "Update contents",
  "outdated.fromFile": "These contents came with the file and weren't the same as the headings there. “Everything” makes the list anew: its look may change, and lines that somebody changed by hand are lost.",
  "outdated.whatToUpdate": "“Everything” brings in headings and captions that are new or have changed. “Page numbers only” leaves the words as they are.",
  "outdated.everything": "Everything",
  "outdated.pageNumbersOnly": "Page numbers only",
} as const;

export const say = reader({ ...common, ...outdated });
