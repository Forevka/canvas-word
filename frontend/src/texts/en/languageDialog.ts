import { reader } from "../texts";
import { common } from "./common";

export const languageDialog = {
  "languageDialog.language": "Language",
  "languageDialog.severalLanguages": "Several languages",
  "languageDialog.notSet": "Not set",
  "languageDialog.theSelectedTextIsIn": "The selected text is in",
  "languageDialog.thisParagraphIsIn": "This paragraph is in",
  "languageDialog.dontCheckItsSpelling": "Don't check its spelling",
} as const;

export const say = reader({ ...common, ...languageDialog });
