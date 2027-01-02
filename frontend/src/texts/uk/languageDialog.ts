import type { languageDialog as english } from "../en/languageDialog";
import type { Translation } from "../texts";

export const languageDialog = {
  "languageDialog.language": "Мова",
  "languageDialog.severalLanguages": "Кілька мов",
  "languageDialog.notSet": "Не вказано",
  "languageDialog.theSelectedTextIsIn": "Мова виділеного тексту",
  "languageDialog.thisParagraphIsIn": "Мова цього абзацу",
  "languageDialog.dontCheckItsSpelling": "Не перевіряти правопис",
} satisfies Translation<typeof english>;
