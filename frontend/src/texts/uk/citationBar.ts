import type { citationBar as english } from "../en/citationBar";
import type { Translation } from "../texts";

export const citationBar = {
  "citationBar.citation": "Посилання на джерело",
  "citationBar.listOfSources": "Список джерел",
  "citationBar.editTip": "Змінити сторінки, додати джерело або не показувати автора",
  "citationBar.openSource": "Відкрити джерело",
  "citationBar.openSourceTip": "Переглянути й виправити дані про це джерело",
  "citationBar.removeThisCitation": "Видалити це посилання",
  "citationBar.listOnlyCitedSources": "Лише процитовані",
  "citationBar.listAllSources": "Усі джерела",
  "citationBar.listCitedTip": "Не показувати джерела, на які немає посилань у тексті",
  "citationBar.listAllTip": "Показати й джерела, на які немає посилань у тексті",
  "citationBar.numberByTheAlphabet": "Нумерувати за алфавітом",
  "citationBar.byAlphabetTip": "Упорядкувати список за алфавітом; номери в тексті зміняться відповідно",
  "citationBar.numberAsCited": "Нумерувати за порядком посилань",
  "citationBar.asCitedTip": "Упорядкувати список так, як текст посилається на джерела",
  "citationBar.sources": "Джерела",
  "citationBar.openTheDocumentsSources": "Відкрити джерела документа",
  "citationBar.removeThisList": "Видалити цей список",
} satisfies Translation<typeof english>;
