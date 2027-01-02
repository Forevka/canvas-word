import type { tocDialog as english } from "../en/tocDialog";
import type { Translation } from "../texts";

export const tocDialog = {
  "tocDialog.tableOfContentsFieldOptions": "Зміст — параметри поля",
  "tocDialog.buildFromHeadingLevels": "Будувати за рівнями заголовків (\\o)",
  "tocDialog.fromLevel": "Від рівня",
  "tocDialog.toLevel": "До рівня",
  "tocDialog.levels": "Рівні",
  "tocDialog.headingLevels": "Рівні заголовків",
  "tocDialog.includeParagraphsWithADirectOutline": "Додавати абзаци з власним рівнем структури (\\u)",
  "tocDialog.makeEntriesHyperlinksToTheirHeading": "Робити пункти гіперпосиланнями на заголовки (\\h)",
  "tocDialog.hideLeaderPageNumbersInWeb": "Ховати заповнення й номери сторінок у вебрежимі (\\z)",
  "tocDialog.options": "Параметри",
  "tocDialog.tab": "табуляція (типово)",
  "tocDialog.labelPageNumberSeparator": "Роздільник між текстом і номером сторінки",
  "tocDialog.labelPageNumberSeparator2": "Роздільник між текстом і номером сторінки (\\p)",
  "tocDialog.fieldInstruction": "Інструкція поля",
  "tocDialog.to": "–",
} satisfies Translation<typeof english>;
