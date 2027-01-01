import type { status as english } from "../en/status";
import type { Translation } from "../texts";

export const status = {
  "status.pageOf": "Сторінка {page} з {pages}",
  "status.leftIndentDragToSet": "Відступ ліворуч — перетягніть, щоб змінити",
  "status.firstLineIndentDragToSet": "Відступ першого рядка — перетягніть, щоб змінити",
  "status.topMarginDragToSet": "Верхнє поле — перетягніть, щоб змінити",
  "status.bottomMarginDragToSet": "Нижнє поле — перетягніть, щоб змінити",
  "status.words": { one: "{count} слово", few: "{count} слова", many: "{count} слів", other: "{count} слова" },
  "status.wordsSelected": {
    one: "{selected} з {count} слова",
    few: "{selected} з {count} слів",
    many: "{selected} з {count} слів",
    other: "{selected} з {count} слова",
  },
  "status.wordsOfGoal": "Слів: {count} з {goal}",
  "status.goalTip": "Кількість слів: {percent}% від мети ({goal})",
} satisfies Translation<typeof english>;
