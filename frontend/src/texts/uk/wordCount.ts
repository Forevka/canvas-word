import type { wordCount as english } from "../en/wordCount";
import type { Translation } from "../texts";

export const wordCount = {
  "wordCount.wordCount": "Кількість слів",
  "wordCount.selection": "Виділене",
  "wordCount.document": "Документ",
  "wordCount.countAlso": "Враховувати також",
  "wordCount.goal": "Мета",
  "wordCount.goalInWords": "Мета, слів",
  "wordCount.pages": "Сторінки",
  "wordCount.words": "Слова",
  "wordCount.charsNoSpaces": "Знаки (без пробілів)",
  "wordCount.chars": "Знаки (з пробілами)",
  "wordCount.paragraphs": "Абзаци",
  "wordCount.lines": "Рядки",
  "wordCount.notes": "Текстові поля та виноски",
  "wordCount.headersFooters": "Колонтитули",
  "wordCount.tables": "Таблиці",
  "wordCount.captions": "Підписи",
  "wordCount.bibliography": "Список джерел",
  "wordCount.goalUnit": "слів",
} satisfies Translation<typeof english>;
