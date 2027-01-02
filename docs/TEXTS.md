# The texts of the interface

Everything people read in the editor belongs into tables in [`frontend/src/texts`](../frontend/src/texts): the ribbon, menus, dialogs, messages, tooltips, names
for screen readers, what is drawn on the canvas. English comes with the code, Ukrainian is a file of its own that is only loaded where it is chosen.
`texts.test.ts` fails if a text is written into the code. What `shared` says, such as "New row" for a suggestion, goes through `texts/inShared.ts`.
How somebody who embeds the editor chooses a language is in [EMBEDDING.md](EMBEDDING.md#the-language-of-the-interface).

## Adding or changing a text

```ts
import { say } from "../texts/en/saving"; // each part of the editor has a table, and "common" comes with each

button.textContent = say("common.close");
badge.textContent = say("saving.offlineWith", { n: pending });
```

1. Put it into a table in `texts/en`. Look first whether `common` has it. A dialog that is loaded later has a table of its own, so that its texts come
   with it.
2. Put it into the same table in `texts/uk`, with the words below. TypeScript and `texts.test.ts` say what is missing.
3. Run `npm run api:update` in `frontend/`: `types/texts.d.ts` lists all keys for those who translate.

- **Whole sentences.** No text is joined from pieces: word order and endings are different in every language. What is only known later gets a name:
  `"{name} has left"`. Two sentences may follow each other.
- **A number that counts something** makes the text an object with its plural forms, and is called `n`:
  `{ one: "{n} page", other: "{n} pages" }`. "One" is not exactly 1: Ukrainian has `one` (1, 21), `few` (2, 23), `many` (5, 11) and `other` (1,5).
  A text that doesn't show its number gets two keys instead, for one and for several.
- **Dates and numbers** go through `Intl` with `textLocale()`, or `formatNumber()`.
- **Not when the code is loaded.** The language isn't known then: `const LABEL = say(…)` outside of a function stays English. Keep the key, or a function.
- **What is written into the document isn't here.** "Figure" in a caption and the heading of the contents go by the language of the document.
- **A tool's name comes before a dash:** `"Font — effects, caps"`. On phones only what is in front of " — " is shown, in every language.
- **Ids don't change with the language.** Tabs, groups and buttons of the ribbon have theirs from the English text.
- Keys may be used by hosts that replace a text. Rename one only with a good reason, and say so in the changelog.

English for developers stays in the code: errors that are thrown, the console, the developer panel, the tools for agents.

## Another language

Copy `texts/uk`, translate, and add a line to `COMES_WITH_IT` and `LanguageId` in `texts/language.ts` and in `types/wordcanvas.d.ts`. Plural forms are
those that `Intl.PluralRules` names for the language. Look at every tab, dialog and panel afterwards, also at the size of a phone: words are longer
than in English.

## Ukrainian words

These are the words of Word and Google Docs in Ukrainian. All texts use them, so that one thing has one name. People are spoken to with "ви", buttons
are verbs in the infinitive ("Зберегти"), states are nouns or short forms ("Збереження…", "Збережено"). The apostrophe is ’, quotes are « ».

| English | Ukrainian | |
| --- | --- | --- |
| Home, Insert, Layout, References | Основне, Вставлення, Макет, Посилання | tabs |
| Mailings, Review, View, Developer | Розсилки, Рецензування, Вигляд, Розробник | tabs |
| Undo, Redo | Скасувати, Повернути | |
| Cancel, Apply, OK | Скасувати, Застосувати, OK | |
| Delete, Remove | Видалити | |
| Edit, Change | Змінити | |
| Find, Replace | Знайти, Замінити | |
| Settings, Properties, Options | Налаштування, Властивості, Параметри | |
| Font, size, colour | Шрифт, розмір, колір | |
| Bold, Italic, Underline, Strikethrough | Жирний, Курсив, Підкреслений, Закреслений | |
| Superscript, Subscript | Верхній індекс, Нижній індекс | |
| Highlight | Виділення кольором | |
| Style | Стиль | |
| Normal, Heading 1, Title, Subtitle | Звичайний, Заголовок 1, Назва, Підзаголовок | only on the screen; the file keeps the name |
| Paragraph | Абзац | |
| Heading | Заголовок | |
| Alignment, Justify | Вирівнювання, За шириною | |
| Indent, hanging indent, first line | Відступ, виступ, перший рядок | |
| Line spacing | Міжрядковий інтервал | |
| Bulleted, numbered, multilevel list | Маркований, нумерований, багаторівневий список | |
| Table, row, column, cell | Таблиця, рядок, стовпець, клітинка | |
| Borders, shading | Межі, заливка | |
| Page, section, page break | Сторінка, розділ, розрив сторінки | |
| Columns (of text) | Колонки | |
| Margins | Поля | |
| Portrait, landscape | Книжкова, альбомна | |
| Header, footer | Верхній колонтитул, нижній колонтитул | |
| Ruler, gridlines | Лінійка, сітка | |
| Zoom | Масштаб | |
| Picture | Зображення | "Рисунок" is the label of a caption |
| Shape | Фігура | |
| Equation | Формула | |
| Symbol | Символ | |
| Watermark | Водяний знак | |
| Link | Гіперпосилання | |
| Bookmark | Закладка | |
| Footnote, endnote | Виноска, кінцева виноска | |
| Table of contents | Зміст | |
| Caption | Підпис | of a figure or table |
| Cross-reference | Перехресне посилання | |
| Citation, source, bibliography | Посилання на джерело, джерело, список джерел | |
| Field | Поле | |
| Content control | Елемент керування | Word adds "вмістом"; too long for buttons |
| Mail merge, recipient | Злиття, одержувач | |
| Comment | Коментар | |
| Suggestion, tracked change | Пропозиція, виправлення | |
| Insertion, deletion, formatting | Вставлення, видалення, форматування | kinds of suggestions |
| New, deleted | Новий, видалений | goes with the gender of the thing |
| Anonymous, unknown author | Анонім, невідомий автор | on the screen; files and the server keep the English |
| Editing, Suggesting, Viewing | Редагування, Пропозиції, Перегляд | modes |
| Accept, reject | Прийняти, відхилити | |
| Resolve, reopen | Вирішити, відкрити знову | |
| Version history | Історія версій | |
| Compare | Порівняти | |
| Spelling | Правопис | |
| Word count | Кількість слів | |
| Share | Поділитися | |
| Template | Шаблон | |
| Untitled document | Документ без назви | |
| Upload, download | Завантажити файл, завантажити як … | the same verb: say which way where it isn't clear |
| Can read, comment, edit | Може читати, коментувати, редагувати | |
| Guest | Гість | behind a name: "(гість)" |
