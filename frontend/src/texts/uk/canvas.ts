import type { canvas as english } from "../en/canvas";
import type { Translation } from "../texts";

export const canvas = {
  "canvas.rotate": "Обернути",
  "canvas.ctrlClickToGoThere": "Ctrl+клацання – перейти туди",
  "canvas.tabLeavesTheDocument": "Tab – вийти з документа",
  "canvas.selectedText": "Виділений текст",
  "canvas.nextPage": "Розрив розділу (наступна сторінка)",
  "canvas.continuous": "Розрив розділу (без розриву сторінки)",
  "canvas.evenPage": "Розрив розділу (парна сторінка)",
  "canvas.oddPage": "Розрив розділу (непарна сторінка)",
  "canvas.editBand": "✎ Змінити",
  "canvas.header": "Верхній колонтитул",
  "canvas.footer": "Нижній колонтитул",
  "canvas.unregisteredBlock": "Незареєстрований блок: {type}",
} satisfies Translation<typeof english>;
