import type { layoutMenus as english } from "../en/layoutMenus";
import type { Translation } from "../texts";

export const layoutMenus = {
  "layoutMenus.startANewSection": "Почати новий розділ",
  "layoutMenus.inTheHeader": "У верхньому колонтитулі",
  "layoutMenus.inTheFooter": "У нижньому колонтитулі",
  "layoutMenus.atTheCaret": "Біля курсора",
  "layoutMenus.selectedText": "Виділений текст",
  "layoutMenus.thisSection": "Цей розділ",
  "layoutMenus.wholeSection": "Увесь розділ",
  "layoutMenus.fromHereOn": "Звідси й далі",
  "layoutMenus.moreColumns": "Інші колонки…",
  "layoutMenus.behindTheTextOfEveryPage": "За текстом кожної сторінки",
  "layoutMenus.notAvailableOnThisServerYet": "На цьому сервері ще недоступно",
  "layoutMenus.customWatermark": "Власний водяний знак…",
  "layoutMenus.removeWatermark": "Видалити водяний знак",
  "layoutMenus.nextPage": "На наступній сторінці",
  "layoutMenus.continuous": "На тій самій сторінці (без розриву)",
  "layoutMenus.evenPage": "На наступній парній сторінці",
  "layoutMenus.oddPage": "На наступній непарній сторінці",
  "layoutMenus.one": "Одна",
  "layoutMenus.two": "Дві",
  "layoutMenus.three": "Три",
  "layoutMenus.left": "Ліва (вузька, широка)",
  "layoutMenus.right": "Права (широка, вузька)",
} satisfies Translation<typeof english>;
