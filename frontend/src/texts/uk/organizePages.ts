import type { organizePages as english } from "../en/organizePages";
import type { Translation } from "../texts";

export const organizePages = {
  "organizePages.organizePages": "Упорядкування сторінок",
  "organizePages.dragAPageToReorderOr": "Перетягніть сторінку, щоб змінити порядок, або перейдіть до неї та натисніть Ctrl+стрілку. Пов’язані сторінки (без розриву між ними) переміщуються разом. Двічі клацніть сторінку, щоб перейти до неї.",
  "organizePages.documentPages": "Сторінки документа",
  "organizePages.thisDocumentHasNoPagesTo": "У цьому документі немає сторінок, щоб їх упорядкувати.",
  "organizePages.pages": "Сторінки {first}–{last}",
  "organizePages.page": "Сторінка {page}",
  "organizePages.pageAlone": "Сторінка",
  "organizePages.useCtrlPlusArrowKeysTo": "{label}. Ctrl зі стрілками переміщує.",
  "organizePages.deleteThesePages": "Видалити ці сторінки",
  "organizePages.deleteThisPage": "Видалити цю сторінку",
  "organizePages.thesePagesHaveNoBreakBetween": "Між цими сторінками немає розриву, тому вони переміщуються разом.",
} satisfies Translation<typeof english>;
