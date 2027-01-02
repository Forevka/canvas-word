import type { find as english } from "../en/find";
import type { Translation } from "../texts";

export const find = {
  "find.matchCount": "Кількість збігів",
  "find.noMatches": "Немає збігів",
  "find.matchCase": "Враховувати регістр",
  "find.matchWholeWordOnly": "Лише ціле слово",
  "find.previousKey": "Назад (Shift+Enter)",
  "find.nextKey": "Далі (Enter)",
  "find.replaceCurrent": "Замінити це місце",
  "find.all": "Усе",
  "find.replaceAll": "Замінити все",
  "find.closeKey": "Закрити (Esc)",
  "find.replaced": "(замінено: {n})",
} satisfies Translation<typeof english>;
