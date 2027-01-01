import type { app as english } from "../en/app";
import type { Translation } from "../texts";

export const app = {
  "app.outdatedContents": "Зміст застарів, бо документ змінився.",
  "app.outdatedList": "Список рисунків або таблиць застарів, бо документ змінився.",
  "app.outdatedLists": "Списки рисунків або таблиць застаріли, бо документ змінився.",
  "app.outdatedContentsAndList": "Зміст і список рисунків або таблиць застаріли, бо документ змінився.",
  "app.outdatedContentsAndLists": "Зміст і списки рисунків або таблиць застаріли, бо документ змінився.",
  "app.outdatedContentsInPdf": "Зміст застарів у цьому документі, тому й у PDF.",
  "app.outdatedListInPdf": "Список рисунків або таблиць застарів у цьому документі, тому й у PDF.",
  "app.outdatedListsInPdf": "Списки рисунків або таблиць застаріли у цьому документі, тому й у PDF.",
  "app.outdatedContentsAndListInPdf": "Зміст і список рисунків або таблиць застаріли у цьому документі, тому й у PDF.",
  "app.outdatedContentsAndListsInPdf": "Зміст і списки рисунків або таблиць застаріли у цьому документі, тому й у PDF.",
  "app.newLinesAreSuggestions": "Нові рядки змісту поки що є пропозиціями. Вони з’являться в PDF, коли їх приймуть.",
  "app.notAllUpdated": "Не все у змісті вдалося оновити.",
} satisfies Translation<typeof english>;
