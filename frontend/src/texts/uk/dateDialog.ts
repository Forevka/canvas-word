import type { dateDialog as english } from "../en/dateDialog";
import type { Translation } from "../texts";

export const dateDialog = {
  "dateDialog.date": "Дата",
  "dateDialog.howTheDateIsWritten": "Як записати дату",
  "dateDialog.anUpdatingDateShowsTheDay": "Дата, що оновлюється, показує день, коли файл відкрито у Word. Тут клацніть її правою кнопкою й виберіть «Оновити поле».",
  "dateDialog.updateAutomatically": "Оновлювати автоматично",
} satisfies Translation<typeof english>;
