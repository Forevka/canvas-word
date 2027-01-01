import type { identity as english } from "../en/identity";
import type { Translation } from "../texts";

export const identity = {
  "identity.whoAreYou": "Хто ви?",
  "identity.why": "Інші бачитимуть ваше ім’я біля вашого курсора та ваших змін.",
  "identity.firstName": "Ім’я",
  "identity.lastName": "Прізвище",
  "identity.continue": "Продовжити",
  "identity.anonymous": "Анонім",
} satisfies Translation<typeof english>;
