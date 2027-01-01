import type { outdated as english } from "../en/outdated";
import type { Translation } from "../texts";

export const outdated = {
  "outdated.updateBeforeThePdfIsMade": "Оновити перед створенням PDF?",
  "outdated.leaveAsItIs": "Залишити як є",
  "outdated.updateContents": "Оновити зміст",
  "outdated.fromFile": "Цей зміст був у файлі й не збігався з заголовками. «Усе» створює його заново: вигляд може змінитися, а рядки, які хтось змінив вручну, зникнуть.",
  "outdated.whatToUpdate": "«Усе» додає нові й змінені заголовки та підписи. «Лише номери сторінок» залишає слова як є.",
  "outdated.everything": "Усе",
  "outdated.pageNumbersOnly": "Лише номери сторінок",
} satisfies Translation<typeof english>;
