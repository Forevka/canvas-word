import { reader } from "../texts";
import { common } from "./common";

export const dateDialog = {
  "dateDialog.date": "Date",
  "dateDialog.howTheDateIsWritten": "How the date is written",
  "dateDialog.anUpdatingDateShowsTheDay": "An updating date shows the day on which Word opens the file. Here, right-click it and choose Update Field.",
  "dateDialog.updateAutomatically": "Update automatically",
} as const;

export const say = reader({ ...common, ...dateDialog });
