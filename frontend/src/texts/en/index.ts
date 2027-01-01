// All texts of the interface. The editor itself reads each table where it is needed, so that a dialog brings its own.
import { app } from "./app";
import { citationBar } from "./citationBar";
import { common } from "./common";
import { find } from "./find";
import { identity } from "./identity";
import { messages } from "./messages";
import { outdated } from "./outdated";
import { panels } from "./panels";
import { ribbon } from "./ribbon";
import { saving } from "./saving";
import { settings } from "./settings";
import { shapes } from "./shapes";
import { status } from "./status";

export const english = {
  ...app,
  ...citationBar,
  ...common,
  ...find,
  ...identity,
  ...messages,
  ...outdated,
  ...panels,
  ...ribbon,
  ...saving,
  ...settings,
  ...shapes,
  ...status,
} as const;

export type EditorTexts = typeof english;
export type TextKey = keyof EditorTexts;
