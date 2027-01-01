// All texts of the interface. The editor itself reads each table where it is needed, so that a dialog brings its own.
import { app } from "./app";
import { bars } from "./bars";
import { canvas } from "./canvas";
import { citationBar } from "./citationBar";
import { colours } from "./colours";
import { common } from "./common";
import { compare } from "./compare";
import { find } from "./find";
import { history } from "./history";
import { identity } from "./identity";
import { keys } from "./keys";
import { layoutMenus } from "./layoutMenus";
import { menus } from "./menus";
import { messages } from "./messages";
import { outdated } from "./outdated";
import { panels } from "./panels";
import { ribbon } from "./ribbon";
import { saving } from "./saving";
import { settings } from "./settings";
import { shapes } from "./shapes";
import { spoken } from "./spoken";
import { status } from "./status";
import { touch } from "./touch";
import { wordCount } from "./wordCount";

export const english = {
  ...app,
  ...bars,
  ...canvas,
  ...citationBar,
  ...colours,
  ...common,
  ...compare,
  ...find,
  ...history,
  ...identity,
  ...keys,
  ...layoutMenus,
  ...menus,
  ...messages,
  ...outdated,
  ...panels,
  ...ribbon,
  ...saving,
  ...settings,
  ...shapes,
  ...spoken,
  ...status,
  ...touch,
  ...wordCount,
} as const;

export type EditorTexts = typeof english;
export type TextKey = keyof EditorTexts;
