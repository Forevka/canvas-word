// The interface in Ukrainian. Its words are in docs/TEXTS.md.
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
import type { EditorTexts } from "../en";
import type { Translation } from "../texts";

export const ukrainian: Translation<EditorTexts> = {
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
};
