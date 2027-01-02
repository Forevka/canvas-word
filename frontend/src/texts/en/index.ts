// All texts of the interface. The editor itself reads each table where it is needed, so that a dialog brings its own.
import { app } from "./app";
import { bars } from "./bars";
import { canvas } from "./canvas";
import { citationBar } from "./citationBar";
import { colours } from "./colours";
import { common } from "./common";
import { compare } from "./compare";
import { controls } from "./controls";
import { dateDialog } from "./dateDialog";
import { equation } from "./equation";
import { fields } from "./fields";
import { fileNotes } from "./fileNotes";
import { find } from "./find";
import { font } from "./font";
import { history } from "./history";
import { identity } from "./identity";
import { keys } from "./keys";
import { languageDialog } from "./languageDialog";
import { layoutMenus } from "./layoutMenus";
import { mailMerge } from "./mailMerge";
import { menus } from "./menus";
import { messages } from "./messages";
import { organizePages } from "./organizePages";
import { outdated } from "./outdated";
import { pageLayout } from "./pageLayout";
import { panels } from "./panels";
import { paragraph } from "./paragraph";
import { references } from "./references";
import { ribbon } from "./ribbon";
import { saving } from "./saving";
import { settings } from "./settings";
import { shapes } from "./shapes";
import { shared } from "./shared";
import { sizePosition } from "./sizePosition";
import { sources } from "./sources";
import { spoken } from "./spoken";
import { status } from "./status";
import { styleEditor } from "./styleEditor";
import { styleManager } from "./styleManager";
import { styleNames } from "./styleNames";
import { symbols } from "./symbols";
import { tableDialog } from "./tableDialog";
import { tocDialog } from "./tocDialog";
import { touch } from "./touch";
import { watermark } from "./watermark";
import { wordCount } from "./wordCount";

export const english = {
  ...app,
  ...bars,
  ...canvas,
  ...citationBar,
  ...colours,
  ...common,
  ...compare,
  ...controls,
  ...dateDialog,
  ...equation,
  ...fields,
  ...fileNotes,
  ...find,
  ...font,
  ...history,
  ...identity,
  ...keys,
  ...languageDialog,
  ...layoutMenus,
  ...mailMerge,
  ...menus,
  ...messages,
  ...organizePages,
  ...outdated,
  ...pageLayout,
  ...panels,
  ...paragraph,
  ...references,
  ...ribbon,
  ...saving,
  ...settings,
  ...shapes,
  ...shared,
  ...sizePosition,
  ...sources,
  ...spoken,
  ...status,
  ...styleEditor,
  ...styleManager,
  ...styleNames,
  ...symbols,
  ...tableDialog,
  ...tocDialog,
  ...touch,
  ...watermark,
  ...wordCount,
} as const;

export type EditorTexts = typeof english;
export type TextKey = keyof EditorTexts;
