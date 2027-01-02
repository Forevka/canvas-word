// The interface in Ukrainian. Its words are in docs/TEXTS.md.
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
import type { EditorTexts } from "../en";
import type { Translation } from "../texts";

export const ukrainian: Translation<EditorTexts> = {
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
};
