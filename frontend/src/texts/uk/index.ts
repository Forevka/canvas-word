// The interface in Ukrainian. Its words are in docs/TEXTS.md.
import { app } from "./app";
import { citationBar } from "./citationBar";
import { common } from "./common";
import { identity } from "./identity";
import { outdated } from "./outdated";
import { saving } from "./saving";
import type { EditorTexts } from "../en";
import type { Translation } from "../texts";

export const ukrainian: Translation<EditorTexts> = {
  ...app,
  ...citationBar,
  ...common,
  ...identity,
  ...outdated,
  ...saving,
};
