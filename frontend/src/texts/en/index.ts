// All texts of the interface. The editor itself reads each table where it is needed, so that a dialog brings its own.
import { app } from "./app";
import { citationBar } from "./citationBar";
import { common } from "./common";
import { identity } from "./identity";
import { outdated } from "./outdated";
import { saving } from "./saving";

export const english = {
  ...app,
  ...citationBar,
  ...common,
  ...identity,
  ...outdated,
  ...saving,
} as const;

export type EditorTexts = typeof english;
export type TextKey = keyof EditorTexts;
