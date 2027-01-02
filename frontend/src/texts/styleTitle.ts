// How a style is called on the screen. What is written into the document or a file is always its own name.
import { say, styleNames } from "./en/styleNames";

type Key = keyof typeof styleNames;

/** "Heading 1" in the language of the interface, if it is a style that Word has itself. All others are called as they are. */
export function styleTitle(name: string): string {
  const [, kind, number = ""] = /^(.*?)(?: (\d))?$/s.exec(name.toLowerCase())!;
  const key = `styleNames.${kind}${number && " {number}"}`;
  if (!Object.hasOwn(styleNames, key)) return name;
  const title = (say as (key: Key, values: { number: string }) => string)(key as Key, { number });
  // In English as the file has it: Word writes "heading 1".
  return title.toLowerCase() === name.toLowerCase() ? name : title;
}
