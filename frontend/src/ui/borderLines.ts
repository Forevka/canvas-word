import { say } from "../texts/en/common";

const NAMES = { single: "common.lineSingle", double: "common.lineDouble", dashed: "common.lineDashed", dotted: "common.lineDotted", thick: "common.lineThick" } as const;

/** What the kinds of lines of a border are called in a list to choose from. */
export function borderLineName(style: string, capital = false): string {
  const name = Object.hasOwn(NAMES, style) ? say(NAMES[style as keyof typeof NAMES]) : style;
  return capital ? name[0]!.toUpperCase() + name.slice(1) : name;
}
