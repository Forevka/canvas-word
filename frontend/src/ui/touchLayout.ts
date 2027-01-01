// Which of the three ways the tools are laid out for fingers, or none where a mouse is the main
// way to point.

export type TouchLayout = "phone" | "sideways" | "tablet";

/** By the editor's own width, as it may be in a narrow part of the page. */
export function touchLayoutFor(width: number, shortSideOfScreen: number): TouchLayout {
  if (width < 600) return "phone";
  return shortSideOfScreen < 500 ? "sideways" : "tablet";
}

export const isFingerFirst = (): boolean => typeof matchMedia === "function" && matchMedia("(pointer: coarse)").matches;
/** In somebody else's page the window doesn't say what the keyboard covers: there only the browser can bring a field into view. */
export const isFramed = (): boolean => window.parent !== window;
/** An iPhone moves the whole page for a field that gets the focus, and the bars with it. So we bring ours into view ourselves. */
export const isShownByUs = (): boolean => isFingerFirst() && !isFramed();
export const touchLayoutOf = (root: HTMLElement): TouchLayout => touchLayoutFor(root.getBoundingClientRect().width || innerWidth, Math.min(screen.width, screen.height));

/** How much of the editor's top and bottom can't be seen while the keyboard is open. */
export function unseen(root: { top: number; bottom: number }, seen: { top: number; bottom: number }): { top: number; bottom: number } {
  const [top, bottom] = [Math.max(0, seen.top - root.top), Math.max(0, root.bottom - seen.bottom)];
  // Not where hardly anything would be left of it: then it is scrolled away.
  return root.bottom - root.top - top - bottom < 80 ? { top: 0, bottom: 0 } : { top: Math.round(top), bottom: Math.round(bottom) };
}

/** Where a list goes that `from` opens: under it or over it, so that it stays in view. Where
 *  neither has room for more than a few rows, over `from` itself. */
export function placeForList(height: number, from: { top: number; bottom: number }, seen: { top: number; bottom: number }): { top: number; maxHeight: number } {
  const [over, under, all] = [from.top - seen.top - 9, seen.bottom - from.bottom - 9, seen.bottom - seen.top - 12];
  if (height <= under) return { top: from.bottom + 3, maxHeight: under };
  const most = Math.max(over, under);
  if (height > most && most < 160) return { top: Math.max(seen.top + 6, seen.bottom - 6 - Math.min(height, all)), maxHeight: all };
  return over >= under ? { top: from.top - 3 - Math.min(height, over), maxHeight: over } : { top: from.bottom + 3, maxHeight: under };
}

/** The name of a tool without its keys and explanations: "Bold (Ctrl+B)", "Font — effects, caps". */
export const shortName = (title: string): string => title.replace(/\s*\((?:[^()]*(?:Ctrl|Shift|Alt|Cmd|⌘|F\d|click)[^()]*)\)\s*/g, " ").split(" — ")[0]!.trim();
