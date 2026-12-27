// The clipboard between two editors: a part of the document with its notes, comments,
// suggestions, bookmarks and sources. It has a type of its own, which other programs and web
// pages don't look for: they must not get comments, or text that was suggested to go.
// Writing and reading it is in ownClip.ts, which is loaded once somebody works in the document.

export const OWN_TYPE = "application/x-wordcanvas";

/** What is copied, for other programs and for an editor like this one. */
export interface Copied {
  html: string;
  text: string;
  own: string | null;
}

export function putOn(data: DataTransfer | null, { html, text, own }: Copied): void {
  data?.setData("text/html", html);
  data?.setData("text/plain", text);
  if (own) data?.setData(OWN_TYPE, own);
}

/** The last that was copied on this page. The menu's Paste can't read our type. */
let last: Copied | null = null;
export const remember = (copied: Copied): void => void (last = copied);
const lines = (text: string): string => text.replace(/\r\n?/g, "\n");
export const recall = (text: string | null): string | null => (last?.text && text && lines(last.text) === lines(text) ? last.own : null);
