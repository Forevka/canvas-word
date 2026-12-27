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
  /** Of a selected object: by this its HTML says which copy it is. */
  id?: string;
}

export function putOn(data: DataTransfer | null, { html, text, own }: Copied): void {
  data?.setData("text/html", html);
  data?.setData("text/plain", text);
  if (own) data?.setData(OWN_TYPE, own);
}

/** The last that was copied on this page. The menu's Paste can't read our type. */
let last: Copied | null = null;
export const remember = (copied: Copied): void => {
  last = copied;
  if (copied.id) talk();
};
/** Whether nothing was copied here since. */
export const isLast = (id: string): boolean => last?.id === id;
const lines = (text: string): string => text.replace(/\r\n?/g, "\n");
export const recall = (text: string | null): string | null => (last?.text && text && lines(last.text) === lines(text) ? last.own : null);

/** Which copy of a selected object this is. A picture that is put beside the HTML, for programs that take
 *  nothing else, replaces our own type: only a copy event can write that, and no picture. */
export const copyIn = (html: string | null): string | undefined => / data-cw-copy="([\w-]+)"/.exec(html?.slice(0, 5000) ?? "")?.[1];

let tabs: BroadcastChannel | null | undefined;
/** The other tabs of this site. */
function talk(): BroadcastChannel | null {
  if (tabs !== undefined) return tabs;
  try {
    tabs = new BroadcastChannel("wordcanvas-clipboard");
    tabs.addEventListener("message", ({ data }) => {
      if (last?.id && last.own && data?.wants === last.id) tabs!.postMessage({ id: last.id, own: last.own });
    });
  } catch {
    tabs = null; // an old browser, or a page that may not
  }
  return tabs;
}

/** What was copied, from this page or another tab. */
export function recallCopy(id: string): Promise<string | null> {
  const from = last?.id === id ? null : talk();
  if (!from) return Promise.resolve(last?.id === id ? last.own : null);
  return new Promise((done) => {
    const end = (own: string | null): void => {
      clearTimeout(timer);
      from.removeEventListener("message", hear);
      done(own);
    };
    const hear = ({ data }: MessageEvent): void => void (data?.id === id && typeof data.own === "string" && end(data.own));
    const timer = setTimeout(() => end(null), 400);
    from.addEventListener("message", hear);
    from.postMessage({ wants: id });
  });
}
