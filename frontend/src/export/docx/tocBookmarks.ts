// The bookmarks that entries of a table of contents or a list of figures point to. When Word makes such a
// list anew, it deletes the bookmarks that the old entries pointed to. So these are never ones that
// somebody named, or that something else refers to: only `_Toc` and digits, as Word calls its own.

/** A bookmark that is there for such entries only. */
export const isTocBookmark = (name: string): boolean => /^_Toc\d+$/i.test(name);

/** Gives names for new ones, none of which is `taken`. */
export function tocBookmarkNames(taken: Iterable<string>): () => string {
  const all = new Set([...taken].map((name) => name.toLowerCase())); // Word sees no difference in case
  let n = 0;
  return () => {
    for (;;) {
      const name = `_Toc9${String(n++).padStart(8, "0")}`; // Word's own begin with other digits
      if (!all.has(name.toLowerCase())) return name;
    }
  };
}
