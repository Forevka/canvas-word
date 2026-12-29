import { locateShape, type Document, type Token } from "@cw/shared";
import { tokenShown } from "./engine";
import { caretRect, objectRect } from "./geometry";
import type { LayoutTree } from "./layoutTree";

/** What stands on the page for a token in this paragraph; undefined if it is on none. */
export type ShowToken = (token: Token, blockId: string) => string | undefined;

/** `scope` is the header, footer or text box that is being edited. */
export const tokensOn = (tree: LayoutTree, scope?: Parameters<typeof caretRect>[2]): ShowToken => (token, blockId) => {
  const at = caretRect(tree, { blockId, offset: token.start }, scope);
  return at ? tokenShown(token, tree.pages[at.pageIndex]!, tree.pages.length) : undefined;
};

/** The same for the text of boxes that are selected themselves, where no caret can be. */
export const tokensInBoxes = (tree: LayoutTree, doc: Document, ids: Iterable<string>): ShowToken => {
  const pages = new Map([...ids].flatMap((id) => {
    const page = tree.pages[objectRect(tree, id)?.pageIndex ?? -1];
    return page ? (locateShape(doc, id)?.block.text?.blocks ?? []).map((p) => [p.id, page] as const) : [];
  }));
  return (token, blockId) => {
    const page = pages.get(blockId);
    return page && tokenShown(token, page, tree.pages.length);
  };
};
