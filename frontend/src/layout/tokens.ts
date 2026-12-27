import type { Token } from "@cw/shared";
import { tokenShown } from "./engine";
import { caretRect } from "./geometry";
import type { LayoutTree } from "./layoutTree";

/** What stands on the page for a token in this paragraph; undefined if it is on none. */
export type ShowToken = (token: Token, blockId: string) => string | undefined;

/** `scope` is the header, footer or text box that is being edited. */
export const tokensOn = (tree: LayoutTree, scope?: Parameters<typeof caretRect>[2]): ShowToken => (token, blockId) => {
  const at = caretRect(tree, { blockId, offset: token.start }, scope);
  return at ? tokenShown(token, tree.pages[at.pageIndex]!, tree.pages.length) : undefined;
};
