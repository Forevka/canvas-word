// Floating comment affordance — the 💬 chip beside a ranged suggest-mode selection
// and the inline composer it expands into. Extracted from createEditor (index.ts)
// so the editor factory no longer owns this DOM + lifecycle. Pure presentation:
// the host injects live selection/doc/layout/mode getters and the addComment sink.

import type { CharStyle, DocPosition, Document, DocSelection, Fragment, UserInfo } from "@cw/shared";
import { blockById, isCollapsed, mapReviewAnchor, styleAtRuns } from "@cw/shared";
import { avatarOf, type AvatarRenderer } from "../review/avatar";
import { attachMentionAutocomplete, type MentionAutocomplete } from "../review/mentions";
import { selectionRects, type CaretRect, type GeoScope } from "../layout/geometry";
import type { LayoutTree } from "../layout/layoutTree";
import type { CellSelection, EditMode } from "./state";
import { isFingerFirst } from "../ui/touchLayout";

/** A comment that isn't sent yet. */
export interface CommentDraft {
  text: string;
  mentions?: UserInfo[] | undefined;
  /** The text it is about. */
  range: { start: DocPosition; end: DocPosition };
  /** Why it is a draft again, if it was sent before. */
  why?: string | undefined;
  /** The user has sent it again, or has done away with it. */
  onSettled?: (() => void) | undefined;
}

export interface CommentControllerDeps {
  container: HTMLElement;
  caretToContainer: (caret: CaretRect) => { left: number; top: number } | null;
  getSelection: () => DocSelection | null;
  /** The selection in document order. */
  selectedRange: () => CommentDraft["range"] | null;
  getCellSelection: () => CellSelection | null | undefined;
  getTree: () => LayoutTree;
  getDoc: () => Document;
  getMode: () => EditMode;
  /** Commenting is allowed although the document is view-only. */
  commentOnly: () => boolean;
  /** The menu for fingers has it, at the same place. */
  isOfferedElsewhere: () => boolean;
  scope: () => GeoScope | undefined;
  reviewAuthor: () => UserInfo;
  mentionableUsers: () => UserInfo[];
  avatar: AvatarRenderer | undefined;
  addComment: (body: Fragment, mentions: UserInfo[], range: CommentDraft["range"]) => string | null;
  focusProxy: () => void;
  /** It is open, and may be out of view. */
  onShown: (el: HTMLElement) => void;
}

export interface CommentController {
  /** Expand the full composer at the current selection (chip click, or API). One that is
   *  open with something in it is only focused. */
  openComposer(): void;
  /** Open the composer with this in it, without taking the focus. False if it can't be
   *  shown: another one is being written, or the text it is about is gone. */
  openDraft(draft: CommentDraft): boolean;
  /** Close the composer, if one is open, and hand over what was written in it. */
  takeDraft(): CommentDraft | null;
  /** The document changed: move along with the text the open composer is about. */
  mapDraft(mapPosition: (p: DocPosition) => DocPosition): void;
  /** Remove the floating chip, if shown. */
  hideChip(): void;
  /** Show/hide the chip as the selection/mode changes (suggest mode only). */
  updateAffordance(): void;
}

export function createCommentController(deps: CommentControllerDeps): CommentController {
  const {
    container, caretToContainer, getSelection, selectedRange, getCellSelection, getTree, getDoc, getMode, commentOnly, isOfferedElsewhere,
    scope, reviewAuthor, mentionableUsers, avatar, addComment, focusProxy, onShown,
  } = deps;

  let bubble: HTMLDivElement | null = null;
  let draft: { from: CommentDraft; range: CommentDraft["range"]; ta: HTMLTextAreaElement; mentions: MentionAutocomplete } | null = null;
  let chip: HTMLButtonElement | null = null;

  const closeComposer = (settled = true): void => {
    draft?.mentions.destroy();
    if (settled) draft?.from.onSettled?.();
    bubble?.remove();
    bubble = draft = null;
  };
  const takeDraft = (): CommentDraft | null => {
    const text = draft?.ta.value.trim();
    const taken = draft && text ? { ...draft.from, text, mentions: draft.mentions.getMentions(), range: draft.range } : null;
    closeComposer(!taken);
    return taken;
  };
  const hideChip = (): void => {
    chip?.remove();
    chip = null;
  };

  /** Container-relative anchor (top-right of the selection's first line) for the
   *  comment chip + composer, or null if there's no usable ranged selection. */
  const anchorAt = (range?: CommentDraft["range"]): { left: number; top: number; lineH: number } | null => {
    const selection = range ? { anchor: range.start, focus: range.end } : getSelection();
    if (!selection || isCollapsed(selection) || (!range && getCellSelection())) return null;
    const rects = selectionRects(getTree(), selection, scope());
    if (rects.length === 0) return null;
    const r = rects[0]!;
    const at = caretToContainer({ pageIndex: r.pageIndex, x: r.x + r.width, y: r.y, height: r.height });
    return at ? { left: at.left, top: at.top, lineH: r.height } : null;
  };

  const styleForComment = ({ end }: CommentDraft["range"]): CharStyle => {
    const block = blockById(getDoc(), end.blockId);
    return (
      (block && styleAtRuns(block.runs, end.offset)) ?? {
        fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#202124",
      }
    );
  };

  /** An iPhone would move the whole page for it, and the bars with it. We bring it into view ourselves. */
  const focus = (ta: HTMLTextAreaElement): void => {
    const isByUs = isFingerFirst();
    ta.focus({ preventScroll: isByUs });
    if (isByUs && bubble?.contains(ta)) onShown(bubble);
  };
  const openComposer = (): void => {
    if (draft?.ta.value.trim()) return focus(draft.ta);
    const range = selectedRange();
    if (!range || !anchorAt()) return;
    show({ text: "", range });
    const ta = draft?.ta;
    if (isFingerFirst() && ta) focus(ta); // a phone opens its keyboard only within the tap
    setTimeout(() => ta && focus(ta), 0);
  };
  const openDraft = (d: CommentDraft): boolean => !draft?.ta.value.trim() && show(d);

  const show = (d: CommentDraft): boolean => {
    if (getMode() === "view" && !commentOnly()) return false;
    const anchor = anchorAt(d.range);
    if (!anchor) return false;
    hideChip();
    closeComposer();
    const style = styleForComment(d.range);

    const el = document.createElement("div");
    el.className = "cw-comment-bubble";
    el.style.top = `${anchor.top + anchor.lineH + 8}px`;
    el.addEventListener("mousedown", (e) => e.stopPropagation());

    const row = document.createElement("div");
    row.className = "cw-bubble-row";
    const ta = document.createElement("textarea");
    ta.placeholder = "Add a comment…  (@ to mention)";
    ta.value = d.text;
    row.append(avatarOf(reviewAuthor(), "cw-avatar", 28, avatar), ta);
    const mentions = attachMentionAutocomplete(ta, mentionableUsers, d.mentions, avatar);

    const actions = document.createElement("div");
    actions.className = "cw-bubble-actions";
    const cancel = document.createElement("button");
    cancel.className = "cw-btn cw-btn-sm";
    cancel.textContent = "Cancel";
    const submit = document.createElement("button");
    submit.className = "cw-btn cw-btn-primary cw-btn-sm";
    submit.textContent = "Comment";
    submit.disabled = !d.text;
    actions.append(cancel, submit);
    el.append(row);
    if (d.why) {
      const why = document.createElement("div");
      why.className = "cw-draft-why";
      why.setAttribute("role", "alert");
      why.textContent = d.why;
      el.append(why);
    }
    el.append(actions);
    container.appendChild(el);
    const maxLeft = container.clientWidth - (isFingerFirst() ? el.offsetWidth + 8 : 312); // for fingers it has another width sideways
    el.style.left = `${Math.max(8, Math.min(anchor.left + 6, maxLeft))}px`;
    bubble = el;
    draft = { from: d, range: d.range, ta, mentions };

    ta.addEventListener("input", () => {
      submit.disabled = ta.value.trim().length === 0;
    });
    const send = (): void => {
      const written = takeDraft();
      if (!written) return;
      addComment([{ text: written.text, style }], written.mentions ?? [], written.range);
      written.onSettled?.();
      focusProxy();
    };
    ta.addEventListener("keydown", (e) => {
      // The text has the focus again after these, and must not take the same key as its own.
      if (e.key === "Escape" || e.key === "Enter") e.stopPropagation();
      if (e.key === "Escape") { e.preventDefault(); closeComposer(); focusProxy(); }
      else if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) { e.preventDefault(); send(); }
    });
    cancel.addEventListener("click", () => { closeComposer(); focusProxy(); });
    submit.addEventListener("click", send);
    return true;
  };

  const mapDraft = (mapPosition: (p: DocPosition) => DocPosition): void => {
    if (draft) draft.range = mapReviewAnchor(draft.range, mapPosition);
  };

  const updateAffordance = (): void => {
    if (bubble) return; // composer open → leave it; chip is irrelevant
    const anchor = isOfferedElsewhere() ? null : getMode() === "suggest" || (getMode() === "view" && commentOnly()) ? anchorAt() : null;
    if (!anchor) {
      hideChip();
      return;
    }
    if (!chip) {
      chip = document.createElement("button");
      chip.className = "cw-comment-chip";
      chip.title = "Leave a comment";
      chip.textContent = "💬";
      // stopPropagation is essential: without it the selection controller sees the
      // mousedown and collapses the selection, so openComposer finds nothing.
      chip.addEventListener("mousedown", (e) => { e.preventDefault(); e.stopPropagation(); });
      chip.addEventListener("click", (e) => { e.stopPropagation(); openComposer(); });
      container.appendChild(chip);
    }
    chip.style.left = `${anchor.left + 6}px`;
    chip.style.top = `${anchor.top - 4}px`;
  };

  return { openComposer, openDraft, takeDraft, mapDraft, hideChip, updateAffordance };
}
