// Layer 4: the IME proxy — the piece that makes canvas-based editing honest.
//
// A visually-hidden but focusable contenteditable div, kept focused while the
// editor is active and positioned at the caret's location (so native IME
// candidate windows pop up in the right place; opacity 0 — display:none would
// break IME).
//
// - beforeinput -> translated to editor callbacks; the proxy's own DOM content
//   is irrelevant and gets cleared after composition.
// - composition events stream to the wiring layer, which renders the preview
//   as TRANSIENT model edits outside the undo stack and commits the final text
//   as one real insert on compositionend.

import { OWN_TYPE } from "./ownClipboard";
import { say } from "../texts/en/spoken";

/** What a paste or a drop brings. */
export interface Clip {
  html: string | null;
  text: string | null;
  files: File[];
  /** A part of a document, from an editor like this one (ownClipboard.ts). */
  own?: string | null;
}

export const clipOf = (data: DataTransfer | null): Clip => ({
  html: data?.getData("text/html") || null,
  text: data?.getData("text/plain") || null,
  files: [...(data?.files ?? [])],
  own: data?.getData(OWN_TYPE) || null,
});

/** What is new in `data`, if `taken` of it is in the text already: a keyboard that doesn't notice goes on with all of
 *  the word. If it has changed it, as from "n" to "に", nobody can tell where the word is by now: rather a letter too
 *  many than a word too few. */
export const restOf = (data: string, taken: string): string => (data.startsWith(taken) ? data.slice(taken.length) : taken.startsWith(data) ? "" : data);

export interface ImeProxyDeps {
  /** View-only mode: keep the proxy focusable (so the copy/keyboard path still
   *  works) but suppress the soft keyboard and announce read-only to AT. The
   *  editor core already drops every edit, so input events here are harmless. */
  readonly?: boolean;
  /** Whether a phone's own keyboard comes with the focus. Absent ⇒ it does. */
  hasKeyboard?: (() => boolean) | undefined;
  /** Whether Alt+F10 has a toolbar to go to. */
  hasToolbar?: boolean;
  /** Before anything that is typed, pasted or composed: it can come sooner after the focus than the first caret. */
  onInput(): void;
  onInsertText(text: string): void;
  onDeleteBackward(by?: "word"): void;
  onDeleteForward(by?: "word"): void;
  onSplitParagraph(): void;
  onPaste(payload: Clip): void;
  onCompositionStart(): void;
  onCompositionUpdate(data: string): void;
  onCompositionEnd(data: string): void;
}

export interface ImeProxy {
  el: HTMLDivElement;
  focus(): void;
  /** While a key is going down: it is meant for the text, though it was pressed elsewhere. */
  focusForKey(): void;
  /** Whether a phone's own keyboard comes with the focus. */
  setKeyboard(isWanted: boolean): void;
  hasFocus(): boolean;
  /** Ends the word that is being composed as it is now, because somebody goes elsewhere. What else the keyboard has of it is a new one. */
  settle(): void;
  /** Position the proxy at the caret (container-relative CSS pixels). */
  moveTo(left: number, top: number, height: number): void;
  destroy(): void;
}

export function createImeProxy(container: HTMLElement, deps: ImeProxyDeps): ImeProxy {
  // Touch keyboards swallow Backspace when the editable is empty (no
  // deleteContentBackward fires with nothing before the caret). On coarse-pointer
  // devices we keep a hidden SENTINEL char in the proxy so the caret always has
  // something to delete; see `seed()`. Desktop keeps the empty-proxy behavior.
  const coarse = typeof matchMedia === "function" && matchMedia("(pointer: coarse)").matches;
  const SENTINEL = " "; // non-breaking space: never collapsed (white-space:pre)

  const el = document.createElement("div");
  el.contentEditable = "true";
  el.spellcheck = false;
  el.setAttribute("role", "textbox");
  el.setAttribute("aria-multiline", "true");
  el.setAttribute("aria-label", say("spoken.documentEditor"));
  el.setAttribute("aria-description", say(deps.hasToolbar ? "spoken.keysWithToolbar" : "spoken.keys"));
  // Soft-keyboard hints. Mobile keyboards read these off the focused element;
  // they're inert on desktop. `enterkeyhint=enter` matches insertParagraph.
  el.setAttribute("inputmode", "text");
  el.setAttribute("enterkeyhint", "enter");
  // On touch we keep a sentinel char in the field, so autocapitalize/autocorrect
  // would operate on that stale content (every letter capitalized after the
  // sentinel space, suggestions for the sentinel) — disable them there. Desktop
  // (empty proxy) keeps sentence capitalization.
  el.setAttribute("autocapitalize", coarse ? "off" : "sentences");
  el.setAttribute("autocorrect", coarse ? "off" : "on");
  // View-only: inputmode=none keeps the on-screen keyboard from opening on focus
  // while leaving the element focusable for selection/copy and keyboard nav.
  if (deps.hasKeyboard?.() === false) el.setAttribute("inputmode", "none");
  if (deps.readonly) {
    el.setAttribute("inputmode", "none");
    el.setAttribute("aria-readonly", "true");
    el.setAttribute("autocorrect", "off");
    el.setAttribute("autocapitalize", "off");
  }
  // font-size:16px keeps iOS Safari from page-zooming when the proxy gains focus
  // (it has no visible text, but Safari still applies the <16px zoom-on-focus rule).
  el.style.cssText =
    "position:absolute;left:0;top:0;width:2px;height:1em;opacity:0;overflow:hidden;" +
    "white-space:pre;outline:none;user-select:text;-webkit-user-select:text;z-index:1;font-size:16px;";
  container.appendChild(el);

  let composing = false;
  /** What there is of the word, and how much of it was taken already (see `settle`). */
  let composed = "";
  let settled = "";

  // Re-assert the sentinel and pin the caret AFTER it, so every Backspace has a
  // char to delete (and the caret can't drift before the sentinel, which would
  // make only the first Backspace fire). No-op on desktop and during composition.
  const seed = (): void => {
    if (!coarse || composing) return;
    if (el.firstChild === null || el.textContent !== SENTINEL) el.textContent = SENTINEL;
    const node = el.firstChild;
    const sel = window.getSelection();
    if (!node || !sel) return;
    const r = document.createRange();
    r.setStart(node, (node.textContent ?? "").length);
    r.collapse(true);
    sel.removeAllRanges();
    sel.addRange(r);
  };

  // A key that closes a dialog, as Enter does, gives the focus back before the browser is done
  // with it. It would end up here, in place of what is selected.
  let pressedElsewhere = false;
  const onKey = (ev: KeyboardEvent): void => {
    if (!ev.repeat) pressedElsewhere = ev.type === "keydown" && ev.target !== el; // held down, it is still the same key
  };
  window.addEventListener("keydown", onKey, true);
  window.addEventListener("keyup", onKey, true);

  const onBeforeInput = (ev: InputEvent): void => {
    if (pressedElsewhere) return ev.preventDefault();
    // All real edits are prevented below, so the sentinel never actually changes;
    // re-pin the caret after each handled key (skipped during composition).
    if (coarse) queueMicrotask(seed);
    deps.onInput();
    switch (ev.inputType) {
      case "insertText":
        ev.preventDefault();
        if (ev.data) deps.onInsertText(ev.data);
        return;
      case "insertParagraph":
        ev.preventDefault();
        deps.onSplitParagraph();
        return;
      case "insertLineBreak":
        // Shift+Enter: a SOFT break — one "\v" character inside the paragraph.
        ev.preventDefault();
        deps.onInsertText("\v");
        return;
      case "deleteContentBackward":
      case "deleteWordBackward":
        if (composing) return; // IME deletions arrive via compositionupdate
        ev.preventDefault();
        deps.onDeleteBackward(ev.inputType === "deleteWordBackward" ? "word" : undefined);
        return;
      case "deleteContentForward":
      case "deleteWordForward":
        ev.preventDefault();
        deps.onDeleteForward(ev.inputType === "deleteWordForward" ? "word" : undefined);
        return;
      case "insertFromPaste": {
        ev.preventDefault();
        deps.onPaste(clipOf(ev.dataTransfer));
        return;
      }
      case "insertCompositionText":
        return; // not cancelable; composition events carry the truth
      default:
        ev.preventDefault(); // never let the proxy accumulate arbitrary edits
    }
  };

  // The input event above has no files, so it only counts where there is no paste event.
  const onPaste = (ev: ClipboardEvent): void => {
    ev.preventDefault();
    deps.onInput();
    deps.onPaste(clipOf(ev.clipboardData));
  };

  const onCompositionStart = (): void => {
    composing = true;
    composed = settled = "";
    deps.onInput();
    deps.onCompositionStart();
  };
  const onCompositionUpdate = (ev: CompositionEvent): void => {
    const data = ev.data ?? "";
    if (!composing) {
      if (!restOf(data, settled)) return;
      composing = true;
      deps.onInput();
      deps.onCompositionStart();
    }
    composed = restOf(data, settled);
    deps.onCompositionUpdate(composed);
  };
  const onCompositionEnd = (ev: CompositionEvent): void => {
    if (!composing) return; // it was taken
    composing = false;
    deps.onCompositionEnd(restOf(ev.data ?? "", settled));
    // Discard whatever the browser staged in the proxy; on touch, restore the
    // sentinel (re-arming Backspace) instead of leaving it empty.
    if (coarse) seed();
    else el.textContent = "";
  };

  el.addEventListener("beforeinput", onBeforeInput);
  el.addEventListener("paste", onPaste);
  el.addEventListener("compositionstart", onCompositionStart);
  el.addEventListener("compositionupdate", onCompositionUpdate);
  el.addEventListener("compositionend", onCompositionEnd);

  return {
    el,
    focusForKey(): void {
      this.focus();
      pressedElsewhere = false;
    },
    focus(): void {
      el.focus({ preventScroll: true });
      seed(); // arm Backspace on touch the moment we take focus
    },
    setKeyboard(isWanted: boolean): void {
      const mode = isWanted && !deps.readonly ? "text" : "none";
      if (el.getAttribute("inputmode") === mode) return;
      el.setAttribute("inputmode", mode);
      // A phone only looks at it when the focus comes.
      if (mode !== "text" || !el.matches(":focus")) return;
      el.blur();
      this.focus();
    },
    settle(): void {
      if (!composing) return;
      composing = false;
      settled += composed;
      deps.onCompositionEnd(composed);
      composed = "";
      // Without its text the browser ends it as well.
      el.textContent = "";
      if (el.matches(":focus")) seed();
    },
    hasFocus(): boolean {
      return document.activeElement === el;
    },
    moveTo(left: number, top: number, height: number): void {
      el.style.left = `${left}px`;
      el.style.top = `${top}px`;
      // Never 0-height: iOS won't reliably keep the soft keyboard open for a
      // zero-height focused element.
      el.style.height = `${Math.max(height, 12)}px`;
    },
    destroy(): void {
      window.removeEventListener("keydown", onKey, true);
      window.removeEventListener("keyup", onKey, true);
      el.remove();
    },
  };
}
