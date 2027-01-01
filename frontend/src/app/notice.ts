// A small, self-dismissing toast for non-blocking notices — e.g. "some linked
// images couldn't be embedded in the export". Deliberately self-contained
// (inline styles, no dependency on ui/styles.ts) so it renders identically no
// matter how the editor is embedded, and stacks bottom-right without stealing focus.
import { say } from "../texts/en/common";
import { markLanguage } from "../texts/texts";

export type NoticeKind = "warning" | "info";

const COLORS: Record<NoticeKind, { bar: string; icon: string }> = {
  warning: { bar: "#d9822b", icon: "⚠" },
  info: { bar: "#2b6cb0", icon: "ℹ" },
};

let host: HTMLDivElement | undefined;
/** Where the keyboard was before it went to a message. */
let before: EventTarget | null = null;

/** What closes the messages that no editor in particular has shown. */
const ofNobody = new Set<() => void>();
let gone = 0;
/** How many editors were destroyed so far: what one of them asked for needs no message any more. */
export const editorsGone = (): number => gone;

/** `showNotice` for one editor: its messages go when it does, and it shows no more after that.
 *  Only what somebody wrote and is nowhere else stays, or comes even then. */
export function noticesOf(editor: AbortSignal): typeof showNotice {
  const open = new Set<() => void>();
  editor.addEventListener("abort", () => {
    gone++;
    for (const close of [...open, ...ofNobody]) close();
  }, { once: true });
  const unsaved = new Set<() => void>();
  return (...args) => {
    if (typeof args[3] === "string") return show(unsaved, ...args);
    return editor.aborted ? () => {} : show(open, ...args);
  };
}

/** How far over the window's lower edge the notices are. */
const fromBelow = (): string => `${16 + Math.max(0, ...raised.values())}px`;
const raised = new Map<AbortSignal, number>();
/** Over the bar for fingers and a phone's keyboard, as long as the editor is there. */
export function raiseNotices(editor: AbortSignal, px: number): void {
  const place = (): void => { if (host) host.style.bottom = fromBelow(); };
  if (!raised.has(editor)) editor.addEventListener("abort", () => { raised.delete(editor); place(); }, { once: true });
  if (!editor.aborted) raised.set(editor, Math.max(0, px));
  place();
}

function ensureHost(): HTMLDivElement {
  if (host && host.isConnected) return host;
  host = document.createElement("div");
  host.className = "cw-notices";
  Object.assign(host.style, {
    position: "fixed",
    right: "16px",
    bottom: fromBelow(),
    zIndex: "2147483000", // above the busy overlay and app chrome
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    maxWidth: "min(420px, calc(100vw - 32px))",
    pointerEvents: "none",
  } satisfies Partial<CSSStyleDeclaration>);
  host.addEventListener("focusin", (e) => {
    if (e.relatedTarget && !host?.contains(e.relatedTarget as Node)) before = e.relatedTarget;
  });
  host.addEventListener("focusout", (e) => {
    // Another window leaves the focus where it is, and coming back from there doesn't say where it was before.
    if (document.activeElement !== e.target && !host?.contains(e.relatedTarget as Node | null)) before = null;
  });
  document.body.appendChild(host);
  return host;
}

/** Show a toast that auto-dismisses after `timeoutMs` (0 = sticky until clicked).
 *  `keep` is something of the user's that is nowhere else now: it is shown, with buttons
 *  to copy it and to close the toast, which a click elsewhere doesn't do then. The first
 *  of the two calls `onSettled`. Or it is what can be done about it, by the labels of the buttons.
 *  Returns a dismiss function. */
export function showNotice(message: string, kind?: NoticeKind, timeoutMs?: number, keep?: string | Record<string, () => void>, onSettled?: () => void): () => void {
  return show(ofNobody, message, kind, timeoutMs, keep, onSettled);
}

function show(open: Set<() => void>, message: string, kind: NoticeKind = "warning", timeoutMs = 8000, keep?: string | Record<string, () => void>, onSettled?: () => void): () => void {
  const c = COLORS[kind];
  const card = document.createElement("div");
  Object.assign(card.style, {
    pointerEvents: "auto",
    display: "flex",
    alignItems: "flex-start",
    gap: "10px",
    padding: "12px 14px",
    borderRadius: "8px",
    borderLeft: `4px solid ${c.bar}`,
    background: "#1f2430",
    color: "#e7ebf0",
    font: "13px/1.45 -apple-system, Segoe UI, Roboto, sans-serif",
    boxShadow: "0 6px 24px rgba(0,0,0,0.28)",
    cursor: keep === undefined ? "pointer" : "auto",
  } satisfies Partial<CSSStyleDeclaration>);
  card.setAttribute("role", "status");
  markLanguage(card);
  if (keep === undefined) card.title = say("common.dismiss");

  const icon = document.createElement("span");
  icon.textContent = c.icon;
  icon.style.color = c.bar;
  icon.style.flex = "0 0 auto";
  icon.style.fontSize = "15px";

  const text = document.createElement("div");
  text.textContent = message;
  text.style.flex = "1 1 auto";

  // A click leaves the keyboard where it is, or the next keys would go nowhere. Only to select the text it takes it.
  card.addEventListener("mousedown", (e) => {
    if (!(e.target as HTMLElement).hasAttribute("tabindex")) e.preventDefault();
  });
  card.append(icon, text);
  ensureHost().appendChild(card);

  // Closing the tab would lose what is only here.
  const ask = (e: Event): void => e.preventDefault();
  const isSafe = (): void => window.removeEventListener("beforeunload", ask);
  if (typeof keep === "string") window.addEventListener("beforeunload", ask);

  let timer: ReturnType<typeof setTimeout> | undefined;
  const dismiss = (): void => {
    if (!open.delete(dismiss)) return;
    clearTimeout(timer);
    isSafe();
    const back = card.contains(document.activeElement) ? (before as HTMLElement | null) : null;
    card.remove();
    if (back) {
      before = null;
      back.focus({ preventScroll: true });
    }
    if (host && host.childElementCount === 0) {
      host.remove();
      host = undefined;
    }
  };
  open.add(dismiss);
  if (keep === undefined) card.addEventListener("click", dismiss);
  else if (typeof keep === "string") text.append(...keptText(keep, () => (onSettled?.(), dismiss()), () => (onSettled?.(), isSafe())));
  else {
    const row = document.createElement("div");
    row.style.marginTop = "8px";
    row.append(...Object.entries(keep).map(([label, run]) => button(label, run)));
    text.append(row);
  }
  if (timeoutMs > 0) timer = setTimeout(dismiss, timeoutMs);
  return dismiss;
}

const button = (label: string, onClick: () => void): HTMLButtonElement => {
  const b = document.createElement("button");
  b.type = "button";
  b.textContent = label;
  b.style.cssText = "font:inherit;color:inherit;background:transparent;border:1px solid #6b7486;border-radius:4px;padding:3px 10px;margin-right:8px;cursor:pointer;";
  b.addEventListener("click", onClick);
  return b;
};

function keptText(kept: string, close: () => void, onCopied?: () => void): HTMLElement[] {
  const quote = document.createElement("div");
  quote.textContent = kept;
  quote.setAttribute("tabindex", "-1");
  Object.assign(quote.style, {
    margin: "8px 0",
    padding: "6px 8px",
    maxHeight: "30vh",
    overflow: "auto",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    userSelect: "text",
    outline: "none",
    background: "rgba(255,255,255,0.08)",
    borderRadius: "4px",
  } satisfies Partial<CSSStyleDeclaration>);
  const copy = button(say("common.copyText"), () => {
    // Not every page may use the clipboard; selected, the text is one key away.
    const select = (): void => (quote.focus(), getSelection()?.selectAllChildren(quote));
    if (!navigator.clipboard) return select();
    navigator.clipboard.writeText(kept).then(() => {
      copy.textContent = say("common.copied");
      onCopied?.();
    }, select);
  });
  return [quote, copy, button(say("common.close"), close)];
}
