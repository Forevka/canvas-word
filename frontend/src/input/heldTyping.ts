// Somebody else deletes the row or paragraph in which the user is typing. The caret goes to the
// next one, but whoever is typing sees that only some letters later, and those don't belong there.

/** Without a key for as long, the user has seen where the caret is. */
export const PAUSE = 1500;

export interface HeldTyping {
  /** What is typed: true if it is held, and not for the document. */
  takes(text: string): boolean;
  /** Backspace, in the same way. */
  takesBack(): boolean;
  /** A word is being composed, which can take longer than a pause does, or that is over. */
  composing(now: boolean): void;
  /** Whether there is text that nobody was told of yet. */
  holds(): boolean;
  /** The place of the caret is gone. */
  placeGone(): void;
  /** The user has chosen another place. */
  end(): void;
}

/** `told` gets the text that had no place, once the user stops typing. */
export function createHeldTyping(told: (text: string) => void): HeldTyping {
  let typedAt = -Infinity;
  let held: string | null = null;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let composing = false;
  const end = (): void => {
    clearTimeout(timer);
    const text = held?.trim();
    held = null;
    if (text) told(text);
  };
  const wait = (): void => {
    clearTimeout(timer);
    if (!composing) timer = setTimeout(end, PAUSE);
  };
  const key = (change: (text: string) => string): boolean => {
    typedAt = Date.now();
    if (held === null) return false;
    held = change(held);
    wait();
    return true;
  };
  return {
    takes: (text) => key((before) => before + text),
    takesBack: () => key((before) => [...before].slice(0, -1).join("")),
    composing: (now) => {
      composing = now;
      if (held !== null) wait();
    },
    holds: () => composing || !!held?.trim(),
    placeGone: () => {
      if (!composing && Date.now() - typedAt >= PAUSE) return;
      held ??= "";
      wait();
    },
    end,
  };
}
