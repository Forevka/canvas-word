// How much of the window a phone's keyboard leaves, after somebody was in another app.
//
// Chrome on an iPhone floats buttons of its own over the page, above the keyboard, and leaves them out of
// `visualViewport.height`. After another app and back it counts them as seen for some seconds, or until the
// keyboard changes (measured, docs/MOBILE.md). A page can't ask what is right, but it knows what was before.
// A little too much room under the bar does no harm; tools under those buttons can't be reached.

/** What is told of the window. `isOpen`: a keyboard covers a part of it. */
export interface Told {
  height: number;
  width: number;
  isOpen: boolean;
  time: number;
}

/** What changed this shortly before somebody left is the browser on its way out. */
const LEAVING = 500;
/** The keyboard is back within this time, or it is another one. */
const BACK = 1500;
/** And what is told so long after that is true again. */
const SETTLED = 1000;

export interface KeyboardHeight {
  /** The browser tells of another size while the page is seen. */
  resized(now: Told): void;
  left(time: number): void;
  returned(time: number): void;
  /** Another field, or the phone was turned: what was before says nothing any more. */
  forget(): void;
  /** The height to go by. */
  of(now: Pick<Told, "height" | "width" | "isOpen">): number;
}

export function createKeyboardHeight(): KeyboardHeight {
  let last: Told | null = null;
  let earlier: Told | null = null;
  /** What was seen before, while it may be more true than what is told. */
  let before: { height: number; width: number } | null = null;
  let isAway = false;
  let returnedAt = 0;
  /** When the keyboard was told of again. */
  let openedAt: number | null = null;
  return {
    resized(now) {
      if (isAway) return;
      if (before) {
        if (now.width !== before.width) before = null;
        else if (openedAt !== null) {
          if (!now.isOpen || now.time - openedAt >= SETTLED) before = null;
        } else if (now.time - returnedAt > BACK) before = null;
        else if (now.isOpen) openedAt = now.time;
      }
      // Gone again before that was over: what was right is still what was before.
      if (before) return;
      [earlier, last] = [last, now];
    },
    left(time) {
      if (isAway) return;
      isAway = true;
      if (before || !last?.isOpen) return;
      const isLeaving = time - last.time < LEAVING && earlier?.isOpen && earlier.width === last.width;
      before = { height: isLeaving ? Math.min(last.height, earlier!.height) : last.height, width: last.width };
    },
    returned(time) {
      if (!isAway) return;
      [isAway, returnedAt, openedAt] = [false, time, null];
    },
    forget() {
      if (!isAway) before = null;
    },
    of: ({ height, width, isOpen }) => (before && !isAway && isOpen && width === before.width ? Math.min(height, before.height) : height),
  };
}
