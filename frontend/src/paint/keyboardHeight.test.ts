import { expect, it } from "vitest";
import { createKeyboardHeight } from "./keyboardHeight";

const WIDTH = 393;
const at = (height: number, time = 0, width = WIDTH) => ({ height, width, isOpen: height < 571, time });

/** Another app and back, as an iPhone told of it: the buttons go, then the keyboard, and both are back with a height that is too large. */
function away(k: ReturnType<typeof createKeyboardHeight>, from: number): void {
  k.resized(at(411, from));
  k.left(from + 50);
  k.resized(at(671, from + 60)); // while hidden
  k.returned(from + 9000);
  expect(k.of(at(671))).toBe(671);
  k.resized(at(394.8, from + 9100));
}

it("goes by what was seen before another app, until it is told something new", () => {
  const k = createKeyboardHeight();
  k.resized(at(340, 0));
  expect(k.of(at(340))).toBe(340);
  away(k, 5000);
  expect(k.of(at(394.8))).toBe(340);
  expect(k.of(at(300))).toBe(300); // less is believed at once
  k.resized(at(340, 19_500));
  k.resized(at(367, 30_000)); // without the row of suggestions
  expect(k.of(at(367))).toBe(367);
});

it("still knows it when somebody goes away twice", () => {
  const k = createKeyboardHeight();
  k.resized(at(340, 0));
  away(k, 5000);
  away(k, 14_400);
  expect(k.of(at(394.8))).toBe(340);
});

it("doesn't go by what was before if the keyboard is another one", () => {
  const back = (then: (k: ReturnType<typeof createKeyboardHeight>) => void, now = at(394.8)): number => {
    const k = createKeyboardHeight();
    k.resized(at(340, 0));
    away(k, 5000);
    then(k);
    return k.of(now);
  };
  expect(back((k) => k.forget()), "another field").toBe(394.8);
  expect(back((k) => (k.resized(at(671, 14_300)), k.resized(at(394.8, 14_600)))), "it went and came").toBe(394.8);
  expect(back(() => {}, at(394.8, 0, 852)), "turned").toBe(394.8);
  const k = createKeyboardHeight();
  k.resized(at(340, 0));
  k.left(5000);
  k.returned(9000);
  k.resized(at(394.8, 12_000)); // it didn't come back by itself
  expect(k.of(at(394.8))).toBe(394.8);
});

it("knows nothing without a keyboard before", () => {
  const k = createKeyboardHeight();
  k.resized(at(671, 0));
  k.left(5000);
  k.returned(9000);
  k.resized(at(394.8, 9100));
  expect(k.of(at(394.8))).toBe(394.8);
});
