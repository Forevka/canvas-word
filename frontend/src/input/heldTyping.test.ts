import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { createHeldTyping, PAUSE } from "./heldTyping";

beforeEach(() => void vi.useFakeTimers());
afterEach(() => void vi.useRealTimers());
const start = () => {
  const told: string[] = [];
  return { told, typing: createHeldTyping((text) => told.push(text)) };
};

it("letters that come after their place is gone are told and not for the document", () => {
  const { told, typing } = start();
  expect(typing.takes("a")).toBe(false);
  typing.placeGone();
  for (const c of "bcd") {
    vi.advanceTimersByTime(PAUSE - 1);
    expect(typing.takes(c)).toBe(true);
  }
  expect(typing.takesBack()).toBe(true);
  expect(told).toEqual([]);
  vi.advanceTimersByTime(PAUSE);
  expect(told).toEqual(["bc"]);
  expect(typing.takes("e")).toBe(false);
});

it("whoever wasn't typing sees where the caret is", () => {
  const { told, typing } = start();
  typing.placeGone();
  expect(typing.takes("a")).toBe(false);
  vi.advanceTimersByTime(PAUSE);
  typing.placeGone();
  expect(typing.takes("b")).toBe(false);
  expect(typing.takesBack()).toBe(false);
  expect(told).toEqual([]);
});

it("a click elsewhere ends it at once", () => {
  const { told, typing } = start();
  typing.takes("a");
  typing.placeGone();
  typing.takes("b");
  typing.end();
  expect(told).toEqual(["b"]);
  expect(typing.takes("c")).toBe(false);
  vi.advanceTimersByTime(PAUSE);
  expect(told).toEqual(["b"]);
});

it("nothing is told if nothing was typed", () => {
  const { told, typing } = start();
  typing.takes("a");
  typing.placeGone();
  vi.advanceTimersByTime(PAUSE);
  expect(told).toEqual([]);
});
