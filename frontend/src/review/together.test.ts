import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { together } from "./together";

beforeEach(() => void vi.useFakeTimers());
afterEach(() => void vi.useRealTimers());

it("draws the first record at once, and a thousand after it in one go", () => {
  const seen: number[] = [];
  let records = 0;
  const draw = together(() => void seen.push(records));
  for (let i = 0; i < 1000; i++) {
    records++;
    draw.run();
  }
  expect(seen).toEqual([1]);
  vi.runAllTimers();
  expect(seen).toEqual([1, 1000]);
  records++;
  draw.run();
  expect(seen).toEqual([1, 1000, 1001]);
});

it("waits as long as the last time took", () => {
  let times = 0;
  const draw = together(() => {
    times++;
    vi.advanceTimersByTime(200);
  });
  draw.run();
  draw.run();
  vi.advanceTimersByTime(150);
  expect(times).toBe(1);
  vi.advanceTimersByTime(60);
  expect(times).toBe(2);
});

it("goes on after a failure, and stops for good", () => {
  let times = 0;
  const draw = together(() => {
    times++;
    if (times === 1) throw new Error("no");
  });
  expect(() => draw.run()).toThrow("no");
  draw.run();
  vi.runAllTimers();
  expect(times).toBe(2);
  draw.run();
  draw.stop();
  vi.runAllTimers();
  expect(times).toBe(3);
});
