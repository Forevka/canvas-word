import { describe, expect, it } from "vitest";
import { offsetIn, stretchesIn } from "./kept";

const kept = (a: string, b: string): string[] => stretchesIn(a, b).map(({ was, is, length }) => {
  expect(b.slice(is, is + length)).toBe(a.slice(was, was + length));
  return a.slice(was, was + length);
});

describe("what is left of a text", () => {
  it("is found in several places, word by word", () => {
    expect(kept("same", "same")).toEqual(["same"]);
    expect(kept("", "new")).toEqual([]);
    expect(kept("one two three four", "zero one three 4 four")).toEqual(["one ", "three", " four"]);
    expect(kept("mistakes", "mistook")).toEqual([]); // no letters by chance
    expect(kept("laXbels", "labels")).toEqual(["la", "bels"]); // unless something was put into the word
    expect(kept("a\u{1F600}", "a\u{1F601}")).toEqual(["a"]);
  });

  it("is only looked for at both ends when there is much to compare", () => {
    const [a, b] = [`first ${"x y ".repeat(900)}last`, `first ${"y z ".repeat(900)}last`];
    const left = { cells: 5_000_000 };
    stretchesIn(a, b, left);
    expect(left.cells).toBeLessThan(5_000_000);
    expect(stretchesIn(a, b, { cells: 100 })).toHaveLength(2);
  });

  it("gives each place one in the other text, in the same order", () => {
    let seed = 7;
    const rnd = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    const words = (n: number): string => Array.from({ length: n }, () => ["on", "labels", " ", " ", "that", "m1", ",", "\u{1F600}", "x"][rnd(9)]).join("");
    for (let i = 0; i < 400; i++) {
      const [a, b] = [words(rnd(12)), words(rnd(12))];
      const s = stretchesIn(a, b);
      kept(a, b);
      const to = Array.from({ length: a.length + 1 }, (_, k) => offsetIn(s, k, b.length));
      expect(to.every((x, k) => x >= (to[k - 1] ?? 0) && x <= b.length), `${a} | ${b}: ${to}`).toBe(true);
    }
  });
});
