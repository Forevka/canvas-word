// A justified line with non-breaking spaces on a canvas that, as browsers do, gives them the word
// spacing too. They keep their own width, as in Word and in the PDF.
import { describe, expect, it } from "vitest";
import { fillInColors, fillJustified, justifiedWidth } from "./paintStyle";

/** Every character 10 px wide; spaces of both kinds take the word spacing. */
function canvas() {
  const drawn: [string, number][] = [];
  const ctx = {
    wordSpacing: "0px",
    measureText(text: string) {
      return { width: 10 * text.length + parseFloat(this.wordSpacing) * (text.match(/[ \u00a0]/g)?.length ?? 0) };
    },
    fillText(text: string, x: number) {
      drawn.push([text, x]);
    },
  };
  return { ctx: ctx as unknown as CanvasRenderingContext2D, drawn };
}

const TEXT = "ab\u00a0cd ef";

describe("non-breaking spaces on a justified line", () => {
  it("are not widened where the text is measured", () => {
    expect(justifiedWidth(canvas().ctx, TEXT, 7)).toBe(80 + 7);
    expect(justifiedWidth(canvas().ctx, "ab cd", 7)).toBe(50 + 7);
  });

  it("are not widened where it is drawn, from either end", () => {
    const left = canvas();
    fillJustified(left.ctx, TEXT, 100, 0, 7, false);
    expect(left.drawn).toEqual([["ab", 100], ["cd ef", 130]]);
    const right = canvas();
    fillJustified(right.ctx, TEXT, 500, 0, 7, true);
    expect(right.drawn).toEqual([["ab", 500], ["cd ef", 470]]);
  });

  it("nor beside a tick, which has a colour of its own", () => {
    const c = canvas();
    c.ctx.wordSpacing = "7px";
    fillInColors(c.ctx, "a\u00a0b \u2705\u00a0c d", 100, 0, "#000", false, 7);
    expect(c.drawn).toEqual([["a", 100], ["b ", 120], ["\u2705", 147], ["c d", 167]]);
    expect(c.ctx.wordSpacing).toBe("7px"); // for what is drawn after it
  });

  it("what follows a tick is where it was measured, with the kerning across the space", () => {
    const c = canvas();
    const plain = c.ctx.measureText.bind(c.ctx);
    c.ctx.measureText = (t: string) => ({ width: plain(t).width - (t.includes(" A") ? 3 : 0) }) as TextMetrics;
    fillInColors(c.ctx, "b \u2705 A", 100, 0, "#000");
    expect(c.drawn).toEqual([["b ", 100], ["\u2705 ", 120], ["A", 137]]);
  });

  it("leaves text of both directions in one piece", () => {
    const c = canvas();
    fillJustified(c.ctx, "12 \u05d0\u00a0\u05d1", 0, 0, 7, false);
    expect(c.drawn).toEqual([["12 \u05d0\u00a0\u05d1", 0]]);
  });

  it("leaves a line that is not justified in one piece", () => {
    const c = canvas();
    fillJustified(c.ctx, TEXT, 0, 0, 0, false);
    expect(c.drawn).toEqual([[TEXT, 0]]);
  });
});
