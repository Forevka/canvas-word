import { describe, expect, it } from "vitest";
import { placeForList, shortName, touchLayoutFor, unseen } from "./touchLayout";

describe("how the tools are laid out for fingers", () => {
  it("goes by the editor's width, and by the screen's short side where it is wide", () => {
    expect([[390, 390], [599, 800], [750, 390], [820, 820], [1180, 820]].map(([w, s]) => touchLayoutFor(w!, s!))).toEqual(["phone", "phone", "sideways", "tablet", "tablet"]);
  });

  it("leaves out what a keyboard covers, unless hardly anything would be left", () => {
    expect(unseen({ top: 0, bottom: 664 }, { top: 0, bottom: 374 })).toEqual({ top: 0, bottom: 290 });
    expect(unseen({ top: 0, bottom: 664 }, { top: 60, bottom: 434 })).toEqual({ top: 60, bottom: 230 });
    expect(unseen({ top: 310, bottom: 700 }, { top: 0, bottom: 374 })).toEqual({ top: 0, bottom: 0 });
    expect(unseen({ top: 0, bottom: 342 }, { top: 0, bottom: 122 })).toEqual({ top: 0, bottom: 220 }); // sideways, with a high keyboard
  });

  it("puts a list under its button, over it, or where there is room for neither over all", () => {
    const seen = { top: 0, bottom: 374 };
    expect(placeForList(200, { top: 0, bottom: 44 }, seen)).toEqual({ top: 47, maxHeight: 321 });
    expect(placeForList(200, { top: 326, bottom: 374 }, seen)).toEqual({ top: 123, maxHeight: 317 });
    expect(placeForList(900, { top: 326, bottom: 374 }, seen)).toEqual({ top: 6, maxHeight: 317 });
    expect(placeForList(400, { top: 118, bottom: 162 }, { top: 0, bottom: 162 })).toEqual({ top: 6, maxHeight: 150 });
  });

  it("names a tool without its keys and explanations", () => {
    expect(["Bold (Ctrl+B)", "Format painter (double-click = sticky)", "Review pane — comments and suggestions", "Date (today)"].map(shortName)).toEqual(["Bold", "Format painter", "Review pane", "Date (today)"]);
  });
});
