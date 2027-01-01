// Regression coverage for the keyboard-layout i18n bug: the built-in editing
// chords (Ctrl+Z/Y/B/I/U, Ctrl+Enter) matched on KeyboardEvent.key, which carries
// the LAYOUT-PRODUCED character — so on a Ukrainian layout the physical Z key emits
// 'я' and Undo was silently dead. This bug is invisible on a Latin layout, which is
// exactly why it survived, so these tests synthesise non-Latin events explicitly.

import { describe, it, expect, vi } from "vitest";
import { createKeymapHandler, isForComposing, KEYMAP_ENTRIES, type KeymapDeps } from "./keymap";

function setup() {
  const deps: KeymapDeps = {
    dispatch: vi.fn(),
    insert: vi.fn(),
    undo: vi.fn(),
    redo: vi.fn(),
    toggleStyle: vi.fn(),
    setCharStyle: vi.fn(),
    toggleBaseline: vi.fn(),
    stepFontSize: vi.fn(),
    align: vi.fn(),
    indent: vi.fn(),
    editLink: vi.fn(),
    comment: vi.fn(),
    cite: vi.fn(),
    spelling: vi.fn(),
    canEdit: () => true,
    canComment: () => true,
    canCite: () => true,
    canCheckSpelling: () => false,
  };
  return { handle: createKeymapHandler(deps), deps };
}

/** A KeyboardEvent-shaped stub: `key` is the produced character, `code` the physical
 *  position. Only the fields the handler reads are provided. */
const kev = (
  key: string,
  code: string,
  mods: Partial<{ ctrlKey: boolean; metaKey: boolean; shiftKey: boolean; altKey: boolean }> = {},
) =>
  ({ key, code, ctrlKey: false, metaKey: false, shiftKey: false, altKey: false, preventDefault: vi.fn(), ...mods }) as unknown as KeyboardEvent;

describe("createKeymapHandler under non-Latin keyboard layouts", () => {
  it("Ctrl+Z undoes even though the physical Z emits 'я' (Ukrainian layout)", () => {
    const { handle, deps } = setup();
    const e = kev("я", "KeyZ", { ctrlKey: true });
    handle(e);
    expect(deps.undo).toHaveBeenCalledTimes(1);
    expect(deps.redo).not.toHaveBeenCalled();
    expect(e.preventDefault).toHaveBeenCalled();
  });

  it("Ctrl+Shift+Z redoes on a Cyrillic layout", () => {
    const { handle, deps } = setup();
    handle(kev("я", "KeyZ", { ctrlKey: true, shiftKey: true }));
    expect(deps.redo).toHaveBeenCalledTimes(1);
  });

  it("Ctrl+Y redoes when the physical Y emits 'н'", () => {
    const { handle, deps } = setup();
    handle(kev("н", "KeyY", { ctrlKey: true }));
    expect(deps.redo).toHaveBeenCalledTimes(1);
  });

  it("Ctrl+B/I/U toggle bold/italic/underline via physical position", () => {
    const { handle, deps } = setup();
    handle(kev("и", "KeyB", { ctrlKey: true }));
    handle(kev("ш", "KeyI", { ctrlKey: true }));
    handle(kev("г", "KeyU", { ctrlKey: true }));
    expect(deps.toggleStyle).toHaveBeenNthCalledWith(1, "bold");
    expect(deps.toggleStyle).toHaveBeenNthCalledWith(2, "italic");
    expect(deps.toggleStyle).toHaveBeenNthCalledWith(3, "underline");
  });

  it("a Dvorak Ctrl+Z (produced 'z' on the physical ';' key) still undoes via the key path", () => {
    const { handle, deps } = setup();
    handle(kev("z", "KeySemicolon", { ctrlKey: true }));
    expect(deps.undo).toHaveBeenCalledTimes(1);
  });

  it("a plain Latin Ctrl+Z still undoes (no regression)", () => {
    const { handle, deps } = setup();
    handle(kev("z", "KeyZ", { ctrlKey: true }));
    expect(deps.undo).toHaveBeenCalledTimes(1);
  });

  it("does nothing without the Ctrl/Meta modifier", () => {
    const { handle, deps } = setup();
    handle(kev("я", "KeyZ")); // no modifier — a literal keystroke
    expect(deps.undo).not.toHaveBeenCalled();
  });
});

// Windows reports AltGr as Ctrl+Alt, so on the layouts that need AltGr to type
// their own alphabet the physical-position fallback above would claim those
// keystrokes: AltGr+Z on Polish produces 'ż' with code 'KeyZ' and ctrlKey set,
// which looks exactly like Ctrl+Z. The character must win — a chord requires
// Ctrl WITHOUT Alt.
describe("createKeymapHandler does not claim AltGr keystrokes", () => {
  it("AltGr+Z typing 'ż' (Polish) neither undoes nor swallows the character", () => {
    const { handle, deps } = setup();
    const e = kev("ż", "KeyZ", { ctrlKey: true, altKey: true });
    handle(e);
    expect(deps.undo).not.toHaveBeenCalled();
    expect(e.preventDefault).not.toHaveBeenCalled();
  });

  it("AltGr+B/I/U type their characters instead of toggling formatting", () => {
    const { handle, deps } = setup();
    handle(kev("ḃ", "KeyB", { ctrlKey: true, altKey: true }));
    handle(kev("į", "KeyI", { ctrlKey: true, altKey: true }));
    handle(kev("ų", "KeyU", { ctrlKey: true, altKey: true }));
    expect(deps.toggleStyle).not.toHaveBeenCalled();
  });

  it("still fires a real Ctrl chord when Alt is absent", () => {
    const { handle, deps } = setup();
    handle(kev("ż", "KeyZ", { ctrlKey: true }));
    expect(deps.undo).toHaveBeenCalledTimes(1);
  });
});

describe("the shortcuts of a word processor", () => {
  const ctrl = { ctrlKey: true };
  const shift = { ctrlKey: true, shiftKey: true };
  const alt = { ctrlKey: true, altKey: true };
  /** What a key does: the name of the dependency it calls, and with what. */
  const does = (e: KeyboardEvent, over: Partial<KeymapDeps> = {}): string => {
    const { deps } = setup();
    Object.assign(deps, over);
    createKeymapHandler(deps)(e);
    const calls = Object.entries(deps).flatMap(([name, f]) => (vi.isMockFunction(f) ? f.mock.calls.map((args) => (name === "dispatch" ? name : `${name} ${args.join(" ")}`)) : []));
    expect(vi.mocked(e.preventDefault).mock.calls.length > 0).toBe(calls.length > 0);
    return calls.join(", ");
  };

  it("align, indent, sizes, baseline, link", () => {
    expect(does(kev("l", "KeyL", ctrl))).toBe("align left");
    expect(does(kev("у", "KeyE", ctrl))).toBe("align center");
    expect(does(kev("m", "KeyM", ctrl))).toBe("indent 1");
    expect(does(kev("M", "KeyM", shift))).toBe("indent -1");
    expect(does(kev(">", "Period", shift))).toBe("stepFontSize 1 preset");
    expect(does(kev("Б", "Comma", shift))).toBe("stepFontSize -1 preset");
    expect(does(kev("]", "BracketRight", ctrl))).toBe("stepFontSize 1 point");
    expect(does(kev("=", "Equal", ctrl))).toBe("toggleBaseline sub");
    expect(does(kev("+", "Equal", shift))).toBe("toggleBaseline super");
    expect(does(kev("k", "KeyK", ctrl))).toBe("editLink ");
    expect(does(kev("X", "KeyX", shift))).toBe("toggleStyle strikethrough");
    expect(does(kev("%", "Digit5", { altKey: true, shiftKey: true }))).toBe("toggleStyle strikethrough");
    expect(does(kev("m", "KeyM", alt))).toBe("comment ");
    expect(does(kev("с", "KeyC", alt))).toBe("cite ");
    expect(does(kev(" ", "Space", ctrl))).toMatch(/^setCharStyle/);
    expect(does(kev("&", "Digit7", shift))).toBe("dispatch");
  });

  it("headings by the digit keys, also on a French keyboard and a Mac", () => {
    expect(does(kev("1", "Digit1", alt))).toBe("dispatch");
    expect(does(kev("é", "Digit2", alt))).toBe("dispatch");
    expect(does(kev("™", "Digit2", { metaKey: true, altKey: true }))).toBe("dispatch");
  });

  it("leaves what AltGr types: German ², Polish ć, French ~, a µ", () => {
    expect(does(kev("²", "Digit2", alt))).toBe("");
    expect(does(kev("~", "Digit2", alt))).toBe("");
    expect(does(kev("µ", "KeyM", alt))).toBe("");
    expect(does(kev("ć", "KeyC", alt))).toBe("");
    expect(does(kev("đ", "KeyD", alt))).toBe("");
    expect(does({ ...kev("1", "Digit1", alt), getModifierState: () => true } as unknown as KeyboardEvent)).toBe("");
  });

  it("leaves the browser its own keys, and the zoom of a German keyboard", () => {
    expect(does(kev("R", "KeyR", shift))).toBe("");
    expect(does(kev("I", "KeyI", shift))).toBe("");
    expect(does(kev("+", "BracketRight", ctrl))).toBe("");
  });

  it("does nothing in view mode but what a commenter may", () => {
    const view = { canEdit: () => false };
    expect(does(kev("r", "KeyR", ctrl), view)).toBe("");
    expect(does(kev("m", "KeyM", alt), view)).toBe("comment ");
    expect(does(kev("m", "KeyM", alt), { ...view, canComment: () => false })).toBe("");
    expect(does(kev("c", "KeyC", alt), { canCite: () => false })).toBe("");
    expect(does(kev("F7", "F7"))).toBe(""); // the browser's, without a spellcheck
    expect(does(kev("F7", "F7"), { canCheckSpelling: () => true })).toBe("spelling ");
  });

  it("gives way to a shortcut of the host's, except for the first few", () => {
    const host = { isHostShortcut: () => true };
    expect(does(kev("k", "KeyK", ctrl), host)).toBe("");
    expect(does(kev("b", "KeyB", ctrl), host)).toBe("toggleStyle bold");
  });

  it("never takes the same keys for two things", () => {
    const chords = KEYMAP_ENTRIES.flatMap((e) => [e.chord, ...(e.also ? [e.also] : [])]);
    expect(new Set(chords).size).toBe(chords.length);
  });
});

describe("keys while a word is composed", () => {
  const press = (key: string, more: Partial<KeyboardEvent> = {}) => ({ key, isComposing: true, keyCode: 229, ctrlKey: false, metaKey: false, ...more });
  it("leaves Ctrl+J, K and L to the Japanese keyboard of a Mac, and ⌘ to us", () => {
    for (const key of ["j", "k", "l", "u"]) {
      expect(isForComposing(press(key, { ctrlKey: true }), true)).toBe(true);
      expect(isForComposing(press(key, { metaKey: true }), true)).toBe(false);
      expect(isForComposing(press(key, { ctrlKey: true }), false)).toBe(false);
    }
  });
  it("leaves arrows and the like to it everywhere, and nothing once the word is over", () => {
    for (const onMac of [true, false]) {
      expect(isForComposing(press("ArrowDown", { ctrlKey: true }), onMac)).toBe(true);
      expect(isForComposing(press("Tab"), onMac)).toBe(true);
      expect(isForComposing(press("j", { ctrlKey: true, isComposing: false, keyCode: 74 }), onMac)).toBe(false);
    }
  });
});
