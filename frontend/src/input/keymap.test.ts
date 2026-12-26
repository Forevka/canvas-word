// Regression coverage for the keyboard-layout i18n bug: the built-in editing
// chords (Ctrl+Z/Y/B/I/U, Ctrl+Enter) matched on KeyboardEvent.key, which carries
// the LAYOUT-PRODUCED character — so on a Ukrainian layout the physical Z key emits
// 'я' and Undo was silently dead. This bug is invisible on a Latin layout, which is
// exactly why it survived, so these tests synthesise non-Latin events explicitly.

import { describe, it, expect, vi } from "vitest";
import { createKeymapHandler, isCitationChord, type KeymapDeps } from "./keymap";

function setup() {
  const deps: KeymapDeps = { dispatch: vi.fn(), undo: vi.fn(), redo: vi.fn(), toggleStyle: vi.fn() };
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

describe("isCitationChord (Ctrl+Alt+C)", () => {
  const press = (key: string, code: string, mods: object, altGr = false): KeyboardEvent =>
    ({ key, code, ctrlKey: false, metaKey: false, shiftKey: false, altKey: false, getModifierState: (m: string) => altGr && m === "AltGraph", ...mods }) as unknown as KeyboardEvent;
  const ctrlAlt = { ctrlKey: true, altKey: true };

  it("is that key on any layout, and Cmd+Option+C on a Mac", () => {
    expect(isCitationChord(press("c", "KeyC", ctrlAlt), false)).toBe(true);
    expect(isCitationChord(press("с", "KeyC", ctrlAlt), false)).toBe(true); // Ukrainian
    expect(isCitationChord(press("ç", "KeyC", { metaKey: true, altKey: true }), true)).toBe(true);
  });

  it("leaves AltGr its letters, and other chords alone", () => {
    expect(isCitationChord(press("ć", "KeyC", ctrlAlt), false)).toBe(false); // Polish
    expect(isCitationChord(press("c", "KeyC", ctrlAlt, true), false)).toBe(false);
    expect(isCitationChord(press("c", "KeyC", { ctrlKey: true }), false)).toBe(false);
    expect(isCitationChord(press("c", "KeyC", { ...ctrlAlt, shiftKey: true }), false)).toBe(false);
  });
});
