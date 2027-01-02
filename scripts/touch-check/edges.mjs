// What a keyboard, a host's page and a turned phone do to the tools for fingers: a word that is still
// being composed, an editor in somebody's dialog, in a web component, as tall as its document.
import assert from "node:assert/strict";
import { mountBar } from "./bar.mjs";
import { mountText } from "./selection.mjs";

/** `size` is one of "phone", "phone sideways", "tablet" and "tablet sideways". */
export async function checkEdges({ page, step, fingers, engine, at, size, shot }) {
  const isTablet = size.startsWith("tablet");
  const KEYS = { phone: 290, "phone sideways": 210, tablet: 330, "tablet sideways": 380 }[size];
  const name = (what) => `${at}: ${what}`;
  const until = (fn, arg) => {
    const { stack } = new Error();
    return page.waitForFunction(fn, arg, { timeout: 15_000 }).catch(async () => {
      await shot("edges-failed");
      throw Object.assign(new Error(`never came true: ${fn}`), { stack: stack.split("\n").slice(2).join("\n") });
    });
  };
  const hold = async (point) => {
    await fingers.press([point]);
    await page.waitForTimeout(560); // how long a finger rests is what is measured here
    await fingers.lift();
  };
  const tap = (label) => page.locator(`.cw-tb .cw-tb-btn[aria-label^="${label}"]`).first().tap();
  const press = (item) => page.locator(`.cw-touch-menu [data-item=${item}]`).tap();

  const cdp = engine === "chromium" ? await page.context().newCDPSession(page) : null;
  /** The keyboard shows a word that isn't finished. Only Chromium can really do it; elsewhere its events are made up. */
  const compose = (text) =>
    cdp
      ? cdp.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length })
      : page.evaluate((data) => {
          const field = document.activeElement;
          const fire = (type) => field.dispatchEvent(new CompositionEvent(type, { data, bubbles: true }));
          if (!window.composing) fire("compositionstart");
          window.composing = data;
          fire("compositionupdate");
        }, text);
  /** It is finished, if the browser still knows of it. */
  const finish = () =>
    page.evaluate((isReal) => {
      const field = document.activeElement;
      if (isReal) return field.blur();
      field.dispatchEvent(new CompositionEvent("compositionend", { data: window.composing, bubbles: true }));
      window.composing = "";
    }, !!cdp);
  const first = () => page.evaluate(() => h.getDocument().blocks[0].runs.map((r) => r.text).join(""));
  const WORDS = "Alpha bravo charlie delta echo";

  await step(name("a word that is still being composed is taken as it is before anything else is done"), async () => {
    const open = () =>
      page.evaluate(async ([mount, text]) => {
        await (0, eval)(`(${mount})`)();
        const doc = h.getDocument();
        const [p, ...rest] = doc.blocks;
        await wc.setDocument({ ...doc, blocks: [{ ...p, runs: [{ ...p.runs[0], text }] }, ...rest] });
        h = await wc.whenReady();
        await fingersCount();
        window.ed = __cw.editor;
        window.composing = "";
        // The pages of a browser share its clipboard, and another one copies and pastes at the same time.
        Object.defineProperty(navigator, "clipboard", { value: { write: async () => {}, writeText: async () => {} }, configurable: true });
      }, [String(mountText), WORDS]);
    /** With "hello" in front of "charlie", still underlined. `after` gives where that letter was before. */
    const start = async ({ writes = false, after = 0 } = {}) => {
      await open();
      if (writes && !isTablet) await tap("Edit");
      const point = await page.evaluate((after) => {
        const point = window.at("first", after);
        ed.setSelection({ anchor: { blockId: "first", offset: 12 }, focus: { blockId: "first", offset: 12 } });
        ed.focus();
        return point;
      }, after);
      await compose("hel");
      await compose("hello");
      assert.equal(await first(), "Alpha bravo hellocharlie delta echo");
      return point;
    };
    for (const [offset, word, without] of [[2, "Alpha", " bravo hellocharlie delta echo"], [22, "delta", "Alpha bravo hellocharlie  echo"]]) {
      const point = await start({ after: offset });
      await hold(word === "delta" ? [point[0] + 34, point[1]] : point);
      await until((w) => menu()?.includes("Cut") && selected().texts[0] === w, word);
      await press("cut");
      await until((w) => h.getDocument().blocks[0].runs.map((r) => r.text).join("").trim() === w.trim(), without);
      await finish();
      await page.evaluate(() => frames2());
      assert.equal((await first()).trim(), without.trim(), `after "${word}" was cut`);
      // What was done within a second is taken back together.
      await page.evaluate(() => ed.undo());
      assert(["Alpha bravo hellocharlie delta echo", WORDS].includes(await first()), `taking back the cut: ${await first()}`);
      await page.evaluate(() => ed.canUndo() && ed.undo());
      assert.equal(await first(), WORDS, "taking back the word");
    }
    // From the bar, by key and by the host, as well. The word goes on after it.
    await start({ writes: true });
    await tap("Bulleted list");
    await until(() => !!h.getDocument().blocks[0].style.list || JSON.stringify(h.getDocument().blocks[0]).includes("numId") || JSON.stringify(h.getDocument().blocks[0]).includes('"list'));
    await finish();
    assert.equal(await first(), "Alpha bravo hellocharlie delta echo", "after a tool of the bar");
    await start();
    await page.evaluate(() => ed.dispatch((s) => ({ ops: [{ type: "insertText", at: { blockId: "first", offset: 0 }, text: "So: " }], selectionAfter: s.selection, origin: "command" })));
    await finish();
    assert.equal(await first(), "So: Alpha bravo hellocharlie delta echo", "after an edit of the host's");
    // A keyboard that doesn't notice goes on with all of the word.
    await start();
    await page.evaluate(() => {
      const field = document.activeElement;
      ed.setSelection({ anchor: { blockId: "first", offset: 17 }, focus: { blockId: "first", offset: 17 } });
      const fire = (type, data) => field.dispatchEvent(new CompositionEvent(type, { data, bubbles: true }));
      fire("compositionupdate", "hellow");
      fire("compositionend", "hellow");
    });
    assert.equal(await first(), "Alpha bravo hellowcharlie delta echo", "the keyboard went on with the word");
    // Or it had only the sound of it until now.
    await open();
    await page.evaluate(() => {
      ed.setSelection({ anchor: { blockId: "first", offset: 12 }, focus: { blockId: "first", offset: 12 } });
      ed.focus();
      const field = document.activeElement;
      const fire = (type, data) => field.dispatchEvent(new CompositionEvent(type, { data, bubbles: true }));
      fire("compositionstart", "");
      fire("compositionupdate", "n");
      ed.dispatch((s) => ({ ops: [], selectionAfter: s.selection, origin: "command" }));
      for (const data of ["に", "にほん", "日本"]) fire("compositionupdate", data);
      fire("compositionend", "日本");
    });
    assert.match(await first(), /日本/, "what the keyboard made of the sound");
    // The arrows, Tab and F7 choose how it is written. They are not for the text.
    for (const [key, before, now] of [["ArrowDown", "にほん", "日本"], ["ArrowLeft", "きょうは", "今日は"], ["Tab", "にほん", "日本"], ["ArrowRight", "한", "한"], ["F7", "にほん", "ニホン"]]) {
      await start();
      await compose(before);
      if (cdp) await cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", key, code: key, windowsVirtualKeyCode: 229 });
      else await page.evaluate((key) => document.activeElement.dispatchEvent(new KeyboardEvent("keydown", { key, code: key, isComposing: true, bubbles: true, cancelable: true })), key);
      await compose(now);
      await finish();
      assert.equal(await first(), `Alpha bravo ${now}charlie delta echo`, `${key} while it is composed`);
    }
    // All suggestions accepted meanwhile: what goes is what was suggested, though there are more letters in front of it.
    await open();
    await page.evaluate(() => {
      const select = (from, to) => ed.setSelection({ anchor: { blockId: "first", offset: from }, focus: { blockId: "first", offset: to } });
      ed.setMode("suggest");
      select(12, 19);
      ed.dispatch((s) => ({ ops: [{ type: "deleteRange", blockId: "first", start: 12, end: 19 }], selectionAfter: s.selection, origin: "command" }));
      ed.setMode("edit");
      select(6, 6);
      ed.focus();
    });
    await compose("hello");
    await page.evaluate(() => ed.acceptAllSuggestions());
    await finish();
    assert.equal(await first(), "Alpha hellobravo  delta echo", "after all suggestions were accepted");
    await page.evaluate(() => { while (ed.canUndo()) ed.undo(); });
    assert.equal(await first(), WORDS, "and all of it taken back");
  });

  /** The caret in front of "charlie". */
  const openThere = () =>
    page.evaluate(async ([mount, text]) => {
      await (0, eval)(`(${mount})`)();
      const doc = h.getDocument();
      const [p, ...rest] = doc.blocks;
      await wc.setDocument({ ...doc, blocks: [{ ...p, runs: [{ ...p.runs[0], text }] }, ...rest] });
      h = await wc.whenReady();
      window.ed = __cw.editor;
      ed.setSelection({ anchor: { blockId: "first", offset: 12 }, focus: { blockId: "first", offset: 12 } });
      ed.focus();
      window.composing = "";
      window.runs = () => h.getDocument().blocks[0].runs;
    }, [String(mountText), WORDS]);

  await step(name("a syllable goes on where it is, whatever a command does meanwhile"), async () => {
    /** Some keyboards begin anew after we have touched the text, without an end before it. */
    const begin = () => page.evaluate(() => void document.activeElement.dispatchEvent(new CompositionEvent("compositionstart", { data: "", bubbles: true })));
    const dispatch = (ops, by = 0) => page.evaluate(([ops, by]) => ed.dispatch((s) => ({ ops, selectionAfter: { anchor: { ...s.selection.anchor, offset: s.selection.anchor.offset + by }, focus: { ...s.selection.focus, offset: s.selection.focus.offset + by } }, origin: "command" })), [ops, by]);
    const WITH = "Alpha bravo 한charlie delta echo";
    const commands = {
      "one that changes no text": [() => page.evaluate(() => ed.align("center")), WITH],
      "one that does nothing": [() => page.evaluate(() => ed.dispatch(() => null)), WITH],
      "one without a change": [() => dispatch([]), WITH],
      "the same selection again": [() => page.evaluate(() => ed.setSelection(ed.getSelection())), WITH],
      "text in front of it": [() => dispatch([{ type: "insertText", at: { blockId: "first", offset: 0 }, text: "So: " }], 4), `So: ${WITH}`],
      "text behind it": [() => dispatch([{ type: "insertText", at: { blockId: "first", offset: 20 }, text: "s" }]), "Alpha bravo 한charlies delta echo"],
    };
    for (const mode of ["edit", "suggest"]) for (const [what, [run, now]] of Object.entries(commands)) for (const isNew of [false, true]) {
      if (mode === "suggest" && (isNew || what !== "one that changes no text")) continue;
      await openThere();
      await page.evaluate((mode) => ed.setMode(mode), mode);
      await compose("ㅎ");
      await compose("하");
      const before = await page.evaluate(() => ed.canUndo());
      await run();
      if (/nothing|without|same/.test(what)) assert.equal(await page.evaluate(() => ed.canUndo()), before, `${what}: the syllable was recorded`);
      if (isNew) await begin();
      await compose("한");
      await run(); // a host may do so with every change
      await compose("하");
      await compose("한");
      await finish();
      assert.equal(await first(), now.replace("So: ", "So: So: ").replace("charlies", "charliess"), `${what}, ${mode}${isNew ? ", begun anew" : ""}`);
      await page.evaluate(() => ed.focus());
      await page.keyboard.type("!");
      assert.match(await first(), /한!/, `${what}: what is typed next`);
      await page.evaluate(() => { while (ed.canUndo()) ed.undo(); });
      assert.equal(await first(), WORDS, `${what}, ${mode}: all of it taken back`);
    }
    // Somebody takes back what was recorded of it: nothing of it is lost, and nothing else is touched.
    await openThere();
    await compose("하");
    await page.evaluate(() => ed.align("center"));
    await dispatch([{ type: "deleteRange", blockId: "first", start: 12, end: 13 }], -1);
    await compose("한");
    await finish();
    assert.equal(await first(), WITH, "its place was deleted");
  });

  await step(name("whatever a host and others do with every change, a word is there once and nothing else goes"), async () => {
    /** A host that hears of every change, and may answer each with one of its own. */
    const openHeard = () =>
      page.evaluate(async (mount) => {
        window.heard = () => {};
        await (0, eval)(`(${mount})`)({ customizeRibbon: (api) => api.addButton("home.font", { id: "own.ear", label: "x", tooltip: "x", onClick() {}, enabled: () => (heard(), true) }) });
        window.ed = __cw.editor;
        window.put = (id, offset) => ed.setSelection({ anchor: { blockId: id, offset }, focus: { blockId: id, offset } });
        const long = h.getDocument().blocks[0].runs.map((r) => r.text).join("").length;
        ed.dispatch((s) => ({ ops: [{ type: "deleteRange", blockId: "first", start: 0, end: long }, { type: "insertText", at: { blockId: "first", offset: 0 }, text: "ABCDEFGHIJ" }], selectionAfter: s.selection, origin: "command" }));
        window.edit = (op, by = 0) => ed.dispatch((s) => ({ ops: [op], selectionAfter: { anchor: { ...s.selection.anchor, offset: s.selection.anchor.offset + by }, focus: { ...s.selection.focus, offset: s.selection.focus.offset + by } }, origin: "command" }));
        /** `answer` to each of them, but not to what it changes itself. */
        window.answering = (answer) => {
          let busy = false;
          heard = () => {
            if (busy) return;
            busy = true;
            try { answer(); } finally { busy = false; }
          };
        };
        put("first", 3);
        ed.focus();
        const field = document.activeElement;
        window.fire = (type, data = "") => field.dispatchEvent(new CompositionEvent(`composition${type}`, { data, bubbles: true }));
        window.words = () => h.getDocument().blocks.slice(0, 1).map((b) => b.runs.map((r) => r.text).join(""))[0];
      }, String(mountText));
    // While the word ends, and the next one is somewhere else.
    await openHeard();
    assert.deepEqual(await page.evaluate(() => {
      fire("start");
      fire("update", "hello");
      answering(() => { heard = () => {}; ed.align("center"); });
      fire("end", "hello");
      const one = words();
      put("first", 12);
      fire("start");
      fire("update", "zz");
      fire("end", "zz");
      return [one, words()];
    }), ["ABChelloDEFGHIJ", "ABChelloDEFGzzHIJ"]);
    // Text in front of it, with every change.
    await openHeard();
    assert.match(await page.evaluate(() => {
      answering(() => edit({ type: "insertText", at: { blockId: "first", offset: 0 }, text: "." }, 1));
      fire("start");
      for (const data of ["ㅎ", "하", "한"]) fire("update", data);
      fire("end", "한");
      heard = () => {};
      return words();
    }), /^\.+ABC한DEFGHIJ$/);
    // Somebody writes in the middle of it, and there is a second command.
    await openHeard();
    assert.equal(await page.evaluate(() => {
      fire("start");
      fire("update", "he");
      ed.align("center");
      edit({ type: "insertText", at: { blockId: "first", offset: 4 }, text: "X" }, 1);
      fire("update", "hel");
      ed.align("right");
      fire("update", "hello");
      fire("end", "hello");
      return words();
    }), "ABChXelloDEFGHIJ");
    // What was recorded of it is deleted, beside a letter that is the same.
    await openHeard();
    assert.equal(await page.evaluate(() => {
      edit({ type: "insertText", at: { blockId: "first", offset: 3 }, text: "하" });
      fire("start");
      fire("update", "하");
      ed.align("center");
      edit({ type: "deleteRange", blockId: "first", start: 3, end: 4 }, -1);
      fire("update", "한");
      fire("end", "한");
      return words();
    }), "ABC한하DEFGHIJ");
    // Somebody else deletes the paragraph, long after the command: what comes then isn't put into the next one.
    await openHeard();
    const next = await page.evaluate(async () => {
      fire("start");
      fire("update", "にほ");
      ed.align("center");
      fire("update", "にほん");
      await new Promise((r) => setTimeout(r, 1700)); // longer than somebody who types waits, which is what is measured
      const doc = ed.getDocument();
      ed.applyRemote({ ...doc, blocks: doc.blocks.slice(1) }, [{ type: "removeBlock", blockId: "first" }]);
      fire("update", "日本語");
      fire("end", "日本語");
      return JSON.stringify(h.getDocument().blocks);
    });
    assert(!next.includes("日本語"), "it went into another paragraph");
    await page.getByText("日本語").first().waitFor();
  });

  await step(name("bold, chosen in the middle of a word, is for the letters after it"), async () => {
    for (const [key, chord] of [["bold", "b"], ["underline", "u"], ["italic", "i"]]) {
      await openThere();
      await compose("ㅎ");
      await compose("하");
      await page.evaluate((key) => document.activeElement.dispatchEvent(new KeyboardEvent("keydown", { key, code: `Key${key.toUpperCase()}`, [/Mac/.test(navigator.platform) ? "metaKey" : "ctrlKey"]: true, isComposing: true, bubbles: true, cancelable: true })), chord);
      await compose("한");
      await finish();
      await page.evaluate(() => ed.focus());
      await page.keyboard.type("x");
      const styles = await page.evaluate((key) => Object.fromEntries(["한", "x"].map((t) => [t, !!runs().find((r) => r.text.includes(t)).style[key]])), key);
      assert.deepEqual(styles, { 한: false, x: true }, key);
      assert.equal(await first(), "Alpha bravo 한xcharlie delta echo");
    }
  });

  await step(name("a word that is held far from the one being composed is the one under the finger"), async () => {
    const mount = (html) =>
      page.evaluate(async ([mount, html]) => {
        await (0, eval)(`(${mount})`)({ html });
        const doc = h.getDocument();
        const [p] = doc.blocks;
        await wc.setDocument({ ...doc, blocks: Array.from({ length: 150 }, (_, i) => ({ ...p, id: `n${i}`, runs: [{ ...p.runs[0], text: `Number${i}` }] })) });
        h = await wc.whenReady();
        await fingersCount();
        window.ed = __cw.editor;
        window.composing = "";
        ed.setSelection({ anchor: { blockId: "n0", offset: 3 }, focus: { blockId: "n0", offset: 3 } });
        ed.focus();
      }, [String(mountText), html]);
    for (const html of [undefined, `<div style="height:200px">Above</div><div id="c"></div><div style="height:900px">Below</div>`]) for (const way of ["hold", "tap"]) {
      await mount(html);
      if (way === "tap" && !isTablet) await tap("Edit");
      const place = await page.evaluate(async () => {
        const scroller = app.scrollHeight > app.clientHeight + 1 ? app : document.scrollingElement;
        window.scrolled = () => scroller.scrollTop;
        // What a new document has still to do can scroll as well.
        const go = async (top) => {
          for (let calm = 0; calm < 5; calm = Math.abs(scroller.scrollTop - top) < 2 ? calm + 1 : 0) {
            if (calm === 0) scroller.scrollTop = top;
            await frames2();
          }
        };
        window.goThere = () => go(2200);
        await go(2200);
        // A paragraph in the middle of what is seen. Asked now, as looking for a place ends the word.
        const r = app.getBoundingClientRect();
        const y = (Math.max(r.top, 0) + Math.min(r.bottom, innerHeight)) / 2;
        const all = Array.from({ length: 150 }, (_, i) => [`n${i}`, window.at(`n${i}`, 3)]).filter(([, p]) => p);
        const [id, point] = all.sort(([, a], [, b]) => Math.abs(a[1] - y) - Math.abs(b[1] - y))[0];
        ed.setSelection({ anchor: { blockId: "n0", offset: 3 }, focus: { blockId: "n0", offset: 3 } });
        await go(0);
        return { id, point };
      });
      await compose("hello");
      place.top = await page.evaluate(async () => (await goThere(), scrolled()));
      assert(place.top > 1000, `it only scrolled to ${place.top}`);
      if (way === "hold") await hold(place.point);
      else await page.touchscreen.tap(...place.point);
      await until((id) => ed.getSelection()?.focus.blockId === id, place.id);
      if (way === "hold") assert.equal(await page.evaluate(() => selected().texts[0]), `Number${place.id.slice(1)}`);
      assert(Math.abs((await page.evaluate(() => scrolled())) - place.top) < 2, `${way}: the page went from ${place.top} to ${await page.evaluate(() => scrolled())}`);
      await finish();
      assert.equal(await page.evaluate(() => h.getDocument().blocks[0].runs.map((r) => r.text).join("")), "Numhellober0");
    }
  });

  const restart = (options) => page.evaluate(mountBar, options);
  const write = async () => {
    await page.evaluate(() => select(3, 3));
    if (isTablet) await page.evaluate(() => ed.focus());
    else await tap("Edit");
    await until(() => state().isInText);
    await page.evaluate((n) => keys(n), KEYS);
  };
  const openAll = async () => {
    await tap("All tools");
    await until(() => state().sheet);
    if (!isTablet) await page.evaluate(() => keys(0));
  };
  /** What a finger would press there. */
  const isOnTop = (selector) => page.evaluate((s) => ((e) => ((r) => e.contains(document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2)))(e.getBoundingClientRect()))([...document.querySelectorAll(s)].find((e) => e.getClientRects().length)), selector);

  await step(name("in a dialog of the host's a word can be held, and what opens is in front of it"), async () => {
    for (const html of [
      `<div role="dialog" style="position:fixed;inset:0;z-index:3000;background:#fff"><div id="c" style="height:100%"></div></div>`,
      `<dialog style="position:fixed;inset:0;width:100%;height:100%;max-width:none;max-height:none;box-sizing:border-box;border:0;padding:0;margin:0"><div id="c" style="height:100%"></div></dialog>`,
      // Opened when the editor is there already, and moved as by an animation.
      `<dialog data-late style="position:fixed;left:12px;top:30px;width:calc(100% - 24px);height:calc(100% - 40px);max-width:none;max-height:none;box-sizing:border-box;border:0;padding:0;margin:0;transform:translateY(0)"><div id="c" style="height:100%"></div></dialog>`,
    ]) {
      const inWindow = async (what, selector) => {
        const [b, width, height] = await page.evaluate((s) => [document.querySelector(s).getBoundingClientRect().toJSON(), innerWidth, visualViewport.height], selector);
        assert(b.left >= 0 && b.top >= 0 && b.right <= width && b.bottom <= height, `${what} is at ${JSON.stringify(b)} in ${width} × ${height}`);
      };
      const openLate = () => page.evaluate(async () => (document.querySelector("dialog[data-late]")?.showModal(), await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)))));
      await page.evaluate(mountText, { html });
      await openLate();
      await hold(await page.evaluate(() => window.at("first", 12)));
      await until(() => menu() && selected().texts[0] === "shared");
      assert(await isOnTop(".cw-touch-menu"), "the menu is behind the dialog");
      await press("more");
      await page.locator(".cw-menu-touch").waitFor();
      assert(await isOnTop(".cw-menu-touch"), "the list is behind the dialog");
      await inWindow("the list", ".cw-menu-touch");
      await restart({ html });
      await openLate();
      await write();
      await tap("Font colour");
      await page.locator(".cw-pop").waitFor();
      assert(await isOnTop(".cw-pop"), "the colours are behind the dialog");
      await inWindow("the list of colours", ".cw-pop");
    }
  });

  await step(name("in a web component the menu goes along with the text, and nothing of ours stays there"), async () => {
    await page.evaluate(async (mount) => {
      window.wc?.destroy();
      window.wc = null;
      await (0, eval)(`(${mount})`)({ html: `<div style="height:60px"></div><div id="host"></div><div id="c" hidden></div><div style="height:900px"></div>` });
      const doc = h.getDocument();
      wc.destroy();
      const root = document.getElementById("host").attachShadow({ mode: "open" });
      root.innerHTML = `<div id="in" style="height:500px"></div>`;
      window.wc = new WordCanvas({ container: root.getElementById("in"), view: { zoom: 1 } });
      await wc.whenReady();
      root.prepend(...[...document.querySelectorAll("style")].filter((s) => !s.id.startsWith("cw-touch")).map((s) => s.cloneNode(true)));
      await wc.setDocument(doc);
      h = await wc.whenReady();
      window.ed = __cw.editor;
      window.app = root.querySelector(".cw-app");
      window.knob = (which) => ((r) => (r?.width ? [r.left, r.top] : null))(root.querySelector(`.cw-touch-handle-${which}`)?.lastElementChild?.getBoundingClientRect());
      while (!document.querySelector(".cw-touch-menu") || !root.querySelector(".cw-tb")) await new Promise((r) => setTimeout(r, 20));
      await frames2();
    }, String(mountText));
    await hold(await page.evaluate(() => window.at("first", 12)));
    await until(() => menu() && knob("start"));
    /** From the text to the menu. */
    const far = () => page.evaluate(() => document.querySelector(".cw-touch-menu").getBoundingClientRect().top - knob("start")[1]);
    const before = await far();
    await page.evaluate(() => scrollBy(0, 50));
    await until((before) => menu() && Math.abs(document.querySelector(".cw-touch-menu").getBoundingClientRect().top - knob("start")[1] - before) < 3, before);
    const left = await page.evaluate(() => {
      const { shadowRoot } = document.getElementById("host");
      const was = shadowRoot.querySelectorAll("style[id^=cw-touch]").length;
      wc.destroy();
      window.wc = null;
      return [was, shadowRoot.querySelectorAll("style[id^=cw-touch]").length, document.querySelectorAll("#cw-touch-bar, #cw-touch-seen, #cw-touch-beside").length];
    });
    assert.deepEqual(left, [1, 0, 0]);
  });

  await step(name("in an editor as tall as its document everything opens where one looks"), async () => {
    await restart({ html: `<div style="height:200px">Above</div><div id="c"></div><div style="height:900px">Below</div>` });
    await write();
    await page.evaluate(async (n) => (scrollTo(0, 1500), await keys(n)), KEYS);
    const seen = async (what, selector) => {
      await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
      const [b, top, low, height] = await page.evaluate((s) => [box(s), box(".cw-tb-top"), box(".cw-tb-low"), visualViewport.height], selector);
      assert(b && b.height > 80 && b.top >= (top?.bottom ?? 0) - 1 && b.bottom <= (low?.top ?? height) + 1, `${what} is at ${b?.top} to ${b?.bottom}, and seen is ${top?.bottom ?? 0} to ${low?.top ?? height}`);
    };
    for (const what of ["Insert", ...(isTablet ? [] : ["Font and paragraph"])]) {
      await page.locator(`.cw-tb:not([hidden]) .cw-tb-btn[aria-label="${what}"]`).tap();
      await until(() => state().sheet);
      await seen(what, ".cw-tb-sheet");
      await page.locator(`.cw-tb:not([hidden]) .cw-tb-btn[aria-label="${what}"]`).tap();
    }
    await openAll();
    await seen("the sheet", ".cw-tb-sheet");
    if (isTablet) return;
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: /^Comments and suggestions/ }).tap();
    await until(() => box(".cw-review.open"));
    await seen("the comments", ".cw-review");
  });

  await step(name("in an editor that grows with a short document the bar is above the keyboard from the first line on"), async () => {
    for (const html of [`<div id="c"></div>`, `<div style="height:80px">Above</div><div id="c"></div><div style="height:700px">Below</div>`]) {
      await restart({ html, empty: true });
      await write();
      const check = async (when) => {
        const [low, editor, seen] = await page.evaluate(() => [box(".cw-tb-low"), box(".wordcanvas-root"), visualViewport.height]);
        if (low) assert(Math.abs(low.bottom - Math.max(Math.min(seen, editor.bottom), editor.top + 100)) < 1.5, `${when}: the bar ends at ${low.bottom}, the keyboard begins at ${seen}, the editor ends at ${editor.bottom}`);
        const top = await page.evaluate(() => box(".cw-tb-top"));
        if (top) assert(Math.abs(top.top - Math.max(0, editor.top)) < 1.5, `${when}: the upper bar is at ${top.top}`);
      };
      await check("at first");
      await page.evaluate(() => ed.dispatch((s) => ({ ops: [{ type: "insertText", at: { blockId: "first", offset: 0 }, text: "Some words to fill more pages than one. ".repeat(150) }], selectionAfter: s.selection, origin: "command" })));
      await page.evaluate(async (n) => {
        while (root.getBoundingClientRect().height < innerHeight * 1.5) await new Promise((r) => requestAnimationFrame(r));
        await keys(n);
      }, KEYS);
      await check("with more text");
      await page.evaluate(() => keys(0));
      await check("without the keyboard");
    }
  });

  await step(name("whatever changes its size, the page around it is told of no error"), async () => {
    // What answers to a new size with another one in the same moment is reported to the page, where a host may listen for errors.
    await restart();
    await page.evaluate(() => {
      window.told = [];
      window.addEventListener("error", (e) => told.push(e.message));
    });
    for (const html of [`<div id="c" style="width:100%"></div>`, `<div id="c" style="position:fixed;inset:0"></div>`]) {
      await restart({ html });
      await write();
      const sizes = await page.evaluate(async (n) => {
        const c = document.querySelector("#c");
        const seen = [];
        for (const [width, height] of [["60%", n], ["100%", n], ["340px", 0], ["100%", n], ["50%", 0], ["100%", 0]]) {
          c.style.width = width;
          await keys(height);
          await keys(height); // what waits for a frame is done as well
          seen.push([width, height, Math.round(root.getBoundingClientRect().height), [...told]]);
        }
        return seen;
      }, KEYS);
      assert.deepEqual(await page.evaluate(() => told), [], JSON.stringify(sizes));
    }
  });

  if (isTablet) {
    await step(name("made narrow like a phone while somebody writes, it goes on writing"), async () => {
      const all = page.viewportSize();
      await restart();
      await write();
      await page.setViewportSize({ width: 390, height: 664 });
      await until(() => root.dataset.cwBar === "phone");
      await page.evaluate(() => keys(290));
      const now = await page.evaluate(() => state());
      assert.deepEqual([now.isInText, now.keyboard, now.low.includes("Bold")], [true, "text", true]);
      await page.keyboard.type("on");
      assert.match(await first(), /on/);
      await page.setViewportSize(all);
      await until(() => root.dataset.cwBar === "tablet");
      // Without the keyboard it is only read there, and stays that.
      await restart();
      await page.setViewportSize({ width: 390, height: 664 });
      await until(() => root.dataset.cwBar === "phone");
      assert.deepEqual(await page.evaluate(() => [state().keyboard, state().low]), ["none", []]);
      await page.setViewportSize(all);
    });
  }

  await step(name("a host's colours are used, light and dark"), async () => {
    await restart();
    const colours = await page.evaluate(() => {
      const css = Object.assign(document.createElement("style"), { textContent: ".wordcanvas-root{--cw-tb-bg:rgb(1, 2, 3);--cw-tb-fg:rgb(250, 251, 252)}" });
      document.head.prepend(css); // as from a page that loaded its styles before the editor
      const now = () => ((c) => `${c.backgroundColor} ${c.color}`)(getComputedStyle(root.querySelector(".cw-tb-top")));
      const was = document.documentElement.dataset.theme;
      const out = ["light", "dark"].map((t) => ((document.documentElement.dataset.theme = t), now()));
      if (was === undefined) delete document.documentElement.dataset.theme;
      else document.documentElement.dataset.theme = was;
      css.remove();
      return out;
    });
    assert.deepEqual(colours, Array(2).fill("rgb(1, 2, 3) rgb(250, 251, 252)"));
  });

  await step(name("with a real keyboard, of which a phone shows only a strip, the bar stays in view"), async () => {
    await restart();
    await write();
    await page.evaluate(() => keys(55));
    const [low, app, seen] = await page.evaluate(() => [box(".cw-tb-low"), box(".cw-app"), visualViewport.height]);
    assert(Math.abs((low ?? app).bottom - seen) < 1, `what is seen ends at ${seen}, the bar at ${low?.bottom}`);
  });

  if (!isTablet) {
    await step(name("a list that closes over the sheet doesn't call the keyboard up"), async () => {
      await restart();
      await write();
      const openColours = async () => {
        await openAll();
        await page.locator(".cw-tb-list .cw-tb-row", { hasText: /^Home$/ }).tap();
        await page.locator('.cw-tb-sheet [data-ribbon-item="home.font.font-colour"] button, .cw-tb-sheet button[data-ribbon-item="home.font.font-colour"]').last().tap();
        await page.locator(".cw-pop").waitFor();
        await page.evaluate(() => new Promise((r) => setTimeout(r, 30))); // it listens a moment after it has opened
      };
      await openColours();
      const beside = await page.evaluate(() => {
        const r = box(".cw-tb-sheet");
        for (let y = r.top + 8; y < r.bottom; y += 6) for (const x of [r.left + 6, r.right - 6]) if (document.elementFromPoint(x, y)?.closest(".cw-tb-sheet") && !document.elementFromPoint(x, y).closest("button")) return [x, y];
      });
      await page.touchscreen.tap(...beside);
      await until(() => !document.querySelector(".cw-pop"));
      assert.deepEqual(await page.evaluate(() => [state().isInText, state().sheet]), [false, true]);
      await page.locator(".cw-tb-sheet [aria-label=Close]").tap();
      await until(() => state().isInText && state().keyboard === "text");
      // With a colour chosen the text is there again, and its keyboard.
      await openColours();
      await page.locator('.cw-pop [title="#ff0000"], .cw-pop [aria-label*="ff0000"]').first().tap();
      await until(() => !state().sheet && state().isInText);
    });

    await step(name("the page is said when a finger moves it, and not beside the caret when the keyboard opens"), async () => {
      await restart();
      await page.evaluate(() => {
        window.said = 0;
        new MutationObserver(() => root.querySelector(".cw-tb-page").classList.contains("shown") && said++).observe(root.querySelector(".cw-tb-page"), { attributes: true });
        ed.setSelection({ anchor: { blockId: "line20", offset: 3 }, focus: { blockId: "line20", offset: 3 } });
      });
      await tap("Edit");
      await page.evaluate(async (n) => {
        const was = app.scrollTop;
        await keys(n);
        window.moved = app.scrollTop !== was;
        app.scrollTop += 40; // as a caret that comes into view does
        await keys(n);
      }, KEYS);
      assert.equal(await page.evaluate(() => said), 0);
      const [x, y] = await page.evaluate(() => ((b) => [b.left + b.width / 2, b.top + b.height * 0.7])(box(".cw-app")));
      await fingers.press([[x, y]]);
      for (let i = 1; i <= 6; i++) await fingers.move([[x, y - i * 12]]);
      if (!cdp) await page.evaluate(() => void (app.scrollTop += 60)); // there the browser doesn't scroll by these
      await until(() => said > 0);
      await fingers.lift();
    });
  }

  if (size === "phone") {
    await step(name("opened to write, or after a look at it, the text gets large enough as well"), async () => {
      const zoom = () => page.evaluate(() => ed.getZoom());
      const tapText = async () => page.touchscreen.tap(...(await page.evaluate(() => ((b) => [b.left + b.width / 2, b.top + b.height / 4])(box(".cw-app")))));
      const isLarge = () => until(() => ed.getZoom() * 16 >= 11.9);
      await restart({ empty: true, touch: { bar: { opens: "writing" } } });
      const all = await zoom();
      assert(all < 0.5);
      await tapText();
      await isLarge();
      await restart();
      await write();
      await page.evaluate(() => ed.setMode("view"));
      await until((all) => Math.abs(ed.getZoom() - all) < 0.01, all);
      await page.evaluate(() => ed.setMode("edit"));
      await isLarge();
    });

    await step(name("who begins to write can read what they write, and sees the whole page after it"), async () => {
      const zoom = () => page.evaluate(() => ed.getZoom());
      await restart();
      const all = await zoom();
      assert(all < 0.5, `it opens at ${all}`);
      await write();
      assert((await zoom()) * 16 >= 11.9, `text of ${(await zoom()) * 16} points`);
      const inView = () => page.evaluate(() => ((c, a, l) => c.left >= a.left && c.right <= a.right && c.top >= a.top && c.bottom <= l.top)(box(".cw-caret"), box(".cw-app"), box(".cw-tb-low")));
      assert(await inView(), "the caret is out of view");
      await shot("edges-writing");
      await page.keyboard.type("and so many more words that the line goes on beyond the edge of the phone ");
      await page.evaluate((n) => keys(n), KEYS);
      assert(await inView(), "the caret went out of view");
      await tap("Done");
      await page.evaluate(() => keys(0));
      assert(Math.abs((await zoom()) - all) < 0.01, `${await zoom()} after it, and ${all} before`);
      // Without a keyboard that slides in, and at the start of a line that the middle of the page is far from.
      const caretAt = (id, offset) => page.evaluate(([id, offset]) => {
        const at = { blockId: id, offset };
        ed.setSelection({ anchor: at, focus: at });
      }, [id, offset]);
      await restart();
      await caretAt("line25", 1);
      await tap("Edit");
      assert(await inView(), `the caret is out of view before the keyboard comes: ${JSON.stringify(await page.evaluate(() => [box(".cw-caret"), box(".cw-app"), box(".cw-tb-low"), ed.getZoom()]))}`);
      // The size is chosen once: not anew with smaller text at the caret, when the keyboard gets lower.
      await restart();
      await page.evaluate(() => {
        ed.setSelection({ anchor: { blockId: "line22", offset: 0 }, focus: { blockId: "line22", offset: 8 } });
        ed.setCharStyle({ fontSizePx: 10 });
      });
      await caretAt("line20", 3);
      await tap("Edit");
      const writing = await zoom();
      await caretAt("line22", 2);
      await page.evaluate((n) => keys(n), KEYS);
      await page.evaluate((n) => keys(n), KEYS - 40);
      assert.equal(await zoom(), writing, "the page changed its size with the keyboard");
      // Who only looks doesn't write: a tap leaves the page as it is, also when it was opened to write.
      await restart({ mode: "view", touch: { bar: { opens: "writing" } } });
      await page.touchscreen.tap(...(await page.evaluate(() => ((b) => [b.left + b.width / 2, b.top + b.height / 2])(box(".cw-app")))));
      await page.evaluate(() => new Promise((r) => setTimeout(r)));
      assert.equal(await zoom(), all, "a tap zoomed for somebody who only looks");
      // Where the host's page scrolls, the text stays where one looks, too, and isn't under the bar.
      await restart({ html: `<div style="height:200px">Above</div><div id="c"></div><div style="height:900px">Below</div>` });
      await page.evaluate(() => {
        const at = { blockId: "line75", offset: 3 };
        ed.setSelection({ anchor: at, focus: at });
        ed.focus();
        ed.revealBlock("line75");
      });
      await tap("Edit");
      await page.evaluate((n) => keys(n), KEYS);
      await page.keyboard.type("so");
      const spot = () => page.evaluate(() => [box(".cw-caret"), box(".cw-tb-top"), box(".cw-tb-low")]);
      const [c, , low] = await spot();
      assert(c.top > 0 && c.bottom <= low.top, `the line is at ${c.top} to ${c.bottom}, the bar at ${low.top}`);
      await tap("Done");
      await page.evaluate(() => keys(0));
      const [after, top] = await spot();
      assert(Math.abs((await zoom()) - all) < 0.01 && after.top >= top.bottom && after.bottom <= 664, `"Done" left the text at ${after.top}, and the upper bar at ${top.top}`);
      // Who scrolls up to read something of the host's and types on sees what they type.
      for (const height of ["560px", "auto"]) {
        await restart({ html: `<div style="height:900px">Above</div><div id="c" style="height:${height}"></div><div style="height:900px">Below</div>` });
        await page.evaluate(() => scrollTo(0, 850));
        await write();
        await page.evaluate(() => (scrollTo(0, 0), new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)))));
        await page.keyboard.type("x");
        await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
        const [c, top, low] = await spot();
        assert(c.top >= top.bottom - 1 && c.bottom <= low.top + 1, `${height}: the letter is at ${c.top}, between bars at ${top.bottom} and ${low.top}`);
      }
      // Somebody who zooms has chosen.
      await restart();
      await page.evaluate(() => ed.setZoom(0.6));
      await write();
      assert.equal(await zoom(), 0.6);
      await tap("Done");
      await restart();
      await write();
      await page.evaluate(() => ed.setZoom(1.3));
      await tap("Done");
      assert.equal(await zoom(), 1.3);
      for (const options of [{ view: { zoom: 0.5 } }, { touch: { bar: { zoomsToWrite: false } } }]) {
        await restart(options);
        const before = await zoom();
        await write();
        assert.equal(await zoom(), before, JSON.stringify(options));
      }
    });
  }

  await step(name("in an iframe the tools are at the top, as it can't be known what the keyboard covers"), async () => {
    if (isTablet) return; // they are there anyway
    await page.evaluate(() => {
      window.wc?.destroy();
      window.wc = null;
      document.body.innerHTML = `<iframe src="/" style="display:block;border:0;width:100%;height:${innerHeight}px"></iframe>`;
    });
    await page.waitForFunction(() => document.querySelector("iframe").contentWindow.WordCanvas);
    const inner = page.frames()[1];
    await inner.evaluate(async () => {
      document.body.innerHTML = `<div id="c" style="position:fixed;inset:0"></div>`;
      window.wc = new WordCanvas({ container: document.getElementById("c") });
      await wc.whenReady();
      while (!document.querySelector(".cw-tb")) await new Promise((r) => setTimeout(r, 20));
    });
    await inner.locator('.cw-tb [aria-label="Edit"]').tap();
    await inner.waitForFunction(() => document.querySelector(".cw-tb-low").offsetHeight > 0);
    const [top, low, text] = await inner.evaluate(() => [".cw-tb-top", ".cw-tb-low", ".cw-app"].map((s) => ((r) => [r.top, r.bottom])(document.querySelector(s).getBoundingClientRect())));
    assert.equal(low[0], top[1]);
    assert(text[0] >= low[1], "the text is under the tools");
  });

  await step(name("a tap on a margin, where no caret goes, has no menu"), async () => {
    await page.evaluate(mountText);
    await page.evaluate(() => {
      ed.setSelection({ anchor: { blockId: "first", offset: 3 }, focus: { blockId: "first", offset: 3 } });
      ed.focus();
    });
    const caret = await page.evaluate(() => ((r) => [r.left + 1, r.top + r.height / 2])(ed.getSelectionAnchorRect()));
    const page0 = await page.evaluate(() => document.querySelector("[data-page]").getBoundingClientRect().top);
    await page.touchscreen.tap(caret[0], page0 + 20);
    await page.evaluate(() => frames2());
    assert.equal(await page.evaluate(() => menu()), null, "a tap on the header");
    await page.waitForTimeout(600); // or the next one is the second of two
    await page.touchscreen.tap(...caret);
    await until(() => menu()?.includes("Paste"));
  });

  await step(name("a pencil pulls the handles like a finger"), async () => {
    await page.evaluate(mountText);
    await hold(await page.evaluate(() => window.at("first", 12)));
    await until(() => menu()?.includes("Comment") && knob("start"));
    await page.evaluate(async () => {
      document.querySelector(".cw-touch-handle-start").dispatchEvent(new PointerEvent("pointerdown", { pointerType: "pen", bubbles: true, composed: true }));
      await frames2();
    });
    assert(await page.evaluate(() => knob("start")), "the handles went away under a pencil");
  });

  await step(name("a comment can be written at once, and a phone's own way to select is only on in what is written in"), async () => {
    await page.evaluate(mountText);
    await hold(await page.evaluate(() => window.at("first", 12)));
    await until(() => menu()?.includes("Comment"));
    const at = await page.evaluate(() => {
      document.querySelector(".cw-touch-menu [data-item=comment]").click();
      return document.activeElement.tagName; // within the tap, as an iPhone wants it
    });
    assert.equal(at, "TEXTAREA");
    await page.keyboard.type("Seen");
    assert.equal(await page.evaluate(() => document.activeElement.value), "Seen");
    assert.deepEqual(await page.evaluate(() => [app, document.querySelector('[aria-label="Document editor"]'), document.activeElement].map((e) => getComputedStyle(e).webkitUserSelect)), ["none", "text", "text"]);
  });

  await step(name("an editor of the same page that keeps the ribbon keeps its own sizes"), async () => {
    await page.evaluate(async (mount) => {
      await (0, eval)(`(${mount})`)({ html: `<div id="c" style="height:330px"></div><div id="d" style="height:330px"></div>` });
      window.other = new WordCanvas({ container: document.getElementById("d"), touch: { bar: false } });
      await other.whenReady();
    }, String(mountBar));
    const height = async (open) => {
      await page.evaluate(open);
      const box = page.locator(".cw-swatches button").first();
      await box.waitFor();
      const { height } = await box.boundingBox();
      await page.evaluate(() => new Promise((r) => setTimeout(r, 30)));
      await page.keyboard.press("Escape");
      await until(() => !document.querySelector(".cw-pop"));
      return height;
    };
    const use = (id) => page.evaluate((id) => document.querySelector(`#${id} .cw-app`).dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, composed: true })), id);
    const open = (id) => `[...document.querySelectorAll('#${id} [data-ribbon-item="home.font.font-colour"] button, #${id} button[data-ribbon-item="home.font.font-colour"]')].at(-1).click()`;
    await use("d");
    assert((await height(open("d"))) < 40);
    await use("c");
    assert.equal(await height(open("c")), 44);
    await page.evaluate(() => other.destroy());
  });

  await step(name("the text stays where it is when the bar comes late"), async () => {
    let come;
    const late = new Promise((r) => (come = r));
    await page.route(/touchBar/, async (route) => (await late, route.continue()));
    await page.reload();
    await page.waitForFunction(() => window.WordCanvas);
    const top = () => page.evaluate(() => document.querySelector(".cw-app").getBoundingClientRect().top);
    await page.evaluate(() => {
      document.body.innerHTML = `<div id="c" style="position:fixed;inset:0"></div>`;
      window.wc = new WordCanvas({ container: document.getElementById("c") });
      return wc.whenReady().then(() => {});
    });
    const before = await top();
    assert.equal(await page.evaluate(() => document.querySelector(".cw-tb")), null);
    come();
    await until(() => document.querySelector(".cw-tb"));
    assert.equal(await top(), before);
    await page.unroute(/touchBar/);
  });
}
