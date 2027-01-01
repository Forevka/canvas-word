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
        window.ed = __cw.editor;
        window.composing = "";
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
    ]) {
      await page.evaluate(mountText, { html });
      await hold(await page.evaluate(() => window.at("first", 12)));
      await until(() => menu() && selected().texts[0] === "shared");
      assert(await isOnTop(".cw-touch-menu"), "the menu is behind the dialog");
      await press("more");
      await page.locator(".cw-menu-touch").waitFor();
      assert(await isOnTop(".cw-menu-touch"), "the list is behind the dialog");
      await restart({ html });
      await write();
      await tap("Font colour");
      await page.locator(".cw-pop").waitFor();
      assert(await isOnTop(".cw-pop"), "the colours are behind the dialog");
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
    await hold(await page.evaluate(() => window.at("second", 5)));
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
      await page.evaluate(() => frames2?.());
      const [b, top, low, height] = await page.evaluate((s) => [box(s), box(".cw-tb-top"), box(".cw-tb-low"), visualViewport.height], selector);
      assert(b && b.height > 100 && b.top >= (top?.bottom ?? 0) - 1 && b.bottom <= (low?.top ?? height) + 1, `${what} is at ${b?.top} to ${b?.bottom}, and seen is ${top?.bottom ?? 0} to ${low?.top ?? height}`);
    };
    for (const what of ["Insert", ...(isTablet ? [] : ["Font and paragraph"])]) {
      await tap(what);
      await until(() => state().sheet);
      await seen(what, ".cw-tb-sheet");
      await tap(what);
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
      await page.evaluate(async (n) => (await new Promise((r) => setTimeout(r, 50)), await keys(n)), KEYS);
      await check("with more text");
      await page.evaluate(() => keys(0));
      await check("without the keyboard");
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
      // Somebody who zooms has chosen.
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
