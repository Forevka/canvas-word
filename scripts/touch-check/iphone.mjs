// What Chrome on a real iPhone did and no browser without one does: it was measured there, and is made up here (docs/MOBILE.md).
import assert from "node:assert/strict";
import { mountBar } from "./bar.mjs";

export async function checkIphone({ page, step, fingers, at, size, shot }) {
  const isTablet = size.startsWith("tablet");
  const KEYS = { phone: 331, "phone sideways": 210, tablet: 400, "tablet sideways": 380 }[size];
  const SHIFT = { phone: 214, "phone sideways": 110, tablet: 214, "tablet sideways": 214 }[size];
  const name = (what) => `${at}: ${what}`;
  const until = (fn, arg) => {
    const { stack } = new Error();
    return page.waitForFunction(fn, arg, { timeout: 15_000 }).catch(async () => {
      await shot("iphone-failed");
      throw Object.assign(new Error(`never came true: ${fn}`), { stack: stack.split("\n").slice(2).join("\n") });
    });
  };
  const restart = (options) =>
    page.evaluate(async ([mount, options]) => {
      await (0, eval)(`(${mount})`)(options);
      /** What is seen of the window, by the rects: an iPhone's own start where its page does. */
      window.seen = () => ((top) => ({ top, bottom: top + visualViewport.height }))(visualViewport.pageTop - scrollY);
      window.part = (s) => [...document.querySelectorAll(s), ...(root.getRootNode() === document ? [] : root.getRootNode().querySelectorAll(s))].find((e) => e.getClientRects().length)?.getBoundingClientRect();
      /** Whether all of it is between the bars, or the bar and the keyboard. */
      window.isFree = (s) => {
        const [r, { top, bottom }, up, low] = [window.part(s), seen(), window.part(".cw-tb-top"), window.part(".cw-tb-low")];
        return !!r && r.height > 20 && r.top >= Math.max(top, up?.bottom ?? top) - 1 && r.bottom <= Math.min(bottom, low?.top ?? bottom) + 1;
      };
      window.where = () => JSON.stringify({ seen: seen(), top: window.part(".cw-tb-top"), low: window.part(".cw-tb-low"), comment: window.part(".cw-comment-bubble"), root: root.getBoundingClientRect(), pad: root.style.padding, scroll: app.scrollTop });
      window.comment = async (id, { isReading = false } = {}) => {
        ed.setSelection({ anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 5 } });
        if (!isReading) ed.focus();
        scrolledTo.length = 0;
        ed.startComment();
        await new Promise((r) => setTimeout(r, 30));
        return document.activeElement?.tagName;
      };
    }, [String(mountBar), options]);
  const free = async (when, what = ".cw-comment-bubble") => {
    await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
    if (!(await page.evaluate((s) => isFree(s), what))) {
      await shot("iphone-failed");
      assert.fail(`${when}: ${what} isn't all to be seen: ${await page.evaluate((s) => where() + JSON.stringify(part(s)), what)}`);
    }
  };
  const barsAreRight = async (when) => {
    const [s, up, low, text] = await page.evaluate(() => [seen(), part(".cw-tb-top"), part(".cw-tb-low"), where()]);
    if (up) assert(Math.abs(up.top - s.top) < 1.5, `${when}: the upper bar is at ${up.top}, what is seen begins at ${s.top}: ${text}`);
    if (low) assert(Math.abs(low.bottom - s.bottom) < 1.5, `${when}: the lower bar ends at ${low.bottom}, the keyboard begins at ${s.bottom}: ${text}`);
  };
  const shifted = (n, by) => page.evaluate(([n, by]) => keys(n, by, { isShifted: true }), [n, by]);

  await step(name("where an iPhone moves the whole page up, the bars are at the edges of what is seen, and so is all that opens"), async () => {
    for (const isWriting of [false, true]) {
      await restart(isWriting ? { touch: { bar: { opens: "writing" } } } : {});
      await page.evaluate(() => (select(3, 3), ed.focus()));
      await shifted(KEYS, SHIFT);
      await barsAreRight("the page is moved");
      // What is fixed is laid out from where the page was.
      const css = await page.evaluate(() => getComputedStyle(document.documentElement).getPropertyValue("--cw-seen-top"));
      assert(Math.abs(parseFloat(css) - SHIFT) < 1.5, `a dialog would begin at ${css}`);
      // And back: at once, not some frames later.
      const pad = await page.evaluate(() => {
        void keys(0);
        return root.style.padding || root.style.paddingTop + root.style.paddingBottom;
      });
      assert.equal(pad, "", "the keyboard is gone, and the room for it isn't");
      await barsAreRight("the keyboard is gone");
    }
    // Searching, a list, a dialog, a message and a menu.
    await restart({ touch: { bar: { opens: "writing" } } });
    await page.evaluate(() => (select(3, 3), ed.focus()));
    await shifted(KEYS, SHIFT);
    const isSeen = async (what, s) => {
      await until((s) => part(s), s);
      const [r, all] = await page.evaluate((s) => [part(s), seen()], s);
      if (r.top < all.top - 1 || r.bottom > all.bottom + 1) {
        await shot("iphone-failed");
        assert.fail(`${what} is at ${r.top} to ${r.bottom}, seen is ${JSON.stringify(all)}`);
      }
    };
    await page.evaluate(() => root.querySelector('.cw-tb [aria-label^="Find"]')?.click() ?? document.dispatchEvent(new KeyboardEvent("keydown", { key: "f", ctrlKey: true, bubbles: true })));
    await isSeen("searching", ".cw-find");
    await page.keyboard.press("Escape");
    await until(() => !part(".cw-find"));
    await page.evaluate(() => root.querySelector('.cw-tb [aria-label^="Font colour"]').click());
    await isSeen("the colours", ".cw-pop");
    await page.keyboard.press("Escape");
    await page.evaluate(() => wc.openDialog?.("paragraph") ?? [...root.querySelectorAll("button")].find((b) => /^Borders (&|and) shading/i.test(b.title || b.getAttribute("aria-label") || b.textContent))?.click());
    await isSeen("a dialog", ".cw-floating");
    // One that was open before, and a message.
    await page.evaluate(() => keys(0));
    await isSeen("a dialog without the keyboard", ".cw-floating");
    await shifted(KEYS, SHIFT);
    await isSeen("a dialog that was open", ".cw-floating");
    // The page alone is moved, for another field of it.
    for (const by of [0, 150]) {
      await page.evaluate((by) => pan(by, { isShifted: true }), by);
      await isSeen(`a dialog, and the page is moved by ${by}`, ".cw-floating");
    }
    await restart();
    await page.evaluate(() => (select(3, 3), ed.focus()));
    await shifted(KEYS, SHIFT);
    await page.evaluate(() => (ed.setSelection(null), ed.startComment())); // there is no text to comment on: it says so
    await isSeen("a message", ".cw-notices > *");
  });

  await step(name("in a long page, and in a web component, a comment and the bars are right as well"), async () => {
    const places = {
      "as tall as its document": { html: `<div style="height:80px">Above</div><div id="c"></div><div style="height:900px">Below</div>` },
      "in a long page": { html: `<div style="height:80px">Above</div><div id="c" style="height:600px"></div><div style="height:1900px">Below</div>` },
      "in a web component": { html: `<div id="host" style="position:fixed;inset:0"></div>`, inShadow: true },
    };
    for (const [where, options] of Object.entries(places)) for (const isShifted of [false, true]) for (const id of ["first", "line20"]) {
      const when = `${where}, ${isShifted ? "moved" : "not moved"}, ${id}`;
      await restart(options);
      await page.evaluate((id) => {
        ed.setSelection({ anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } });
        ed.revealBlock(id);
      }, id);
      await page.evaluate((id) => comment(id, { isReading: true }), id);
      assert.deepEqual(await page.evaluate(() => scrolledTo), [], `${when}: the browser scrolls to it by itself`);
      await page.evaluate((n) => keys(n), KEYS);
      await free(when);
      if (isShifted) await shifted(KEYS, 34);
      else await page.evaluate((n) => keys(n, 34), KEYS);
      await free(`${when}, moved a little`);
      await page.evaluate(() => keys(0));
    }
  });

  await step(name("a reply, and the list of a content control, are all to be seen above the keyboard"), async () => {
    for (const isShifted of [false, true]) {
      await restart({ touch: { bar: { opens: "writing" } } });
      const open = (n) => (isShifted ? shifted(n, SHIFT) : page.evaluate((n) => keys(n), n));
      await page.evaluate(async () => {
        for (let i = 0; i < 9; i++) {
          ed.setSelection({ anchor: { blockId: i ? `line${i}` : "first", offset: 0 }, focus: { blockId: i ? `line${i}` : "first", offset: 5 } });
          ed.addComment([{ text: `Comment ${i}`, style: h.getDocument().blocks[0].runs[0].style }]);
        }
        scrolledTo.length = 0;
        const last = ed.getReview().threads.at(-1).id;
        ed.revealReview?.(last);
      });
      await page.evaluate(() => [...root.querySelectorAll('[data-ribbon-item="review.comments.review-pane-comments-and-suggestions"]')].map((e) => (e.matches("button") ? e : e.querySelector("button"))).at(0)?.click());
      await until(() => part(".cw-review.open"));
      await page.evaluate(() => [...root.querySelectorAll(".cw-review-tab")].find((b) => /comments/i.test(b.textContent)).click());
      await until(() => root.querySelectorAll(".cw-thread").length === 9);
      await page.evaluate(() => [...root.querySelectorAll(".cw-thread")].at(-1).querySelectorAll(".cw-thread-actions button")[0].click());
      assert.deepEqual(await page.evaluate(() => [document.activeElement.tagName, scrolledTo]), ["TEXTAREA", []]);
      await open(KEYS);
      await page.waitForTimeout(300); // the panel slides in
      await free(isShifted ? "a reply, moved" : "a reply", ".cw-reply-box.open");
      await page.evaluate(() => keys(0));

      await restart({ touch: { bar: { opens: "writing" } } });
      await page.evaluate(async () => {
        const doc = h.getDocument();
        const list = { id: "s", type: "dropDown", listItems: ["One", "Two", "Three", "Four", "Five"].map((display) => ({ display, value: display })) };
        await wc.setDocument({ ...doc, sdts: { s: list }, blocks: doc.blocks.map((b) => (b.id === "line88" ? { ...b, runs: b.runs.map((r) => ({ ...r, style: { ...r.style, sdtPath: ["s"] } })) } : b)) });
        h = await wc.whenReady();
        window.ed = __cw.editor;
        ed.setSelection({ anchor: { blockId: "line88", offset: 3 }, focus: { blockId: "line88", offset: 3 } });
        ed.focus();
      });
      await open(KEYS);
      const at = await page.evaluate(async () => {
        ed.revealBlock("line88");
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
        const r = ed.getSelectionAnchorRect();
        return [r.left + 1, r.top + r.height / 2 + (scrollY > 0 ? scrollY : 0)];
      });
      await page.touchscreen.tap(...at);
      await until(() => part(".cw-sdt-list"));
      await free(isShifted ? "the list, moved" : "the list", ".cw-sdt-list");
    }
  });

  await step(name("who scrolls away from what they write isn't pulled back to it"), async () => {
    let by = "touchstart";
    const drag = (fn, arg) => page.evaluate(async ([fn, arg, by]) => {
      // A finger comes down first, or a wheel turns.
      window.dispatchEvent(new Event(by));
      return (0, eval)(`(${fn})`)(arg);
    }, [String(fn), arg, by]);
    for (const isShifted of [false, true]) for (const what of ["the text", "a comment"]) {
      by = isShifted ? "wheel" : "touchstart";
      await restart({ touch: { bar: { opens: "writing" } } });
      await page.evaluate(() => (select(3, 3), ed.focus()));
      if (what === "a comment") await page.evaluate(() => comment("first"));
      await page.evaluate((n) => keys(n), KEYS);
      const end = await drag(async () => {
        app.scrollTop = app.scrollHeight;
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
        return app.scrollTop;
      });
      assert(end > 500);
      for (const by of [5, 15, 30]) await drag(([by, isShifted]) => pan(by, { isShifted }), [by, isShifted]);
      const now = await page.evaluate(() => app.scrollTop);
      assert(Math.abs(now - end) < 60, `${what}${isShifted ? ", moved" : ""}: scrolled to ${end}, and then it was at ${now}`);
      if (what === "a comment") {
        await page.keyboard.type("a");
        await free("typing goes on");
      }
    }
    // A reply in the panel of an editor in a long page.
    await restart({ html: `<div style="height:80px">Above</div><div id="c" style="height:600px"></div><div style="height:1900px">Below</div>`, touch: { bar: { opens: "writing" } } });
    await page.evaluate(() => {
      ed.setSelection({ anchor: { blockId: "first", offset: 0 }, focus: { blockId: "first", offset: 5 } });
      ed.addComment([{ text: "A comment", style: h.getDocument().blocks[0].runs[0].style }]);
      [...root.querySelectorAll('[data-ribbon-item="review.comments.review-pane-comments-and-suggestions"]')].map((e) => (e.matches("button") ? e : e.querySelector("button"))).at(0)?.click();
    });
    await until(() => part(".cw-review.open"));
    await page.evaluate(() => [...root.querySelectorAll(".cw-review-tab")].find((b) => /comments/i.test(b.textContent)).click());
    await until(() => root.querySelector(".cw-thread"));
    await page.evaluate(() => root.querySelector(".cw-thread-actions button").click());
    await page.evaluate((n) => keys(n), KEYS);
    await free("a reply in a long page", ".cw-reply-box.open");
    const [end, now] = await drag(async () => {
      scrollTo(0, document.documentElement.scrollHeight);
      const end = scrollY;
      await new Promise((r) => setTimeout(r, 100));
      return [end, scrollY];
    });
    assert(end > 1000);
    assert(Math.abs(now - end) < 2, `the page was scrolled to ${end}, and then it was at ${now}`);
  });

  await step(name("in an iframe the browser brings a comment into view, as we can't know of the keyboard there"), async () => {
    await page.evaluate(() => {
      window.wc?.destroy();
      window.wc = null;
      document.body.innerHTML = `<iframe src="/" style="display:block;border:0;width:100%;height:${innerHeight}px"></iframe>`;
    });
    await page.waitForFunction(() => document.querySelector("iframe").contentWindow.WordCanvas);
    const inner = page.frames().at(-1);
    await inner.evaluate(mountBar);
    assert((await inner.evaluate(() => {
      select(0, 5);
      scrolledTo.length = 0;
      ed.startComment();
      return scrolledTo;
    })).length > 0);
  });

  await step(name("the bar stays above the browser's own buttons after another app"), async () => {
    const low = isTablet ? null : ".cw-tb-low";
    const edge = () => page.evaluate((low) => (low ? part(low).bottom : root.getBoundingClientRect().bottom - parseFloat(root.style.paddingBottom || "0")), low);
    const agent = await page.evaluate(() => navigator.userAgent);
    const be = (ua) => page.evaluate((ua) => Object.defineProperty(navigator, "userAgent", { configurable: true, get: () => ua }), ua);
    const all = page.viewportSize().height;
    const barsAreRightAt = async (y) => {
      const [up, low] = await page.evaluate(() => [part(".cw-tb-top"), part(".cw-tb-low")]);
      if (up) near(up.top, 0, "moved after another app, the upper bar");
      if (low) near(low.bottom, y, "moved after another app");
    };
    const near = (a, b, what) => assert(Math.abs(a - b) < 1.5, `${what}: the room ends at ${a}, not at ${b}`);
    const open = async () => {
      await restart({ touch: { bar: { opens: "writing" } } });
      await page.evaluate(() => (select(3, 3), ed.focus()));
      await page.evaluate((n) => keys(n), KEYS);
      await page.waitForTimeout(600); // how long something has been like that is what is measured
      near(await edge(), all - KEYS, "before");
    };
    await be(`${agent} CriOS/159.0`);
    await open();
    await page.evaluate(() => away());
    near(await edge(), all - KEYS, "back from another app");
    // With a field the page is moved a little as well.
    await page.evaluate(() => pan(34, { isShifted: true }));
    await barsAreRightAt(all - KEYS);
    await page.evaluate((n) => keys(n), KEYS);
    near(await edge(), all - KEYS, "told of the right one");
    // Again, without having been told of the right one.
    await page.evaluate(() => away());
    await page.evaluate(() => away(0));
    near(await edge(), all - KEYS, "away twice");
    // What is told later is true: the row of suggestions is gone.
    await page.waitForTimeout(1100);
    await page.evaluate((n) => keys(n), KEYS - 27);
    near(await edge(), all - KEYS + 27, "a while later");
    await page.evaluate(() => keys(0));
    near(await edge(), all, "the keyboard is gone");
    // The keyboard goes at once, and comes again larger.
    await open();
    await page.evaluate(() => away());
    await page.evaluate(() => keys(0));
    near(await edge(), all, "gone after coming back");
    await page.evaluate((n) => keys(n), KEYS - 27);
    near(await edge(), all - KEYS + 27, "another keyboard");
    // Another field.
    await open();
    await page.evaluate(() => away());
    await page.evaluate(async (n) => {
      await comment("first");
      await keys(n);
    }, KEYS - 40);
    near(await edge(), all - KEYS + 40, "another field");
    // Safari has no such buttons, and is believed.
    await be(agent.replace(/ CriOS\S+/, ""));
    await open();
    await page.evaluate(() => away());
    near(await edge(), all - KEYS + 54.8, "in Safari");
  });

  await step(name("a comment is all to be seen while it is written, wherever its text is and whatever moves the page"), async () => {
    for (const isShifted of [false, true]) for (const [isReading, id] of [[false, "first"], [false, "line89"], [true, "line20"], [true, "line89"]]) {
      await restart();
      const when = `${isShifted ? "moved" : "not moved"}, ${isReading ? "reading" : "writing"}, ${id}`;
      if (!isReading && !isTablet) await page.locator('.cw-tb .cw-tb-btn[aria-label^="Edit"]').first().tap();
      await page.evaluate((id) => {
        ed.setSelection({ anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } });
        ed.revealBlock?.(id);
      }, id);
      assert.equal(await page.evaluate(([id, isReading]) => comment(id, { isReading }), [id, isReading]), "TEXTAREA");
      assert.deepEqual(await page.evaluate(() => scrolledTo), [], "the browser scrolls to it by itself");
      await page.evaluate((n) => keys(n), KEYS);
      await free(when);
      // As it was after another app.
      if (isShifted) await shifted(KEYS, 34);
      else await page.evaluate((n) => keys(n, 34), KEYS);
      await free(`${when}, moved a little`);
      await barsAreRight(when);
      if (!isReading) await shot(`comment-${id}`);
      await page.evaluate(() => keys(0));
      assert(await page.evaluate(() => !!part(".cw-comment-bubble")));
    }
  });

  await step(name("a comment is all to be seen with wide buttons, large letters and the reason why it wasn't sent"), async () => {
    for (const isReading of [false, true]) for (const why of [undefined, "Not saved: you may have to sign in again, or can't open it any more. ".repeat(3)]) for (const [letters, wide] of [["", 0], ["font-size:22px !important", 0], ["", 320]]) {
      await restart(wide ? { html: `<div id="c" style="height:100vh;width:${wide}px"></div>` } : undefined);
      if (!isReading && !isTablet) await page.locator('.cw-tb .cw-tb-btn[aria-label^="Edit"]').first().tap();
      await page.evaluate(([isReading, why, letters]) => {
        const at = (offset) => ({ blockId: "line20", offset });
        ed.setSelection({ anchor: at(0), focus: at(5) });
        if (!isReading) ed.focus();
        if (!ed.openCommentDraft({ text: "Is this right?", range: { start: at(0), end: at(5) }, why })) throw new Error("no comment");
        const box = root.querySelector(".cw-comment-bubble");
        for (const [i, text] of ["Kommentar verwerfen", "Kommentar veröffentlichen"].entries()) box.querySelectorAll("button")[i].textContent = text;
        for (const e of box.querySelectorAll("textarea, button, .cw-draft-why")) e.style.cssText += letters;
        box.querySelector("textarea").focus({ preventScroll: true });
      }, [isReading, why, letters]);
      // Sideways a narrow one has both bars, with 40 points between them above the keyboard: nothing fits there. So only what is in the box counts.
      if (!wide) await page.evaluate((n) => keys(n), KEYS);
      const when = `${isReading ? "reading" : "writing"}${why ? ", not sent" : ""}${letters && ", large letters"}${wide ? ", a narrow editor" : ""}`;
      if (!wide) await free(when);
      else await page.evaluate(() => root.querySelector(".cw-comment-bubble").scrollIntoView({ block: "center" }));
      await shot(`comment-wide${why ? "-why" : ""}${letters && "-large"}${wide ? "-narrow" : ""}`);
      const [box, field, ...others] = await page.evaluate(() => [".cw-comment-bubble", ".cw-comment-bubble textarea", ".cw-comment-bubble .cw-btn:first-child", ".cw-comment-bubble .cw-btn:last-child", ".cw-comment-bubble .cw-draft-why"].map(part).filter(Boolean));
      assert.equal(others.length, why ? 3 : 2);
      assert(field.width >= 60 && field.height >= 40, `${when}: the field is ${field.width} x ${field.height}`);
      for (const r of [field, ...others]) assert(r.width >= 44 && r.height > 12 && r.left >= box.left && r.right <= box.right && r.top >= box.top && r.bottom <= box.bottom, `${when}: ${JSON.stringify(r)} isn't in the box at ${JSON.stringify(box)}`);
      const all = [field, ...others];
      for (const a of all) for (const b of all) assert(a === b || a.right <= b.left + 0.5 || b.right <= a.left + 0.5 || a.bottom <= b.top + 0.5 || b.bottom <= a.top + 0.5, `${when}: ${JSON.stringify(a)} lies over ${JSON.stringify(b)}`);
    }
  });
}
