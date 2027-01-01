// The editor under fingers, at the size of a phone and of a tablet, upright and sideways: every
// corner of a page can be reached, two fingers zoom what is between them, no canvas is larger
// than Safari allows, and a pull at the top doesn't reach the browser. What this guards, and what
// only a real phone can show: docs/MOBILE.md.
//
//   npm run build:lib --workspace @forevka/wordcanvas && npm run check:touch
//
// In Chromium the fingers are real input, with the browser's own scrolling. Playwright's WebKit has
// no such input, so there the events are made by script. CHROMIUM_PATH selects a browser binary;
// BROWSERS=chromium leaves WebKit out, SIZE=phone the other sizes, PARTS=text, zoom, bar, edges, sizes or iphone the other parts.
// STEP="over pages" only what has that in its name. SHOTS=dir keeps pictures.
// SLOW=6 makes Chromium as slow as a phone that is so many times slower than this machine.
import assert from "node:assert/strict";
import { createReadStream, existsSync, readdirSync, statSync } from "node:fs";
import { createServer } from "node:http";
import { availableParallelism } from "node:os";
import { createRequire } from "node:module";
import { dirname, extname, join, sep } from "node:path";
import { fileURLToPath } from "node:url";
import { checkBar, checkNoBar, madeUpKeyboard } from "./bar.mjs";
import { checkEdges } from "./edges.mjs";
import { checkIphone } from "./iphone.mjs";
import { checkSizes } from "./sizes.mjs";
import { checkLaptop, checkSelection } from "./selection.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const frontend = join(here, "../../frontend");
const playwright = createRequire(join(frontend, "package.json"))("playwright");

const newest = Math.max(
  ...[join(frontend, "src"), join(here, "../../shared/src")].flatMap((dir) =>
    readdirSync(dir, { recursive: true }).filter((f) => /\.\w+$/.test(f) && !f.endsWith(".test.ts")).map((f) => statSync(join(dir, f)).mtimeMs),
  ),
);
const built = join(frontend, "dist-lib/wordcanvas.js");
if (!existsSync(built) || statSync(built).mtimeMs < newest) throw new Error("the source is newer than what was built from it; first: npm run build:lib --workspace @forevka/wordcanvas");

const SIZES = [
  { name: "phone", width: 390, height: 664, ratio: 3 },
  { name: "phone sideways", width: 750, height: 342, ratio: 3 },
  { name: "tablet", width: 820, height: 1106, ratio: 2 },
  { name: "tablet sideways", width: 1180, height: 746, ratio: 2 },
];
const ZOOMS = [0.5, 1, 2, 5];
/** What Safari on an iPhone allows for one canvas, and (since iOS 12) in bytes for all of them. */
const ONE = 16_777_216;
const ALL = 224 * 1024 * 1024;

const TYPES = { ".html": "text/html", ".js": "text/javascript", ".json": "application/json", ".wasm": "application/wasm" };
const server = createServer((req, res) => {
  // Compared as a path of this machine: on Windows it has backslashes.
  const path = join(frontend, decodeURIComponent(new URL(req.url, "http://x").pathname));
  const file = path.startsWith(join(frontend, "dist-lib") + sep) ? path : join(here, "index.html");
  if (!existsSync(file) || !statSync(file).isFile()) return res.writeHead(404).end();
  res.writeHead(200, { "content-type": TYPES[extname(file)] ?? "application/octet-stream" });
  createReadStream(file).pipe(res);
});
await new Promise((r) => server.listen(0, "127.0.0.1", r));
const origin = `http://127.0.0.1:${server.address().port}`;

/** Runs in the page: an editor with ten pages, a mark in every corner of the first and the last, and what the checks ask for. */
async function mount(html) {
  document.body.innerHTML = html;
  window.wc = new WordCanvas({ container: document.getElementById("c"), view: { zoom: 1 } });
  window.h = await wc.whenReady();
  const doc = h.getDocument();
  const p = doc.blocks.find((b) => b.kind === "paragraph" && b.runs.length);
  const P = (id, text, pageBreakBefore) => ({ ...p, id, style: { ...p.style, ...(pageBreakBefore ? { pageBreakBefore } : {}) }, runs: [{ ...p.runs[0], text }] });
  const blocks = Array.from({ length: 10 }, (_, n) => [P(`p${n}`, `Page ${n + 1}. Some words to look at, enough of them for more than a line on a page of this size.`, n > 0), ...Array.from({ length: 12 }, (_, i) => P(`p${n}-${i}`, `Line ${i} with some words in it.`))]).flat();
  await wc.setDocument({ ...doc, section: { ...doc.section, pageBorders: { offsetFrom: "page", ...Object.fromEntries(["top", "right", "bottom", "left"].map((side) => [side, { style: "single", widthPx: 16, color: "#d00000", spacePx: 0 }])) } }, blocks });
  h = await wc.whenReady();
  window.app = document.querySelector("#c .cw-app");
  window.pages = () => [...app.querySelectorAll("[data-page]")];
  window.canvases = () => [...document.querySelectorAll("canvas")].map((c) => ({ pixels: c.width * c.height }));
  /** After what was scrolled to is painted, and (calm) after the zoom has settled as well. */
  window.still = async () => {
    for (let i = 0; i < 4; i++) await new Promise((r) => requestAnimationFrame(r));
  };
  window.calm = async () => {
    await new Promise((r) => setTimeout(r, 160));
    await still();
  };
  window.zoom = async (z) => (__cw.editor.setZoom(z), calm());
  /** The sharpest canvas over a point of the window: its colour there, and its pixels to a point. */
  window.look = (x, y, withColour = true) => {
    const over = [...app.querySelectorAll("[data-page] > canvas")].filter((c) => {
      const r = c.getBoundingClientRect();
      return c.width && x >= r.left && x < r.right && y >= r.top && y < r.bottom;
    });
    const sharp = (c) => c.width / c.getBoundingClientRect().width;
    const c = over.sort((a, b) => sharp(b) - sharp(a))[0];
    if (!c) return null;
    if (!withColour) return { sharp: sharp(c) }; // reading is slow
    const r = c.getBoundingClientRect();
    const [r0, g, b, a] = c.getContext("2d").getImageData(Math.floor((x - r.left) * sharp(c)), Math.floor((y - r.top) * sharp(c)), 1, 1).data;
    return { colour: `${r0},${g},${b},${a}`, sharp: sharp(c) };
  };
  /** The fewest pixels to a point at these points. None where a page isn't painted, or where there is no page at all. */
  window.leastSharp = (points) => {
    const onPages = points.filter(([x, y]) => pages().some((p) => ((r) => x > r.left + 1 && x < r.right - 1 && y > r.top + 1 && y < r.bottom - 1)(p.getBoundingClientRect())));
    return onPages.length ? Math.min(...onPages.map(([x, y]) => look(x, y, false)?.sharp ?? 0)) : 0;
  };
  /** Where on its page a point of the window is, in parts of the page. */
  window.placeOf = (x, y) => {
    const page = pages().findIndex((p) => ((r) => y >= r.top && y <= r.bottom)(p.getBoundingClientRect()));
    if (page < 0) return null;
    const r = pages()[page].getBoundingClientRect();
    return { page, x: (x - r.left) / r.width, y: (y - r.top) / r.height };
  };
  await calm();
}
const FULL = `<div id="c" style="position:fixed;inset:0"></div>`;

let failed = 0;
const step = async (name, fn) => {
  if (process.env.STEP && !name.includes(process.env.STEP)) return;
  const t = Date.now();
  try {
    await fn();
    console.log(`ok   ${name} (${Date.now() - t} ms)`);
  } catch (e) {
    failed++;
    console.log(`FAIL ${name}\n     ${String(e.message).split("\n").slice(0, 6).join("\n     ")}\n     ${/\w+\.mjs:\d+(?=:\d+\)?$)/m.exec(e.stack)?.[0] ?? ""}`);
  }
};

const slowDown = async (page, engine, times = Number(process.env.SLOW ?? 1)) => {
  if (engine === "chromium" && times > 1) await (await page.context().newCDPSession(page)).send("Emulation.setCPUThrottlingRate", { rate: times });
};

/** Fingers: `press`, `move` and `lift` take where all fingers are. */
const fingersOf = async (page, isReal) => {
  if (isReal) {
    const cdp = await page.context().newCDPSession(page);
    const send = (type, points) => cdp.send("Input.dispatchTouchEvent", { type, touchPoints: points.map(([x, y], id) => ({ x, y, id })) });
    let down = 0; // still, from a step that failed: the next one would only go on with it
    return {
      press: async (at) => {
        if (down >= at.length) await send("touchCancel", []);
        down = at.length;
        await send("touchStart", at);
      },
      move: (at) => send("touchMove", at),
      lift: () => ((down = 0), send("touchEnd", [])),
    };
  }
  const send = (type, points) =>
    page.evaluate(([type, points]) => {
      window.fingers ??= [];
      if (type === "touchstart") fingers = points.map(([x, y], identifier) => ({ identifier, target: ((e) => e.shadowRoot?.elementFromPoint(x, y) ?? e)(document.elementFromPoint(x, y)) }));
      const touches = points.map(([clientX, clientY], i) => ({ ...fingers[i], clientX, clientY }));
      for (const target of new Set(fingers.map((f) => f.target))) {
        const ev = Object.assign(new Event(type, { bubbles: true, cancelable: true, composed: true }), {});
        for (const k of ["touches", "targetTouches", "changedTouches"]) Object.defineProperty(ev, k, { value: touches });
        target.dispatchEvent(ev);
      }
    }, [type, points]);
  return { press: (at) => send("touchstart", at), move: (at) => send("touchmove", at), lift: () => send("touchend", []) };
};

const frame = (page) => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));

async function checkText(browser, engine, { name, width, height, ratio }) {
  const context = await browser.newContext({ viewport: { width, height }, deviceScaleFactor: ratio, hasTouch: true, isMobile: true, ...(engine === "chromium" ? { permissions: ["clipboard-read", "clipboard-write"] } : {}) });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  await page.goto(origin);
  await page.waitForFunction(() => window.WordCanvas);
  await slowDown(page, engine);
  const shot = async (what) => process.env.SHOTS && void (await page.screenshot({ path: join(process.env.SHOTS, `${engine}-${name}-${what}.png`.replaceAll(" ", "-")) }));
  await checkSelection({ page, step, fingers: await fingersOf(page, engine === "chromium"), engine, at: `${engine}, ${name}`, shot });
  assert.deepEqual(errors, []);
  await context.close();
}

async function checkTools(browser, engine, size, check) {
  const context = await browser.newContext({ viewport: { width: size.width, height: size.height }, deviceScaleFactor: size.ratio, hasTouch: true, isMobile: true, ...(engine === "chromium" ? { permissions: ["clipboard-read", "clipboard-write"] } : {}) });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  await page.addInitScript(madeUpKeyboard);
  await page.goto(origin);
  await page.waitForFunction(() => window.WordCanvas);
  await slowDown(page, engine);
  const shot = async (what) => process.env.SHOTS && void (await page.screenshot({ path: join(process.env.SHOTS, `${engine}-${size.name}-${what}.png`.replaceAll(" ", "-")) }));
  await check({ page, step, engine, fingers: await fingersOf(page, engine === "chromium"), at: `${engine}, ${size.name}`, size: size.name, shot });
  assert.deepEqual(errors, []);
  await context.close();
}

async function check(browser, engine, { name, width, height, ratio }) {
  const context = await browser.newContext({ viewport: { width, height }, deviceScaleFactor: ratio, hasTouch: true, isMobile: true });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  await page.goto(origin);
  await page.waitForFunction(() => window.WordCanvas);
  await page.evaluate(mount, FULL);
  const at = `${engine}, ${name}`;
  const fingers = await fingersOf(page, engine === "chromium");

  await step(`${at}: every corner of the first and the last page can be reached, and is painted`, async () => {
    for (const zoom of ZOOMS) {
      await page.evaluate((z) => window.zoom(z), zoom);
      const wrong = await page.evaluate(async () => {
        const wrong = [];
        const isRed = (colour) => ((c) => c?.[0] > 180 && c[1] < 100 && c[2] < 100)(colour?.split(",").map(Number));
        for (const n of [0, pages().length - 1]) {
          for (const [cx, cy] of [[0, 0], [1, 0], [0, 1], [1, 1]]) {
            const r = () => pages()[n].getBoundingClientRect();
            const box = () => app.getBoundingClientRect();
            // By scrolling alone, as a finger would.
            app.scrollTop += (cy ? r().bottom : r().top) - (box().top + app.clientHeight / 2);
            app.scrollLeft += (cx ? r().right : r().left) - (box().left + app.clientWidth / 2);
            await still();
            const [x, y] = [cx ? r().right - 1.5 : r().left + 1.5, cy ? r().bottom - 1.5 : r().top + 1.5];
            const isIn = x > box().left && x < box().left + app.clientWidth && y > box().top && y < box().top + app.clientHeight;
            const colour = look(x, y)?.colour;
            if (!isIn || !isRed(colour)) wrong.push(`page ${n + 1}, ${cy ? "bottom" : "top"} ${cx ? "right" : "left"}: ${isIn ? `painted ${colour}` : `out of reach at ${Math.round(x)}, ${Math.round(y)}`}`);
          }
        }
        return wrong;
      });
      assert.deepEqual(wrong, [], `at ${zoom * 100}%`);
    }
  });

  await step(`${at}: no canvas is over the limit, nor all of them, and what is seen is sharp`, async () => {
    for (const zoom of [...ZOOMS, 1.25, 3]) {
      await page.evaluate((z) => window.zoom(z), zoom);
      for (const part of [0, 0.37, 0.8]) {
        const { most, all, sharp } = await page.evaluate(async (part) => {
          app.scrollTop = app.scrollHeight * part;
          app.scrollLeft = (app.scrollWidth - app.clientWidth) * part;
          await still();
          const sizes = canvases().map((c) => c.pixels);
          const b = app.getBoundingClientRect();
          const seen = [];
          for (const fx of [0.02, 0.5, 0.98]) for (const fy of [0.02, 0.5, 0.98]) seen.push([b.left + app.clientWidth * fx, b.top + app.clientHeight * fy]);
          return { most: Math.max(...sizes), all: 4 * sizes.reduce((a, b) => a + b, 0), sharp: leastSharp(seen) };
        }, part);
        assert(most <= ONE, `a canvas of ${most} pixels at ${zoom * 100}%`);
        assert(all <= ALL, `${Math.round(all / 2 ** 20)} MB for all canvases at ${zoom * 100}%`);
        assert(sharp > ratio * 0.99, `${sharp.toFixed(2)} pixels to a point at ${zoom * 100}%, of ${ratio}`);
      }
    }
  });

  /** The fewest pixels to a point anywhere in what is seen of the document. */
  const sharpness = () =>
    page.evaluate(() => {
      const b = app.getBoundingClientRect();
      const [right, bottom] = [Math.min(b.left + app.clientWidth, innerWidth), Math.min(b.top + app.clientHeight, innerHeight)];
      const seen = [];
      for (const fx of [0.02, 0.5, 0.98]) for (const fy of [0.02, 0.3, 0.6, 0.98]) seen.push([b.left + (right - b.left) * fx, b.top + (bottom - b.top) * fy]);
      return leastSharp(seen);
    });
  const isSharp = async (what) => {
    const s = await sharpness();
    assert(s > ratio * 0.99, `${what}: ${s.toFixed(2)} pixels to a point, of ${ratio}`);
  };

  await step(`${at}: zoomed in, text stays sharp while scrolling, typing, and when more of it is seen`, async () => {
    await page.evaluate(async () => {
      await zoom(3);
      app.scrollTop = pages()[1].offsetTop + 60;
      app.scrollLeft = 150;
      await calm();
    });
    await isSharp("at first");
    for (let i = 0; i < 6; i++) {
      await page.evaluate(async () => ((app.scrollTop += app.clientHeight * 0.4), (app.scrollLeft += 60), still()));
      await isSharp(`after scrolling ${i + 1} times on one page`);
    }
    // The first line of a page, typed into.
    const seen = await page.evaluate(async () => {
      const id = "p1";
      __cw.editor.setSelection({ anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } });
      app.scrollTop = pages()[1].offsetTop + 200;
      app.scrollLeft = 200;
      await calm();
      const detail = () => app.querySelector("[data-page='1'] > canvas + canvas");
      const ink = () => {
        const d = detail();
        return d ? [...d.getContext("2d").getImageData(0, 0, d.width, d.height).data].reduce((n, v, i) => n + (i % 4 === 0 && v < 128 ? 1 : 0), 0) : -1;
      };
      __cw.editor.focus();
      const type = async (data) => (document.activeElement.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data, bubbles: true, cancelable: true })), calm());
      await type("W"); // brings the caret into view; after it nothing scrolls
      const before = ink();
      await type("W");
      return { before, after: ink() };
    });
    assert(seen.before > 0 && seen.after !== seen.before, `what was typed isn't in the sharp part: ${JSON.stringify(seen)}`);
    // The box of the editor grows, as when a keyboard or a panel goes away, and nothing scrolls.
    await page.evaluate(async () => {
      document.getElementById("c").style.bottom = "35%";
      await still();
      app.scrollTop += app.clientHeight * 2;
      await still();
      document.getElementById("c").style.bottom = "0";
      await calm();
    });
    await isSharp("after the editor grew");
  });

  /** In the middle of what is seen of a page that has room on all sides. */
  const ready = async (zoom) => {
    await page.evaluate(async (z) => {
      await window.zoom(z);
      app.scrollTop = pages()[2].offsetTop + pages()[2].offsetHeight * 0.4;
      app.scrollLeft = (app.scrollWidth - app.clientWidth) / 2;
      await calm();
    }, zoom);
    return page.evaluate(() => ((b) => [b.left + app.clientWidth * 0.4, b.top + app.clientHeight * 0.55])(app.getBoundingClientRect()));
  };
  const near = (a, b, what) => {
    assert(a && b && a.page === b.page, `${what}: ${JSON.stringify([a, b])}`);
    assert(Math.abs(a.x - b.x) < 0.004 && Math.abs(a.y - b.y) < 0.004, `${what}: from ${a.x.toFixed(3)}, ${a.y.toFixed(3)} of the page to ${b.x.toFixed(3)}, ${b.y.toFixed(3)}`);
  };
  const zoomNow = () => page.evaluate(() => __cw.editor.getZoom());

  await step(`${at}: what is between two fingers stays there while they spread, close and move along`, async () => {
    for (const [from, to, dx, dy] of [[1.2, 2, 0, 0], [2.4, 0.6, 0, 0], [1.5, 1, 40, -50], [1.5, 1.6, -30, 40]]) {
      const [x, y] = await ready(from);
      const place = await page.evaluate(([x, y]) => placeOf(x, y), [x, y]);
      const pair = (cx, cy, d) => [[cx - d * 0.95, cy - d * 0.2], [cx + d * 0.95, cy + d * 0.2]];
      const start = to > 1 ? 40 : 60;
      await fingers.press(pair(x, y, start));
      for (let i = 1; i <= 10; i++) {
        await fingers.move(pair(x + (dx * i) / 10, y + (dy * i) / 10, start * (1 + ((to - 1) * i) / 10)));
        if (i % 5 === 0) {
          await frame(page);
          near(place, await page.evaluate(([x, y]) => placeOf(x, y), [x + (dx * i) / 10, y + (dy * i) / 10]), `by ${to} from ${from * 100}%, step ${i}`);
        }
      }
      await fingers.lift();
      await page.evaluate(() => calm());
      near(place, await page.evaluate(([x, y]) => placeOf(x, y), [x + dx, y + dy]), `by ${to} from ${from * 100}%, after it`);
      assert(Math.abs((await zoomNow()) - from * to) < 0.06, `zoomed to ${await zoomNow()}, not ${from * to}`);
    }
  });

  await step(`${at}: a page that is taken away under a finger doesn't end the zoom`, async () => {
    const [x, y] = await ready(1.2);
    await fingers.press([[x - 40, y], [x + 40, y]]);
    await fingers.move([[x - 50, y], [x + 50, y]]);
    await frame(page);
    await page.evaluate(() => app.querySelectorAll("[data-page] > canvas").forEach((c) => c.remove()));
    for (const d of [60, 70, 80]) await fingers.move([[x - d, y], [x + d, y]]);
    await frame(page);
    await fingers.lift();
    await page.evaluate(() => calm());
    assert(Math.abs((await zoomNow()) - 2.4) < 0.06, `zoomed to ${await zoomNow()}, not 2.4`);
    await page.evaluate(() => wc.destroy());
    await page.evaluate(mount, FULL);
  });

  await step(`${at}: the point under the mouse stays with Ctrl and the wheel, and on a trackpad`, async () => {
    for (const [from, delta, times, to] of [[1.2, -100, 5, 1.2 * 1.1 ** 5], [2, 100, 4, 2 / 1.1 ** 4], [1.2, -4, 12, 1.2 * Math.exp(0.48)]]) {
      const [x, y] = await ready(from);
      const place = await page.evaluate(([x, y]) => placeOf(x, y), [x, y]);
      await page.evaluate(async ([x, y, deltaY, times]) => {
        for (let i = 0; i < times; i++) document.elementFromPoint(x, y).dispatchEvent(new WheelEvent("wheel", { clientX: x, clientY: y, deltaY, ctrlKey: true, bubbles: true, cancelable: true }));
        await calm();
      }, [x, y, delta, times]);
      near(place, await page.evaluate(([x, y]) => placeOf(x, y), [x, y]), `${times} times ${delta}`);
      assert(Math.abs((await zoomNow()) - to) < 0.02, `zoomed to ${await zoomNow()}, not ${to}`);
    }
    // Safari on a Mac has events of its own for a trackpad.
    const [x, y] = await ready(1.2);
    const place = await page.evaluate(([x, y]) => placeOf(x, y), [x, y]);
    const isKept = await page.evaluate(async ([clientX, clientY]) => {
      const kept = [["gesturestart", 1], ["gesturechange", 1.4], ["gesturechange", 1.8], ["gestureend", 1.8]].map(([type, scale]) => !document.elementFromPoint(clientX, clientY).dispatchEvent(Object.assign(new Event(type, { bubbles: true, cancelable: true }), { clientX, clientY, scale })));
      await calm();
      return kept.every(Boolean);
    }, [x, y]);
    assert(isKept, "the browser would zoom its page as well");
    near(place, await page.evaluate(([x, y]) => placeOf(x, y), [x, y]), "with Safari's events");
    assert(Math.abs((await zoomNow()) - 2.16) < 0.02, `zoomed to ${await zoomNow()}`);
  });

  await step(`${at}: a tap puts the caret there, also on a page that is scrolled sideways`, async () => {
    const [x, y] = await ready(2);
    const before = await page.evaluate(() => [app.scrollLeft, app.scrollTop]);
    await page.touchscreen.tap(x, y);
    await page.evaluate(() => calm());
    const field = await page.evaluate(() => ((r) => ({ x: r.left, focused: document.activeElement.getAttribute("aria-label") }))(document.querySelector('#c [aria-label="Document editor"]').getBoundingClientRect()));
    assert.equal(field.focused, "Document editor");
    const caret = await page.evaluate(() => document.querySelector("#c .cw-caret").getBoundingClientRect().left);
    assert(Math.abs(field.x - caret) < 4, `the field for the keyboard is at ${field.x}, the caret at ${caret}`);
    const after = await page.evaluate(() => [app.scrollLeft, app.scrollTop]);
    assert(Math.abs(after[1] - before[1]) < 400, "the view jumped");
  });

  /** Pulls a finger from one point to another. Says which moves were kept from the browser. */
  const drag = async (from, to) => {
    await page.evaluate(() => {
      window.kept = [];
      window.addEventListener("touchmove", (window.onMove = (e) => kept.push(e.defaultPrevented)), { passive: true });
    });
    const steps = 8;
    await fingers.press([from]);
    for (let i = 1; i <= steps; i++) {
      await fingers.move([[from[0] + ((to[0] - from[0]) * i) / steps, from[1] + ((to[1] - from[1]) * i) / steps]]);
      await frame(page);
    }
    await fingers.lift();
    return page.evaluate(() => (window.removeEventListener("touchmove", onMove), kept));
  };
  const middle = () => page.evaluate(() => ((b) => [b.left + app.clientWidth / 2, b.top + app.clientHeight * 0.3, app.clientHeight * 0.5])(app.getBoundingClientRect()));

  await step(`${at}: a pull at the top stays in the editor, and scrolling goes on`, async () => {
    await page.evaluate(async () => (await zoom(1), (app.scrollTop = 0), calm()));
    const [x, y, far] = await middle();
    assert.deepEqual([...new Set(await drag([x, y], [x + 5, y + far]))], [true], "a pull on the page");
    const bar = await page.evaluate(() => ((r) => [r.left + r.width / 2, r.top + 12])(document.querySelector("#c .cw-tb-top").getBoundingClientRect()));
    assert.deepEqual([...new Set(await drag(bar, [bar[0], bar[1] + far]))], [true], "a pull on the bar");
    assert.deepEqual([...new Set(await drag([x, y + far], [x, y]))], [false], "scrolling down");
    if (engine === "chromium") {
      await page.waitForFunction(() => app.scrollTop > 10);
      await page.evaluate(async () => ((app.scrollTop += 200), await calm())); // far enough from the top, on a low screen too
      assert.deepEqual([...new Set(await drag([x, y], [x, y + 60]))], [false], "scrolling up again");
    }
    assert.deepEqual(await page.evaluate(() => [getComputedStyle(app).overscrollBehaviorX, getComputedStyle(app).overscrollBehaviorY]), ["contain", "contain"]);
  });

  await step(`${at}: a page that fits still does after the phone is turned`, async () => {
    await page.evaluate(() => wc.destroy());
    await page.evaluate(mount, FULL);
    await page.evaluate(() => (wc.destroy(), (window.wc = new WordCanvas({ container: document.getElementById("c") })), wc.whenReady()));
    for (const turned of [true, false]) {
      await page.setViewportSize(turned ? { width: height, height: width } : { width, height });
      await page.waitForFunction(() => {
        const app = document.querySelector("#c .cw-app");
        const r = app?.querySelector("[data-page]")?.getBoundingClientRect();
        return r && Math.abs(r.width - Math.min(816, Math.max(816 * 0.3, app.clientWidth - 40))) < 60 && app.scrollWidth <= app.clientWidth + 1;
      }, null, { timeout: 10_000 });
    }
  });

  await step(`${at}: a page around the editor scrolls as before, and nothing is set on it`, async () => {
    await page.evaluate(() => wc.destroy());
    const before = await page.evaluate(() => [document.documentElement, document.body].map((e) => e.getAttribute("style")));
    await page.evaluate(mount, `<div style="height:300px">Above</div><div id="c" style="height:480px"></div><div style="height:1500px">Below</div>`);
    assert.deepEqual(await page.evaluate(() => [document.documentElement, document.body].map((e) => e.getAttribute("style"))), before);
    assert.equal(await page.evaluate(() => getComputedStyle(app).overscrollBehaviorY), "auto");
    await page.evaluate(async () => {
      scrollTo(0, 290);
      app.scrollTop = 0;
      await calm();
    });
    const [x, y] = await middle();
    assert.deepEqual([...new Set(await drag([x, y], [x, y + 120]))], [false], "the page above can still be scrolled to");
    if (engine === "chromium") await page.waitForFunction(() => scrollY < 250);
  });

  await step(`${at}: zooming in a box of its own leaves the page around it where it is`, async () => {
    const [x, y] = await page.evaluate(async () => {
      scrollTo(0, 200);
      await zoom(2);
      return ((b) => [b.left + app.clientWidth / 2, b.top + app.clientHeight / 2])(app.getBoundingClientRect());
    });
    const [before, after] = await page.evaluate(async ([clientX, clientY]) => {
      const before = scrollY;
      for (let i = 0; i < 6; i++) app.querySelector("[data-page]").dispatchEvent(new WheelEvent("wheel", { clientX, clientY, deltaY: 100, ctrlKey: true, bubbles: true, cancelable: true }));
      await calm();
      return [before, scrollY];
    }, [x, y]);
    assert.equal(after, before);
  });

  await step(`${at}: in a web component the text is sharp after scrolling, too`, async () => {
    await page.evaluate(() => wc.destroy());
    const least = await page.evaluate(async () => {
      document.body.innerHTML = `<div id="host" style="position:fixed;inset:0"></div>`;
      const root = document.getElementById("host").attachShadow({ mode: "open" });
      root.innerHTML = `<div id="c" style="height:100%"></div>`;
      window.wc = new WordCanvas({ container: root.getElementById("c"), view: { zoom: 2 } });
      await wc.whenReady();
      root.prepend(...[...document.querySelectorAll("style")].map((s) => s.cloneNode(true)));
      window.app = root.querySelector(".cw-app");
      await calm();
      let least = Infinity;
      for (let i = 0; i < 5; i++) {
        app.scrollTop += app.clientHeight * 0.45;
        await still();
        const b = app.getBoundingClientRect();
        least = Math.min(least, leastSharp([0.1, 0.5, 0.95].map((f) => [b.left + app.clientWidth / 2, b.top + app.clientHeight * f])));
      }
      return least;
    });
    assert(least > ratio * 0.99, `${least} pixels to a point, of ${ratio}`);
  });

  await step(`${at}: in an iframe the page around it scrolls as before`, async () => {
    await page.evaluate(() => wc.destroy());
    await page.evaluate(() => {
      document.body.innerHTML = `<div style="height:300px">Above</div><iframe src="/" style="display:block;border:0;width:100%;height:300px"></iframe><div style="height:1500px">Below</div>`;
    });
    await page.waitForFunction(() => document.querySelector("iframe").contentWindow.WordCanvas);
    const inner = page.frames()[1];
    await inner.evaluate(async () => {
      document.body.innerHTML = `<div id="c" style="position:fixed;inset:0"></div>`;
      window.wc = new WordCanvas({ container: document.getElementById("c"), chrome: "minimal" });
      await wc.whenReady();
      window.kept = [];
      addEventListener("touchmove", (e) => kept.push(e.defaultPrevented), { passive: true });
    });
    assert.equal(await inner.evaluate(() => getComputedStyle(document.querySelector(".cw-app")).overscrollBehaviorY), "auto");
    if (engine !== "chromium") return page.evaluate(mount, `<div id="c"></div>`);
    await page.evaluate(async () => (scrollTo(0, 290), still()));
    const y = await page.evaluate(() => document.querySelector("iframe").getBoundingClientRect().top + 150);
    await drag([width / 2, y], [width / 2, y + 120]);
    assert(!(await inner.evaluate(() => kept)).includes(true), "kept from the page around it");
    await page.waitForFunction(() => scrollY < 250);
    await page.evaluate(mount, `<div id="c"></div>`);
  });

  await step(`${at}: an editor as tall as its document stays within the limits too`, async () => {
    await page.evaluate(() => wc.destroy());
    await page.evaluate(mount, `<div id="c"></div>`);
    for (const top of [0, 0.5, 1]) {
      const { all, painted } = await page.evaluate(async (top) => {
        document.scrollingElement.scrollTop = document.scrollingElement.scrollHeight * top;
        await calm();
        const p = pages().map((e) => e.getBoundingClientRect()).find((r) => r.bottom > 20 && r.top < innerHeight - 20);
        return { all: 4 * canvases().reduce((n, c) => n + c.pixels, 0), painted: p && look(Math.min(innerWidth, p.right) / 2, Math.max(p.top, 0) + 10) };
      }, top);
      assert(all <= ALL, `${Math.round(all / 2 ** 20)} MB for all canvases`);
      assert(painted, "a page that is seen isn't painted");
    }
    await page.evaluate(() => {
      window.last = [...document.querySelectorAll("#c [data-page] canvas")];
      wc.destroy();
    });
    const kept = await page.evaluate(() => last.filter((c) => c.width * c.height).length);
    assert.equal(kept, 0, "canvases keep their memory after destroy()");
  });

  assert.deepEqual(errors, []);
  await context.close();
}

/** A computer whose scrollbars take up room, which Playwright hides otherwise. */
async function checkDesktop() {
  // Playwright's own `hasTouch` makes a phone of it, without a mouse.
  const laptop = await playwright.chromium.launch({ args: ["--blink-settings=primaryPointerType=4,availablePointerTypes=6", "--touch-events=enabled"], ...(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {}) });
  try {
    await checkLaptop(laptop, origin, step, fingersOf);
    await checkNoBar(laptop, origin, step);
  } finally {
    await laptop.close();
  }
  const browser = await playwright.chromium.launch({ ignoreDefaultArgs: ["--hide-scrollbars"], ...(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {}) });
  try {
    const page = await browser.newPage({ viewport: { width: 1200, height: 800 } });
    await page.goto(origin);
    await page.waitForFunction(() => window.WordCanvas);
    await page.evaluate(mount, `<div style="height:300px"></div><div id="c" style="height:600px"></div><div style="height:1500px"></div>`);
    await step("computer: a scrollbar that comes or goes while zooming moves neither to another page nor the page around", async () => {
      const seen = await page.evaluate(async () => {
        const middle = () => ((b) => placeOf(b.left + app.clientWidth / 2, b.top + app.offsetHeight / 2))(app.getBoundingClientRect());
        const bar = () => app.offsetHeight - app.clientHeight;
        scrollTo(0, 250);
        await zoom(1);
        app.scrollTop = pages()[6].offsetTop + 300;
        await still();
        const out = [{ bar: bar(), ...middle() }];
        for (const z of [2, 1]) {
          await zoom(z);
          out.push({ bar: bar(), ...middle() });
        }
        app.scrollTop = 0;
        await zoom(2);
        const r = app.getBoundingClientRect();
        for (let i = 0; i < 12; i++) app.dispatchEvent(new WheelEvent("wheel", { clientX: r.left + 400, clientY: r.top + 200, deltaY: 100, ctrlKey: true, bubbles: true, cancelable: true }));
        await calm();
        return { out, scrolled: scrollY };
      });
      assert(seen.out[0].bar === 0 && seen.out[1].bar > 5, `there was no scrollbar to test with: ${JSON.stringify(seen.out)}`);
      for (const o of seen.out) assert(o.page === 6 && Math.abs(o.y - seen.out[0].y) < 0.03, `from page to page: ${JSON.stringify(seen.out)}`);
      assert.equal(seen.scrolled, 250, "the page around the editor moved");
    });
  } finally {
    await browser.close();
  }
}

const only = (process.env.BROWSERS ?? "chromium,webkit").split(",");
const parts = (process.env.PARTS ?? "zoom,text,bar,sizes,edges,iphone").split(",");
/** As many pages at a time as there are processors: with more, a finger that rests half a second does so in a page that stands still. */
let free = Math.max(2, availableParallelism());
const queue = [];
const inTurn = async (run) => {
  if (free > 0) free--;
  else await new Promise((go) => queue.push(go));
  try {
    return await run();
  } finally {
    const next = queue.shift();
    if (next) next();
    else free++;
  }
};
const sizes = SIZES.filter((s) => !process.env.SIZE || s.name === process.env.SIZE);
if (!sizes.length) throw new Error(`SIZE is one of: ${SIZES.map((s) => s.name).join(", ")}`);
try {
  if (only.includes("chromium")) await checkDesktop();
  await Promise.all(
    only.map(async (engine) => {
      const browser = await playwright[engine].launch(engine === "chromium" && process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {});
      try {
        await Promise.all(sizes.flatMap((size) => [...(parts.includes("zoom") ? [inTurn(() => check(browser, engine, size))] : []), ...(parts.includes("text") ? [inTurn(() => checkText(browser, engine, size))] : []), ...(parts.includes("bar") ? [inTurn(() => checkTools(browser, engine, size, checkBar))] : []), ...(parts.includes("sizes") ? [inTurn(() => checkTools(browser, engine, size, checkSizes))] : []), ...(parts.includes("edges") ? [inTurn(() => checkTools(browser, engine, size, checkEdges))] : []), ...(parts.includes("iphone") ? [inTurn(() => checkTools(browser, engine, size, checkIphone))] : [])]));
      } finally {
        await browser.close();
      }
    }),
  );
} finally {
  server.close();
}
if (failed) {
  console.log(`\n${failed} failed`);
  process.exit(1);
}
console.log("\nTouch: OK");
