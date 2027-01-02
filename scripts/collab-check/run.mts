// Collaboration end to end: the built editor in Chromium, the real server in token
// mode, and examples/embed-auth as the host app. Several people with different rights
// share a document while the server restarts and tokens expire.
//
//   npm run build:dist --workspace @forevka/wordcanvas && npm run check:collab
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import type { AddressInfo } from "node:net";
import type { Server } from "node:http";
import type { BrowserContextOptions, Page } from "playwright";
import { createApp } from "../../backend/src/app";
import { signDocToken, tokenAuthorizer } from "../../backend/src/auth/docToken";
import { loadDocument } from "../../backend/src/store/history";
import { MemoryChangeStore } from "../../backend/src/store/memoryStore";
import { serializeDocument } from "../../shared/src/index";
// @ts-expect-error — the example is plain JavaScript
import { createHost } from "../../examples/embed-auth/server.mjs";

/** CI must never hang: whatever isn't there after a while is an error that says what it was. */
const within = async <T>(ms: number, what: string, work: Promise<T>): Promise<T> => {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const late = new Promise<never>((_, reject) => (timer = setTimeout(() => reject(new Error(`nothing after ${ms / 1000} s: ${what}`)), ms)));
  return Promise.race([work, late]).finally(() => clearTimeout(timer));
};
setTimeout(() => {
  console.error("the whole check took longer than 6 minutes");
  process.exit(1);
}, 360_000).unref();

const { chromium } = createRequire(new URL("../../frontend/package.json", import.meta.url))("playwright") as typeof import("playwright");
const secret = "x".repeat(32);
/** Why the server refuses what one person sends, such as a limit that a host has set. */
const refusals: { review?: { by: string; why: string } | undefined; change?: { by: string; why: string; with?: string } | undefined } = {};
const { appendReviewOp, appendChange } = MemoryChangeStore.prototype;
const refuse = (what: { by: string; why: string } | undefined, by: string | undefined): void => {
  if (what?.by === by && what) throw Object.assign(new Error(what.why), { statusCode: 429 });
};
/** How long the server takes to store a comment. */
let reviewSlowness = 0;
MemoryChangeStore.prototype.appendReviewOp = async function (docId, env) {
  if (reviewSlowness) await new Promise((r) => setTimeout(r, reviewSlowness));
  refuse(refusals.review, env.author?.id);
  return appendReviewOp.call(this, docId, env);
};
/** How long the server takes to store a change. */
let slowness = 0;
MemoryChangeStore.prototype.appendChange = async function (docId, change) {
  if (slowness) await new Promise((r) => setTimeout(r, slowness));
  if (JSON.stringify(change.ops).includes(refusals.change?.with ?? "")) refuse(refusals.change, change.userId);
  return appendChange.call(this, docId, change);
};
const store = new MemoryChangeStore();
let port = 0;
const serve = async () => {
  const { app } = await createApp(store, { authorize: tokenAuthorizer([{ kid: "default", secret }]) });
  await app.listen({ port, host: "127.0.0.1" });
  port = (app.server.address() as AddressInfo).port;
  return app;
};
let app = await serve();
/** When it was stopped. */
const stops: number[] = [];
/** Chromium opens connections in advance, and Node waits for those that were never used. */
const stop = async (): Promise<void> => {
  stops.push(Date.now());
  const { server } = app;
  const closed = app.close();
  const rest = setTimeout(() => server.closeAllConnections(), 500);
  await closed.finally(() => clearTimeout(rest));
};
const TOKEN_SECONDS = 4;
/** The host app's own records, to change someone's rights in mid-session. */
const rights = new Map<string, Record<string, string>>();
const host = createHost({ secret, backendUrl: `http://127.0.0.1:${port}`, tokenSeconds: TOKEN_SECONDS, documents: rights }) as Server;
await new Promise<void>((r) => host.listen(0, "127.0.0.1", () => r()));
const origin = `http://127.0.0.1:${(host.address() as AddressInfo).port}`;
const browser = await chromium.launch(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {});

const errors: string[] = [];
const step = async (name: string, fn: () => Promise<void>): Promise<void> => {
  const t = Date.now();
  await within(90_000, name, fn()).catch((e: unknown) => {
    console.error(`FAILED ${name} (${Date.now() - t} ms)`, e); // at once: closing everything can take its time
    throw e;
  });
  console.log(`ok   ${name} (${Date.now() - t} ms)`);
};
type Ev = Record<string, unknown> & { event: string };
const open = async (who: string, doc?: string, before?: (page: Page) => Promise<unknown>, device: BrowserContextOptions = { viewport: { width: 1300, height: 900 } }): Promise<Page> => {
  const page = await (await browser.newContext(device)).newPage();
  await before?.(page);
  page.setDefaultTimeout(8_000);
  const loading = new Set<string>();
  page.on("request", (r) => loading.add(r.url()));
  for (const event of ["requestfinished", "requestfailed"] as const) page.on(event, (r) => loading.delete(r.url()));
  const failed: string[] = [];
  page.on("requestfailed", (r) => failed.push(`${new Date().toISOString().slice(14, 23)} ${r.method()} ${r.url()}: ${r.failure()?.errorText}`));
  const evaluate = page.evaluate.bind(page) as (fn: unknown, arg?: unknown) => Promise<unknown>;
  page.evaluate = ((fn: unknown, arg?: unknown) =>
    within(30_000, `${who}'s page was asked for ${String(fn).replace(/\s+/g, " ").slice(0, 160)}`, evaluate(fn, arg)).catch(async (e: Error) => {
      if (/^nothing after/.test(e.message)) {
        const other = await within(3_000, "", evaluate(() => 1)).then(() => "answers other questions", () => "answers nothing at all");
        throw new Error(`${e.message}\n  loading: ${[...loading].join(", ") || "nothing"}\n  the page ${other}`);
      }
      if (/Failed to fetch/.test(e.message)) {
        const server = await fetch(`http://127.0.0.1:${port}/`).then((r) => `answers ${r.status}`, (x: Error) => `doesn't answer: ${x.cause ?? x}`);
        throw new Error(`${e.message}\n  failed: ${failed.join("\n          ") || "no request"}\n  the server ${server}`);
      }
      throw e;
    })) as Page["evaluate"];
  // tsx wraps named functions in a helper that a page evaluating them doesn't have. The page
  // sets `editor` as soon as it has made one: listening from then on misses no event.
  await page.addInitScript(`
    globalThis.__name = (f) => f;
    globalThis.events = [];
    globalThis.states = [];
    let editor;
    Object.defineProperty(globalThis, "editor", {
      get: () => editor,
      set: (made) => {
        editor = made;
        for (const event of ["connectionChanged", "authError", "loadError", "refused"]) editor.on(event, ({ settled, ...d }) => {
          events.push({ event, ...d });
          if (event === "connectionChanged") states.push({ state: d.state, at: Date.now() });
          settled?.then(() => events.push({ event: "settled", ...d }));
        });
        editor.whenReady().then(() => (globalThis.mounted = true));
      },
    });`);
  page.on("pageerror", (e) => errors.push(`${who}: ${String(e)}`));
  await page.goto(`${origin}/?as=${who}${doc ? `&doc=${doc}` : ""}`);
  // Asked again and again, not awaited in the page: Chromium can lose track of a promise that
  // a script waits for while the editor loads ("Promise was collected"), and Playwright then
  // says that the page has navigated.
  await until(`${who}'s editor`, () => page.evaluate(() => (window as any).mounted === true));
  return page;
};
const events = (p: Page): Promise<Ev[]> => p.evaluate(() => (window as any).events as Ev[]);
const text = (p: Page): Promise<string> =>
  p.evaluate(async () => {
    const doc = (await (window as any).editor.whenReady()).getDocument();
    return doc.blocks.map((b: any) => (b.runs ?? []).map((r: any) => r.text).join("")).join("\n");
  });
const until = async (what: string, cond: () => Promise<boolean>, ms = 15_000): Promise<void> => {
  const end = Date.now() + ms;
  while (!(await within(Math.max(1_000, end - Date.now()) + 20_000, what, cond()))) {
    if (Date.now() > end) throw new Error(`timed out waiting for: ${what}`);
    await new Promise((r) => setTimeout(r, 50));
  }
};
/** Click into the first line. The page is the tall, wide canvas (the ribbon has some
 *  too), and a document that was only just set, or scrolled, is painted a frame later: until then
 *  the canvas can be that of a page far below the window, where a click takes the focus away. */
const clickText = async (p: Page): Promise<void> => {
  const find = (): Promise<{ x: number; y: number } | null> =>
    p.locator("#editor").evaluate((h) => {
      h.querySelector(".cw-app")!.scrollTop = 0;
      const r = [...h.querySelectorAll("canvas")].map((c) => c.getBoundingClientRect()).find((c) => c.width > 500 && c.height > 500 && c.y > 0 && c.y < innerHeight / 2);
      return r ? { x: r.x, y: r.y } : null;
    });
  let box = await find();
  await until("the page to be painted", async () => (box = await find()) !== null);
  await p.mouse.click(box!.x + 300, box!.y + 110);
};
const type = async (p: Page, s: string, delay = 0): Promise<void> => {
  await clickText(p);
  await p.keyboard.press("Control+End");
  await p.keyboard.type(s, { delay });
};
const comment = async (p: Page, s: string): Promise<void> => {
  await clickText(p);
  await p.keyboard.press("Shift+Home");
  await p.locator(".cw-comment-chip").click();
  await p.locator(".cw-comment-bubble textarea").fill(s);
  await p.locator(".cw-comment-bubble button", { hasText: "Comment" }).click();
};
/** Restore the version that is shown, and say yes to the question. */
const restoreShown = async (p: Page): Promise<void> => {
  await p.locator(".cw-ver-foot button", { hasText: "Restore this version" }).click();
  await p.locator(".cw-ver-ask button", { hasText: "Restore" }).click();
};
const badge = (p: Page): Promise<string> => p.locator(".cw-save").innerText();

try {
  const ada = await open("ada");
  let docId = "";
  await step("shares a document under an id the host approved, leaving its URL alone", async () => {
    await ada.evaluate(async () => {
      const { editor } = window as any;
      const doc = (await editor.whenReady()).getDocument();
      const p = doc.blocks.find((b: any) => b.kind === "paragraph" && b.style.align === "left" && b.runs.length === 1) ?? doc.blocks[0];
      const para = (id: string, t: string) => ({ ...p, id, style: { ...p.style, list: undefined, namedStyle: undefined }, runs: [{ text: t, style: { ...p.runs[0].style, fontSizePx: 16 } }] });
      await editor.setDocument({ section: { ...doc.section, header: undefined, footer: undefined }, stylesheet: doc.stylesheet, blocks: [para("one", "Shared text."), para("two", "Second.")] });
    });
    assert.equal(await badge(ada), "Not saved");
    await ada.evaluate(() => (window as any).editor.share());
    docId = await ada.evaluate(() => (window as any).editor.getDocId());
    assert.match(docId, /^[0-9a-f-]{36}$/);
    assert.equal(new URL(ada.url()).search, "?as=ada");
    await until("Saved", async () => (await badge(ada)) === "Saved");
    assert.equal((await store.getActivity(docId))!.createdBy, "ada");
  });

  const cy = await open("cy", docId);
  await step("two writers typing at once at one spot end up with the same text, each one's in one piece", async () => {
    await Promise.all([type(ada, " ADA WROTE THIS", 60), type(cy, " CY WROTE THAT", 60)]);
    await until("agreement", async () => {
      const [a, c] = await Promise.all([text(ada), text(cy)]);
      return a === c && a.length === "Shared text.\nSecond. ADA WROTE THIS CY WROTE THAT".length;
    });
    const both = await text(ada);
    assert(both.includes(" ADA WROTE THIS") && both.includes(" CY WROTE THAT"), both);
  });

  await step("an image added during the session reaches others and the export", async () => {
    const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAAEklEQVR4nGP4z8CAFWEXHbQSACj/P8Fu7N9hAAAAAElFTkSuQmCC", "base64");
    await ada.getByText("Insert", { exact: true }).first().click();
    const chooser = ada.waitForEvent("filechooser", { timeout: 5000 });
    await ada.locator('button[title*="image" i], button[title*="picture" i]').locator("visible=true").first().click();
    await (await chooser).setFiles({ name: "dot.png", mimeType: "image/png", buffer: png });
    const bytesAt = (p: Page): Promise<number> =>
      p.evaluate(async () => {
        const doc = (await (window as any).editor.whenReady()).getDocument();
        const img = doc.blocks.find((b: any) => b.kind === "image");
        return img?.src ? (await (await fetch(img.src)).blob()).size : 0;
      });
    await until("the image at the other end", async () => (await bytesAt(cy)) === png.length);
    const link = await app.inject({ url: `/docs/${docId}/document`, headers: { authorization: `Bearer ${await token("cy")}` } });
    assert(!link.body.includes("blob:"), "a session-local URL was stored");
    const docx = await app.inject({ url: `/docs/${docId}/export.docx`, headers: { authorization: `Bearer ${await token("cy")}` } });
    assert(docx.rawPayload.includes(Buffer.from("word/media/")), "the export has no image");
  });
  async function token(who: string): Promise<string> {
    return (await fetch(`${origin}/api/doc-token?as=${who}&doc=${docId}`)).text();
  }

  await step("two people begin the same header at once, and what both wrote stays", async () => {
    const header = (p: Page): Promise<string[]> => p.evaluate(() => ((window as any).__cw.editor.getDocument().section.header ?? []).map((b: any) => b.runs.map((r: any) => r.text).join("")));
    for (const p of [ada, cy]) {
      const sheet = p.locator('#editor .cw-app [data-page="0"]');
      await sheet.evaluate((e) => e.scrollIntoView());
      await p.waitForTimeout(200);
      const r = (await sheet.boundingBox())!;
      await p.mouse.dblclick(r.x + r.width * 0.4, r.y + r.height * 0.05);
    }
    assert.deepEqual([await header(ada), await header(cy)], [[], []], "looking at a header made one");
    await Promise.all([ada.keyboard.type("ADAHEAD"), cy.keyboard.type("CYHEAD")]);
    await until("both in both", async () => {
      const [a, c] = await Promise.all([header(ada), header(cy)]);
      // In one line if the one's header was there before the other's first letter: then that is typed in it.
      return a.join("|") === c.join("|") && ["ADAHEADCYHEAD", "CYHEADADAHEAD"].includes(a.join(""));
    }).catch(async (e: Error) => {
      throw new Error(`${e.message}; headers ${JSON.stringify([await header(ada), await header(cy)])}, texts ${JSON.stringify([await text(ada), await text(cy)])}`);
    });
    for (const p of [ada, cy]) await p.keyboard.press("Escape");
  });

  await step("a reader sees edits live and cannot make any", async () => {
    const vi = await open("vi", docId);
    await type(vi, "NOPE");
    await type(ada, " more");
    await until("the edit at the reader's", async () => (await text(vi)) === (await text(ada)));
    assert(!(await text(ada)).includes("NOPE"));
    const ime = await vi.context().newCDPSession(vi);
    const told = (): Promise<number> => vi.locator("[role=status]").count();
    const asked = (): Promise<boolean> => vi.evaluate(() => !dispatchEvent(new Event("beforeunload", { cancelable: true })));
    const before = [await text(vi), await told()];
    await ime.send("Input.imeSetComposition", { text: "NOPE", selectionStart: 4, selectionEnd: 4 });
    assert(!(await asked()), "a reader who composes a word is asked before the tab closes");
    await ime.send("Input.insertText", { text: "NOPE" });
    assert.deepEqual([await text(vi), await told()], before, "a reader who composes a word is told that its place is gone");
    assert(!(await asked()), "a reader who composed a word is asked before the tab closes");
    await vi.context().close();
  });

  await step("a commenter can comment and not edit", async () => {
    const bob = await open("bob", docId);
    await type(bob, "NOPE");
    await comment(bob, "Looks good to me");
    await until("the comment at the writer's", () =>
      ada.evaluate(async () => {
        const { threads } = await (window as any).editor.getReview();
        return threads.length === 1 && threads[0].comments[0].author.id === "bob" && threads[0].comments[0].body[0].text === "Looks good to me";
      }),
    );
    assert(!(await text(ada)).includes("NOPE"));
    await bob.context().close();
    // On a phone: a finger is held on a word.
    const phone = await open("bob", docId, undefined, { viewport: { width: 390, height: 664 }, hasTouch: true, isMobile: true });
    const page = await phone.locator(".cw-app [data-page='0']").boundingBox();
    const finger = await phone.context().newCDPSession(phone);
    const menu = phone.locator(".cw-touch-menu");
    // Where the first line is depends on how the page fits.
    for (let y = page!.y + page!.height * 0.08; !(await menu.locator("[data-item=copy]").isVisible()); y += 6) {
      assert(y < 600, "no word was found to hold");
      await finger.send("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: [{ x: page!.x + page!.width * 0.2, y }] });
      await phone.waitForTimeout(600);
      await finger.send("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
      await phone.waitForTimeout(250);
    }
    assert.deepEqual(await menu.locator("button:visible").evaluateAll((all) => all.map((b) => b.getAttribute("aria-label")).filter((n) => n !== "More")), ["Copy", "Comment", "Find"]);
    await menu.locator("[data-item=comment]").tap();
    await phone.locator(".cw-comment-bubble textarea").waitFor();
    // The bar has what somebody who comments may do, and no more.
    const bar = (page: Page) => page.locator(".cw-tb:visible .cw-tb-btn").evaluateAll((all) => all.map((b) => b.getAttribute("aria-label")));
    await phone.getByText("You can comment").waitFor();
    assert.deepEqual(await bar(phone), ["Find", "Comments", "All tools"]);
    await phone.locator(".cw-tb [aria-label=Comments]").tap();
    await phone.locator(".cw-review-body").getByText("Looks good to me").waitFor();
    if (process.env.SHOTS) await phone.screenshot({ path: `${process.env.SHOTS}/phone-commenter-comments.png` });
    await phone.locator('.cw-tb [aria-label="All tools"]').tap();
    const rows = await phone.locator(".cw-tb-list .cw-tb-row").evaluateAll((all) => all.map((r) => r.querySelector("span:not([aria-hidden])")!.textContent));
    assert.deepEqual(rows, ["Download", "Comments and suggestions", "File", "Review", "View"]);
    if (process.env.SHOTS) await phone.screenshot({ path: `${process.env.SHOTS}/phone-commenter.png` });
    await phone.locator(".cw-tb-search").fill("bold");
    assert.equal(await phone.locator(".cw-tb-list .cw-tb-row").count(), 0, "a tool that a commenter can't use is found");
    await phone.context().close();
    const reader = await open("vi", docId, undefined, { viewport: { width: 390, height: 664 }, hasTouch: true, isMobile: true });
    await reader.getByText("You can read").waitFor();
    assert.deepEqual(await bar(reader), ["Find", "All tools"]);
    await reader.context().close();
  });

  await step("comments that can't be loaded are not said to be none, and come by themselves", async () => {
    let down = true;
    const bob = await open("bob", docId, (page) => page.route("**/review", (r) => (down ? r.fulfill({ status: 503, body: "{}" }) : r.continue())));
    await bob.locator('.rib-tab[data-ribbon-tab="review"]').click();
    await bob.locator('button[title^="Review pane"]').click();
    await bob.locator(".cw-review-tab-comments").click();
    const pane = bob.locator(".cw-review-body");
    await pane.getByText("can't be loaded right now").waitFor();
    assert.doesNotMatch((await pane.textContent())!, /No comments/);
    if (process.env.SHOTS) await bob.screenshot({ path: `${process.env.SHOTS}/comments-missing.png` });
    down = false;
    await pane.getByText("Looks good to me").waitFor();
    assert.doesNotMatch((await pane.textContent())!, /can't be loaded/);
    await bob.context().close();
  });

  await step("a stranger gets an empty page and events, not somebody's document", async () => {
    const eve = await open("eve", docId);
    const seen = (await events(eve)).map((e) => e.event);
    assert.deepEqual([...new Set(seen)].sort(), ["authError", "loadError"]);
    await type(eve, "NOPE");
    assert.equal((await text(eve)).trim(), "");
    await eve.context().close();
  });

  await step("edits made while the server is down arrive once it is back", async () => {
    await stop();
    await until("an honest indicator", async () => /Reconnecting|Offline/.test(await badge(ada)));
    await Promise.all([type(ada, " ada-offline"), type(cy, " cy-offline")]);
    assert.match(await badge(ada), /Reconnecting|Offline/);
    app = await serve();
    await until("both edits everywhere", async () => {
      const [a, c] = await Promise.all([text(ada), text(cy)]);
      return a === c && a.includes("ada-offline") && a.includes("cy-offline");
    }, 40_000);
    await until("Saved", async () => (await badge(ada)) === "Saved" && (await badge(cy)) === "Saved");
  });

  await step("undo takes back your own edit, not a collaborator's", async () => {
    await type(ada, "ADAUNDO");
    await until("it at the other end", async () => (await text(cy)).includes("ADAUNDO"));
    await clickText(cy);
    await cy.keyboard.press("Control+Home");
    await cy.keyboard.type("CYKEEPS ");
    await until("that too", async () => (await text(ada)).includes("CYKEEPS"));
    await ada.locator("#editor").evaluate((h) => (h.querySelector('[aria-label="Document editor"]') as HTMLElement).focus());
    await ada.keyboard.press("Control+z");
    await until("undone everywhere", async () => {
      const [a, c] = await Promise.all([text(ada), text(cy)]);
      return a === c && !a.includes("ADAUNDO") && a.includes("CYKEEPS");
    });
  });

  await step("formats in one paragraph and new styles, made while the server is down, all stay, and undo takes only one's own", async () => {
    const look = (p: Page): Promise<string> => p.evaluate(() => {
      const { blocks, stylesheet } = (window as any).__cw.editor.getDocument();
      const runs = blocks.find((b: any) => b.id === "one").runs.filter((r: any) => r.style.underline || r.style.italic);
      return [...runs.map((r: any) => `${r.text}${r.style.underline ? "_" : ""}${r.style.italic ? "/" : ""}`), ...stylesheet.styles.map((s: any) => s.name).filter((n: string) => /^(Ada|Cy)'s$/.test(n)).sort()].join();
    });
    const make = async (p: Page, end: boolean, key: string, name: string): Promise<void> => {
      await clickText(p);
      await p.evaluate(([end, name]) => {
        const { editor } = (window as any).__cw;
        const { stylesheet } = editor.getDocument();
        const styles = [...stylesheet.styles, { id: name, name, type: "paragraph", char: {}, para: {} }];
        editor.dispatch((state: any) => ({ ops: [{ type: "setStylesheet", stylesheet: { ...stylesheet, styles } }], selectionAfter: state.selection, origin: "command" }));
        const length = editor.getDocument().blocks.find((b: any) => b.id === "one").runs.map((r: any) => r.text).join("").length;
        const [from, to] = end ? [length - 3, length] : [0, 3];
        editor.setSelection({ anchor: { blockId: "one", offset: from }, focus: { blockId: "one", offset: to } });
        editor.focus();
      }, [end, name] as const);
      await p.keyboard.press(key);
    };
    const [first, last] = await ada.evaluate(() => {
      const t = (window as any).__cw.editor.getDocument().blocks.find((b: any) => b.id === "one").runs.map((r: any) => r.text).join("");
      return [t.slice(0, 3), t.slice(-3)];
    });
    await stop();
    await until("both to notice", async () => (await Promise.all([ada, cy].map(badge))).every((b) => /Reconnecting|Offline/.test(b)));
    await make(ada, false, "Control+u", "Ada's");
    await make(cy, true, "Control+i", "Cy's");
    app = await serve();
    await until("both formats and both styles everywhere", async () => (await Promise.all([ada, cy].map(look))).every((l) => l === `${first}_,${last}/,Ada's,Cy's`), 40_000);
    await ada.keyboard.press("Control+z");
    await ada.keyboard.press("Control+z");
    await until("only Cy's", async () => (await Promise.all([ada, cy].map(look))).every((l) => l === `${last}/,Cy's`));
  });

  await step("text being composed lands where it was typed, though others edit before it", async () => {
    await clickText(ada);
    await ada.keyboard.press("Home");
    for (let i = 0; i < 3; i++) await ada.keyboard.press("ArrowRight");
    const ime = await ada.context().newCDPSession(ada);
    await ime.send("Input.imeSetComposition", { text: "に", selectionStart: 1, selectionEnd: 1 });
    await clickText(cy);
    await cy.keyboard.press("Home");
    await cy.keyboard.type("EARLIER ");
    await until("the edit on the server", async () => (await store.getChanges(docId, 0)).length > 0 && (await text(cy)).startsWith("EARLIER"));
    await new Promise((r) => setTimeout(r, 200));
    assert(!(await text(ada)).includes("EARLIER"), "a remote edit was applied under the composition");
    await ime.send("Input.insertText", { text: "日本" });
    await until("both", async () => {
      const [a, c] = await Promise.all([text(ada), text(cy)]);
      return a === c && a.startsWith("EARLIER CYK日本EEPS");
    });
  });

  await step("a word that is cut with a finger while another is being composed is cut for everybody, and no other", async () => {
    const words = "Alpha bravo charlie delta echo. ";
    const phone = await open("ada", docId, undefined, { viewport: { width: 390, height: 664 }, hasTouch: true, isMobile: true });
    const edit = (op: object): Promise<void> => phone.evaluate((op) => (window as any).__cw.editor.dispatch((s: any) => ({ ops: [op], selectionAfter: s.selection, origin: "command" })), op);
    await edit({ type: "insertText", at: { blockId: "two", offset: 0 }, text: words });
    await until("the words everywhere", async () => (await text(cy)).includes(words));
    await phone.locator(".cw-touch-menu").waitFor({ state: "attached" });
    const finger = await phone.context().newCDPSession(phone);
    // One in front of the word and one after it: what comes after it was counted with letters that nobody else had.
    for (const [word, left] of [["Alpha", " bravo hellocharlie delta echo. "], ["echo", "Alpha bravo hellocharlie delta . "]] as const) {
      const [x, y, before] = await phone.evaluate(async ([from, to]) => {
        const { editor } = (window as any).__cw;
        const caret = (offset: number) => (editor.setSelection({ anchor: { blockId: "two", offset }, focus: { blockId: "two", offset } }), editor.getSelectionAnchorRect());
        caret(from);
        editor.focus();
        await new Promise((r) => setTimeout(r, 200));
        const at = caret(from);
        caret(to);
        return [at.left, at.top + at.height / 2, editor.getSelectionAnchorRect().left] as const;
      }, [words.indexOf(word) + 2, words.indexOf("charlie")] as const);
      await finger.send("Input.imeSetComposition", { text: "hello", selectionStart: 5, selectionEnd: 5 });
      const after = await phone.evaluate(() => (window as any).__cw.editor.getSelectionAnchorRect().left as number);
      await finger.send("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: [{ x: word === "echo" ? x + after - before : x, y }] });
      await phone.waitForTimeout(600);
      await finger.send("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
      await phone.locator(".cw-touch-menu [data-item=cut]").tap();
      let all: string[] = [];
      await until("the same text for everybody", async () => {
        all = await Promise.all([phone, cy, ada].map(text));
        return all.every((t) => t === all[0] && t.includes(`\n${left}`));
      }, 5_000).catch((e: Error) => Promise.reject(new Error(`${e.message}: ${JSON.stringify(all)}`)));
      await edit({ type: "deleteRange", blockId: "two", start: 0, end: left.length });
      await edit({ type: "insertText", at: { blockId: "two", offset: 0 }, text: words });
      await until("the words again", async () => (await text(cy)).includes(words));
    }
    await edit({ type: "deleteRange", blockId: "two", start: 0, end: words.length });
    await until("as before", async () => !(await text(ada)).includes("Alpha"));
    await phone.context().close();
  });

  await step("a syllable that goes on after a command, and after what somebody else types, is the same for everybody", async () => {
    const words = "Alpha bravo charlie. ";
    const edit = (page: Page, op: object): Promise<void> => page.evaluate((op) => (window as any).__cw.editor.dispatch((s: any) => ({ ops: [op], selectionAfter: s.selection, origin: "command" })), op);
    await edit(ada, { type: "insertText", at: { blockId: "two", offset: 0 }, text: words });
    await until("the words everywhere", async () => (await text(cy)).includes(words));
    await ada.evaluate(() => {
      const { editor } = (window as any).__cw;
      editor.setSelection({ anchor: { blockId: "two", offset: 12 }, focus: { blockId: "two", offset: 12 } });
      editor.focus();
    });
    const keys = await ada.context().newCDPSession(ada);
    const compose = (text: string) => keys.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
    await compose("하");
    await ada.evaluate(() => (window as any).__cw.editor.align("center"));
    await edit(cy, { type: "insertText", at: { blockId: "two", offset: 0 }, text: "So: " });
    await until("what the other typed", async () => (await text(ada)).includes("So: Alpha"));
    await compose("한");
    await keys.send("Input.insertText", { text: "한" });
    let all: string[] = [];
    await until("the same text for everybody", async () => {
      all = await Promise.all([ada, cy].map(text));
      return all.every((t) => t === all[0] && t.includes("So: Alpha bravo 한charlie. "));
    }, 5_000).catch((e: Error) => Promise.reject(new Error(`${e.message}: ${JSON.stringify(all)}`)));
    await edit(ada, { type: "deleteRange", blockId: "two", start: 0, end: words.length + 5 });
    await until("as before", async () => !(await text(cy)).includes("Alpha"));
  });

  await step("rights that change in mid-session change the editor", async () => {
    const vi = await open("vi", docId);
    const toolbar = vi.locator(".cw-toolbar");
    assert(!(await toolbar.isVisible()), "a reader has no toolbar");
    rights.get(docId)!["vi"] = "write";
    await until("the toolbar", () => toolbar.isVisible());
    await until("a drawn ruler", () =>
      vi.locator("canvas.cw-ruler, .cw-ruler canvas").first().evaluate((c) => {
        const { width, height } = c as HTMLCanvasElement;
        return width > 0 && (c as HTMLCanvasElement).getContext("2d")!.getImageData(0, 0, width, height).data.some((v) => v !== 0);
      }),
    );
    await type(vi, " VI-NOW-WRITES");
    await until("vi's edit", async () => (await text(ada)).includes("VI-NOW-WRITES"));
    rights.get(docId)!["vi"] = "read";
    await until("a bare view again", async () => !(await toolbar.isVisible()));
    await type(vi, "NOPE");
    assert(!(await text(vi)).includes("NOPE"));
    // A document of their own is theirs to edit.
    await vi.evaluate(async () => {
      const { editor } = window as any;
      await editor.setDocument((await editor.whenReady()).getDocument());
    });
    await type(vi, " MY-COPY");
    assert((await text(vi)).includes("MY-COPY") && (await toolbar.isVisible()));
    assert(!(await text(ada)).includes("MY-COPY"));
    await vi.context().close();
  });

  type Thread = { id: string; status: string; anchor: { end: { offset: number } }; comments: Array<{ body: Array<{ text: string }> }> };
  const threads = (p: Page): Promise<Thread[]> => p.evaluate(async () => (await (window as any).editor.getReview()).threads);
  const said = async (p: Page): Promise<string[]> => (await threads(p)).flatMap((t) => t.comments.map((c) => c.body.map((r) => r.text).join("")));
  const pending = async (p: Page): Promise<unknown> => (await events(p)).filter((e) => e.event === "connectionChanged").at(-1);
  /** What the host was told about the text that was refused. */
  const told = async (p: Page, s: string): Promise<string[]> => (await events(p)).filter((e) => e.text === s).map((e) => e.event);
  const kept = (p: Page, s: string) => p.locator('[role="status"]', { hasText: s }).filter({ has: p.getByRole("button", { name: "Copy text" }) });

  await step("a comment that is refused comes back as a draft, and can be sent again", async () => {
    rights.get(docId)!["bob"] = "comment";
    const bob = await open("bob", docId);
    const before = await said(ada);
    refusals.review = { by: "bob", why: "too many comments today" };
    await comment(bob, "Is this right?");
    const bubble = bob.locator(".cw-comment-bubble");
    await until("the draft", async () => /too many comments today/.test(await bubble.innerText().catch(() => "")));
    assert.equal(await bubble.locator("textarea").inputValue(), "Is this right?");
    await until("no comment that nobody else has", async () => (await said(bob)).join() === before.join());
    const [refused, saved] = (await events(bob)).slice(-2);
    assert.deepEqual(refused, { event: "refused", docId, status: 429, message: "too many comments today", what: "comment", text: "Is this right?" });
    assert.deepEqual(saved, { event: "connectionChanged", state: "online", pending: 0 }); // only then
    // The text it is about moves on; the draft goes with it.
    const end = await bob.evaluate(async () => {
      const { anchor, focus } = await (window as any).editor.getSelection();
      return Math.max(anchor.offset, focus.offset) as number;
    });
    await clickText(ada);
    await ada.keyboard.press("Home");
    await ada.keyboard.type("NEW ");
    await until("ada's edit", async () => (await text(bob)).includes("NEW "));
    refusals.review = undefined;
    await bubble.getByRole("button", { name: "Comment" }).click();
    await until("it at the other end, once", async () => (await said(ada)).join() === [...before, "Is this right?"].join());
    assert.deepEqual(await told(bob, "Is this right?"), ["refused", "settled"]);
    assert.equal((await threads(ada)).at(-1)!.anchor.end.offset, end + "NEW ".length);

    // The same for a reply, though the pane is drawn anew when somebody else comments.
    refusals.review = { by: "bob", why: "too many comments today" };
    const mine = (await threads(bob)).at(-1)!.id;
    await bob.evaluate((id) => (window as any).editor.replyToComment(id, [{ text: "And this?", style: {} }]), mine);
    const reply = bob.locator(".cw-reply-box.open textarea");
    await until("the reply in its box", async () => (await reply.count()) === 1 && (await reply.inputValue()) === "And this?");
    assert.match(await bob.locator(".cw-thread", { has: reply }).innerText(), /Not saved: too many comments today/);
    assert.equal((await bob.locator(".cw-toolbar").boundingBox())!.x, 0, "opening the pane pushed the editor aside");
    await reply.focus();
    await reply.press("End");
    await bob.keyboard.type(" Or");
    await ada.evaluate((id) => (window as any).editor.replyToComment(id, [{ text: "Yes", style: {} }]), mine);
    await until("ada's reply", async () => (await said(bob)).includes("Yes"));
    await bob.keyboard.type(" that?");
    assert.equal(await reply.inputValue(), "And this? Or that?");
    refusals.review = undefined;
    await bob.locator(".cw-reply-box.open button").click();
    await until("the reply at the other end", async () => (await said(ada)).includes("And this? Or that?"));
    assert(!(await said(ada)).includes("And this?"));
    assert.equal(await bob.locator(".cw-reply-box.open").count(), 0);
    assert.deepEqual(await told(bob, "And this?"), ["refused", "settled"]);

    // An answer that is refused is not shown as given.
    refusals.review = { by: "bob", why: "too many comments today" };
    await bob.evaluate((id) => (window as any).editor.resolveThread(id), mine);
    await until("the thread open again", async () => (await threads(bob)).find((t) => t.id === mine)!.status === "open");
    assert.deepEqual((await events(bob)).filter((e) => e.event === "refused").at(-1), { event: "refused", docId, status: 429, message: "too many comments today", what: "other" });
    refusals.review = undefined;
    await bob.context().close();
  });

  await step("what was written is kept when somebody may not comment any more", async () => {
    const bob = await open("bob", docId);
    const before = await said(ada);
    await until("the comments", async () => (await said(bob)).join() === before.join());
    const thread = (await threads(bob))[0]!.id;
    await stop();
    await until("the lost connection", async () => /Reconnecting|Offline/.test(await badge(bob)));
    await comment(bob, "Written on the train");
    await bob.evaluate((id) => (window as any).editor.replyToComment(id, [{ text: "A reply, too", style: {} }]), thread);
    await comment(bob, "Not even sent");
    rights.get(docId)!["bob"] = "read";
    await new Promise((r) => setTimeout(r, TOKEN_SECONDS * 1000)); // what bob holds still lets them comment
    app = await serve();
    for (const s of ["Written on the train", "A reply, too", "Not even sent"]) await until(`"${s}" in a message`, () => kept(bob, s).isVisible(), 40_000);
    await until("the comments that the others see", async () => (await said(bob)).join() === before.join());
    assert.deepEqual(await said(ada), before);
    for (const s of ["Written on the train", "A reply, too"]) assert.deepEqual(await told(bob, s), ["refused"]);
    await bob.context().grantPermissions(["clipboard-read", "clipboard-write"]);
    await kept(bob, "Written on the train").getByRole("button", { name: "Copy text" }).click();
    await until("the copy", async () => (await bob.evaluate(() => navigator.clipboard.readText())) === "Written on the train");
    await until("word of the copy", async () => (await told(bob, "Written on the train")).includes("settled"));
    await new Promise((r) => setTimeout(r, 9_000)); // longer than an ordinary message stays
    assert(await kept(bob, "A reply, too").isVisible());
    await kept(bob, "A reply, too").getByRole("button", { name: "Close" }).click();
    assert.equal(await kept(bob, "A reply, too").count(), 0);
    assert.deepEqual(await told(bob, "A reply, too"), ["refused", "settled"]);
    assert.deepEqual(await told(bob, "Not even sent"), ["refused"]);
    await bob.context().close();
    rights.get(docId)!["bob"] = "comment";
  });

  await step("a comment doesn't go to the text that was selected before a click on a picture", async () => {
    const bob = await open("bob", docId);
    await clickText(ada);
    const pictures = (p: Page): Promise<number> => p.evaluate(async () => (await (window as any).editor.whenReady()).getDocument().blocks.filter((b: any) => b.kind === "image").length);
    const before = await pictures(ada);
    await ada.keyboard.press("Control+Home");
    await ada.evaluate(async () => {
      const canvas = Object.assign(document.createElement("canvas"), { width: 200, height: 200 });
      canvas.getContext("2d")!.fillRect(0, 0, 200, 200);
      const png = await new Promise<Blob | null>((r) => canvas.toBlob(r));
      const clipboardData = new DataTransfer();
      clipboardData.items.add(new File([png!], "a.png", { type: "image/png" }));
      document.activeElement!.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
    });
    await until("the picture", async () => (await pictures(bob)) === before + 1);
    const selected = (): Promise<boolean> => bob.evaluate(async () => (await (window as any).editor.getSelection()) !== null);
    const black = (): Promise<{ x: number; y: number } | null> => bob.evaluate(() => {
      const page = [...document.querySelectorAll<HTMLCanvasElement>("#editor .cw-app > div canvas")].find((c) => c.getBoundingClientRect().height > 500)!;
      const box = page.getBoundingClientRect();
      const [w, h] = [page.width, page.height];
      const { data } = page.getContext("2d")!.getImageData(0, 0, w, h);
      const dark = (x: number, y: number): boolean => data[(y * w + x) * 4 + 3]! > 250 && data[(y * w + x) * 4]! < 5;
      for (let y = 0; y < h - 60; y += 20) for (let x = 0; x < w - 60; x += 20) {
        if ([0, 20, 40, 60].every((d) => dark(x + d, y) && dark(x, y + d) && dark(x + d, y + d))) return { x: box.x + ((x + 30) * box.width) / w, y: box.y + ((y + 30) * box.height) / h };
      }
      return null;
    });
    await clickText(bob);
    assert.equal(await selected(), true);
    let at: { x: number; y: number } | null = null;
    await until("it to be painted", async () => (at = await black()) !== null);
    await bob.mouse.click(at!.x, at!.y);
    assert.equal(await selected(), false);
    // As after another window.
    await bob.evaluate(async () => {
      const at = document.activeElement as HTMLElement;
      at.blur();
      at.focus();
      await new Promise((r) => setTimeout(r, 50));
    });
    assert.equal(await selected(), false);
    await bob.keyboard.press("Control+Alt+m");
    await bob.locator('[role="status"]', { hasText: "Select the text to comment on first" }).waitFor();
    assert.equal(await bob.locator(".cw-comment-bubble textarea").count(), 0);
    await bob.context().close();
    await ada.keyboard.press("Control+z");
    await until("the picture to be gone", async () => (await pictures(ada)) === before);
  });

  await step("an edit that is too large for the socket is sent another way", async () => {
    // To this page everything is.
    const page = await open("cy", docId, (p) => p.addInitScript(`
      const { parse } = JSON;
      JSON.parse = (...args) => { const v = parse(...args); if (v?.type === "ready") v.maxMessage = 50; return v; };
    `));
    const posts: string[] = [];
    page.on("request", (r) => void (r.method() === "POST" && posts.push(new URL(r.url()).pathname)));
    await type(page, " CY-POSTED");
    await until("ada has it", async () => (await text(ada)).includes(" CY-POSTED"));
    await until("nothing is unsaved", async () => ((await pending(page)) as { pending: number }).pending === 0);
    assert(posts.includes(`/docs/${docId}/changes`), "it wasn't posted");
    await page.context().close();
  });

  await step("an edit that is refused can be undone, and the rest is saved", async () => {
    const page = await open("cy", docId);
    refusals.change = { by: "cy", why: "the document is too large", with: "CY-TOO-MUCH" };
    await page.context().setOffline(true);
    await type(page, " CY-OFFLINE");
    await page.keyboard.insertText(" CY-TOO-MUCH");
    await page.keyboard.type(" CY-AFTER");
    await page.context().setOffline(false);
    const notice = page.locator('[role="status"]', { hasText: "the document is too large" });
    await until("the message", () => notice.isVisible());
    await until("ada has what came before it", async () => (await text(ada)).includes(" CY-OFFLINE"));
    refusals.change = undefined;
    await notice.getByRole("button", { name: "Undo that change" }).click();
    await until("the connection is back", async () => ((await pending(page)) as { state: string }).state === "online");
    assert(!(await notice.isVisible()), "the message is still there");
    await type(page, " CY-LATER");
    await until("ada has it", async () => (await text(ada)).includes(" CY-OFFLINE CY-AFTER CY-LATER"));
    await until("both have the same", async () => (await text(ada)) === (await text(page)));

    await page.keyboard.press("Control+f");
    await page.getByRole("textbox", { name: "Find" }).fill("CY-LATER");
    const found = page.getByLabel("Match count");
    await until("one is found", async () => (await found.innerText()) === "1/1");
    await type(ada, " CY-LATER");
    await until("another is counted without searching again", async () => (await found.innerText()) === "1/2");
    await page.context().close();
  });

  await step("an edit that is refused ends the connection, and stays in the document for a copy", async () => {
    const page = await open("cy", docId);
    const before = await text(ada);
    refusals.change = { by: "cy", why: "the document is too large" };
    await type(page, " CY-TOO-MUCH");
    const notice = page.locator('[role="status"]', { hasText: "the document is too large" });
    await until("the message", () => notice.isVisible());
    assert.match(await notice.innerText(), /One of your changes can't be saved.*Download a copy/);
    const last = (await pending(page)) as { state: string; pending: number };
    assert.equal(last.state, "failed");
    assert(last.pending > 0, "the host can't tell that something is unsaved");
    const shown = await text(page);
    assert(shown.includes(" CY"), "the refused text is gone");
    await type(page, "NOPE");
    assert.equal(await text(page), shown);
    await new Promise((r) => setTimeout(r, 9_000));
    assert(await notice.isVisible(), "the message went away by itself");
    const saved = await page.evaluate(async () => {
      const { editor } = window as any;
      await editor.openDocx(await (await editor.exportDocx()).arrayBuffer());
      return (await editor.whenReady()).getDocument().blocks.map((b: any) => (b.runs ?? []).map((r: any) => r.text).join("")).join("\n");
    });
    assert(saved.includes(shown.split("\n").at(-1)!), "the copy lacks what was refused");
    assert(!(await notice.isVisible()), "the message is about a document that isn't open any more");
    assert.equal(await text(ada), before);
    refusals.change = undefined;
    await page.context().close();
  });

  await step("an editor destroyed while its token is pending leaves nothing behind", async () => {
    const page = await open("eve");
    const left = await page.evaluate(async () => {
      const w = window as any;
      w.editor.destroy();
      const container = document.getElementById("editor")!;
      const e = new w.editor.constructor({ container, backendUrl: "http://127.0.0.1:9", docId: "00000000-0000-0000-0000-000000000000", getAuthToken: () => new Promise(() => {}) });
      while (container.childElementCount === 0) await new Promise((r) => setTimeout(r, 20));
      e.destroy();
      return [container.childElementCount, document.body.childElementCount];
    });
    assert.deepEqual(left, [0, 3]); // the page's own header, container and script
    await page.context().close();
  });

  await step("a version can be named, looked at and restored", async () => {
    await ada.locator('.rib-tab[data-ribbon-tab="view"]').click();
    await ada.locator('button[title^="Activity"]').click();
    await ada.locator(".cw-versions button", { hasText: "Name this version" }).click();
    await ada.locator(".cw-input-modal input").fill("Before the rewrite");
    await ada.locator(".cw-input-modal button", { hasText: "Save" }).click();
    const row = ada.locator(".cw-versions-row", { hasText: "Before the rewrite" });
    await row.waitFor();
    const before = await text(ada);
    await type(cy, " REWRITE");
    await until("the rewrite", async () => (await text(ada)).includes("REWRITE"));
    await row.click();
    await ada.locator(".cw-ver-modal canvas").first().waitFor();
    if (process.env.SHOTS) await ada.screenshot({ path: `${process.env.SHOTS}/version-preview.png` });
    await restoreShown(ada);
    await until("the old text everywhere", async () => (await text(ada)) === before && (await text(cy)) === before);
    await ada.locator(".cw-ver-modal").waitFor({ state: "detached" });
    await clickText(cy);
    await cy.keyboard.press("Control+z"); // Cy's last edit was made in another text
    await new Promise((r) => setTimeout(r, 500));
    assert.deepEqual([await text(cy), await text(ada)], [before, before]);
  });

  await step("the history says what was done in one go, opens by keyboard, and shows what was changed", async () => {
    const rows = ada.locator(".cw-hist-row");
    await rows.filter({ hasText: "Restored “Before the rewrite”" }).waitFor();
    assert.equal(await ada.locator(".cw-hist h3").first().innerText(), "Today");
    const row = rows.filter({ hasText: "written" }).first();
    assert.match(await row.locator(".what").innerText(), /^(\w+ \d+, \d{4}, )?\d{1,2}:\d\d(\s[AP]M)?( – (\w+ \d+, \d{4}, )?\d{1,2}:\d\d(\s[AP]M)?)? · about [\d,]+ words? written/);
    const more = row.locator(".more");
    await more.focus();
    await ada.keyboard.press("Enter");
    await row.locator(".edits button").first().waitFor();
    assert.equal(await more.getAttribute("aria-expanded"), "true");
    if (process.env.SHOTS) await ada.screenshot({ path: `${process.env.SHOTS}/history.png` });
    await ada.keyboard.press("Enter");
    assert.equal(await more.getAttribute("aria-expanded"), "false");
    assert.equal(await row.locator(".edits").isVisible(), false);

    await row.locator(".open").focus();
    await ada.keyboard.press("Enter");
    await ada.locator(".cw-ver-marks", { hasText: /\d+ changes?/ }).waitFor();
    if (process.env.SHOTS) await ada.screenshot({ path: `${process.env.SHOTS}/history-changes.png` });
    await ada.locator(".cw-ver-marks input").uncheck();
    await ada.locator(".cw-ver-modal canvas").first().waitFor();
    const now = await text(ada);
    await ada.locator(".cw-ver-foot button", { hasText: "Restore this version" }).click();
    assert.match(await ada.locator(".cw-ver-ask").innerText(), /^Go back to the version of [^?]+\?\s+The document as it is now stays in the history[\s\S]* the document open\. It changes for them too\./);
    if (process.env.SHOTS) await ada.screenshot({ path: `${process.env.SHOTS}/restore-question.png` });
    await ada.locator(".cw-ver-ask button", { hasText: "Cancel" }).click();
    await ada.locator(".cw-ver-foot button", { hasText: "Name this version" }).click();
    await ada.locator(".cw-input-modal input").fill("An older one");
    await ada.locator(".cw-input-modal button", { hasText: "Save" }).click();
    await row.locator(".name", { hasText: "An older one" }).waitFor();
    assert.equal(await text(ada), now);
  });

  await step("somebody whose unsaved text has no place in a restored version is shown it", async () => {
    let down = false;
    let drop = (): void => {};
    const page = await open("cy", docId, (p) =>
      p.routeWebSocket(/\/ws\?/, (ws) => {
        if (down) return void ws.close();
        const server = ws.connectToServer();
        drop = () => void Promise.all([ws.close(), server.close()]);
      }));
    await ada.locator(".cw-versions button", { hasText: "Name this version" }).click();
    await ada.locator(".cw-input-modal input").fill("Without the new part");
    await ada.locator(".cw-input-modal button", { hasText: "Save" }).click();
    const row = ada.locator(".cw-versions-row", { hasText: "Without the new part" });
    await row.waitFor();
    const before = await text(ada);
    await clickText(ada);
    await ada.keyboard.press("Control+End");
    await ada.keyboard.press("Enter");
    await ada.keyboard.type("NEWPART");
    await until("the new paragraph", async () => (await text(page)).endsWith("NEWPART"));
    down = true;
    drop();
    await until("the lost connection", async () => /Reconnecting|Offline/.test(await badge(page)));
    await type(page, " CYALONE");
    await row.click();
    await restoreShown(ada);
    await until("the old text", async () => (await text(ada)) === before);
    down = false;
    const notice = page.locator('[role="status"]', { hasText: "restored an earlier version" });
    await until("the message", () => notice.isVisible());
    assert.match(await notice.innerText(), /^\W*(?!Somebody|You)\S.* restored an earlier version\. This text of yours has no place in it any more:\s+CYALONE\s/);
    if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/lost-text.png` });
    await notice.getByRole("button", { name: "Close" }).click();
    assert(!(await notice.isVisible()), "the message is still there");
    assert.equal(await text(page), before);
    await page.context().close();
  });

  await step("who writes while a version is restored goes on at the same words, or at the nearest place", async () => {
    const page = await open("cy", docId);
    await ada.locator(".cw-versions button", { hasText: "Name this version" }).click();
    await ada.locator(".cw-input-modal input").fill("While Cy writes");
    await ada.locator(".cw-input-modal button", { hasText: "Save" }).click();
    const row = ada.locator(".cw-versions-row", { hasText: "While Cy writes", hasNotText: "Before restoring" });
    await row.waitFor();
    const before = await text(ada);
    const restore = async (): Promise<void> => {
      await row.click();
      await restoreShown(ada);
      await ada.locator(".cw-ver-modal").waitFor({ state: "detached" });
      await until("the old text", async () => (await text(ada)) === before && (await text(page)) === before);
    };
    await clickText(page);
    await page.keyboard.press("Control+End");
    for (let i = 0; i < 3; i++) await page.keyboard.press("ArrowLeft");
    await page.keyboard.type("CY-BEFORE ");
    await until("what they wrote", async () => (await text(ada)).includes("CY-BEFORE "));
    await restore();
    await page.keyboard.type("CY-AFTER ");
    await until("the rest at the same words", async () => (await text(ada)) === `${before.slice(0, -3)}CY-AFTER ${before.slice(-3)}`);
    await restore();
    await page.keyboard.press("Control+End");
    await page.keyboard.press("Enter");
    await page.keyboard.type("A paragraph");
    await until("the new paragraph", async () => (await text(ada)) === `${before}\nA paragraph`);
    await restore();
    await page.keyboard.type(" that goes on");
    await until("the rest at the end of the one above", async () => (await text(ada)) === `${before} that goes on`);
    await restore();

    // Without a pause, and with letters on their way when it comes.
    slowness = 150;
    const typed = Array.from({ length: 24 }, (_, i) => `w${10 + i} `).join("");
    const [start, rest] = [before.slice(0, -3), before.slice(-3)];
    for (const [where, keys, first, last] of [["at the same words", ["ArrowLeft", "ArrowLeft", "ArrowLeft"], start, rest], ["at the end of the one above", ["Enter"], before, ""]] as const) {
      await page.keyboard.press("Control+End");
      for (const key of keys) await page.keyboard.press(key);
      const typing = page.keyboard.type(typed, { delay: 40 });
      await until("the first words", async () => (await text(ada)).includes("w11"));
      await row.click();
      await restoreShown(ada);
      await typing;
      await until("everything saved", async () => (await badge(page)) === "Saved" && (await text(page)) === (await text(ada)));
      const now = await text(ada);
      const goesOn = now.slice(first.length, now.length - last.length);
      assert(now.startsWith(first) && now.endsWith(last) && goesOn.length > 8 && typed.endsWith(goesOn), `what was typed on isn't ${where}, in one piece: ${now}`);
      await ada.locator(".cw-ver-modal").waitFor({ state: "detached" });
      await restore();
    }
    slowness = 0;
    await page.context().close();
  });

  await step("somebody without a right to the past reads along, and catches up after a lost connection", async () => {
    let claims: Record<string, unknown> = { sub: "zoe", name: "Zoe Doe", doc: docId, role: "read", history: false, comments: false };
    const credential = (): string => signDocToken({ kid: "default", secret }, { ...claims, exp: Math.floor(Date.now() / 1000) + TOKEN_SECONDS });
    let down = false;
    let drop = (): void => {};
    const reviews: string[] = [];
    const zoe = await open("vi", docId, async (page) => {
      await page.route("**/api/doc-token*", (r) => r.fulfill({ body: credential() }));
      await page.routeWebSocket(/\/ws\?/, (ws) => {
        if (down) return void ws.close();
        const server = ws.connectToServer();
        server.onMessage((m) => {
          if (JSON.parse(String(m)).type === "review") reviews.push(String(m));
          ws.send(m);
        });
        drop = () => void Promise.all([ws.close(), server.close()]);
      });
    });
    const states = async (): Promise<unknown[]> => (await events(zoe)).filter((e) => e.event === "connectionChanged").map((e) => e.state);
    const threads = (p: Page): Promise<number> => p.evaluate(async () => (await (window as any).editor.getReview()).threads.length);
    const before = await threads(cy);
    assert(before > 0 && (await threads(zoe)) === 0, "comments reached somebody they aren't for");
    await type(ada, " LIVE");
    await until("a live edit", async () => (await text(zoe)) === (await text(ada)));
    const bob = await open("bob", docId);
    await comment(bob, "Not for everybody");
    await until("the comment at another writer's", async () => (await threads(cy)) > before);

    down = true;
    drop();
    await until("the lost connection", async () => (await states()).includes("reconnecting"));
    await type(ada, " MISSED");
    await until("it on the server", async () => (await badge(ada)) === "Saved");
    assert(!(await text(zoe)).includes("MISSED"));
    down = false;
    await until("what was missed", async () => (await text(zoe)) === (await text(ada)));
    assert.deepEqual((await events(zoe)).filter((e) => e.event !== "connectionChanged"), []);
    assert.deepEqual([reviews, await threads(zoe)], [[], 0]);

    const get = async (path: string): Promise<number> => (await app.inject({ url: `/docs/${docId}${path}`, headers: { authorization: `Bearer ${credential()}` } })).statusCode;
    for (const path of ["", "/changes?since=0", "/versions", "/versions/1/document", "/activity"]) assert.equal(await get(path), 403, path);
    for (const path of ["/document", "/review", "/text"]) assert.equal(await get(path), 200, path);
    assert.equal(await zoe.locator(".cw-review-tab-comments").evaluate((e) => getComputedStyle(e).display), "none");

    // Other rights, with the next token.
    const [toolbar, activity, versions] = [zoe.locator(".cw-toolbar"), zoe.locator('button[title^="Activity"]'), zoe.locator(".cw-versions")];
    claims = { ...claims, role: "write", comments: true };
    await until("a toolbar and the comments", async () => (await toolbar.isVisible()) && (await threads(zoe)) === (await threads(cy)));
    await zoe.locator('.rib-tab[data-ribbon-tab="view"]').click();
    assert(!(await activity.isVisible()));
    if (process.env.SHOTS) await zoe.screenshot({ path: `${process.env.SHOTS}/without-the-past.png` });
    claims = { ...claims, history: true };
    await activity.waitFor();
    await activity.click();
    await versions.waitFor();
    claims = { ...claims, history: false };
    await versions.waitFor({ state: "hidden" });
    assert(!(await activity.isVisible()));
    await Promise.all([bob, zoe].map((p) => p.context().close()));
  });

  await step("an undo brings a deleted note back for those who weren't told of it", async () => {
    const notes = (p: Page): Promise<string[]> => p.evaluate(async () => Object.keys((await (window as any).editor.whenReady()).getDocument().footnotes ?? {}));
    const before = await text(ada);
    await clickText(ada);
    await ada.keyboard.press("End");
    await ada.keyboard.type(" NOTED");
    await ada.keyboard.press("Control+Alt+f");
    await until("a note", async () => (await notes(ada)).length === 1);
    const noted = await text(ada);
    await ada.mouse.wheel(0, -5000); // the caret went into the note, at the foot of the page
    await ada.waitForTimeout(200);
    await clickText(ada);
    await ada.keyboard.press("End");
    await ada.keyboard.press("Shift+Home");
    await ada.keyboard.press("Delete");
    await until("the deletion at another writer's", async () => !(await text(cy)).includes("NOTED") && (await badge(ada)) === "Saved");
    const claims = { sub: "max", name: "Max Doe", doc: docId, role: "read", history: false };
    const max = await open("vi", docId, (page) =>
      page.route("**/api/doc-token*", (r) => r.fulfill({ body: signDocToken({ kid: "default", secret }, { ...claims, exp: Math.floor(Date.now() / 1000) + TOKEN_SECONDS }) })),
    );
    assert.deepEqual([await notes(max), (await notes(cy)).length], [[], 1]);
    await ada.keyboard.press("Control+z");
    await until("the text everywhere", async () => (await text(ada)) === noted && (await text(cy)) === noted && (await text(max)) === noted);
    assert.deepEqual(await notes(max), await notes(ada));
    await max.context().close();
    for (let i = 0; i < 10 && (await text(ada)) !== before; i++) await ada.keyboard.press("Control+z");
    assert.deepEqual([await text(ada), await notes(ada)], [before, []]);
  });

  await step("notes keep the right numbers when some are deleted, by two at once too", async () => {
    type Block = { runs?: { text: string; style: { footnoteRef?: string } }[] };
    const marks = (p: Page): Promise<{ end: number; number: string }[]> =>
      p.evaluate(async () => ((await (window as any).editor.whenReady()).getDocument().blocks as Block[]).flatMap((b) => {
        let end = 0;
        return (b.runs ?? []).flatMap((r) => ((end += r.text.length), r.style.footnoteRef ? [{ end, number: r.text }] : []));
      }));
    const numbers = (what: string, want: string): Promise<void> =>
      until(what, async () => (await Promise.all([ada, cy].map(async (p) => (await marks(p)).map((m) => m.number).join()))).every((n) => n === want));
    const caret = async (p: Page, offset: number): Promise<void> => {
      await p.mouse.wheel(0, -5000); // with a new note the caret is at the foot of the page
      await p.waitForTimeout(200);
      await clickText(p);
      for (const key of ["Control+Home", ...Array<string>(offset).fill("ArrowRight")]) await p.keyboard.press(key);
    };
    const before = await text(ada);
    for (const offset of [3, 2, 1, 0]) {
      await caret(ada, offset);
      await ada.keyboard.press("Control+Alt+f");
    }
    await numbers("four notes", "1,2,3,4");
    const behind = async (p: Page, i: number): Promise<void> => caret(p, (await marks(p))[i]!.end);
    const backspace = async (p: Page, i: number): Promise<void> => {
      await behind(p, i);
      await p.keyboard.press("Backspace");
    };
    await ada.waitForTimeout(1_100); // or it is undone in one go
    await backspace(ada, 0);
    await numbers("one deleted", "1,2,3");
    await ada.keyboard.press("Control+z");
    await numbers("it undone", "1,2,3,4");
    // Both are there before one of them deletes: the way is counted in characters.
    await Promise.all([behind(ada, 0), behind(cy, 2)]);
    await Promise.all([ada, cy].map((p) => p.keyboard.press("Backspace")));
    await numbers("two deleted at once", "1,2");
    await Promise.all([ada, cy].map((p) => p.keyboard.press("Control+z")));
    await numbers("both undone", "1,2,3,4");
    for (let i = 0; i < 4; i++) await ada.keyboard.press("Control+z"); // one for each note
    await numbers("only the one that somebody else brought back", "1");
    await backspace(cy, 0);
    await until("the text as it was", async () => (await text(ada)) === before && (await text(cy)) === before);
  });

  await step("a stored document with something malformed in it opens, and is written in", async () => {
    const snapshot = serializeDocument((await loadDocument(store, docId))!.doc);
    snapshot.doc.blocks.splice(1, 0, null as never);
    Object.assign(snapshot.doc, { bookmarks: { gone: null } });
    const { docId: malformed } = await store.createDocument(snapshot);
    rights.set(malformed, { ada: "write", cy: "write" });
    const [a, b] = [await open("ada", malformed), await open("cy", malformed)];
    await type(a, " MENDED");
    await until("the text at the other writer's", async () => (await text(b)).includes("MENDED"));
    await type(b, " TOO");
    await until("both at the first one's", async () => (await text(a)).includes("MENDED TOO") && (await badge(a)) === "Saved");
    await b.reload();
    await b.waitForFunction(() => "editor" in window);
    assert.equal(await text(b), await text(a));
    await a.context().close();
    await b.context().close();
  });

  await step("what is typed beside a suggestion stays, and an undo puts back what an edit cut", async () => {
    type Suggested = { kind: string; anchor: Record<"start" | "end", { offset: number }>; parts?: unknown[] };
    const suggested = (p: Page): Promise<string[]> =>
      p.evaluate(async () => ((await (window as any).editor.getReview()).suggestions as Suggested[]).map((s) => `${s.kind} ${s.anchor.end.offset - s.anchor.start.offset}${s.parts ? ` in ${s.parts.length}` : ""}`).sort());
    const all = (what: string, line: string, want: string[]): Promise<void> =>
      until(what, async () => (await Promise.all([ada, cy].map(async (p) => (await text(p)).split("\n")[0] === line && (await suggested(p)).join() === want.join()))).every(Boolean));
    const mode = (p: Page, m: string): Promise<unknown> => p.evaluate((x) => (window as any).editor.setMode(x), m);
    const press = async (p: Page, ...keys: string[]): Promise<void> => {
      await clickText(p);
      for (const key of keys) await p.keyboard.press(key);
    };
    const pause = (): Promise<void> => ada.waitForTimeout(1_100); // or it is undone in one go
    const [line] = (await text(ada)).split("\n") as [string];
    await mode(ada, "suggest");
    await press(ada, "End", ...Array<string>(5).fill("Shift+ArrowLeft"), "Delete");
    await all("the deletion", line, ["delete 5"]);
    await pause();
    await press(ada, "End");
    await ada.keyboard.type("words");
    const both = ["delete 5", "insert 5"];
    await all("other words behind it", `${line}words`, both);
    await ada.keyboard.press("Control+z");
    await all("the typing undone", line, ["delete 5"]);
    await ada.keyboard.press("Control+y");
    await all("all of it redone", `${line}words`, both);
    await press(cy, "End", ...Array<string>(7).fill("ArrowLeft"));
    await cy.keyboard.type("!!");
    await all("somebody's text within the deletion", `${line.slice(0, -2)}!!${line.slice(-2)}words`, ["delete 7 in 2", "insert 5"]);
    await cy.keyboard.press("Control+z");
    await all("it undone", `${line}words`, both);
    await press(cy, "End", ...Array<string>(3).fill("ArrowLeft"), ...Array<string>(4).fill("Shift+ArrowLeft"), "Delete");
    await all("a deletion across both", `${line.slice(0, -2)}rds`, ["delete 3", "insert 3"]);
    await cy.keyboard.press("Control+z");
    await all("both as they were", `${line}words`, both);
    await ada.keyboard.press("Control+z");
    await all("what somebody else brought back, still suggested", `${line}wo`, ["delete 5", "insert 2"]);
    await ada.keyboard.press("Control+y");
    await all("the rest redone", `${line}words`, both);
    await ada.evaluate(() => (window as any).editor.acceptAllSuggestions());
    await all("the words after accepting", `${line.slice(0, -5)}words`, []);
    await ada.keyboard.press("Control+z");
    await all("the decision undone", `${line}words`, both);
    await press(cy, "End", ...Array<string>(6).fill("ArrowLeft"), "Backspace");
    await all("a letter less", `${line.slice(0, -2)}${line.slice(-1)}words`, ["delete 4", "insert 5"]);
    await ada.evaluate(() => (window as any).editor.rejectAllSuggestions());
    await all("the old words after refusing", `${line.slice(0, -2)}${line.slice(-1)}`, []);
    await cy.keyboard.press("Control+z");
    await all("the letter back, and nothing to decide again", line, []);
    await mode(ada, "edit");
  });

  await step("a restored version brings its suggestions back, for everybody, and Ctrl+Z takes that back", async () => {
    const both = async (): Promise<string[]> =>
      Promise.all([ada, cy].map(async (p) => JSON.stringify([await text(p), await p.evaluate(async () => ((await (window as any).editor.getReview()).suggestions as { id: string }[]).map((s) => s.id).sort())])));
    const all = (what: string, want: string): Promise<void> => until(what, async () => (await both()).every((s) => s === want));
    const mode = (m: string): Promise<unknown> => ada.evaluate((x) => (window as any).editor.setMode(x), m);
    await mode("suggest");
    await clickText(ada);
    await ada.keyboard.press("End");
    for (let i = 0; i < 5; i++) await ada.keyboard.press("Shift+ArrowLeft");
    await ada.keyboard.type("other");
    await until("two suggestions", async () => (await both()).every((s, _, [first]) => s === first && JSON.parse(s)[1].length === 2));
    const [undecided] = (await both()) as [string];
    if (!(await ada.locator(".cw-versions").isVisible())) {
      await ada.locator('.rib-tab[data-ribbon-tab="view"]').click();
      await ada.locator('button[title^="Activity"]').click();
    }
    await ada.locator(".cw-versions button", { hasText: "Name this version" }).click();
    await ada.locator(".cw-input-modal input").fill("To decide on");
    await ada.locator(".cw-input-modal button", { hasText: "Save" }).click();
    const row = ada.locator(".cw-versions-row", { hasText: "To decide on", hasNotText: "Before" });
    await row.waitFor();
    await ada.evaluate(() => (window as any).editor.acceptAllSuggestions());
    await until("nothing left to decide", async () => (await both()).every((s) => JSON.parse(s)[1].length === 0));
    const [accepted] = (await both()) as [string];

    await row.click();
    await ada.locator(".cw-ver-modal button", { hasText: "Compare" }).click();
    await ada.getByText("Both documents say the same").waitFor(); // as they do once all is accepted
    await ada.locator(".cw-cmp button", { hasText: "Close" }).click();
    await row.click();
    await ada.locator(".cw-ver-modal canvas").first().waitFor();
    assert.equal(await ada.locator(".cw-ver-note").count(), 0);
    if (process.env.SHOTS) await ada.screenshot({ path: `${process.env.SHOTS}/version-suggestions.png` });
    await restoreShown(ada);
    await all("the suggestions open again", undecided);
    await ada.locator(".cw-ver-modal").waitFor({ state: "detached" });
    await ada.locator(".cw-versions-row", { hasText: "Before restoring “To decide on”" }).waitFor();
    if (process.env.SHOTS) await ada.screenshot({ path: `${process.env.SHOTS}/restored-suggestions.png` });
    const late = await open("bob", docId);
    await until("the same for somebody who comes later", async () => (await late.evaluate(async () => (await (window as any).editor.getReview()).suggestions.length)) === 2);
    await late.context().close();
    await clickText(ada);
    await ada.keyboard.press("Control+z");
    await all("the accepted text again", accepted);
    await ada.keyboard.press("Control+z"); // what came before was made in another text
    await row.click();
    await restoreShown(ada);
    await all("the suggestions open once more", undecided);
    await type(cy, "Z");
    await until("somebody else's letter", async () => (await both()).every((s, _, [first]) => s === first && s !== undecided));
    const [edited] = (await both()) as [string];
    await clickText(ada);
    await ada.keyboard.press("Control+z");
    await ada.getByText("Others have edited the document since").click();
    await all("their letter still there", edited);
    await mode("edit");
    await ada.evaluate(() => (window as any).editor.rejectAllSuggestions());
    await until("nothing left to decide", async () => (await both()).every((s) => JSON.parse(s)[1].length === 0));
  });

  await step("a source comes with its citation, also for those who weren't told of it", async () => {
    const sources = (p: Page): Promise<string[]> => p.evaluate(async () => Object.values<any>((await (window as any).editor.whenReady()).getDocument().sources ?? {}).map((s) => s.title).sort());
    const cite = async (choose: () => Promise<void>): Promise<void> => {
      await clickText(ada);
      await ada.keyboard.press("End");
      await ada.keyboard.press("Control+Alt+c");
      await choose();
      await ada.locator(".cw-cite-chosen").waitFor();
      await ada.keyboard.press("Enter");
      await ada.locator(".cw-cite-modal").waitFor({ state: "detached" });
    };
    const before = await text(ada);
    await ada.locator('.rib-tab[data-ribbon-tab="references"]').click();
    await ada.locator('button[title^="Sources"]').click();
    await ada.getByRole("button", { name: "Import…" }).click();
    await ada.locator(".cw-cite-modal textarea").fill("@book{b, title={On lakes}, author={Roe, Bo}, year={2021}}");
    await ada.getByRole("button", { name: "Import", exact: true }).click();
    await until("the sources at another writer's", async () => (await sources(cy)).length === 1);
    await ada.keyboard.press("Escape");
    await ada.locator(".cw-cite-modal").waitFor({ state: "detached" });
    await cite(async () => {
      await ada.getByText("Add a new source…").click();
      await ada.getByRole("textbox", { name: "Article title" }).fill("On rivers");
      await ada.getByText("Add an author").click();
      await ada.getByRole("textbox", { name: "Last name, author 1" }).fill("Doe");
      await ada.getByRole("textbox", { name: "Year", exact: true }).fill("2020");
      await ada.getByRole("button", { name: "Use this source" }).click();
    });
    const cited = await text(ada);
    assert(cited.includes("(Doe, 2020)"), cited);
    for (const again of [false, true]) {
      await clickText(ada);
      await ada.keyboard.press("End");
      await ada.keyboard.press("Shift+ArrowLeft");
      await ada.keyboard.press("Delete");
      await until("the deletion", async () => (await text(ada)) !== cited && (await text(cy)) === (await text(ada)) && (await badge(ada)) === "Saved");
      const claims = { sub: "max", name: "Max Doe", doc: docId, role: "read", history: false };
      const max = await open("vi", docId, (page) =>
        page.route("**/api/doc-token*", (r) => r.fulfill({ body: signDocToken({ kid: "default", secret }, { ...claims, exp: Math.floor(Date.now() / 1000) + TOKEN_SECONDS }) })),
      );
      // What was imported is no secret, what came with a citation goes with it.
      assert.deepEqual([await sources(max), await sources(cy)], [["On lakes"], ["On lakes", "On rivers"]]);
      if (again) {
        await cite(async () => {
          await ada.getByRole("combobox", { name: "Source" }).fill("rivers");
          await ada.keyboard.press("Enter");
        });
      } else for (let i = 0; i < 20 && (await text(ada)) !== cited; i++) await ada.keyboard.press("Control+z");
      await until("the citation everywhere", async () => (await text(max)) === cited && (await text(cy)) === cited);
      assert.deepEqual(await sources(max), ["On lakes", "On rivers"]);
      await max.context().close();
    }
    for (let i = 0; i < 20 && (await sources(ada)).length > 0; i++) await ada.keyboard.press("Control+z");
    assert.deepEqual([await text(ada), await sources(ada)], [before, []]);
    await until("the same at another writer's", async () => (await text(cy)) === before && (await sources(cy)).length === 0);
  });

  await step("a comment is on its words again when deleted text comes back", async () => {
    type At = { blockId: string; offset: number };
    const words = (p: Page): Promise<string> => p.evaluate(async () => {
      const { anchor } = ((await (window as any).editor.getReview()).threads as { anchor: { start: At; end: At }; comments: { body: { text: string }[] }[] }[])
        .find((t) => t.comments[0]!.body[0]!.text === "Not four?") ?? {};
      if (!anchor) return "no comment";
      const block = (await (window as any).editor.whenReady()).getDocument().blocks.find((b: any) => b.id === anchor.start.blockId);
      const all = (block?.runs ?? []).map((r: any) => r.text).join("");
      return anchor.end.blockId === anchor.start.blockId ? all.slice(anchor.start.offset, anchor.end.offset) : "in several paragraphs";
    });
    const all = (what: string, line: string, on: string, pages = [ada, cy]): Promise<void> =>
      until(what, async () => (await Promise.all(pages.map(async (p) => (await text(p)).includes(line) && (await words(p)) === on))).every(Boolean));
    const press = async (...keys: string[]): Promise<void> => {
      for (const key of keys) await ada.keyboard.press(key);
    };
    const remove = async (): Promise<void> => {
      await ada.waitForTimeout(1_100); // or it is undone in one go
      await clickText(ada);
      await press("Control+End", ...Array<string>(4).fill("ArrowLeft"), ...Array<string>(22).fill("Shift+ArrowLeft"), "Delete");
    };
    const lines = "one two\n> three four\nfive six";
    await clickText(ada);
    await press("Control+End");
    await ada.keyboard.type("\none two\nthree four\nfive six");
    await press("ArrowUp", "Home", ...Array<string>(5).fill("Shift+ArrowRight"));
    await ada.evaluate(() => (window as any).editor.addComment([{ text: "Not four?" }]));
    await all("the comment", "three four", "three");
    await press("Control+z");
    await all("no comment", "three four", "no comment");
    await clickText(cy);
    for (const key of ["Control+End", "ArrowUp", "Home", ">", "Space"]) await cy.keyboard.press(key);
    await until("text before the words", async () => (await text(ada)).includes(lines));
    await press("Control+y");
    await all("the comment redone", lines, "three");
    await remove();
    await all("the text gone", "one six", "");
    await type(cy, " MEANWHILE");
    await until("somebody's text", async () => (await text(ada)).includes("MEANWHILE"));
    await press("Control+z");
    await all("the deletion undone", lines, "three");
    await press("Control+y");
    await all("it redone", "one six", "");
    await press("Control+z");
    await ada.evaluate(() => (window as any).editor.setMode("suggest"));
    await remove();
    await until("the suggested deletion", () => cy.evaluate(async () => (await (window as any).editor.getReview()).suggestions.length > 0));
    await cy.evaluate(() => (window as any).editor.rejectAllSuggestions());
    await all("it refused", lines, "three");
    const late = await open("cy", docId);
    await all("the same for who opens it now", lines, "three", [late]);
    await late.context().close();
    await ada.evaluate(() => (window as any).editor.setMode("edit"));
  });

  await step("a comment moves with text that is cut, and a copy of it keeps its author", async () => {
    type At = { blockId: string; offset: number };
    /** Who said it, and on which words. Ada's own page doesn't know who she is. */
    const said = (p: Page): Promise<string[]> => p.evaluate(async () => {
      const { threads } = (await (window as any).editor.getReview()) as { threads: { anchor: { start: At; end: At }; comments: { author: { id: string }; body: { text: string }[] }[] }[] };
      const { blocks } = (await (window as any).editor.whenReady()).getDocument();
      return threads.filter((t) => t.comments[0]!.body[0]!.text === "Which fox?").map(({ anchor, comments }) => {
        const all = (blocks.find((b: any) => b.id === anchor.start.blockId)?.runs ?? []).map((r: any) => r.text).join("");
        return `${comments[0]!.author.id}: ${all.slice(anchor.start.offset, anchor.end.offset)}`;
      });
    });
    const all = (what: string, line: string, on: string[]): Promise<void> =>
      until(what, async () => (await Promise.all([ada, cy].map(async (p) => (await text(p)).endsWith(line) && (await said(p)).join().replaceAll("anon:", "ada:") === on.join()))).every(Boolean));
    const press = async (p: Page, ...keys: string[]): Promise<void> => {
      for (const key of keys) await p.keyboard.press(key);
    };
    await clickText(ada);
    await press(ada, "Control+End");
    await ada.keyboard.type("\nred fox\nlast");
    await press(ada, "ArrowUp", "End", ...Array<string>(3).fill("Shift+ArrowLeft"));
    await ada.evaluate(() => (window as any).editor.addComment([{ text: "Which fox?" }]));
    await all("the comment", "\nred fox\nlast", ["ada: fox"]);
    await press(ada, "Home", "Shift+End", "Control+x");
    await all("the text cut", "\n\nlast", ["ada: "]);
    await press(ada, "ArrowDown", "End", "Control+v");
    await all("the text and its comment", "\n\nlastred fox", ["ada: fox"]);
    await press(ada, "Control+z");
    await all("the paste undone", "\n\nlast", ["ada: "]);
    await press(ada, "Control+y");
    await all("it redone", "\n\nlastred fox", ["ada: fox"]);
    await clickText(cy);
    await press(cy, "Control+End", ...Array<string>(7).fill("Shift+ArrowLeft"), "Control+c", "Control+End", "Home", "Control+v");
    await all("somebody else's copy", "\n\nred foxlastred fox", ["ada: fox", "ada: fox"]);
  });

  await step("the session outlives its tokens", async () => {
    const life = TOKEN_SECONDS * 1000;
    await new Promise((r) => setTimeout(r, Math.max(0, stops.at(-1)! + 3.5 * life - Date.now())));
    await type(cy, " STILL HERE");
    await until("an edit", async () => (await text(ada)).includes("STILL HERE"));
    const seen = (await events(ada)).filter((e) => e.event === "authError");
    assert.deepEqual(seen, []);
    const states = await ada.evaluate(() => (window as any).states as { state: string; at: number }[]);
    const lost = states.filter(({ state }, i) => state === "reconnecting" && !["reconnecting", "offline"].includes(states[i - 1]?.state ?? "")).map(({ at }) => at);
    // A new token goes over the connection there is. That is lost only when the server stops, and at times
    // once more when it is back: when the token from before the stop ends before a new one is there.
    assert(lost.length > 0, "the stops are noticed");
    assert.deepEqual(lost.filter((at) => !stops.some((stopped) => at >= stopped && at <= stopped + life)).map((at) => `${at - stops.at(-1)!} ms after the last stop`), []);
  });

  await step("what somebody deletes in many paragraphs is shown to others in one go", async () => {
    const lines = 60;
    await type(ada, Array.from({ length: lines }, (_, i) => `\nline ${i}`).join(""));
    await until("the lines", async () => (await text(cy)).endsWith(`line ${lines - 1}`));
    await cy.evaluate(() => {
      (window as any).shown = 0;
      (window as any).editor.on("reviewChanged", () => (window as any).shown++);
    });
    await ada.evaluate(() => (window as any).editor.setMode("suggest"));
    for (let i = 1; i < lines; i++) await ada.keyboard.press("Shift+ArrowUp");
    await ada.keyboard.press("Delete");
    const left = (p: Page): Promise<number> => p.evaluate(async () => (await (window as any).editor.getReview()).suggestions.length);
    await until("all that was deleted", async () => (await left(ada)) >= lines && (await left(cy)) === (await left(ada)));
    await cy.waitForTimeout(200);
    const shown = await cy.evaluate(() => (window as any).shown as number);
    if (shown < 1 || shown > lines / 2) throw new Error(`${await left(cy)} records were shown in ${shown} steps`);
    await ada.evaluate(() => (window as any).editor.acceptAllSuggestions());
    await until("it accepted", async () => (await left(cy)) === 0 && !(await text(cy)).includes("line 5"));
    await ada.evaluate(() => (window as any).editor.setMode("edit"));
  });

  await step("what somebody else writes doesn't scroll the page away from what is being read", async () => {
    await type(ada, Array.from({ length: 80 }, (_, i) => `\nmore ${i}`).join(""));
    await until("the lines", async () => (await text(cy)).endsWith("more 79"));
    await type(cy, "CYHERE");
    await until("cy's word", async () => (await text(ada)).endsWith("CYHERE"));
    const scrolled = (p: Page, to?: number): Promise<number> =>
      p.locator("#editor .cw-app").evaluate((e, top) => { if (top !== undefined) e.scrollTop = top; return Math.round(e.scrollTop); }, to);
    assert((await scrolled(cy)) > 500, "typing at the end shows the end");
    await scrolled(cy, 0);
    // In front of cy's caret, which goes along with it.
    await ada.keyboard.press("Home");
    await ada.keyboard.type("ADAFIRST ");
    await until("it at the other end", async () => (await text(cy)).includes("ADAFIRST"));
    await cy.waitForTimeout(200);
    assert.equal(await scrolled(cy), 0);
  });

  await step("what two people write or suggest at one spot stays in one piece each, and each sees the other's caret where it is", async () => {
    const carets = (p: Page, which: string): Promise<string[]> =>
      p.locator("#editor").evaluate((h, which) => [...h.querySelectorAll<HTMLElement>(which)].filter((c) => c.style.display !== "none").map((c) => `${c.style.left} ${c.style.top}`), which);
    const suggested = (p: Page): Promise<string[]> => p.evaluate(async () => {
      const editor = (window as any).editor;
      const { blocks } = (await editor.whenReady()).getDocument();
      const textOf = (id: string): string => blocks.find((b: any) => b.id === id).runs.map((r: any) => r.text).join("");
      return (await editor.getReview()).suggestions.map(({ anchor: { start, end } }: any) => textOf(start.blockId).slice(start.offset, end.offset)).sort();
    });
    slowness = 250; // what is typed meanwhile waits, and the caret is told before it
    for (const [n, modes] of [["edit", "edit"], ["suggest", "suggest"], ["suggest", "edit"]].entries()) {
      await type(ada, "\n");
      await until("the new paragraph", async () => (await text(cy)) === (await text(ada)) && (await badge(ada)) === "Saved");
      const each = [ada, cy].map((p, i) => ({ p, mode: modes[i]!, says: `${"AC"[i]}${n} words of ${["Ada", "Cy, who goes on when Ada has stopped"][i]}. ` })); // nothing of Ada's then puts Cy's caret right
      for (const { p, mode } of each) await p.evaluate((m) => (window as any).editor.setMode(m), mode);
      await Promise.all(each.map(({ p, says }) => type(p, says, 70)));
      const now = async (): Promise<string[]> => Promise.all(each.map(async ({ p }) => (await text(p)).split("\n").at(-1)!));
      const orders = [each[0]!.says + each[1]!.says, each[1]!.says + each[0]!.says];
      await until("everything saved", async () => (await Promise.all(each.map(({ p }) => badge(p)))).every((b) => b === "Saved") && (await now()).every((t, _, [first]) => t === first && t.length === orders[0]!.length));
      const [line] = await now();
      assert(orders.includes(line!), `${modes}: ${line}`);
      const want = each.filter(({ mode }) => mode === "suggest").map(({ says }) => says).sort();
      for (const { p } of each) await until(`only one's own words suggested (${modes})`, async () => (await suggested(p)).join("|") === want.join("|"));
      await ada.waitForTimeout(500); // the last caret has arrived: a wrong one stays wrong
      for (const [me, other] of [[ada, cy], [cy, ada]] as const) assert.deepEqual(await carets(me, ".cw-rcaret"), await carets(other, ".cw-caret"), `the other's caret (${modes})`);
      await ada.evaluate(() => (window as any).editor.acceptAllSuggestions());
      await until("nothing suggested", async () => (await Promise.all(each.map(({ p }) => suggested(p)))).every((s) => s.length === 0));
      for (const { p } of each) await p.evaluate(() => (window as any).editor.setMode("edit"));
    }
    slowness = 0;
  });

  /** Ada and Cy, both in the first cell of a table with three rows. */
  const inRows = async () => {
    const a = await open("ada");
    await a.evaluate(async () => {
      const { editor } = window as any;
      const doc = (await editor.whenReady()).getDocument();
      const p = doc.blocks.find((b: any) => b.kind === "paragraph" && b.runs.length === 1);
      const para = (id: string, t: string) => ({ ...p, id, style: { ...p.style, list: undefined, namedStyle: undefined }, runs: [{ text: t, style: { ...p.runs[0].style, fontSizePx: 16 } }] });
      const rows = [1, 2, 3].map((n) => ({ id: `r${n}`, cells: [1, 2].map((m) => ({ id: `c${n}${m}`, blocks: [para(`p${n}${m}`, `Cell ${n}${m}`)] })) }));
      const table = { kind: "table", id: "t", revision: 0, columnWidthsPx: [200, 200], rows };
      await editor.setDocument({ section: { ...doc.section, header: undefined, footer: undefined }, stylesheet: doc.stylesheet, blocks: [para("above", "Above."), table, para("below", "Below.")] });
      await editor.share();
    });
    const id = (await a.evaluate(() => (window as any).editor.getDocId())) as string;
    const c = await open("cy", id);
    const cells = (p: Page): Promise<string> => p.evaluate(async () =>
      (await (window as any).editor.whenReady()).getDocument().blocks.map((b: any) => (b.kind === "table" ? b.rows : [{ cells: [{ blocks: [b] }] }])
        .map((r: any) => r.cells.map((x: any) => x.blocks.map((y: any) => y.runs.map((z: any) => z.text).join("")).join("/")).join(",")).join("|")).join("\n"));
    for (const p of [a, c]) {
      await clickText(p);
      for (const key of ["Control+Home", "ArrowDown", "End"]) await p.keyboard.press(key);
    }
    await a.locator("#editor [data-ribbon-tab=table]").click();
    const button = a.locator("#editor .rib-panel.active").getByTitle("Delete row", { exact: true });
    await button.waitFor();
    return {
      a, c, id, cells, button,
      both: (want: string) => until(`${JSON.stringify(want)} for both`, async () => (await cells(a)) === want && (await cells(c)) === want).catch(async (e: Error) => {
        throw new Error(`${e.message}; Ada has ${JSON.stringify(await cells(a))}, Cy ${JSON.stringify(await cells(c))}`);
      }),
      /** What the notices give Cy back. */
      offered: (): Promise<string> => c.evaluate(() => [...document.querySelectorAll("[role=status]")].filter((x) => /where you were typing/.test(x.textContent!)).map((x) => /:([^:]+?)Copy text/.exec(x.textContent!)?.[1] ?? x.textContent).join(" + ")),
      /** Whether Cy is asked before the tab closes. */
      asked: (): Promise<boolean> => c.evaluate(() => !dispatchEvent(new Event("beforeunload", { cancelable: true }))),
    };
  };
  const TYPED = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
  /** What was stored of it before the first change by somebody else. */
  const savedFirst = async (id: string): Promise<string> => {
    const changes = await store.getChanges(id, 0);
    const { siteId } = changes.find((x) => x.ops.some((op) => op.type === "insertText"))!;
    return changes.slice(0, changes.findIndex((x) => x.siteId !== siteId)).flatMap((x) => x.ops).map((op) => (op.type === "insertText" ? op.text : "")).join("");
  };

  await step("what is typed in a table row that somebody deletes stays out of the next one, and none of it is lost", async () => {
    const { a, c, id, cells, button, both, offered, asked } = await inRows();
    slowness = 250; // so that some of it isn't saved yet
    const typing = c.keyboard.type(TYPED, { delay: 60 });
    await until("the first letters at the other end", async () => (await cells(a)).includes("Cell 11abc"));
    await button.click();
    await typing;
    await both("Above.\nCell 21,Cell 22|Cell 31,Cell 32\nBelow.");
    const saved = await savedFirst(id);
    await until("the rest in the notice", async () => (saved + (await offered())).replaceAll(" + ", "") === TYPED).catch(async (e: Error) => {
      throw new Error(`${e.message}; saved ${saved}, offered ${await offered()}`);
    });
    assert(saved.length > 2 && saved.length < TYPED.length - 10, saved);
    await c.keyboard.type("Q");
    await until("typing to go on in the text", async () => (await cells(a)).includes("Q") && (await cells(a)) === (await cells(c)));
    await until("Saved", async () => (await badge(c)) === "Saved");
    assert(await asked(), "the tab closes, though the text is only in the notices");
    for (const close of await c.locator("[role=status]").getByRole("button", { name: "Close" }).all().then((all) => all.reverse())) await close.click();
    assert(!(await asked()), "it asks though there is nothing to lose");
    slowness = 0;
    for (const p of [a, c]) await p.context().close();
  });

  await step("a word that is composed in a table row as somebody deletes it isn't lost either, and not in the next one", async () => {
    const { a, c, cells, button, both, offered, asked } = await inRows();
    const ime = await c.context().newCDPSession(c);
    const compose = (text: string): Promise<unknown> => ime.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
    // Begun when the row is gone, and it takes longer than a pause does.
    await c.keyboard.type("x");
    await until("it at the other end", async () => (await cells(a)).includes("Cell 11x"));
    await c.keyboard.type("y");
    await button.click();
    await until("the row gone", async () => !(await cells(c)).includes("Cell 11"));
    await compose("か");
    await c.waitForTimeout(2_000);
    assert(await asked(), "the tab closes, though letters are held back");
    await compose("かんじ");
    await ime.send("Input.insertText", { text: "漢字" });
    await both("Above.\nCell 21,Cell 22|Cell 31,Cell 32\nBelow.");
    await until("the word in the notice", async () => (await offered()).includes("漢字"));

    // Begun in the row, which goes meanwhile.
    await compose("KANJ");
    await until("it to be seen", async () => (await cells(c)).includes("KANJ"));
    await button.click();
    await until("the row gone at Ada's", async () => !(await cells(a)).includes("Cell 21"));
    await c.waitForTimeout(2_000);
    await ime.send("Input.insertText", { text: "KANJI" });
    await both("Above.\nCell 31,Cell 32\nBelow.");
    await until("that word in a notice", async () => (await offered()).includes("KANJI"));
    await c.waitForTimeout(1_600); // Cy has seen it
    await compose("OK");
    await ime.send("Input.insertText", { text: "OK" });
    await until("the next word in the text", async () => (await cells(a)).includes("OK") && (await cells(a)) === (await cells(c)));

    // Nobody can write any more as it is done.
    const mode = (to: string): Promise<unknown> => c.evaluate(async (m) => void (await (window as any).editor.whenReady()).setMode(m), to);
    const before = await cells(c);
    await compose("LATE");
    await until("it to be seen", async () => (await cells(c)).includes("LATE"));
    await mode("view");
    await ime.send("Input.insertText", { text: "LATER" });
    await both(before);
    await until("the last word in a notice", async () => (await offered()).includes("LATER"));

    // Whoever only reads has nothing to lose, whatever keys they press.
    const known = await offered();
    await c.keyboard.type("NO");
    await button.click();
    await both("Above.\nBelow.");
    await c.keyboard.type("PE");
    await c.waitForTimeout(2_000);
    assert.equal(await offered(), known, "somebody who only reads is told that their place is gone");
    for (const p of [a, c]) await p.context().close();
  });

  await step("a message that is copied or closed leaves the keyboard where it was", async () => {
    const page = await open("ada");
    const ime = await page.context().newCDPSession(page);
    const said = page.locator("[role=status]", { hasText: "where you were typing" });
    const press = (name: string): Promise<void> => said.getByRole("button", { name }).click();
    const mode = (m: string): Promise<unknown> => page.evaluate(async (x) => void (await (window as any).editor.whenReady()).setMode(x), m);
    /** Something typed that finds no place, so that a message has it. */
    const lose = async (): Promise<void> => {
      await ime.send("Input.imeSetComposition", { text: "LOST", selectionStart: 4, selectionEnd: 4 });
      await until("it to be seen", async () => (await text(page)).includes("LOST"));
      await mode("view");
      await ime.send("Input.insertText", { text: "LOST" });
      await mode("edit");
      await said.waitFor();
    };
    const lands = async (letters: string): Promise<void> => {
      await page.keyboard.type(letters);
      await until(`${letters} in the text`, async () => (await text(page)).includes(letters), 3_000);
    };
    const selected = (): Promise<string> => page.evaluate(() => getSelection()!.toString().trim());
    await clickText(page);
    await page.context().grantPermissions(["clipboard-write"]);
    await lose();
    await press("Copy text");
    await said.getByRole("button", { name: "Copied" }).waitFor();
    await lands("AFTERCOPY");
    await press("Close");
    await lands("AFTERCLOSE");

    await lose();
    await said.getByText("LOST", { exact: true }).dblclick({ position: { x: 20, y: 15 } }); // the box is wider than the word
    assert.equal(await selected(), "LOST", "the text of a message can't be selected");
    await press("Close");
    await lands("AFTERSELECTING");

    // Where the page may not use the clipboard, the text is selected for Ctrl+C.
    await page.evaluate(() => (navigator.clipboard.writeText = () => Promise.reject(new Error("no"))));
    await lose();
    await press("Copy text");
    await until("it selected", async () => (await selected()) === "LOST");
    await press("Close");
    await lands("AFTERREFUSAL");

    await lose();
    await said.getByRole("button", { name: "Close" }).focus();
    await page.keyboard.press("Enter");
    await lands("AFTERENTER");

    // Somewhere else in the host's page, and nowhere.
    await lose();
    await page.evaluate(() => document.body.prepend(Object.assign(document.createElement("input"), { id: "theirs" })));
    const theirs = page.locator("#theirs");
    await theirs.focus();
    await press("Close");
    await page.keyboard.type("title");
    assert.equal(await theirs.inputValue(), "title");
    await clickText(page);
    await lose();
    await page.evaluate(() => (document.activeElement as HTMLElement).blur());
    await press("Close");
    assert(await page.evaluate(() => document.activeElement === document.body), "the focus went to the document, where it wasn't");
    await page.context().close();
  });

  await step("letters that are held back, or being composed, survive a restored version and a file that replaces the document", async () => {
    const server = async (path: string, init: RequestInit, token?: string): Promise<any> => {
      const res = await fetch(`http://127.0.0.1:${port}${path}`, { method: "POST", ...init, headers: { ...init.headers, ...(token ? { authorization: `Bearer ${token}` } : {}) } });
      assert(res.ok, `${path}: ${res.status} ${await res.clone().text()}`);
      return res.json();
    };
    const json = (body: object): RequestInit => ({ body: JSON.stringify(body), headers: { "content-type": "application/json" } });
    const { token } = await server("/admin/login", json({ username: "admin", password: "admin" }));
    for (const how of ["restore", "replace"]) {
      const { a, c, id, cells, button, offered } = await inRows();
      const all = await cells(a);
      const file = await a.evaluate(async () => [...new Uint8Array(await (await (window as any).editor.exportDocx()).arrayBuffer())]);
      const version = await server(`/docs/${id}/versions`, json({ name: "All rows" }), token);
      const comes = (): Promise<unknown> => how === "restore"
        ? server(`/docs/${id}/versions/${version.version}/restore`, json({}), token)
        : server(`/docs/${id}/replace`, { body: new Uint8Array(file), headers: { "content-type": "application/octet-stream" } }, token);
      const same = (): Promise<void> => until(`${how}: the same for both`, async () => (await cells(a)) === (await cells(c)) && (await cells(a)).includes("Cell 11"));

      const typing = c.keyboard.type(TYPED, { delay: 60 });
      await until("the first letters at the other end", async () => (await cells(a)).includes("Cell 11abc"));
      await button.click();
      await until("the row gone", async () => !(await cells(c)).includes("Cell 11"));
      const saved = await savedFirst(id);
      await comes();
      await typing;
      await same();
      await until(`${how}: the rest in the notice`, async () => saved + (await offered()) === TYPED).catch(async (e: Error) => {
        throw new Error(`${e.message}; saved ${saved}, offered ${await offered()}, in the document ${JSON.stringify(await cells(c))}`);
      });
      assert.equal(await cells(c), all);

      const ime = await c.context().newCDPSession(c);
      const compose = (text: string): Promise<unknown> => ime.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
      await compose("KANJ");
      await until("it to be seen", async () => (await cells(c)).includes("KANJ"));
      await button.click();
      await until("a row gone at Ada's", async () => (await cells(a)) !== all);
      await comes();
      await c.waitForTimeout(2_000);
      await ime.send("Input.insertText", { text: "KANJI" });
      await same();
      await c.waitForTimeout(2_000);
      const [text, notices] = [await cells(c), await offered()];
      assert.equal((text + notices).split("KANJI").length, 2, `${how}: ${JSON.stringify(text)}, offered ${notices}`);
      for (const p of [a, c]) await p.context().close();
    }
  });

  await step("a reply that comes as somebody undoes theirs isn't hidden in a resolved comment", async () => {
    const threads = (p: Page): Promise<string> => p.evaluate(async () =>
      (await (window as any).editor.getReview()).threads.filter((t: any) => t.comments[0].body[0].text === "Is this so?").map((t: any) => `${t.status}: ${t.comments.map((c: any) => c.body[0].text).join(", ")}`).join());
    const both = (want: string): Promise<void> => until(want, async () => (await threads(ada)) === want && (await threads(cy)) === want);
    await clickText(ada);
    await ada.keyboard.press("Control+Home");
    await ada.keyboard.press("Shift+End");
    const thread = (await ada.evaluate(() => (window as any).editor.addComment([{ text: "Is this so?" }]))) as string;
    await ada.evaluate((t) => (window as any).editor.resolveThread(t), thread);
    await both("resolved: Is this so?");
    const reply = (p: Page, says: string): Promise<unknown> => p.evaluate(([t, says]) => (window as any).editor.replyToComment(t, [{ text: says }]), [thread, says]);
    await clickText(cy);
    await reply(cy, "Yes");
    await both("open: Is this so?, Yes");
    reviewSlowness = 400; // so that the reply is there first, and not known yet
    await reply(ada, "No");
    await cy.keyboard.press("Control+z");
    assert.equal(await threads(cy), "resolved: Is this so?", "the undo came after the reply");
    await both("open: Is this so?, No");
    await until("Saved", async () => (await badge(cy)) === "Saved");
    reviewSlowness = 0;
    const later = await open("cy", docId);
    await until("the same for who opens it now", async () => (await threads(later)) === "open: Is this so?, No");
    await later.context().close();
    // Their next undo is of what they have done again, below the other answer.
    await cy.keyboard.press("Control+y");
    await both("open: Is this so?, No, Yes");
    await cy.keyboard.press("Control+z");
    await both("open: Is this so?, No");
    // And one that somebody has resolved meanwhile was resolved before it.
    await ada.evaluate((t) => (window as any).editor.resolveThread(t), thread);
    await both("resolved: Is this so?, No");
    await cy.keyboard.press("Control+y");
    await both("open: Is this so?, No, Yes");
    await cy.keyboard.press("Control+z");
    await both("resolved: Is this so?, No");
  });

  assert.deepEqual(errors, []);
  console.log("Collaboration: OK");
} catch (e) {
  for (const [i, c] of browser.contexts().entries()) await c.pages()[0]?.screenshot({ path: `${process.env.SHOTS ?? "."}/collab-check-${i}.png` }).catch(() => {});
  console.error(errors.join("\n"));
  throw e;
} finally {
  host.close();
  await within(20_000, "closing the browser and the server", Promise.all([browser.close(), stop()])).catch(console.error);
}
process.exit(0);
