// Collaboration end to end: the built editor in Chromium, the real server in token
// mode, and examples/embed-auth as the host app. Several people with different rights
// share a document while the server restarts and tokens expire.
//
//   npm run build:dist --workspace @forevka/wordcanvas && npm run check:collab
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import type { AddressInfo } from "node:net";
import type { Server } from "node:http";
import type { Page } from "playwright";
import { createApp } from "../../backend/src/app";
import { signDocToken, tokenAuthorizer } from "../../backend/src/auth/docToken";
import { MemoryChangeStore } from "../../backend/src/store/memoryStore";
// @ts-expect-error — the example is plain JavaScript
import { createHost } from "../../examples/embed-auth/server.mjs";

const { chromium } = createRequire(new URL("../../frontend/package.json", import.meta.url))("playwright") as typeof import("playwright");
const secret = "x".repeat(32);
const store = new MemoryChangeStore();
let port = 0;
const serve = async () => {
  const { app } = await createApp(store, { authorize: tokenAuthorizer([{ kid: "default", secret }]) });
  await app.listen({ port, host: "127.0.0.1" });
  port = (app.server.address() as AddressInfo).port;
  return app;
};
let app = await serve();
const TOKEN_SECONDS = 4;
/** The host app's own records, to change someone's rights in mid-session. */
const rights = new Map<string, Record<string, string>>();
const host = createHost({ secret, backendUrl: `http://127.0.0.1:${port}`, tokenSeconds: TOKEN_SECONDS, documents: rights }) as Server;
await new Promise<void>((r) => host.listen(0, "127.0.0.1", () => r()));
const origin = `http://127.0.0.1:${(host.address() as AddressInfo).port}`;
const browser = await chromium.launch(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {});

const errors: string[] = [];
let started = 0;
const step = async (name: string, fn: () => Promise<void>): Promise<void> => {
  const t = Date.now();
  await fn();
  console.log(`ok   ${name} (${Date.now() - t} ms)`);
};
type Ev = Record<string, unknown> & { event: string };
const open = async (who: string, doc?: string, before?: (page: Page) => Promise<unknown>): Promise<Page> => {
  const page = await (await browser.newContext({ viewport: { width: 1300, height: 900 } })).newPage();
  await before?.(page);
  page.setDefaultTimeout(8_000);
  // tsx wraps named functions in a helper that a page evaluating them doesn't have.
  await page.addInitScript("globalThis.__name = (f) => f");
  page.on("pageerror", (e) => errors.push(`${who}: ${String(e)}`));
  await page.goto(`${origin}/?as=${who}${doc ? `&doc=${doc}` : ""}`);
  await page.waitForFunction(() => "editor" in window);
  await page.evaluate(async () => {
    const w = window as never as { editor: any; events: unknown[] };
    w.events = [];
    for (const event of ["connectionChanged", "authError", "loadError"]) w.editor.on(event, (d: object) => w.events.push({ event, ...d }));
    await w.editor.whenReady();
  });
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
  while (!(await cond())) {
    if (Date.now() > end) throw new Error(`timed out waiting for: ${what}`);
    await new Promise((r) => setTimeout(r, 50));
  }
};
/** Click into the first line. The page is the tall, wide canvas (the ribbon has some
 *  too), and a document that was only just set is painted a frame later. */
const clickText = async (p: Page): Promise<void> => {
  const find = (): Promise<{ x: number; y: number } | null> =>
    p.locator("#editor").evaluate((h) => {
      const r = [...h.querySelectorAll("canvas")].map((c) => c.getBoundingClientRect()).find((c) => c.width > 500 && c.height > 500);
      return r ? { x: r.x, y: r.y } : null;
    });
  let box = await find();
  await until("the page to be painted", async () => (box = await find()) !== null);
  await p.mouse.click(box!.x + 300, box!.y + 110);
};
const type = async (p: Page, s: string): Promise<void> => {
  await clickText(p);
  await p.keyboard.press("Control+End");
  await p.keyboard.type(s);
};
const comment = async (p: Page, s: string): Promise<void> => {
  await clickText(p);
  await p.keyboard.press("Shift+Home");
  await p.locator(".cw-comment-chip").click();
  await p.locator(".cw-comment-bubble textarea").fill(s);
  await p.locator(".cw-comment-bubble button", { hasText: "Comment" }).click();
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
    started = Date.now();
    assert.match(docId, /^[0-9a-f-]{36}$/);
    assert.equal(new URL(ada.url()).search, "?as=ada");
    await until("Saved", async () => (await badge(ada)) === "Saved");
    assert.equal((await store.getActivity(docId))!.createdBy, "ada");
  });

  const cy = await open("cy", docId);
  await step("two writers typing at once end up with the same text", async () => {
    await Promise.all([type(ada, " ADA WROTE THIS"), type(cy, " CY WROTE THAT")]);
    await until("agreement", async () => {
      const [a, c] = await Promise.all([text(ada), text(cy)]);
      return a === c && a.length === "Shared text.\nSecond. ADA WROTE THIS CY WROTE THAT".length;
    });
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

  await step("a reader sees edits live and cannot make any", async () => {
    const vi = await open("vi", docId);
    await type(vi, "NOPE");
    await type(ada, " more");
    await until("the edit at the reader's", async () => (await text(vi)) === (await text(ada)));
    assert(!(await text(ada)).includes("NOPE"));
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
    await app.close();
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
    await ada.locator(".cw-ver-modal button", { hasText: "Restore" }).click();
    await until("the old text everywhere", async () => (await text(ada)) === before && (await text(cy)) === before);
    await ada.locator(".cw-ver-modal").waitFor({ state: "detached" });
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

  await step("the session outlives its tokens", async () => {
    await new Promise((r) => setTimeout(r, Math.max(0, started + 2.5 * TOKEN_SECONDS * 1000 - Date.now())));
    await type(cy, " STILL HERE");
    await until("an edit", async () => (await text(ada)).includes("STILL HERE"));
    const seen = (await events(ada)).filter((e) => e.event === "authError");
    assert.deepEqual(seen, []);
    const states = (await events(ada)).filter((e) => e.event === "connectionChanged").map((e) => e.state);
    // One planned restart: a lapse would show as more reconnects.
    assert.equal(states.filter((s, i) => s === "reconnecting" && states[i - 1] !== "reconnecting" && states[i - 1] !== "offline").length, 1);
  });

  assert.deepEqual(errors, []);
  console.log("Collaboration: OK");
} catch (e) {
  for (const [i, c] of browser.contexts().entries()) await c.pages()[0]?.screenshot({ path: `${process.env.SHOTS ?? "."}/collab-check-${i}.png` }).catch(() => {});
  console.error(errors.join("\n"));
  throw e;
} finally {
  await browser.close();
  host.close();
  await app.close();
}
process.exit(0);
