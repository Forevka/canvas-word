// Proves the embed contract (docs/EMBEDDING.md) against the package as published:
// pack the npm tarball, install it into an empty project outside this workspace,
// and drive it in Chromium with every request except the page's own origin blocked.
//
//   npm run build:dist --workspace @forevka/wordcanvas && npm run check:embed
//
// CHROMIUM_PATH selects a browser binary; otherwise Playwright's own is used.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { copyFileSync, cpSync, createReadStream, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { dirname, extname, join, normalize } from "node:path";
import { fileURLToPath } from "node:url";
import { gzipSync } from "node:zlib";
import { strToU8, zipSync } from "fflate";
import { build } from "vite-latest";
import { checkCaptions } from "./captions.mjs";
import { checkCaretInView } from "./caret.mjs";
import { checkHeaders } from "./headers.mjs";
import { checkPictures } from "./pictures.mjs";
import { checkPlaceholders } from "./placeholders.mjs";
import { checkEverything } from "./everything.mjs";
import { checkArrows } from "./arrows.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const frontend = join(here, "../../frontend");
const { chromium } = createRequire(join(frontend, "package.json"))("playwright");
// Under `npm run` this names npm's own script. Running that directly needs no shell,
// which on Windows would split a path containing spaces.
const npmCli = process.env.npm_execpath;
if (!npmCli) throw new Error("start this with: npm run check:embed");
const npm = (args, cwd) => execFileSync(process.execPath, [npmCli, ...args], { cwd, encoding: "utf8" });

// What is packed is what was built last. An older build would pass for code that isn't in it.
const newest = Math.max(
  ...[join(frontend, "src"), join(here, "../../shared/src")].flatMap((dir) =>
    readdirSync(dir, { recursive: true }).filter((f) => /\.\w+$/.test(f) && !f.endsWith(".test.ts")).map((f) => statSync(join(dir, f)).mtimeMs),
  ),
);
const built = ["wordcanvas.js", "import.js"].map((f) => join(frontend, "dist-lib", f));
if (!built.every((f) => existsSync(f) && statSync(f).mtimeMs >= newest)) {
  throw new Error("the source is newer than what was built from it; first: npm run build:dist --workspace @forevka/wordcanvas");
}

const project = mkdtempSync(join(tmpdir(), "wordcanvas-embed-"));
let server;
let browser;
/** Chromium can lose track of a promise that a script waits for while an editor loads ("Promise
 *  was collected"), and Playwright then says that the page has navigated. So the page keeps the
 *  answer, and is asked for it again and again. */
const askOften = (page) => {
  const evaluate = page.evaluate.bind(page);
  let asked = 0;
  page.evaluate = async (fn, arg) => {
    const id = ++asked;
    await evaluate(([id, fn, arg]) => {
      const answers = (window.answers ??= {});
      answers[id] = {};
      answers[id].work = (async () => (0, eval)(`(${fn})`)(arg))().then(
        (value) => (answers[id].done = { value }),
        (e) => (answers[id].done = { error: String(e?.stack ?? e) }),
      );
    }, [id, String(fn), arg]);
    for (const end = Date.now() + 60_000; ; await new Promise((r) => setTimeout(r, 20))) {
      const done = await evaluate((id) => {
        const { done } = window.answers[id];
        if (done) delete window.answers[id];
        return done;
      }, id);
      if (done?.error) throw new Error(done.error);
      if (done) return done.value;
      if (Date.now() > end) throw new Error(`nothing after 60 s from: ${String(fn).replace(/\s+/g, " ").slice(0, 160)}`);
    }
  };
};
const step = async (name, fn) => {
  const t = Date.now();
  await fn();
  console.log(`ok   ${name} (${Date.now() - t} ms)`);
};

try {
  const [{ filename }] = JSON.parse(npm(["pack", "--json", "--ignore-scripts", "--pack-destination", project], frontend));
  const pkgDir = join(project, "node_modules/@forevka/wordcanvas");
  writeFileSync(join(project, "package.json"), JSON.stringify({ name: "embed-check", private: true }));
  // --offline: an install that needs anything beyond the tarball fails here.
  npm(["install", `./${filename}`, "--offline", "--ignore-scripts", "--no-audit", "--no-fund"], project);
  cpSync(join(here, "index.html"), join(project, "index.html"));

  await step("the published manifest has no runtime dependencies", () => {
    const m = JSON.parse(readFileSync(join(pkgDir, "package.json"), "utf8"));
    for (const k of ["dependencies", "peerDependencies", "optionalDependencies"]) {
      assert.deepEqual(m[k] ?? {}, {}, `${k} must stay empty`);
    }
    for (const [name, targets] of Object.entries(m.exports)) {
      for (const t of Object.values(targets)) assert(existsSync(join(pkgDir, t)), `${name}: ${t} is missing from the tarball`);
    }
  });

  await step("bundle size is within frontend/size-budget.json", () => {
    const budget = JSON.parse(readFileSync(join(frontend, "size-budget.json"), "utf8"));
    const dist = join(pkgDir, "dist-lib");
    const gz = (f) => gzipSync(readFileSync(join(dist, f))).length;
    const js = readdirSync(dist).filter((f) => f.endsWith(".js"));
    // Each bundled font sits base64-encoded in a module of its own.
    const fonts = js.filter((f) => /^[A-Z]\w+-(Regular|Bold|Italic|BoldItalic)-/.test(f));
    assert.equal(fonts.length, 30, "one module per font");
    const editor = js.find((f) => f.startsWith("editorApp-"));
    const workers = readdirSync(join(dist, "assets")).filter((f) => f.startsWith("worker-"));
    assert.equal(workers.length, 4, "each worker is a single file, because bundlers don't split workers by default");
    const actual = {
      tarball: statSync(join(project, filename)).size,
      editorGzip: gz(editor),
      workersGzip: workers.reduce((n, f) => n + gz(`assets/${f}`), 0),
      fontsGzip: fonts.reduce((n, f) => n + gz(f), 0),
    };
    for (const [k, limit] of Object.entries(budget.maxBytes)) {
      console.log(`     ${k}: ${(actual[k] / 1e6).toFixed(2)} MB of ${(limit / 1e6).toFixed(2)} MB`);
      assert(actual[k] <= limit, `${k} is ${actual[k]} bytes, over the budget of ${limit}`);
    }
  });

  const TYPES = { ".html": "text/html", ".js": "text/javascript", ".json": "application/json", ".wasm": "application/wasm" };
  server = createServer((req, res) => {
    const path = join(project, normalize(decodeURIComponent(new URL(req.url, "http://x").pathname)).replace(/^[/\\]$/, "index.html"));
    if (!existsSync(path) || !statSync(path).isFile()) return res.writeHead(404).end();
    res.writeHead(200, { "content-type": TYPES[extname(path)] ?? "application/octet-stream" });
    createReadStream(path).pipe(res);
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  const origin = `http://127.0.0.1:${server.address().port}`;

  browser = await chromium.launch(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {});
  const page = await browser.newPage({ viewport: { width: 1300, height: 1450 } });
  const outside = [];
  const errors = [];
  // For every page, so that the bundled app below is held to the same.
  const watch = async (p) => {
    askOften(p);
    await p.route("**/*", (route) => {
      const url = route.request().url();
      if (url.startsWith(origin) || /^(data|blob):/.test(url)) return route.continue();
      outside.push(url);
      return route.abort();
    });
    p.on("websocket", (ws) => outside.push(ws.url()));
  };
  await watch(page);
  page.on("pageerror", (e) => errors.push(String(e)));

  await step("mounts with only a container", async () => {
    await page.goto(origin);
    await page.waitForFunction(() => window.loaded);
    await page.evaluate(async () => {
      window.a = new WordCanvas({ container: document.getElementById("a") });
      await a.whenReady();
    });
    assert((await page.locator("#a canvas").count()) > 0, "nothing was painted");
  });

  const text = (id) =>
    page.evaluate(async (k) => {
      const doc = (await window[k].whenReady()).getDocument();
      return doc.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join("")).join("\n");
    }, id);
  const setText = (id, value) =>
    page.evaluate(async ([k, v]) => {
      const h = await window[k].whenReady();
      const doc = h.getDocument();
      const p = doc.blocks.find((b) => b.kind === "paragraph" && b.runs.length > 0);
      await window[k].setDocument({ ...doc, blocks: [{ ...p, id: `p-${k}`, runs: [{ ...p.runs[0], text: v }] }] });
    }, [id, value]);
  // Click into the first line of the page, as a user would.
  const clickInto = async (id) => {
    // A document that was just opened has no page for a moment.
    await page.waitForFunction((k) => [...document.querySelectorAll(`#${k} canvas`)].some((c) => c.getBoundingClientRect().width > 500 && c.getBoundingClientRect().height > 500), id);
    // The ribbon and rulers are canvases too; the page is the tall, wide one.
    const box = await page.locator(`#${id}`).evaluate((host) => {
      const r = [...host.querySelectorAll("canvas")].map((c) => c.getBoundingClientRect()).find((c) => c.width > 500 && c.height > 500);
      return { x: r.x, y: r.y, width: r.width };
    });
    await page.mouse.click(box.x + box.width / 2, box.y + 120);
  };

  const focus = async (id) => {
    const ok = await page.evaluate((k) => {
      const input = document.querySelector(`#${k} [role="textbox"][aria-label="Document editor"]`);
      input.focus();
      return document.activeElement === input;
    }, id);
    assert(ok, `could not focus editor ${id}`);
  };

  await step("focus() puts the keyboard into the text, at its start when there is no caret yet", async () => {
    await setText("a", "Start.");
    await page.evaluate(() => a.focus());
    await page.keyboard.type("Now ");
    assert.equal(await text("a"), "Now Start.");
    // By a program, or on a busy computer, the first of it comes before the caret does.
    for (const how of ["key", "paste", "composition"]) {
      await setText("a", "Start.");
      await page.evaluate(async (how) => {
        const h = await a.whenReady();
        document.activeElement.blur();
        h.focus();
        const at = document.activeElement;
        if (how === "key") at.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "Now ", bubbles: true, cancelable: true }));
        if (how === "composition") for (const type of ["start", "update", "end"]) at.dispatchEvent(new CompositionEvent(`composition${type}`, { data: "Now " }));
        if (how !== "paste") return;
        const clipboardData = new DataTransfer();
        clipboardData.setData("text/plain", "Now ");
        at.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
      }, how);
      await page.waitForTimeout(100);
      assert.equal(await text("a"), "Now Start.", how);
    }
  });

  await step("typing edits the document", async () => {
    await setText("a", "Start.");
    await clickInto("a");
    await page.keyboard.press("Control+End");
    await page.keyboard.type(" typed");
    assert.match(await text("a"), /typed/);
  });

  await step("a click in the outline puts the caret there, also from its filter and out of a header", async () => {
    await page.evaluate(async () => {
      window.b2 = new WordCanvas({ container: document.getElementById("b") });
      await b2.whenReady();
    });
    const rows = page.locator("#b .outline-item[class*=lvl-]");
    await rows.first().waitFor();
    const goes = async (n, mark) => {
      await rows.nth(n).click();
      await page.keyboard.type(mark);
      await rows.filter({ hasText: mark }).waitFor({ timeout: 5000 });
    };
    await goes(1, "Qa");
    await page.locator("#b .cw-outline-filter input").click();
    await goes(2, "Qb");
    await rows.first().click();
    const paper = await page.locator("#b").evaluate((host) => {
      const r = [...host.querySelectorAll("canvas")].map((c) => c.getBoundingClientRect()).find((c) => c.width > 500 && c.height > 500);
      return { x: r.x + r.width / 2, y: r.y };
    });
    await page.mouse.dblclick(paper.x, paper.y + 48);
    await page.keyboard.type("Qhead");
    assert(await page.evaluate(async () => { const { blocks, ...rest } = (await b2.whenReady()).getDocument(); return JSON.stringify(rest).includes("Qhead"); }), "the header wasn't entered");
    await goes(3, "Qc");
    await page.evaluate(() => b2.destroy());
  });

  await step("exports DOCX and PDF", async () => {
    const head = (kind) =>
      page.evaluate(async (k) => {
        const blob = await a[k]();
        return { size: blob.size, magic: String.fromCharCode(...new Uint8Array(await blob.slice(0, 4).arrayBuffer())) };
      }, kind);
    const [docx, pdf] = await Promise.all([head("exportDocx"), head("exportPdf")]);
    assert.equal(docx.magic, "PK\u0003\u0004");
    assert.equal(pdf.magic, "%PDF");
    assert(docx.size > 1000 && pdf.size > 1000);
  });

  await step("a PDF has transparent PNGs, GIFs and WebPs as they look, and says when a picture is missing", () => checkPictures(page));
  await step("downloads are named after the title the document has now", async () => {
    const name = async (title) => {
      await page.evaluate((t) => a.setDocumentTitle(t), title);
      const [download] = await Promise.all([page.waitForEvent("download"), page.evaluate(() => document.querySelector("#a [title^='Export to .docx']").click())]);
      return download.suggestedFilename();
    };
    assert.equal(await name("First offer"), "First offer.docx");
    assert.equal(await name("Offer 2/2026: Lindqvist"), "Offer 2_2026_ Lindqvist.docx");
    assert.equal(await name("  "), "Untitled document.docx");
  });

  let reviewed;
  await step("a document reviewed in Word opens with its changes and comments, and is saved with them", async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const by = 'w:id="1" w:author="Ada Lovelace" w:date="2026-03-01T10:00:00Z"';
    reviewed = zipSync(Object.fromEntries(Object.entries({
      "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
      "word/document.xml": `<w:document ${W}><w:body><w:p><w:r><w:t xml:space="preserve">The </w:t></w:r><w:del ${by}><w:r><w:delText xml:space="preserve">old </w:delText></w:r></w:del><w:ins ${by}><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins><w:commentRangeStart w:id="7"/><w:r><w:t>text</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p></w:body></w:document>`,
      "word/comments.xml": `<w:comments ${W}><w:comment w:id="7" w:author="Bob" w:date="2026-03-02T10:00:00Z"><w:p><w:r><w:t>Really?</w:t></w:r></w:p></w:comment></w:comments>`,
    }).map(([k, v]) => [k, strToU8(v)])));
    const seen = await page.evaluate(async (bytes) => {
      const host = document.getElementById("b");
      const w = new WordCanvas({ container: host });
      const look = async () => {
        const [h, r] = [await w.whenReady(), await w.getReview()];
        return { text: h.getDocument().blocks.map((b) => (b.runs ?? []).map((x) => x.text).join("")).join("|"), changes: r.suggestions.map((s) => `${s.kind} by ${s.author.lastName}`), comments: r.threads.map((t) => t.comments[0].author.firstName) };
      };
      const opened = [];
      await w.openDocx(new Uint8Array(bytes).buffer);
      opened.push(await look());
      const files = [];
      for (const tracked of ["keep", "accept", undefined]) files.push(await (await w.exportDocx({ tracked })).arrayBuffer());
      for (const file of files) {
        await w.openDocx(file);
        opened.push(await look());
      }
      w.destroy();
      return opened;
    }, [...reviewed]);
    const all = { text: "The old new text", changes: ["delete by Lovelace", "insert by Lovelace"], comments: ["Bob"] };
    assert.deepEqual(seen, [all, all, { text: "The new text", changes: [], comments: [] }, { text: "The old text", changes: [], comments: [] }]);

    // A host that saves gets a clean file, unless it asks for more.
    for (const [saveTracked, want] of [[undefined, { text: "The old text", changes: [], comments: [] }], ["keep", all]]) {
      await page.evaluate(async ([bytes, saveTracked]) => {
        window.saved = new Promise((resolve) => {
          window.b3 = new WordCanvas({ container: document.getElementById("b"), onSave: ({ bytes }) => resolve(bytes), ...(saveTracked ? { saveTracked } : {}) });
        });
        await b3.openDocx(new Uint8Array(bytes).buffer);
      }, [[...reviewed], saveTracked]);
      await focus("b");
      await page.keyboard.press("Control+s");
      const got = await page.evaluate(async () => {
        await b3.openDocx((await saved).slice().buffer);
        const [h, r] = [await b3.whenReady(), await b3.getReview()];
        b3.destroy();
        return { text: h.getDocument().blocks.map((b) => (b.runs ?? []).map((x) => x.text).join("")).join("|"), changes: r.suggestions.map((s) => `${s.kind} by ${s.author.lastName}`), comments: r.threads.map((t) => t.comments[0].author.firstName) };
      });
      assert.deepEqual(got, want, `saveTracked: ${saveTracked}`);
    }
  });

  await step("tracked changes that a file couldn't keep are told to the user and to the host", async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const by = 'w:author="Ada Lovelace" w:date="2026-03-01T10:00:00Z"';
    const file = (rPr) => zipSync(Object.fromEntries(Object.entries({
      "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
      "word/document.xml": `<w:document ${W}><w:body><w:p><w:r><w:t>Text</w:t></w:r></w:p>${rPr}</w:body></w:document>`,
    }).map(([k, v]) => [k, strToU8(v)])));
    const seen = await page.evaluate(async ([changed, plain]) => {
      const w = new WordCanvas({ container: document.getElementById("b") });
      const told = [];
      w.on("imported", ({ warnings }) => told.push(warnings.filter((x) => x.code === "changes-accepted").map((x) => [x.count, x.places])));
      const shown = () => [...document.querySelectorAll('[role="status"]')].filter((n) => n.textContent.includes("couldn't be kept")).length;
      const counts = [];
      for (const bytes of [changed, changed, plain]) {
        await w.openDocx(new Uint8Array(bytes).buffer);
        counts.push(shown());
      }
      w.destroy();
      return { told, counts };
    }, [[...file(`<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:sectPrChange w:id="1" ${by}><w:sectPr/></w:sectPrChange></w:sectPr>`)], [...file("")]]);
    const one = [[1, [{ place: "formatting", count: 1 }]]];
    assert.deepEqual(seen, { told: [one, one, []], counts: [1, 1, 0] });
  });

  await step("the contents say what a heading will say, in the document, in files and after a decision", async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const by = 'w:author="Ada Lovelace" w:date="2026-03-01T10:00:00Z"';
    const file = zipSync(Object.fromEntries(Object.entries({
      "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
      "word/document.xml": `<w:document ${W}><w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t xml:space="preserve">The </w:t></w:r><w:del w:id="1" ${by}><w:r><w:delText>old</w:delText></w:r></w:del><w:ins w:id="2" ${by}><w:r><w:t>new</w:t></w:r></w:ins></w:p><w:p><w:r><w:t>Text</w:t></w:r></w:p></w:body></w:document>`,
    }).map(([k, v]) => [k, strToU8(v)])));
    const seen = await page.evaluate(async (bytes) => {
      const w = new WordCanvas({ container: document.getElementById("b") });
      await w.openDocx(new Uint8Array(bytes).buffer);
      let h = await w.whenReady();
      const contents = () => h.getDocument().blocks.filter((b) => b.style?.tocEntry).map((b) => b.runs.map((r) => r.text).join("")).join("|");
      const press = (title) => [...document.querySelectorAll("#b button")].find((b) => b.title.startsWith(title)).click();
      press("Insert contents");
      const pane = () => [...document.querySelectorAll("#b .outline-label")].map((l) => l.textContent).join("|");
      const said = [contents(), pane()];
      h.rejectAllSuggestions();
      said.push(contents(), pane());
      press("Update contents");
      for (let i = 0; i < 400 && !document.querySelector(".cw-mm-modal"); i++) await new Promise((r) => setTimeout(r, 25));
      [...document.querySelectorAll(".cw-mm-modal button")].find((b) => b.textContent === "Everything").click();
      said.push(contents());
      press("Undo");
      press("Undo");
      said.push(contents(), h.getReview().suggestions.length);
      const files = [];
      for (const tracked of [undefined, "accept"]) files.push(await (await w.exportDocx({ tracked })).arrayBuffer());
      for (const f of files) {
        await w.openDocx(f);
        h = await w.whenReady();
        said.push(contents());
      }
      w.destroy();
      return said;
    }, [...file]);
    assert.deepEqual(seen, ["The new", "The new", "The new", "The old", "The old", "The new", 2, "The old", "The new"]);
  });

  await step("before a PDF somebody is asked about outdated contents, once, and a reader is told", async () => {
    const seen = await page.evaluate(async () => {
      const until = async (what) => { for (let i = 0; i < 400 && !what(); i++) await new Promise((r) => setTimeout(r, 25)); return what(); };
      const files = [];
      const w = new WordCanvas({ container: document.getElementById("b"), onSave: (f) => void files.push(f) });
      const h = await w.whenReady();
      const paragraph = (id, text, namedStyle) => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...h.getDocument().blocks[0].runs[0].style } }], style: { ...h.getDocument().blocks[0].style, namedStyle } });
      const heading = async (text) => {
        const doc = structuredClone(h.getDocument());
        doc.blocks.find((b) => b.id === "one").runs[0].text = text;
        await w.setDocument(doc);
      };
      const press = (title) => [...document.querySelectorAll("#b button")].find((b) => b.title.startsWith(title)).click();
      const dialog = () => document.querySelector(".cw-mm-modal");
      const contents = () => h.getDocument().blocks.filter((b) => b.style?.tocEntry).map((b) => b.runs.map((r) => r.text).join("")).join("|");
      const saved = async () => { const n = files.length; press("Export to PDF"); return (await until(() => files.length > n || dialog())) && (dialog() ? "asked" : "saved"); };
      const choose = async (text) => { const n = files.length; [...dialog().querySelectorAll("button")].find((b) => b.textContent === text).click(); await until(() => files.length > n); return files.length - n; };
      await w.setDocument({ ...h.getDocument(), blocks: [paragraph("one", "Methods", "Heading1"), paragraph("text", "Text", "Normal")] });
      press("Insert contents");
      const said = [await saved()];
      await heading("Material");
      said.push(await saved(), dialog().textContent.includes("table of contents is out of date"), document.activeElement.textContent);
      document.activeElement.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      said.push(!dialog(), files.length);
      said.push(await saved(), await choose("Leave as it is"), contents(), await saved());
      await heading("Findings");
      said.push(await saved(), await choose("Update"), contents(), await saved());
      await heading("Results");
      for (const text of ["Page numbers only", "Everything"]) {
        press("Update contents");
        await until(dialog);
        said.push(document.activeElement.textContent);
        [...dialog().querySelectorAll("button")].find((b) => b.textContent === text).click();
        said.push(contents());
      }
      await heading("Summary");
      await w.setMode("view");
      said.push(await saved(), document.body.textContent.includes("out of date in this document, and so in the PDF"));
      await w.setMode("edit");
      await heading("Results");
      await w.setDocument({ ...h.getDocument(), blocks: [...h.getDocument().blocks, paragraph("two", "Outlook", "Heading1")] });
      await w.setMode("suggest");
      said.push(await saved(), await choose("Update"), contents(), document.body.textContent.includes("They will be in the PDF once they are accepted"), await saved());
      w.destroy();
      return said;
    });
    assert.deepEqual(seen, ["saved", "asked", true, "Update", true, 1, "asked", 1, "Methods", "saved", "asked", 1, "Findings", "saved", "Everything", "Findings", "Everything", "Results", "saved", true, "asked", 1, "Results|Outlook", true, "saved"]);
  });

  await step("copied text has suggestions as made, and no comments", async () => {
    await page.evaluate(async (bytes) => {
      window.b3 = new WordCanvas({ container: document.getElementById("b") });
      await b3.openDocx(new Uint8Array(bytes).buffer);
    }, [...reviewed]);
    await focus("b");
    await page.keyboard.press("Control+a");
    // Not with Ctrl+C, which would replace what is on this computer's clipboard.
    const copied = await page.evaluate(() => {
      const clipboardData = new DataTransfer();
      document.activeElement.dispatchEvent(new ClipboardEvent("copy", { clipboardData, bubbles: true, cancelable: true }));
      b3.destroy();
      const [text, html] = ["text/plain", "text/html"].map((type) => clipboardData.getData(type));
      return [text, new DOMParser().parseFromString(html, "text/html").body.textContent];
    });
    assert.deepEqual(copied, ["The new text", "The new text"]);
  });

  await step("cutting hidden text says so only if it can't be pasted here either", async () => {
    await page.evaluate(() => void (window.b3 = new WordCanvas({ container: document.getElementById("b") })));
    const open = async (inCells, byHand) => {
      await page.evaluate(async (inCells) => {
        const doc = (await b3.whenReady()).getDocument();
        const p = doc.blocks.find((b) => b.kind === "paragraph") ?? doc.blocks[0].rows[0].cells[0].blocks[0];
        const { style } = p.runs[0];
        const text = { ...p, runs: [{ text: "Text ", style }, { text: "secret ", style: { ...style, hidden: true } }, { text: "here", style }] };
        const cells = [text, { ...p, id: "p2", runs: [{ text: "too", style }] }].map((x, i) => ({ id: `c${i}`, blocks: [x] }));
        await b3.setDocument({ ...doc, blocks: [inCells ? { kind: "table", id: "t", revision: 0, rows: [{ cells }] } : text] });
      }, inCells);
      await focus("b");
      for (const key of byHand ? ["Control+Home", "Control+Shift+End"] : ["Control+a"]) await page.keyboard.press(key);
    };
    const clip = (type) => page.evaluate((type) => {
      const clipboardData = new DataTransfer();
      document.activeElement.dispatchEvent(new ClipboardEvent(type, { clipboardData, bubbles: true, cancelable: true }));
      return clipboardData.getData("text/plain");
    }, type);
    const told = page.getByText("Hidden text was cut as well");
    await open(false);
    assert.equal(await clip("copy"), "Text here");
    assert.equal(await clip("cut"), "Text here");
    assert.equal(await text("b3"), "");
    await open(true); // the whole table is copied, with what is hidden
    assert.equal(await clip("cut"), "Text here\ttoo");
    await page.waitForTimeout(300);
    assert.equal(await told.count(), 0);
    await open(true, true);
    assert.equal(await clip("copy"), "Text here\ttoo");
    assert.equal(await told.count(), 0);
    assert.equal(await clip("cut"), "Text here\ttoo");
    await told.click(); // it stays for 8 seconds, and a later step wants the page clean
    await page.evaluate(() => b3.destroy());
  });

  await step("a formula is pasted as one: from here, as MathML, and from what Word writes for itself", async () => {
    await page.evaluate(async () => {
      window.b3 = new WordCanvas({ container: document.getElementById("b") });
      window.h3 = await b3.whenReady();
      const doc = h3.getDocument();
      const p = doc.blocks.find((b) => b.kind === "paragraph");
      const { style } = p.runs[0];
      const equation = { root: { type: "row", children: [{ type: "ident", text: "x" }] }, display: false };
      await b3.setDocument({ ...doc, blocks: [{ ...p, runs: [{ text: "Let ", style }, { text: "\uFFFC", style: { ...style, equation } }, { text: " be", style }] }] });
    });
    await focus("b");
    await page.keyboard.press("Control+a");
    const copied = await page.evaluate(() => {
      const clipboardData = new DataTransfer();
      document.activeElement.dispatchEvent(new ClipboardEvent("copy", { clipboardData, bubbles: true, cancelable: true }));
      return Object.fromEntries([...clipboardData.types].map((type) => [type, clipboardData.getData(type)]));
    });
    assert.equal(copied["text/plain"], "Let x be");
    const word = '<p>Let <!--[if gte msEquation 12]><m:oMath><i><span><m:r>x</m:r></span></i></m:oMath><![endif]--><![if !msEquation]><span><img width=9 height=9 src="file:///a.png"></span><![endif]> be</p>';
    for (const [name, clip] of Object.entries({ own: copied, html: { "text/html": copied["text/html"] }, word: { "text/html": word } })) {
      await page.keyboard.press("Control+a");
      await page.keyboard.press("Delete");
      assert.equal(await text("b3"), "", name);
      await page.evaluate((clip) => {
        const clipboardData = new DataTransfer();
        for (const [type, data] of Object.entries(clip)) clipboardData.setData(type, data);
        document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
      }, clip);
      await page.waitForFunction(() => h3.getDocument().blocks.some((b) => b.runs?.some((r) => r.style.equation?.root.children[0].text === "x")));
      assert.equal(await text("b3"), "Let \uFFFC be", name);
    }
    await page.evaluate(() => b3.destroy());
  });

  await step("a selected picture is copied, also as a PNG, cut and pasted as it was", async () => {
    await page.evaluate(async () => {
      window.b3 = new WordCanvas({ container: document.getElementById("b") });
      window.h3 = await b3.whenReady();
      const doc = h3.getDocument();
      const p = doc.blocks.find((b) => b.kind === "paragraph");
      await b3.setDocument({ ...doc, blocks: [{ ...p, runs: [{ text: "After", style: p.runs[0].style }] }] });
      // This computer's clipboard stays as it is.
      window.written = [];
      Object.defineProperty(navigator.clipboard, "write", { configurable: true, value: async ([item]) => {
        const all = await Promise.all(item.types.map(async (t) => [t, await item.getType(t)]));
        written.push(Object.fromEntries(await Promise.all(all.map(async ([t, b]) => [t, t === "image/png" ? await createImageBitmap(b).then((x) => [x.width, x.height]) : await b.text()]))));
      } });
      window.clip = (type, data = {}) => {
        const clipboardData = new DataTransfer();
        for (const [t, d] of Object.entries(data)) clipboardData.setData(t, d);
        document.activeElement.dispatchEvent(new ClipboardEvent(type, { clipboardData, bubbles: true, cancelable: true }));
        return Object.fromEntries([...clipboardData.types].map((t) => [t, clipboardData.getData(t)]));
      };
      window.pictures = () => h3.getDocument().blocks.filter((b) => b.kind === "image");
    });
    await focus("b");
    await page.evaluate(() => {
      const canvas = Object.assign(document.createElement("canvas"), { width: 40, height: 20 });
      clip("paste", { "text/html": `<img src="${canvas.toDataURL("image/jpeg")}" width="40" height="20" alt="A mark">` });
    });
    await page.waitForFunction(() => pictures().length === 1);
    await page.evaluate(() => {
      const doc = h3.getDocument();
      return b3.setDocument({ ...doc, blocks: doc.blocks.map((b) => (b.kind === "image" ? { ...b, align: "right", rotation: 90, crop: { left: 0.5, top: 0, right: 0, bottom: 0 }, widthPx: 20 } : b)) });
    });
    await focus("b");
    await page.keyboard.press("F6");
    const copied = await page.evaluate(() => clip("copy"));
    assert.deepEqual(Object.keys(copied).sort(), ["application/x-wordcanvas", "text/html", "text/plain"]);
    await page.waitForFunction(() => written.length === 1);
    const [{ "text/html": html, "image/png": size }] = await page.evaluate(() => written);
    assert.deepEqual(size, [20, 20]);
    assert.match(html, /^<div data-cw-copy="[^"]+"><img src="data:image\/png;base64,[^"]+" width="20" height="20" alt="A mark"><\/div>$/);
    // The picture beside it took our own type away.
    for (const [i, data] of [copied, { "text/html": html }].entries()) {
      await page.evaluate((data) => void clip("paste", data), data);
      await page.waitForFunction((n) => pictures().length === n, i + 2);
    }
    const looks = await page.evaluate(() => pictures().map(({ align, rotation, crop, widthPx, alt, mediaId }) => JSON.stringify({ align, rotation, crop, widthPx, alt, mediaId })));
    assert.equal(new Set(looks).size, 1, looks.join());
    await page.keyboard.press("F6");
    await page.evaluate(() => void clip("cut"));
    assert.equal(await page.evaluate(() => pictures().length), 2);
    await page.keyboard.press("Control+z");
    assert.equal(await page.evaluate(() => pictures().length), 3);
    await page.evaluate(() => {
      delete navigator.clipboard.write;
      b3.destroy();
    });
  });

  await step("with a picture selected, what the ribbon inserts goes behind it, and a new picture takes its place", async () => {
    await page.evaluate(async () => {
      window.b4 = new WordCanvas({ container: document.getElementById("b") });
      window.h4 = await b4.whenReady();
      const doc = h4.getDocument();
      const p = doc.blocks.find((x) => x.kind === "paragraph");
      const canvas = Object.assign(document.createElement("canvas"), { width: 40, height: 20 });
      const picture = { id: "pic", kind: "image", src: canvas.toDataURL(), widthPx: 40, heightPx: 20, align: "left" };
      window.start = (inCell) => {
        const text = { ...p, id: "after", runs: [{ text: "After", style: p.runs[0].style }] };
        const cell = { blocks: [{ ...picture }, { ...p, id: "in-cell", runs: [] }] };
        const blocks = inCell ? [{ id: "tbl", kind: "table", columnWidthsPx: [200], rows: [{ cells: [cell] }] }, text] : [{ ...picture }, text];
        return b4.setDocument({ ...doc, blocks, footnotes: {} });
      };
      window.kinds = () => h4.getDocument().blocks.map((x) => (x.kind === "paragraph" ? x.runs.map((r) => (r.style.footnoteRef ? "[note]" : r.text)).join("") : x.kind));
    });
    const ribbon = page.locator("#b .rib-panel.active");
    const begin = async (tab = "insert", inCell = false) => {
      await page.evaluate((c) => start(c), inCell);
      await page.locator(`#b [data-ribbon-tab=${tab}]`).click();
      await focus("b");
      await page.keyboard.press("F6");
    };

    await begin("references");
    await ribbon.getByTitle("Insert footnote (Ctrl+Alt+F)", { exact: true }).click();
    assert.deepEqual(await page.evaluate(() => kinds()), ["image", "[note]After"]);
    await page.keyboard.type("Said there");
    assert.equal(await page.evaluate(() => Object.values(h4.getDocument().footnotes)[0][0].runs.map((r) => r.text).join("")), "Said there", "typing doesn't go into the note");

    await begin();
    await ribbon.getByTitle("Page break (Ctrl+Enter)", { exact: true }).click();
    await page.locator("#b").getByText(/^Page \d of 2$/).first().waitFor();
    assert.equal(await page.evaluate(() => kinds()[0]), "image");

    await begin();
    await ribbon.getByTitle("Insert table", { exact: true }).click();
    await page.getByLabel("2 × 2 table", { exact: true }).click();
    assert.deepEqual(await page.evaluate(() => kinds()), ["image", "table", "After"]);

    await begin();
    const chooser = page.waitForEvent("filechooser");
    await ribbon.getByTitle("Insert image from your device", { exact: true }).click();
    const png = await page.evaluate(() => Object.assign(document.createElement("canvas"), { width: 80, height: 80 }).toDataURL().split(",")[1]);
    await (await chooser).setFiles({ name: "new.png", mimeType: "image/png", buffer: Buffer.from(png, "base64") });
    await page.waitForFunction(() => h4.getDocument().blocks[0].heightPx !== 20);
    assert.deepEqual(await page.evaluate(() => [kinds(), h4.getDocument().blocks[0].widthPx, h4.getDocument().blocks[0].heightPx]), [["image", "After"], 40, 40]);

    await begin("insert", true);
    await ribbon.getByTitle("Insert table", { exact: true }).click();
    await page.getByText("That can't go into a table cell").first().waitFor();
    assert.deepEqual(await page.evaluate(() => kinds()), ["table", "After"]);
    await page.evaluate(() => b4.destroy());
  });

  await step("Next goes to deleted rows too, and Accept leaves those alone that are elsewhere", async () => {
    await page.evaluate(async () => {
      window.b4 = new WordCanvas({ container: document.getElementById("b") });
      const h = await b4.whenReady();
      const doc = h.getDocument();
      const like = doc.blocks.find((b) => b.kind === "paragraph" && b.runs.length > 0);
      const p = (id, text) => ({ ...like, id, revision: 0, runs: [{ ...like.runs[0], text }], style: { ...like.style, tocEntry: undefined, list: undefined } });
      const rows = ["one", "two", "three", "four"].map((name) => ({ cells: [{ id: `c-${name}`, blocks: [p(name, name)] }] }));
      await b4.setDocument({ ...doc, blocks: [p("first", "Start"), { kind: "table", id: "t", revision: 0, colFractions: [1], rows }, p("last", "End")] });
      h.setMode("suggest");
    });
    const left = () => page.evaluate(async () => (await b4.whenReady()).getReview().suggestions.map((s) => s.structural.inverse.row.cells[0].blocks[0].id).sort().join());
    const button = async (tab, name) => {
      await page.locator(`#b [data-ribbon-tab=${tab}]`).click();
      await page.locator(`#b button[title="${name}"]`).locator("visible=true").first().click();
    };
    await clickInto("b");
    const toStart = async (down) => {
      await focus("b");
      await page.keyboard.press("Control+Home");
      for (let i = 0; i < down; i++) await page.keyboard.press("ArrowDown");
    };
    for (const down of [3, 1]) {
      await toStart(down);
      await button("table", "Delete row");
    }
    assert.equal(await left(), "one,three");
    await toStart(0);
    await button("review", "Accept and go to the next suggestion");
    assert.equal(await left(), "one,three", "a row is nowhere near the caret, so it only goes there");
    await button("review", "Next suggestion");
    await button("review", "Accept and go to the next suggestion");
    assert.equal(await left(), "one", "the second row was gone to");
    await button("review", "Accept and go to the next suggestion");
    assert.equal(await left(), "", "it went on to the other one");
    await page.evaluate(() => b4.destroy());
  });

  await step("suggestions can't be accepted or rejected while viewing", async () => {
    const seen = await page.evaluate(async (bytes) => {
      const w = new WordCanvas({ container: document.getElementById("b") });
      await w.openDocx(new Uint8Array(bytes).buffer);
      const h = await w.whenReady();
      const count = () => h.getReview().suggestions.length;
      const { id } = h.getReview().suggestions[0];
      [...document.querySelectorAll("#b [data-ribbon-group='review.comments'] button")].find((b) => b.title.startsWith("Review pane")).click();
      const offered = () => [...document.querySelectorAll("#b .cw-btn-accept, #b .cw-btn-reject")].length;
      const editing = offered();
      h.setMode("view");
      const viewing = offered();
      h.acceptSuggestion(id);
      h.rejectSuggestion(id);
      h.acceptAllSuggestions();
      h.rejectAllSuggestions();
      const kept = count();
      h.setMode("edit");
      h.acceptSuggestion(id);
      const left = count();
      w.destroy();
      return { editing, viewing, kept, left };
    }, [...reviewed]);
    assert.deepEqual(seen, { editing: 6, viewing: 0, kept: 2, left: 1 });
  });

  await step("misspelled words are found and corrected, from a dictionary in the page", async () => {
    for (const f of ["aff", "dic"]) copyFileSync(join(here, `../../node_modules/dictionary-en/index.${f}`), join(project, `en.${f}`));
    const before = await text("a");
    await setText("a", "This sentence has a mistaek in it.");
    const added = page.evaluate(async () => {
      const { localSpellcheck } = await import("/node_modules/@forevka/wordcanvas/dist-lib/spellcheck.js");
      return new Promise((resolve) => {
        window.speller = localSpellcheck({ dictionaries: { en: { aff: "/en.aff", dic: "/en.dic" } }, language: "en-US", onAddWord: (word, language) => resolve({ word, language }) });
        a.setSpellcheck(speller);
      });
    });
    added.catch(() => {}); // the step failed before it was needed
    // Its red line, among black text on white.
    const red = () =>
      page.locator("#a").evaluate((host) => {
        const c = [...host.querySelectorAll("canvas")].find((x) => x.getBoundingClientRect().width > 500 && x.getBoundingClientRect().height > 500);
        if (!c) return null; // another document is just being opened
        const { data } = c.getContext("2d").getImageData(0, 0, c.width, Math.min(c.height, 400));
        let [left, right, y] = [Infinity, -1, 0];
        for (let i = 0; i < data.length; i += 4) {
          if (data[i] < 180 || data[i + 1] > 120 || data[i + 2] > 120) continue;
          const x = (i / 4) % c.width;
          [left, right, y] = [Math.min(left, x), Math.max(right, x), Math.floor(i / 4 / c.width)];
        }
        const box = c.getBoundingClientRect();
        const k = box.width / c.width;
        return right < 0 ? null : { x: box.x + ((left + right) / 2) * k, y: box.y + y * k, width: (right - left) * k };
      });
    const until = async (want, what) => {
      for (let i = 0; i < 100; i++) {
        const at = await red();
        if (!!at === want) return at;
        await page.waitForTimeout(50);
      }
      throw new Error(what);
    };
    const mark = await until(true, "the misspelled word isn't underlined");
    assert(mark.width > 30 && mark.width < 150, `the line is ${mark.width} px wide`);
    await page.mouse.click(mark.x, mark.y - 6, { button: "right" });
    if (process.env.SHOTS) await page.waitForTimeout(500), await page.screenshot({ path: join(process.env.SHOTS, "spelling.png"), clip: { x: 0, y: 0, width: 1300, height: 700 } });
    await page.getByText("mistake", { exact: true }).click();
    await until(false, "the correction is still underlined");
    assert.equal(await text("a"), "This sentence has a mistake in it.");
    await setText("a", "Ask Forevkaa about it.");
    const name = await until(true, "the unknown name isn't underlined");
    await page.mouse.click(name.x, name.y - 6, { button: "right" });
    await page.getByText("Add to Dictionary").click();
    assert.deepEqual(await added, { word: "Forevkaa", language: "en-US" });
    await until(false, "the added word is still underlined");
    // The same by keyboard: the menu key at the word, then arrows and Enter.
    const words = "This sentence has a mistaek in it.";
    await setText("a", words);
    await until(true, "the misspelled word isn't underlined the second time");
    await focus("a");
    await page.keyboard.press("Control+Home");
    for (let i = 0; i < words.indexOf("mistaek") + 2; i++) await page.keyboard.press("ArrowRight");
    await page.keyboard.press("Shift+F10");
    const chosen = () => page.evaluate(() => document.activeElement?.closest("[role=menuitem]")?.textContent ?? null);
    await page.getByRole("menuitem", { name: "mistake", exact: true }).waitFor();
    assert(await chosen(), "opened by a key, the menu has the focus");
    for (let i = 0; i < 8 && (await chosen()) !== "mistake"; i++) await page.keyboard.press("ArrowDown");
    assert.equal(await chosen(), "mistake", "the arrow keys reach every suggestion");
    await page.keyboard.press("Enter");
    assert.equal(await text("a"), "This sentence has a mistake in it.");
    assert.equal(await page.evaluate(() => document.activeElement?.getAttribute("aria-label")), "Document editor", "the focus goes back to the text");
    await page.evaluate(() => { a.setSpellcheck(null); speller.destroy(); });
    await setText("a", before);
  });

  await step("a screen reader hears where the caret is, and the keyboard can leave the document", async () => {
    const before = await text("a");
    await page.evaluate(async () => {
      const h = await a.whenReady();
      const doc = h.getDocument();
      const p = doc.blocks.find((x) => x.kind === "paragraph" && x.runs.length > 0);
      const para = (id, t) => ({ ...p, id, runs: [{ ...p.runs[0], text: t }] });
      const table = { kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], rows: [{ cells: [{ blocks: [para("c1", "Left")] }, { blocks: [para("c2", "Right")] }] }] };
      await a.setDocument({ ...doc, blocks: [para("p1", "Say cheese"), table, para("p2", "The end")] });
    });
    await focus("a");
    const said = async (keys) => {
      for (const k of [].concat(keys)) await page.keyboard.press(k);
      await page.waitForTimeout(120);
      return (await page.locator("#a [aria-live=assertive]").textContent()).replace(/\u00a0$/, "");
    };
    await said("Control+Home");
    assert.equal(await said("ArrowRight"), "a");
    assert.equal(await said(["Control+ArrowRight", "Control+ArrowRight"]), "cheese");
    assert.equal(await said("Backspace"), "deleted e");
    assert.match(await said("ArrowDown"), /^table with 1 row and 2 columns, row 1 column [12], title, (Left|Right)$/);
    const inEditor = () => page.evaluate(() => document.activeElement?.getAttribute("aria-label") === "Document editor");
    const cell = () => page.evaluate(() => a.getSelection()?.focus.blockId);
    if ((await cell()) === "c2") await said("Shift+Tab");
    assert.equal(await cell(), "c1");
    await said("Tab");
    assert(await inEditor(), "Tab in a table stays in the document");
    assert.equal(await cell(), "c2", "and goes to the next cell");
    await said("Escape");
    await said("Tab");
    assert(!(await inEditor()), "Escape, then Tab has to leave the document");
    // From an ordinary paragraph, where Tab belongs to the text as well.
    const caretIn = async (offset) => {
      await focus("a");
      await said(["Control+End", "Home", ...Array(offset).fill("ArrowRight")]);
      assert.deepEqual(await page.evaluate(() => a.getSelection().focus), { blockId: "p2", offset });
    };
    const last = () => page.evaluate(async () => {
      const doc = (await a.whenReady()).getDocument();
      const p = doc.blocks.find((b) => b.id === "p2");
      return [p.runs.map((r) => r.text).join(""), p.style.indentFirstLinePx / (doc.defaultTabStopPx ?? 48), p.style.indentLeftPx];
    });
    await caretIn(3);
    await said("Tab");
    await page.keyboard.type("very ");
    assert.deepEqual((await last()).slice(0, 2), ["The\tvery  end", 0], "Tab puts in a tab, and what is typed next follows it");
    await caretIn(0);
    await said("Tab");
    assert.equal((await last())[1], 1, "Tab at the start indents the first line");
    await said("Shift+Tab");
    assert.equal((await last())[1], 0, "and Shift+Tab takes that back");
    assert(await inEditor(), "Tab in a paragraph stays in the document");
    for (const key of ["Tab", "Shift+Tab"]) {
      await caretIn(2);
      const before = await last();
      await said(["Escape", key]);
      assert(!(await inEditor()), `Escape, then ${key} has to leave an ordinary paragraph`);
      assert.deepEqual(await last(), before, "and changes nothing");
    }
    await caretIn(2);
    await said("Alt+F10");
    assert.equal(await page.evaluate(() => document.activeElement?.textContent), "Home");
    await said(["ArrowRight", "ArrowDown", "ArrowRight"]);
    assert(await page.evaluate(() => !!document.activeElement?.closest("[data-ribbon-panel=insert]")), "the arrows reach the Insert tab's buttons");
    await said("Escape");
    assert(await inEditor(), "Escape goes back to the document");
    const tree = await page.locator("#a [role=document]").ariaSnapshot();
    assert.match(tree, /table:[\s\S]*row[\s\S]*cell/);
    await setText("a", before);
  });

  await step("a menu that is replaced as it opens stops listening for keys", async () => {
    await clickInto("a");
    const taken = await page.evaluate(async () => {
      const area = document.querySelector("#a .cw-app");
      const box = area.getBoundingClientRect();
      const open = () => area.dispatchEvent(new MouseEvent("contextmenu", { clientX: box.x + box.width / 2, clientY: box.y + 200, bubbles: true, cancelable: true }));
      open();
      open();
      await new Promise((r) => setTimeout(r, 50));
      const menus = document.querySelectorAll(".cw-menu");
      if (menus.length !== 1) throw new Error(`${menus.length} menus`);
      [...menus[0].querySelectorAll("[role=menuitem]")].find((e) => e.textContent.startsWith("Bold")).dispatchEvent(new MouseEvent("mouseup", { bubbles: true }));
      if (document.querySelector(".cw-menu")) throw new Error("still open");
      return !document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true }));
    });
    assert(!taken, "a closed menu took the arrow key");
  });

  await step("every side panel can be scrolled to its end", async () => {
    await page.evaluate(async () => {
      const host = document.getElementById("b");
      host.style.height = "420px";
      window.b2 = new WordCanvas({ container: host });
      const h = await b2.whenReady();
      const doc = h.getDocument();
      const p = doc.blocks.find((x) => x.kind === "paragraph");
      const table = doc.blocks.find((x) => x.kind === "table");
      const copy = (x, i) => JSON.parse(JSON.stringify(x), (k, v) => (k === "id" ? `${v}-${i}` : v));
      h.setDocument({ ...doc, blocks: Array.from({ length: 60 }, (_, i) => [copy(table, i), copy({ ...p, style: { ...p.style, pageBreakBefore: true } }, i)]).flat() });
    });
    for (const name of ["Pages", "Objects", "Styles"]) {
      await page.locator("#b").getByRole("button", { name, exact: true }).first().click();
      const last = page.locator("#b .cw-nav-panel.active button, #b .cw-nav-panel.active [class*=style-card]").last();
      const box = await page.locator("#b .cw-nav-panel.active").boundingBox();
      await page.mouse.move(box.x + 40, box.y + box.height - 20);
      for (let i = 0; i < 40; i++) await page.mouse.wheel(0, 400);
      await page.waitForTimeout(100);
      const at = await last.boundingBox();
      assert(at && at.y + at.height <= box.y + box.height + 1 && at.y >= box.y, `the last entry of ${name} can't be reached`);
    }
    await page.evaluate(() => { b2.destroy(); document.getElementById("b").style.height = ""; });
  });

  await step("two editors on one page stay independent", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      await b.whenReady();
    });
    await setText("b", "Second.");
    const palettes = page.locator(".cw-palette");
    await clickInto("a");
    await page.keyboard.press("Control+Shift+P");
    await page.waitForTimeout(50);
    assert.equal(await palettes.count(), 1, "one shortcut must open one palette, not one per editor");
    await page.keyboard.press("Escape");
    assert.equal(await palettes.count(), 0);
    await clickInto("b");
    await page.keyboard.press("Control+/");
    const sheet = page.locator(".cw-keys-modal");
    await sheet.waitFor(); // it is loaded when it is first asked for
    assert.equal(await sheet.count(), 1);
    // B's dialog must survive an Escape pressed in A.
    await focus("a");
    await page.keyboard.press("Escape");
    assert.equal(await sheet.count(), 1, "Escape in A closed B's dialog");
    await focus("b");
    await page.keyboard.press("Escape");
    assert.equal(await sheet.count(), 0, "Escape in B left its own dialog open");
    assert.match(await text("a"), /typed/);
    assert.equal(await text("b"), "Second.");
  });

  await step("destroy leaves the host page clean, and the container can be reused", async () => {
    const left = await page.evaluate(() => {
      a.destroy();
      b.destroy();
      return {
        hosts: document.getElementById("a").childElementCount + document.getElementById("b").childElementCount,
        body: [...document.body.children].filter((e) => !["SCRIPT", "STYLE"].includes(e.tagName) && !e.classList.contains("host")).map((e) => e.outerHTML.slice(0, 120)),
      };
    });
    assert.deepEqual(left, { hosts: 0, body: [] });
    await page.evaluate(async () => {
      window.a = new WordCanvas({ container: document.getElementById("a") });
      await a.whenReady();
    });
    assert((await page.locator("#a canvas").count()) > 0);
  });

  await step("a message goes with the editor that showed it, and only that", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      await b.whenReady();
    });
    const messages = page.locator("body > div > [role=status]", { hasText: "Select the text to comment on first" });
    for (const id of ["a", "b"]) {
      await clickInto(id);
      await page.keyboard.press("Control+End");
      await page.keyboard.press("Enter"); // there is no word here to comment on
      await page.keyboard.press("Control+Alt+m");
    }
    assert.equal(await messages.count(), 2);
    await page.evaluate(() => b.destroy());
    assert.equal(await messages.count(), 1);
    await page.evaluate(() => a.destroy());
    assert.equal(await messages.count(), 0);
    await page.evaluate(async () => {
      window.a = new WordCanvas({ container: document.getElementById("a") });
      await a.whenReady();
    });
  });

  await step("nothing keeps an editor in memory that is destroyed", async () => {
    await page.evaluate(async () => {
      const host = document.getElementById("b");
      const w = new WordCanvas({ container: host });
      await w.whenReady();
      await w.insertText("Hello");
      window.gone = new WeakRef(host.querySelector(".cw-app"));
      w.destroy();
    });
    let kept = true;
    for (let i = 0; i < 20 && kept; i++) {
      await new Promise((r) => setTimeout(r, 250));
      await page.requestGC();
      kept = await page.evaluate(() => window.gone.deref() !== undefined);
    }
    assert(!kept, "the editor is still in memory");
  });

  await step("nor a document that is replaced", async () => {
    const styles = await page.evaluate(async () => {
      const host = document.getElementById("b");
      window.replaced = new WordCanvas({ container: host });
      await window.replaced.whenReady();
      await window.replaced.insertText("Hello");
      while (!host.querySelector(".cw-app canvas")) await new Promise((r) => setTimeout(r, 50));
      window.gone = new WeakRef(host.querySelector(".cw-app canvas"));
      host.querySelector(".cw-nav-tab[title=Styles]").click();
      const next = structuredClone(__cw.editor.getDocument());
      next.stylesheet.styles.push({ ...next.stylesheet.styles[0], id: "Own", name: "Own style" });
      await window.replaced.setDocument(next);
      return [".style-card .name", ".cw-style-name"].map((s) => [...host.querySelectorAll(s)].map((n) => n.textContent));
    });
    assert(styles[0].includes("Own style"), "the gallery shows the styles of the document before");
    assert(styles[1].includes("Own style"), "the side panel shows the styles of the document before");
    let kept = true;
    for (let i = 0; i < 20 && kept; i++) {
      await new Promise((r) => setTimeout(r, 250));
      await page.requestGC();
      kept = await page.evaluate(() => window.gone.deref() !== undefined);
    }
    await page.evaluate(() => window.replaced.destroy());
    assert(!kept, "its pages are still in memory");
  });

  await step("a narrow pane fits the page and shows the start of the document", async () => {
    const opened = await page.evaluate(async () => {
      const host = document.getElementById("b");
      host.style.width = "400px";
      const w = new WordCanvas({ container: host });
      await w.whenReady();
      await new Promise((r) => setTimeout(r, 300)); // side panels fold away, and the page is fitted again
      const area = host.querySelector(".cw-app");
      const width = Math.max(...[...area.querySelectorAll("canvas")].map((c) => c.getBoundingClientRect().width));
      const result = { scrolled: area.scrollTop, fits: width > 300 && width <= 400 };
      w.destroy();
      host.style.width = "";
      return result;
    });
    assert.deepEqual(opened, { scrolled: 0, fits: true });
  });

  await step("Tab stays in the text of an editor in a dialog of the page", async () => {
    for (const modal of [false, true]) {
      await page.evaluate(async (modal) => {
        const box = document.createElement(modal ? "dialog" : "div");
        box.id = "theirs";
        if (!modal) box.setAttribute("role", "dialog");
        box.style.cssText = "position:fixed;inset:20px;width:900px;height:600px;z-index:9;background:#fff";
        const host = box.appendChild(document.createElement("div"));
        host.style.height = "100%";
        document.body.append(box);
        if (modal) box.showModal();
        window.b = new WordCanvas({ container: host });
        const doc = (await b.whenReady()).getDocument();
        const p = doc.blocks.find((x) => x.kind === "paragraph" && x.runs.length > 0);
        await b.setDocument({ ...doc, blocks: [{ ...p, id: "own", style: { ...p.style, list: undefined, indentLeftPx: 0, indentFirstLinePx: 0 }, runs: [{ ...p.runs[0], text: "Desk" }] }] });
      }, modal);
      await page.evaluate(() => b.focus());
      await page.keyboard.press("Control+End");
      await page.keyboard.press("Tab");
      await page.keyboard.type("4800");
      const own = () => page.evaluate(async () => {
        const [p] = (await b.whenReady()).getDocument().blocks;
        return [p.runs.map((r) => r.text).join(""), p.style.indentLeftPx > 0];
      });
      assert.deepEqual(await own(), ["Desk\t4800", false]);
      await page.keyboard.press("Home");
      await page.keyboard.press("Shift+End");
      await page.keyboard.press("Tab");
      assert.deepEqual(await own(), ["Desk\t4800", true], "a paragraph that is selected whole is indented, not replaced");
      await page.evaluate(() => { b.destroy(); document.getElementById("theirs").remove(); });
    }
  });

  await step("a ribbon without room for a group has a button for it, and its menus work by keyboard", async () => {
    await page.evaluate(async () => {
      const host = document.getElementById("b");
      host.style.width = "1000px";
      window.b = new WordCanvas({ container: host });
      await b.whenReady();
    });
    const ribbon = page.locator("#b .rib-panel.active");
    const fold = ribbon.locator(".rib-fold", { hasText: "Editing" });
    await fold.waitFor();
    assert(await ribbon.evaluate((e) => e.scrollWidth <= e.clientWidth), "something is cut off");
    const find = ribbon.getByTitle("Find & replace (Ctrl+F)");
    assert.equal(await find.isVisible(), false);
    await fold.press("Enter");
    assert(await find.evaluate((e) => e === document.activeElement));
    await page.keyboard.press("Escape");
    assert.equal(await find.isVisible(), false);
    await ribbon.getByTitle("Line spacing").press("Enter");
    const row = page.locator(".cw-menu [role=menuitem]:focus");
    assert.equal(await row.locator(".cw-menu-lbl").textContent(), "1.0");
    await page.waitForTimeout(50); // a menu listens for keys a moment after it opens
    await page.keyboard.press("ArrowDown");
    assert.equal(await row.locator(".cw-menu-lbl").textContent(), "1.15");
    await page.keyboard.press("Escape");
    assert.equal(await page.locator(".cw-menu").count(), 0);
    await page.evaluate(() => { document.getElementById("b").style.width = "1400px"; });
    await find.waitFor();
    assert.equal(await page.evaluate(() => b.showHistory()), false, "offline there is no history");
    await page.evaluate(() => { b.destroy(); document.getElementById("b").style.width = ""; });
  });

  await step("the ribbon is as high under every tab, so the page stays where it is", async () => {
    const heights = await page.evaluate(async () => {
      const host = document.getElementById("b");
      window.b = new WordCanvas({ container: host });
      await b.whenReady();
      const seen = {};
      for (const width of [1400, 1000, 700, 390]) {
        host.style.width = `${width}px`;
        await new Promise((r) => setTimeout(r, 200)); // it folds its groups when it is told of its width
        seen[width] = [...host.querySelectorAll("[data-ribbon-tab]")].filter((t) => t.offsetParent).map((t) => {
          t.click();
          return `${t.textContent} ${host.querySelector(".rib-bodies").offsetHeight}`;
        });
      }
      b.destroy();
      host.style.width = "";
      return seen;
    });
    for (const [width, seen] of Object.entries(heights)) {
      assert(seen.length > 5, "the tabs are there");
      assert.equal(new Set(seen.map((s) => s.split(" ").at(-1))).size, 1, `at ${width} pixels: ${seen.join(", ")}`);
    }
  });

  await step("before the first click, the ribbon shows how the document begins", async () => {
    const shown = await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      const doc = (await b.whenReady()).getDocument();
      const p = doc.blocks.find((x) => x.kind === "paragraph" && x.runs.length > 0);
      const style = { ...p.runs[0].style, fontFamily: "Font Of Theirs", fontSizePx: 28 };
      await b.setDocument({ ...doc, blocks: [{ ...p, id: "p-b", runs: [{ text: "A title", style }] }] });
      const font = document.querySelector('#b select[title="Font family"]').selectedOptions[0].textContent;
      return [font, document.querySelector('#b [title="Font size (pt)"]').value, document.querySelector("#b .style-card").innerText.trim()];
    });
    assert.deepEqual(shown, ["Font Of Theirs", "21", "Normal"]); // and a style's sample is only a picture
    await page.evaluate(() => b.destroy());
  });

  await step("in a low window, nothing in the citation dialog lies over anything else", async () => {
    await page.setViewportSize({ width: 1280, height: 720 });
    await page.evaluate(async () => {
      const book = (i) => ({ tag: `B${i}`, type: "book", title: `Book ${i}`, author: [{ family: "Smith", given: "A." }], year: String(1990 + i) });
      const list = async () => Array.from({ length: 12 }, (_, i) => book(i));
      window.b = new WordCanvas({ container: document.getElementById("b"), citations: { library: { list, add: async () => {} }, lookup: async () => [book(40)] } });
      await b.whenReady();
    });
    await focus("b");
    await page.keyboard.press("Control+Alt+c");
    const dialog = page.getByRole("dialog");
    await dialog.getByRole("combobox").fill("new one");
    await dialog.getByRole("option", { name: /Look up/ }).click();
    await dialog.getByRole("option", { name: /Book 40/ }).click();
    await dialog.getByText("Keep in my library").waitFor();
    await dialog.getByRole("option", { name: /Book 11/ }).waitFor();
    const parts = await dialog.locator(".cw-cite-body > :not([hidden])").evaluateAll((all) => all.map((e) => ({ top: e.offsetTop, bottom: e.offsetTop + Math.max(e.offsetHeight, e.scrollHeight) })));
    assert(parts.length === 5 && parts.every((x, i) => !i || x.top >= parts[i - 1].bottom), JSON.stringify(parts));
    await page.evaluate(() => b.destroy());
    await page.setViewportSize({ width: 1300, height: 1450 });
  });

  await step("typing goes on in the text after every dialog and drop-down, however it closes", async () => {
    const lost = await page.evaluate(async () => {
      const host = document.getElementById("b");
      window.b = new WordCanvas({ container: host });
      await b.whenReady();
      const wait = (ms) => new Promise((r) => setTimeout(r, ms));
      const shown = (e) => e.getClientRects().length > 0;
      const all = (selector) => [...document.querySelectorAll(selector)].filter(shown);
      const open = () => all(".cw-menu, .cw-pop, .cw-palette, [role=dialog]");
      const press = (key, more) => (document.activeElement ?? document.body).dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...more }));
      const text = host.querySelector('[aria-label="Document editor"]');
      const ways = {
        Escape: () => press("Escape"),
        Cancel: () => all("[role=dialog] button").find((e) => /^(Cancel|Close|Done)$/.test(e.textContent))?.click(),
        "×": () => all("[role=dialog] button").find((e) => e.textContent === "×")?.click(),
        OK: () => (all("[role=dialog] button.primary").at(-1) ?? all(".cw-menu [role=menuitem]:not(.cw-disabled):not([aria-haspopup]), .cw-pop button")[0])?.click(),
      };
      const lost = [];
      const complaints = new Set();
      let closed = 0;
      const check = async (what, start) => {
        for (const [how, close] of Object.entries(ways)) {
          while (open().length) { const n = open().length; press("Escape"); await wait(10); if (open().length === n) throw new Error(`${what} can't be closed with Escape`); }
          text.focus();
          start();
          for (let i = 0; i < 20 && !open().length; i++) await wait(15); // it may still have to load
          if (!open().length) return;
          await wait(20); // it takes the keyboard, and listens to it, a moment later
          if (all('[role=dialog] [aria-invalid=true], [role=dialog] [role=alert]:not(:empty), [role=dialog] [class*="err"]:not(:empty)').length) complaints.add(what);
          close();
          await wait(20);
          if (open().length) continue; // it has no such button, or something to say
          closed++;
          if (document.activeElement !== text) lost.push(`${what}, ${how}: ${document.activeElement.title || document.activeElement.tagName}`);
        }
      };
      for (const tab of all("#b [data-ribbon-tab]")) {
        tab.click();
        for (const button of all("#b .rib-panel.active button[data-ribbon-item], #b .rib-panel.active button:has(> .caret)")) {
          // Not what asks for a file or makes one, nor what hides a part that is clicked below.
          if (button.disabled || /^(Open|Export to|Print|Insert image|New comment)|ruler/i.test(button.title)) continue;
          await check(`${tab.textContent}/${button.title}`, () => { tab.click(); button.focus(); button.click(); });
        }
      }
      await check("palette", () => press("P", { ctrlKey: true, shiftKey: true, code: "KeyP" }));
      await check("shortcuts", () => press("/", { ctrlKey: true, code: "Slash" }));
      for (let i = 0; i < 5 && open().length; i++) { press("Escape"); await wait(20); } // the last way may not have closed it
      return { lost, closed, complaints: [...complaints] };
    });
    assert.deepEqual(lost.lost, []);
    assert.deepEqual(lost.complaints, [], "these find fault before anybody has typed");
    assert(lost.closed > 60, `only ${lost.closed} were closed`); // 86, fewer where they load slowly

    // With a real mouse: a press beside it closes some of them, and takes the keyboard along.
    const inText = () => page.evaluate(() => document.activeElement === document.querySelector('#b [aria-label="Document editor"]'));
    const press = async (selector) => {
      const box = await page.locator(selector).first().boundingBox();
      await page.mouse.click(box.x + 6, box.y + 6);
    };
    for (const [tab, title] of [["home", "Line spacing"], ["insert", "Insert table"], ["insert", "Insert/remove hyperlink"]]) {
      await press(`#b [data-ribbon-tab=${tab}]`);
      assert(await inText(), "a tab took the keyboard");
      await page.locator("#b .rib-panel.active").getByTitle(title).click();
      await page.locator(".cw-menu, .cw-pop").first().waitFor();
      await page.waitForTimeout(50); // it listens for the mouse a moment after it opens
      await press("#b .cw-statusbar");
      await page.locator(".cw-menu, .cw-pop").first().waitFor({ state: "detached" });
      assert(await inText(), `${title}: lost by a click beside it`);
    }
    await page.keyboard.press("Control+Shift+P");
    await page.locator(".cw-palette").waitFor();
    await page.mouse.click(5, 500);
    await page.locator(".cw-palette").waitFor({ state: "detached" });
    assert(await inText(), "the command palette: lost by a click beside it");
    for (const part of [".cw-ruler", ".cw-vruler", '[title="Redo (Ctrl+Y)"]']) {
      await press(`#b ${part}`);
      assert(await inText(), `a click on ${part} took the keyboard`);
    }
    await page.evaluate(() => b.destroy());
  });

  await step("what a mouse can do in menus, lists and comments, the keyboard can too", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      window.h = await b.whenReady();
    });
    const text = page.locator("#b").getByLabel("Document editor");
    const keys = async (...list) => { for (const k of list) { await page.keyboard.press(k); await page.waitForTimeout(50); } };
    const at = () => page.evaluate(() => { const a = document.activeElement; return a.getAttribute("aria-label") || a.title || a.placeholder || a.textContent; });
    const blocks = () => page.evaluate(() => h.getDocument().blocks.slice(0, 3).map((x) => (x.kind === "paragraph" ? x.runs.map((r) => r.text).join("") : x.kind)));
    const press = async (tab, title) => {
      await page.locator(`#b [data-ribbon-tab=${tab}]`).click();
      await page.locator("#b .rib-panel.active").getByTitle(title, { exact: true }).focus();
      await keys("Enter");
    };

    await text.focus();
    await keys("Control+Home", "End", "Enter", "/", "Escape");
    assert.equal((await blocks())[1], "/", "a plain / can't be typed");
    await keys("Backspace", "/", ..."table", "Enter");
    assert.equal((await blocks())[1], "table", "/table made no table in place of the empty line");
    const caretIn = () => page.evaluate(() => {
      const { blockId } = h.getSelection().focus;
      return h.getDocument().blocks.some((x) => x.kind === "table" && x.rows[0].cells[0].blocks[0].id === blockId) ? "first cell" : blockId;
    });
    assert.equal(await caretIn(), "first cell", "/table leaves the caret beside the table");
    await keys("Control+z");

    const before = await blocks();
    await page.locator("#b .cw-skip").focus();
    await keys("Enter");
    assert.equal(await at(), "Document editor", "the first stop doesn't skip to the text");
    assert.deepEqual(await blocks(), before, "skipping to the text changed it");
    const inRibbon = () => page.evaluate(() => !!document.activeElement.closest("#b .cw-toolbar"));
    await page.locator("#b .cw-skip").focus();
    await keys("Tab", "ArrowDown", "ArrowRight");
    assert(await inRibbon(), "Tab and the arrows don't lead into the ribbon");
    await keys("Tab");
    assert(!(await inRibbon()), "the ribbon is more than one Tab stop");
    await keys("Shift+Tab");
    assert(await inRibbon(), "Shift+Tab doesn't lead back into the ribbon");
    await keys("ArrowUp", "ArrowRight");
    assert(await page.evaluate(() => !!document.activeElement.closest("#b .cw-ident-row")), "the row above the tabs can't be reached");

    await page.locator("#b").getByTitle("Font family").focus();
    await keys("ArrowRight", "ArrowRight", "ArrowLeft");
    assert.equal(await at(), "Font size (pt)", "the arrows don't go past the font list and the size");
    await page.locator("#b").getByTitle("Font family").focus();
    const font = await page.evaluate(() => document.activeElement.value);
    await keys("ArrowDown");
    assert.deepEqual(await page.evaluate(() => [document.activeElement.value, document.activeElement.title]), [font, "Font family"], "an arrow chose a font");
    await keys("Escape");

    await press("insert", "Insert table");
    await keys("ArrowRight", "ArrowDown", "ArrowDown");
    assert.equal(await at(), "2 × 3 table");
    await keys("Escape");
    await text.focus();
    const line = await caretIn();
    await press("insert", "Insert table");
    await keys("ArrowRight", "Enter");
    assert.equal(await caretIn(), "first cell", "the grid leaves the caret beside the table");
    await keys("Control+z");
    assert.equal(await caretIn(), line, "undo doesn't bring the caret back");
    await press("insert", "Insert symbol or special character");
    await page.locator("[role=dialog]").waitFor();
    await page.waitForTimeout(50);
    assert(await page.evaluate(() => !!document.activeElement.closest("[role=dialog]")), "a dialog didn't take the keyboard");
    await keys("Escape");

    await page.locator("#b .cw-nav-tab").first().focus();
    await keys("ArrowDown", "Enter");
    assert.equal(await at(), "Pages", "the arrows don't go along the navigator's tabs");
    await keys("ArrowUp", "Enter", "Tab");
    assert.equal(await at(), "Close navigator", "the navigator's tabs are more than one Tab stop");

    await page.locator("#b .cw-outline-filter input").focus();
    await keys("Tab", "ArrowDown");
    const heading = await at();
    await keys("Enter", ..."Qh");
    await page.locator("#b [role=treeitem]").filter({ hasText: `Qh${heading}` }).waitFor({ timeout: 5000 });

    const [title] = await blocks();
    await keys("Control+Home", "Shift+End", "Control+Alt+m", ..."Oe", "ArrowLeft", "n");
    assert.equal(await page.evaluate(() => document.activeElement.value), "One", "an arrow didn't move in the comment");
    await keys("Control+a", "Control+x");
    assert.equal(await page.evaluate(() => document.activeElement.value), "", "nothing was cut in the comment");
    await keys(..."One", "Control+Enter");
    assert.equal((await blocks())[0], title, "sending a comment changed the text");
    await keys("Control+Home", "Shift+End");
    await press("review", "Word count");
    await page.getByLabel("Goal, in words").fill("500");
    await keys("Enter");
    assert.equal((await blocks())[0], title, "the Enter that closed a dialog went on into the text");
    await page.evaluate(() => {
      document.body.insertAdjacentHTML("beforeend", "<dialog id=host-dialog><input></dialog>");
      document.getElementById("host-dialog").showModal();
    });
    await keys("Control+f");
    assert.equal(await page.locator("#b .cw-float-panel:visible, body > .cw-float-panel:visible").count(), 0, "the search opened behind a dialog of the page");
    await page.evaluate(() => {
      const dialog = document.getElementById("host-dialog");
      dialog.close(); // gives the keyboard back to the text
      dialog.remove();
    });
    await keys("Control+Home", "ArrowRight", "Shift+F10", ..."reply", "Enter");
    assert.equal(await at(), "Reply…", "the menu key didn't lead to the reply");
    await keys(..."Two", "Control+Enter", ..."Qt");
    assert.deepEqual(await page.evaluate(() => h.getReview().threads[0].comments.map((c) => c.body.map((r) => r.text).join(""))), ["One", "Two"]);
    assert.match((await blocks())[0], /Qt/, "typing didn't go on after the reply");

    await keys("Shift+F10", ..."edit h", "Enter", ..."Qhead", "Escape", ..."Qb");
    assert(await page.evaluate(() => JSON.stringify(h.getDocument().section.header).includes("Qhead")), "the menu key didn't open the header");
    assert.match((await blocks())[0], /Qb/, "Escape didn't lead back to the text");
    await page.evaluate(() => b.destroy());
  });

  await step("cells stay selected while somebody else types", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      window.h = await b.whenReady();
    });
    await page.locator("#b").getByLabel("Document editor").focus();
    await page.waitForFunction(() => h.getSelection()); // the caret comes a moment later
    await page.keyboard.press("Control+Home");
    await page.evaluate(() => {
      const clipboardData = new DataTransfer();
      clipboardData.setData("text/html", "<table><tr><td>Set</td><td>Words</td></tr><tr><td>Products</td><td>200</td></tr></table>");
      document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
    });
    const cells = () => page.evaluate(() => h.getDocument().blocks.find((x) => x.kind === "table")?.rows.map((r) => r.cells.map((c) => c.blocks.map((x) => x.runs.map((y) => y.text).join("")).join("/"))));
    assert.deepEqual(await cells(), [["Set", "Words"], ["Products", "200"]]);
    /** The middle of a cell of the second row. */
    const middle = (i) => page.evaluate((i) => {
      const { id: blockId, runs } = h.getDocument().blocks.find((x) => x.kind === "table").rows[1].cells[i].blocks[0];
      __cw.editor.setSelection({ anchor: { blockId, offset: 0 }, focus: { blockId, offset: runs[0].text.length } });
      const r = __cw.editor.getSelectionAnchorRect();
      return [r.left + r.width / 2, r.top + r.height / 2];
    }, i);
    const [to, from] = [await middle(1), await middle(0)];
    await page.mouse.move(...from);
    await page.mouse.down();
    await page.mouse.move(...to, { steps: 5 });
    await page.mouse.up();
    const selected = () => page.evaluate(() => JSON.stringify(__cw.editor.getCellSelectionRect()));
    const before = await selected();
    assert.notEqual(before, "null");
    await page.evaluate(() => {
      const doc = h.getDocument();
      const blocks = doc.blocks.map((x, i) => (i === doc.blocks.findLastIndex((y) => y.kind === "paragraph") ? { ...x, runs: [{ ...x.runs[0], text: `${x.runs[0].text}!` }, ...x.runs.slice(1)] } : x));
      const { id: blockId, runs } = doc.blocks.findLast((y) => y.kind === "paragraph");
      __cw.editor.applyRemote({ ...doc, blocks }, [{ type: "insertText", at: { blockId, offset: runs[0].text.length }, text: "!", style: runs[0].style }]);
    });
    assert.equal(await selected(), before);
    await page.keyboard.press("Delete");
    assert.deepEqual(await cells(), [["Set", "Words"], ["", ""]]);
    await page.evaluate(() => b.destroy());
  });

  await step("the ribbon and Find show what is there after others' changes and a paste", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      window.h = await b.whenReady();
      const doc = h.getDocument();
      const p = doc.blocks.find((x) => x.kind === "paragraph" && x.runs.length > 0);
      await b.setDocument({ ...doc, blocks: [{ ...p, id: "one", style: { ...p.style, align: "left" }, runs: [{ ...p.runs[0], text: "cat and cat" }] }] });
      b.focus();
    });
    await page.waitForFunction(() => h.getSelection());
    const theirs = (op) => page.evaluate((op) => {
      const doc = h.getDocument();
      const [p] = doc.blocks;
      const next = op.type === "insertText" ? { ...p, runs: [{ ...p.runs[0], text: op.text + p.runs[0].text }] } : { ...p, style: { ...p.style, ...op.patch } };
      __cw.editor.applyRemote({ ...doc, blocks: [next, ...doc.blocks.slice(1)] }, [op]);
    }, op);
    const pressed = (name) => page.evaluate((name) => [...document.querySelectorAll("#b button")].find((x) => x.title.startsWith(name)).classList.contains("active"), name);
    assert.equal(await pressed("Center (Ctrl+E)"), false);
    await theirs({ type: "setParaStyle", blockId: "one", patch: { align: "center" } });
    assert.equal(await pressed("Center (Ctrl+E)"), true);

    await page.keyboard.press("Control+f");
    await page.keyboard.type("cat");
    const found = (n) => page.waitForFunction((n) => [...document.querySelectorAll("[aria-label='Match count']")].some((x) => x.textContent.endsWith(`/${n}`)), n, { timeout: 5000 });
    await found(2);
    await theirs({ type: "insertText", at: { blockId: "one", offset: 0 }, text: "cat " });
    await found(3);
    await page.keyboard.press("Escape");

    await page.evaluate(() => {
      b.focus();
      const clipboardData = new DataTransfer();
      clipboardData.setData("text/html", `<p style="font-family:'Segoe Script'">Said</p>`);
      clipboardData.setData("text/plain", "Said");
      document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
    });
    await page.waitForFunction(() => h.getDocument().blocks[0].runs.some((r) => /Segoe Script/.test(r.style.fontFamily)));
    await page.keyboard.press("ArrowLeft");
    assert.deepEqual(await page.evaluate(() => [...document.querySelectorAll("#b select")].map((s) => s.selectedOptions[0]?.textContent).filter((x) => /Segoe/.test(x))), ["Segoe Script"]);
    await page.evaluate(() => b.destroy());
  });

  await step("what is typed after somebody deleted the paragraph stays out of the next one, and can be copied", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      window.h = await b.whenReady();
      const doc = h.getDocument();
      const p = doc.blocks.find((x) => x.kind === "paragraph" && x.runs.length > 0);
      await b.setDocument({ ...doc, blocks: ["Mine", "Next"].map((text) => ({ ...p, id: text, runs: [{ ...p.runs[0], text }] })) });
      h.focus();
    });
    await page.waitForFunction(() => h.getSelection());
    await page.keyboard.type("a");
    await page.evaluate(() => {
      const doc = h.getDocument();
      __cw.editor.applyRemote({ ...doc, blocks: doc.blocks.slice(1) }, [{ type: "removeBlock", blockId: "Mine" }]);
    });
    for (const k of ["b", "Enter", "c", "Tab", "d", "x", "Backspace"]) await page.keyboard.press(k);
    const said = () => page.evaluate(() => h.getDocument().blocks.map((x) => x.runs.map((r) => r.text).join("")));
    assert.deepEqual(await said(), ["Next"]);
    await page.waitForFunction(() => document.body.innerText.includes("where you were typing is gone") && document.body.innerText.includes("c\td"));
    await page.keyboard.type("e");
    assert.deepEqual(await said(), ["eNext"]);
    await page.evaluate(() => b.destroy());
  });

  await step("the box of a comment comes with a click, and is gone while somebody types", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      window.h = await b.whenReady();
    });
    const box = page.getByRole("toolbar", { name: "Review" });
    const click = async () => {
      const at = await page.evaluate(() => { const r = __cw.editor.getSelectionAnchorRect(); return [r.left + r.width / 2, r.top + r.height / 2]; });
      await page.mouse.click(...at);
      await page.waitForTimeout(600); // the next one isn't a double click
    };
    await page.locator("#b").getByLabel("Document editor").focus();
    await page.waitForFunction(() => h.getSelection()); // the caret comes a moment later
    const inField = (yes) => page.waitForFunction((y) => (document.activeElement?.tagName === "TEXTAREA") === y, yes);
    for (const k of ["Control+Home", "Shift+End", "Control+Alt+m"]) await page.keyboard.press(k);
    await inField(true);
    for (const k of [..."Why", "Control+Enter"]) await page.keyboard.press(k);
    await inField(false);
    for (const k of ["Control+Home", "Shift+End"]) await page.keyboard.press(k);
    await click();
    await box.waitFor();
    await page.keyboard.type("Qa");
    await box.waitFor({ state: "hidden" });
    await page.keyboard.press("ArrowLeft");
    await page.waitForTimeout(100);
    assert(!(await box.isVisible()), "an arrow brought the box back");
    await page.keyboard.press("Shift+End");
    await click();
    await box.getByText("Resolve").click();
    await box.waitFor({ state: "hidden" });
    assert.equal(await page.evaluate(() => h.getReview().threads[0].status), "resolved");
    // Whose name was only in a file, the pane says so.
    await page.evaluate(() => {
      const [{ anchor, comments: [c] }] = h.getReview().threads;
      __cw.editor.applyRemoteReviewOp({ type: "addThread", t: { id: "f", anchor, status: "open", comments: [{ ...c, id: "f1", author: { id: "word:Ada King", firstName: "Ada", lastName: "King" } }] } });
      document.querySelector("#b .cw-review-tab-comments").click();
    });
    const whose = await page.evaluate(() => [...document.querySelectorAll("#b .cw-comment-who")].map((x) => x.querySelector(".cw-from-file")?.getAttribute("aria-label") ?? ""));
    assert.deepEqual(whose, ["", "from the file. This name was in a Word file. Nobody has checked that it is right."]);
    await page.evaluate(() => b.destroy());
  });

  await step("the host draws people, and initials are there for whom it doesn't", async () => {
    await page.evaluate(async () => {
      const dot = (fill) => `data:image/svg+xml,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 9 9"><rect width="9" height="9" fill="${fill}"/></svg>`)}`;
      window.asked = [];
      window.b = new WordCanvas({
        container: document.getElementById("b"),
        user: { id: "me", firstName: "Mia", lastName: "Berg" },
        knownUsers: [{ id: "el", firstName: "Eli", lastName: "" }, { id: "none", firstName: "🦊 Fox", lastName: "Team" }],
        avatar: (u, about) => {
          asked.push([u.id, about.size, about.fromFile]);
          if (u.id === "me") return dot("red");
          if (u.id === "gone") return "/no-such-picture.png";
          if (u.id === "html") return "<b>not markup</b>";
          if (u.id === "bad") throw new Error("the host's");
          if (u.id === "late") return Promise.resolve("/x.png");
          if (u.id !== "el") return undefined;
          return Object.assign(document.createElement("i"), { className: "mine" });
        },
      });
      window.h = await b.whenReady();
    });
    await page.locator("#b").getByLabel("Document editor").focus();
    await page.waitForFunction(() => h.getSelection());
    await page.keyboard.type("Hello");
    for (const k of ["Control+Home", "Shift+End", "Control+Alt+m"]) await page.keyboard.press(k);
    await page.waitForFunction(() => document.activeElement?.tagName === "TEXTAREA");
    await page.waitForFunction(() => document.querySelector("#b .cw-comment-bubble .cw-avatar img")?.naturalWidth > 0);
    await page.keyboard.type("@");
    const inMenu = await page.evaluate(() => [...document.querySelectorAll(".cw-mention-item")].map((x) => [x.querySelector(".cw-mention-av > .mine")?.getBoundingClientRect().width ?? x.querySelector(".cw-mention-av").textContent, x.lastChild.textContent]));
    assert.deepEqual(inMenu.filter(([, name]) => name !== "Mia Berg"), [[24, "Eli"], ["🦊T", "🦊 Fox Team"]]);
    await page.keyboard.press("Backspace");
    for (const k of [..."Why", "Control+Enter"]) await page.keyboard.press(k);
    await page.waitForFunction(() => h.getReview().threads.length === 1);
    await page.evaluate(() => {
      const [{ anchor, comments: [c] }] = h.getReview().threads;
      const people = [["el", "Eli", ""], ["gone", "Gus", "Orr"], ["html", "Hal", "Tim"], ["bad", "Bo", "Day"], ["late", "Lea", "Ito"], ["word:Ada King", "Ada", "King"]];
      __cw.editor.applyRemoteReviewOp({ type: "addThread", t: { id: "f", anchor, status: "open", comments: people.map(([id, firstName, lastName]) => ({ ...c, id: `f-${id}`, author: { id, firstName, lastName } })) } });
      document.querySelector("#b .cw-review-tab-comments").click();
    });
    const shown = () => page.evaluate(() => [...document.querySelectorAll("#b .cw-comment > .cw-avatar")].map((x) => (x.querySelector("img") ? "picture" : x.querySelector(".mine") ? "element" : x.textContent)));
    await page.waitForFunction(() => document.querySelectorAll("#b .cw-comment > .cw-avatar img").length === 1); // the others don't load
    assert.deepEqual(await shown(), ["picture", "element", "GO", "HT", "BD", "LI", "AK"]);
    assert.deepEqual(await page.evaluate(() => asked.findLast(([id]) => id.startsWith("word:"))), ["word:Ada King", 28, true]);
    assert.deepEqual(await page.evaluate(() => asked.findLast(([id]) => id === "el")), ["el", 28, false]);
    assert.equal(await page.evaluate(() => document.querySelectorAll("#b .cw-avatar b").length), 0);
    await page.evaluate(() => b.destroy());
  });

  await step("features that the host leaves out are offered nowhere, and the others everywhere", async () => {
    // All that is offered for making one of these, by where it is found. Whoever adds a way adds it here.
    const REMOVABLE = [
      "ribbon: Layout/Watermark (text or a picture behind the text of every page)",
      "ribbon: References/Number headings",
      "ribbon: References/group Captions",
      "ribbon: References/Insert caption — number a picture, table or equation",
      "ribbon: References/List of figures, tables or equations…",
      "ribbon: References/Cross-reference to a heading, figure, table, note or bookmark…",
      "ribbon: tab Mailings",
      "ribbon: Mailings/group Letters to",
      "ribbon: Mailings/Recipients — the list of people who get a letter",
      "ribbon: Mailings/group Write",
      "ribbon: Mailings/Insert field — a name, an address or anything else from your list",
      "ribbon: Mailings/Rule — words that depend on the recipient",
      "ribbon: Mailings/group Finish",
      "ribbon: Mailings/Preview — see the letter of each recipient",
      "ribbon: Mailings/Finish — make the letters as Word or PDF files",
      "ribbon: Review/group Compare",
      "ribbon: Review/Compare — see what is different in another version of this document",
      "palette: Watermark (text or a picture behind the text of every page)",
      "palette: Number headings",
      "palette: Insert caption — number a picture, table or equation",
      "palette: List of figures, tables or equations…",
      "palette: Cross-reference to a heading, figure, table, note or bookmark…",
      "palette: Recipients — the list of people who get a letter",
      "palette: Insert field — a name, an address or anything else from your list",
      "palette: Rule — words that depend on the recipient",
      "palette: Preview — see the letter of each recipient",
      "palette: Finish — make the letters as Word or PDF files",
      "palette: Compare — see what is different in another version of this document",
      "minimal bar: Caption…",
      "minimal bar: Cross-reference…",
      "insert menu: Caption…",
      "insert menu: List of figures…",
      "insert menu: Cross-reference…",
      "right click: Insert Caption…",
      "right click: Insert Cross-reference…",
      "right click: Number This Equation",
      "right click: Edit Field (REF)…",
      "right click: Edit Field (PAGEREF)…",
      "floating bar: Number this equation",
      "kinds of field: Cross-reference: the text",
      "kinds of field: Cross-reference: the page",
      "ribbon: References/Bibliography — insert the list of the sources that are cited, which keeps itself up to date",
      "ribbon: References/Citation style",
      "ribbon: References/Insert citation (Ctrl+Alt+C)",
      "ribbon: References/Sources — add, correct, import and export what you cite",
      "ribbon: References/group Citations & bibliography",
      "palette: Bibliography — insert the list of the sources that are cited, which keeps itself up to date",
      "palette: Insert citation (Ctrl+Alt+C)",
      "palette: Sources — add, correct, import and export what you cite",
      "minimal bar: Citation…",
      "insert menu: Bibliography",
      "insert menu: Citation…",
      "right click: Edit citation…",
      "right click: List all sources",
      "right click: Open source…",
      "right click: Sources…",
      "floating bar: Change the pages, add a source or leave out the author",
      "floating bar: Also list the sources that the text doesn't cite",
      "floating bar: Open the document's sources",
      "floating bar: Remove this citation",
      "floating bar: Remove this list",
      "floating bar: See and correct what is known of this source",
      "shortcuts: Citation",
    ];
    // The list above can't know of a new entry that forgot to say what it belongs to. Its words can.
    const NAMES = /caption|cross-ref|list of (fig|tab)|number (this|the) (eq|head)|number headings|citation|sources|bibliograph|mail|recipient|letters|compare|watermark/i;
    const FEATURES = ["captions", "citations", "watermark", "mailMerge", "compare"];
    const NONE = Object.fromEntries(FEATURES.map((f) => [f, false]));

    await page.evaluate(async (features) => {
      const host = document.getElementById("b");
      host.style.height = "1400px";
      window.used = [];
      window.b = new WordCanvas({ container: host, features, onFeatureUsed: (f) => used.push(f), view: { zoom: 1 } });
      const h = await b.whenReady();
      // One of everything that has a menu of its own, on one page.
      const doc = __cw.sampleDoc();
      const first = (fits) => doc.blocks.find(fits);
      const plain = first((x) => x.kind === "paragraph" && !x.style.list && !/Heading/.test(x.style.namedStyle ?? ""));
      const empty = { ...plain, id: "empty", runs: [{ ...plain.runs[0], text: "", style: { ...plain.runs[0].style, fieldId: undefined } }] };
      const field = first((x) => x.kind === "paragraph" && x.runs.some((r) => doc.fields?.[r.style.fieldId]?.spec?.type === "REF"));
      const cited = first((x) => x.kind === "paragraph" && x.runs.some((r) => doc.fields?.[r.style.fieldId]?.spec?.type === "CITATION"));
      const list = first((x) => x.customType === "wordcanvas:bibliography");
      const blocks = [empty, field, cited, list, ...["equation", "image", "shape", "table"].map((kind) => first((x) => x.kind === kind))];
      if (blocks.some((x) => !x)) throw new Error("the sample document has lost a kind of block");
      h.setDocument({ ...doc, section: { ...doc.section, header: undefined, footer: undefined }, blocks });
      await new Promise((r) => setTimeout(r, 500));
    }, NONE);

    /** Everything that is offered, as "where: what". */
    const offered = async () => {
      const found = await page.evaluate(async () => {
        const host = document.getElementById("b");
        const found = new Set();
        const soon = () => new Promise((r) => setTimeout(r, 20));
        const shown = (e) => getComputedStyle(e).display !== "none" && e.getClientRects().length > 0;
        const see = (where, what) => found.add(`${where}: ${what.trim()}`);
        const readMenu = (where) => {
          for (const row of document.querySelectorAll(".cw-menu [role=menuitem]")) {
            see(where, row.querySelector(".cw-menu-lbl").textContent);
            if (!row.hasAttribute("aria-haspopup")) continue;
            row.dispatchEvent(new MouseEvent("mouseenter"));
            for (const e of [...document.querySelectorAll(".cw-menu")].at(-1).querySelectorAll(".cw-menu-lbl")) see(where, e.textContent);
          }
        };
        const closeMenu = async () => { await soon(); window.dispatchEvent(new Event("blur")); };

        for (const tab of host.querySelectorAll("[data-ribbon-tab]")) {
          if (!shown(tab)) continue;
          see("ribbon", `tab ${tab.textContent}`);
          tab.click();
          for (const g of host.querySelectorAll(".rib-panel.active .rib-group")) if (shown(g)) see("ribbon", `${tab.textContent}/group ${g.querySelector(".rib-label").textContent}`);
          for (const e of host.querySelectorAll(".rib-panel.active [data-ribbon-item]")) if (shown(e)) see("ribbon", `${tab.textContent}/${e.title || e.dataset.ribbonItem}`);
        }
        host.querySelector("[data-ribbon-tab=home]").click();
        host.querySelector(".cw-minibar-insert").click();
        readMenu("minimal bar");
        await closeMenu();

        const area = host.querySelector(".cw-app");
        const box = area.getBoundingClientRect();
        for (let y = box.top + 10; y < box.bottom - 10; y += 20) {
          for (let x = box.left + 60; x < box.right - 30; x += 90) {
            area.dispatchEvent(new MouseEvent("contextmenu", { clientX: x, clientY: y, bubbles: true, cancelable: true }));
            readMenu("right click");
            for (const e of document.querySelectorAll(".cw-ctxbar button")) if (shown(e)) see("floating bar", e.title || e.textContent);
          }
          await soon();
          for (const e of document.querySelectorAll(".cw-ctxbar button")) if (shown(e)) see("floating bar", e.title || e.textContent);
        }
        await closeMenu();
        __cw.editor.setSelection({ anchor: { blockId: "empty", offset: 0 }, focus: { blockId: "empty", offset: 0 } });
        return [...found];
      });
      const read = (where, selector) => page.evaluate(([w, s]) => [...document.querySelectorAll(s)].map((e) => `${w}: ${e.textContent.trim()}`), [where, selector]);
      const press = async (keys, where, selector) => {
        await focus("b");
        await page.keyboard.press(keys);
        await page.waitForSelector(selector);
        found.push(...(await read(where, selector)));
        await page.waitForTimeout(50); // a menu listens for keys a moment after it opens
        await page.keyboard.press("Escape");
        await page.waitForSelector(selector, { state: "detached" });
      };
      await press("/", "insert menu", ".cw-menu .cw-menu-lbl");
      await page.keyboard.press("Backspace"); // Escape leaves the "/"
      await press("Control+Shift+P", "palette", ".cw-palette-item .lbl");
      await press("Control+/", "shortcuts", ".cw-keys-row .lbl");
      await focus("b");
      await page.keyboard.press("Shift+F10");
      await page.locator(".cw-menu [role=menuitem]", { hasText: "Insert Field…" }).click();
      await page.locator(".cw-fc-modal").waitFor(); // it loads when it is first asked for
      found.push(...(await read("kinds of field", ".cw-fc-modal select:first-of-type option")));
      await page.keyboard.press("Escape");
      return [...new Set(found)];
    };

    const without = await offered();
    assert.deepEqual(without.filter((x) => NAMES.test(x) && !/lists of figures|: Remove citation$/.test(x)), [], "still offered with everything off");
    // What the arrows in the ribbon open, too.
    const dropped = await page.evaluate(async () => {
      const labels = [];
      for (const tab of document.querySelectorAll("#b [data-ribbon-tab]")) {
        if (getComputedStyle(tab).display === "none") continue;
        tab.click();
        for (const button of document.querySelectorAll("#b .rib-panel.active button:has(.caret)")) {
          if (!button.getClientRects().length || button.disabled) continue;
          button.click();
          await new Promise((r) => setTimeout(r, 20));
          labels.push(...[...document.querySelectorAll(".cw-pop button, .cw-menu-lbl")].map((e) => e.title || e.textContent));
          document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
          window.dispatchEvent(new Event("blur"));
        }
      }
      return labels;
    });
    assert(dropped.length > 50, "the drop-downs were not read");
    assert.deepEqual(dropped.filter((x) => NAMES.test(x)), []);
    await page.evaluate(() => b.setFeatures({}));
    const all = await offered();
    assert.deepEqual(REMOVABLE.filter((x) => !all.includes(x)), [], "not offered with everything on");
    assert.deepEqual(all.filter((x) => !without.includes(x)).sort(), [...REMOVABLE].sort(), "exactly these depend on the features");
    assert.deepEqual(without.filter((x) => !all.includes(x)), []);
    for (const where of ["ribbon", "palette", "minimal bar", "insert menu", "right click", "floating bar", "shortcuts", "kinds of field"]) {
      assert(without.some((x) => x.startsWith(`${where}: `)), `nothing was read from: ${where}`);
    }
    assert.deepEqual(await page.evaluate(() => used), [], "opening menus is not using");

    // The host hears of the first of each kind, and not of an undo.
    await focus("b");
    await page.keyboard.press("/");
    await page.locator(".cw-menu [role=menuitem]", { hasText: "List of figures…" }).click();
    await page.locator(".cw-ref-modal button.primary").click();
    assert.deepEqual(await page.evaluate(() => used), ["captions"]);
    await page.keyboard.press("Control+Z");
    await page.keyboard.press("Control+Y");
    await page.evaluate(() => __cw.editor.insertBibliography());
    assert.deepEqual(await page.evaluate(() => used), ["captions", "citations"]);
    await page.evaluate(async () => {
      const h = await b.whenReady();
      (await h.compareWith(h.getDocument())).close();
      (await h.compareWith(h.getDocument())).close();
    });
    assert.deepEqual(await page.evaluate(() => used), ["captions", "citations", "compare"]);
    // One that is there can be taken out without the feature, and that isn't using it.
    const watermark = page.locator("#b [data-ribbon-item][title^=Watermark]");
    const inMenu = () => page.locator(".cw-menu [role=menuitem]").allTextContents();
    await page.locator("#b [data-ribbon-tab=layout]").click();
    await watermark.click();
    await page.locator(".cw-menu [role=menuitem]", { hasText: "DRAFT" }).click();
    assert.deepEqual(await page.evaluate(() => used), ["captions", "citations", "compare", "watermark"]);
    await page.evaluate(() => b.setFeatures({ watermark: false }));
    await watermark.click();
    assert.deepEqual(await inMenu(), ["Remove watermark"]);
    await page.locator(".cw-menu [role=menuitem]", { hasText: "Remove watermark" }).click();
    await watermark.waitFor({ state: "hidden" });
    await page.evaluate(() => b.setFeatures({}));
    await watermark.waitFor();
    // While its tab is open, too.
    await page.locator("#b [data-ribbon-tab=mailings]").click();
    await page.evaluate(() => b.setFeatures({ mailMerge: false }));
    assert.equal(await page.locator("#b .rib-tab.active").textContent(), "Home");
    await page.evaluate(() => { b.destroy(); document.getElementById("b").style.height = ""; });
  });

  await step("the windows that are loaded later open from the object they belong to", async () => {
    await page.evaluate(async () => {
      const host = document.getElementById("b");
      host.style.height = "1400px";
      window.b = new WordCanvas({ container: host, view: { zoom: 1 } });
      const h = await b.whenReady();
      const doc = __cw.sampleDoc();
      const first = (fits) => doc.blocks.find(fits);
      const contents = first((x) => x.kind === "paragraph" && x.style.tocEntry && !x.style.tocEntry.tocId);
      const control = first((x) => x.kind === "paragraph" && x.runs.some((r) => r.style.sdtPath?.length));
      const shape = first((x) => x.kind === "shape");
      const blocks = [contents, control, shape];
      if (blocks.some((x) => !x)) throw new Error("the sample document has lost a kind of block");
      h.setDocument({ ...doc, section: { ...doc.section, header: undefined, footer: undefined }, blocks });
      await new Promise((r) => setTimeout(r, 500));
    });
    for (const name of ["Table of Contents options…", "Properties & Edit Content…", "Size & Position…"]) {
      const found = await page.evaluate(async (wanted) => {
        const area = document.querySelector("#b .cw-app");
        const box = area.getBoundingClientRect();
        for (let y = box.top + 10; y < box.bottom - 10; y += 8) {
          for (let x = box.left + 120; x < box.right - 30; x += 60) {
            area.dispatchEvent(new MouseEvent("contextmenu", { clientX: x, clientY: y, bubbles: true, cancelable: true }));
            if ([...document.querySelectorAll(".cw-menu-lbl")].some((e) => e.textContent === wanted)) return true;
          }
        }
        return false;
      }, name);
      assert(found, `no menu has "${name}"`);
      await page.locator(".cw-menu [role=menuitem]", { hasText: name }).click();
      const dialog = page.getByRole("dialog");
      await dialog.waitFor();
      await dialog.getByRole("button", { name: "Close", exact: true }).first().click();
      await dialog.waitFor({ state: "detached" });
    }
    await page.evaluate(() => b.destroy());
  });

  await step("the version history offers to compare only if the host wants that", async () => {
    // A server that has one document with one version.
    const online = await browser.newPage();
    askOften(online);
    online.on("pageerror", (e) => errors.push(String(e)));
    await online.goto(origin);
    await online.waitForFunction(() => window.loaded);
    const doc = await online.evaluate(async () => {
      const w = new WordCanvas({ container: document.getElementById("a") });
      const d = (await w.whenReady()).getDocument();
      w.destroy();
      return d;
    });
    await online.route(`${origin}/api/**`, (route) => {
      const path = new URL(route.request().url()).pathname;
      const json = path.endsWith("/document") ? { doc, version: 0, role: "write" }
        : path.endsWith("/versions") ? { versions: [{ version: 0, name: "First draft", firstName: "Ada", lastName: "Byron", createdAt: Date.now() }] }
        : path.endsWith("/review") ? { layer: { suggestions: [], threads: [] }, version: 0 }
        : { changes: [], activity: [] };
      return route.fulfill({ json });
    });
    await online.routeWebSocket(/\/api\/ws/, (ws) => ws.onMessage((m) => {
      if (JSON.parse(m).type === "hello") ws.send(JSON.stringify({ type: "ready", protocol: 2, role: "write", head: 0 }));
    }));
    for (const compare of [true, false]) {
      await online.evaluate(async ([backendUrl, on]) => {
        window.v = new WordCanvas({ container: document.getElementById("a"), backendUrl, docId: "d1", manageUrl: false, view: { activity: true }, features: { compare: on } });
        await v.whenReady();
      }, [`${origin}/api`, compare]);
      const hint = online.getByText("Pick a version or an edit in the list");
      if (compare) {
        await online.locator(".rib-tab:visible", { hasText: /^Review$/ }).click();
        for (let i = 0; i < 2; i++) {
          await online.locator('.cw-toolbar [title^="Compare"]:visible').click();
          await online.getByText("With an earlier version…").click();
        }
        assert.equal(await hint.count(), 1);
      }
      await online.locator(".cw-versions-row").click();
      assert.equal(await hint.count(), 0, "what to do stays on the screen after it was done");
      await online.locator(".cw-ver-foot button", { hasText: "Restore this version" }).waitFor();
      assert.equal(await online.evaluate(() => v.showHistory()), true);
      assert.equal(await online.getByTitle("Save (Ctrl+S)").isVisible(), false, "the server saves by itself");
      assert.equal(await online.locator(".cw-ver-foot button", { hasText: "Compare with now" }).count(), compare ? 1 : 0);
      await online.evaluate(() => v.destroy());
    }
    await online.close();
  });

  await step("a comment can be shown from outside, wherever it is, and nobody is disturbed in typing", async () => {
    const online = await browser.newPage();
    askOften(online);
    online.on("pageerror", (e) => errors.push(String(e)));
    let [comments, opens, reviewAfter] = [true, true, 0];
    // Before the page is there, or it would go unnoticed.
    await online.routeWebSocket(/\/api\/ws/, (ws) => ws.onMessage((m) => {
      if (JSON.parse(m).type === "hello") ws.send(JSON.stringify({ type: "ready", protocol: 2, role: "write", head: 0, ...(comments ? {} : { comments: false }) }));
    }));
    await online.goto(origin);
    await online.waitForFunction(() => window.loaded);
    const p = (id, ...runs) => ({ kind: "paragraph", id, revision: 0, runs: runs.map((r) => ({ text: r.text ?? `Text of ${id}`, style: {}, ...r })), style: {} });
    const doc = await online.evaluate(async () => {
      const w = new WordCanvas({ container: document.getElementById("a") });
      const h = await w.whenReady();
      const { runs: [{ style }], style: pStyle } = h.getDocument().blocks.find((b) => b.kind === "paragraph" && b.runs.length);
      const { section, stylesheet } = h.getDocument();
      w.destroy();
      return { section: { pageWidthPx: section.pageWidthPx, pageHeightPx: section.pageHeightPx, marginPx: section.marginPx }, stylesheet, style, pStyle };
    });
    const { style, pStyle } = doc;
    const para = (id, extra = {}) => ({ ...p(id, {}), runs: [{ text: `Text of ${id}`, style: { ...style, ...extra } }], style: pStyle });
    const blocks = Array.from({ length: 200 }, (_, i) => para(`p${i}`, i === 100 ? { footnoteRef: "1" } : {}));
    blocks.splice(150, 0, { kind: "table", id: "t", revision: 0, columnWidthsPx: [200], rows: [{ id: "r", cells: [{ id: "c", blocks: [para("cell")] }] }] });
    const shared = { section: { ...doc.section, header: [para("head")] }, stylesheet: doc.stylesheet, blocks, footnotes: { 1: [para("note")] } };
    const who = { id: "ada", firstName: "Ada", lastName: "Byron" };
    const thread = (id, blockId, status = "open") => ({ id, status, anchor: { start: { blockId, offset: 0 }, end: { blockId, offset: 4 } }, comments: [{ id: `${id}1`, author: who, createdAt: 1, body: [{ text: `About ${id}`, style }] }] });
    const threads = [thread("near", "p1"), thread("far", "p190"), thread("done", "p120", "resolved"), thread("header", "head"), thread("note", "note"), thread("cell", "cell"), thread("gone", "nowhere")];
    await online.route(`${origin}/api/**`, async (route) => {
      const path = new URL(route.request().url()).pathname;
      if (path.endsWith("/document") && !opens) return route.fulfill({ status: 404, json: { error: "no such document" } });
      if (path.endsWith("/review")) await new Promise((r) => setTimeout(r, reviewAfter));
      return route.fulfill({ json: path.endsWith("/document") ? { doc: shared, version: 0, role: "write", ...(comments ? {} : { comments: false }) }
        : path.endsWith("/review") ? { layer: { suggestions: [], threads: comments ? threads : [] }, version: 0 }
        : { changes: [], activity: [] } });
    });
    const mount = () => online.evaluate((backendUrl) => {
      window.v?.destroy();
      window.v = new WordCanvas({ container: document.getElementById("a"), backendUrl, docId: "d1", manageUrl: false });
    }, `${origin}/api`);
    const show = (id) => online.evaluate((t) => v.showComment(t), id);
    const card = () => online.evaluate(() => [...document.querySelectorAll("#a .cw-review.open .cw-thread.shown .cw-comment-body")].map((x) => x.textContent).join());
    /** The pages from the top to the middle of what is seen. */
    const place = () => online.evaluate(() => { const a = document.querySelector("#a .cw-app"); return (a.scrollTop + a.clientHeight / 2) / a.scrollHeight; });

    reviewAfter = 700;
    await mount();
    assert.equal(await show("far"), true, "it doesn't wait for the document and its comments");
    assert.equal(await card(), "About far");
    assert((await place()) > 0.85, `the text far down isn't shown, but ${await place()}`);

    await online.locator("#a").getByLabel("Document editor").focus();
    await online.waitForFunction(async () => (await v.whenReady()).getSelection());
    await online.keyboard.press("Control+Home");
    const caret = () => online.evaluate(() => [v.getSelection(), document.activeElement.getAttribute("aria-label")]);
    const before = await caret();
    const seen = {};
    for (const { id } of threads.slice(1)) {
      assert.equal(await show(id), true, id);
      assert.equal(await card(), `About ${id}`);
      assert.deepEqual(await caret(), before, `${id} moved the caret or the keyboard`);
      seen[id] = await place();
    }
    assert(seen.header < 0.2 && seen.note > 0.4 && seen.note < seen.done && seen.done < seen.cell && seen.cell < seen.far && seen.gone === seen.cell, JSON.stringify(seen));
    await online.keyboard.type("Q");
    assert.match(await online.evaluate(async () => (await v.whenReady()).getDocument().blocks[0].runs[0].text), /^QText/, "typing didn't go on where it was");
    await online.locator("#a .cw-thread", { hasText: "About near" }).locator(".cw-thread-actions").getByText("Reply").click();
    await show("far");
    await online.keyboard.type("Mine");
    assert.equal(await online.evaluate(() => document.activeElement.value), "Mine", "the reply lost the keyboard");
    assert.equal(await show("nobody's"), false);

    // With the caret, for a host that has people go on typing there.
    const showWithCaret = (id) => online.evaluate(async (t) => {
      const shown = await v.showComment(t, { caret: true });
      await v.focus();
      return shown;
    }, id);
    for (const { id, anchor } of threads.slice(1, -1)) {
      assert.equal(await showWithCaret(id), true, id);
      assert.deepEqual((await caret())[0], { anchor: anchor.start, focus: anchor.start }, `the caret isn't at ${id}`);
      assert(Math.abs((await place()) - seen[id]) < 0.02, `${id}: scrolled to ${await place()} and not to ${seen[id]}`);
    }
    await showWithCaret("far");
    await online.keyboard.type("Z");
    assert.match(await online.evaluate(async () => (await v.whenReady()).getDocument().blocks.find((b) => b.id === "p190").runs[0].text), /^ZText/, "typing didn't go to the comment");
    const [there] = await caret();
    assert.equal(await showWithCaret("gone"), true);
    assert.deepEqual((await caret())[0], there, "the caret went away for a comment without a text");

    comments = false;
    await mount();
    assert.equal(await show("far"), false, "it shows a comment that isn't for this user");
    comments = true;
    opens = false;
    await mount();
    assert.equal(await show("far"), false, "a document that can't be opened");
    opens = true;
    reviewAfter = 60_000;
    await mount();
    assert.equal(await online.evaluate(async () => {
      const [early, late] = [v.showComment("far"), v.whenReady().then(() => v.showComment("far"))];
      await v.whenReady();
      setTimeout(() => v.destroy(), 300);
      return `${await early} ${await late} ${await v.showComment("far")}`;
    }), "false false false", "destroy() leaves somebody waiting");
    await mount();
    assert.equal(await online.evaluate(() => { const shown = v.showComment("far"); v.destroy(); return shown; }), false, "destroy() before the editor is there leaves somebody waiting");
    await online.close();
  });

  await step("somebody who can't change the text is offered nothing that would, and can copy what is around a picture", async () => {
    await page.evaluate(async () => {
      const doc = (await a.whenReady()).getDocument();
      const p = doc.blocks.find((x) => x.kind === "paragraph" && x.runs.length > 0);
      const canvas = Object.assign(document.createElement("canvas"), { width: 300, height: 200 });
      const para = (id, text) => ({ ...p, id, runs: [{ text, style: p.runs[0].style }] });
      const read = { ...doc, footnotes: {}, blocks: [para("one", "Before"), { id: "pic", kind: "image", src: canvas.toDataURL(), widthPx: 300, heightPx: 200, align: "left" }, para("two", "After")], bookmarks: { Here: { start: { blockId: "two", offset: 0 }, end: { blockId: "two", offset: 5 } } } };
      window.reader = new WordCanvas({ container: document.getElementById("b"), readonly: true, organizePages: true });
      await reader.whenReady();
      await reader.setDocument(read);
    });
    const b = page.locator("#b");
    const offered = async () => {
      const there = [await b.locator('.cw-nav-tab[title="Styles"]').isVisible()];
      await b.locator('.cw-nav-tab[title="Pages"]').click();
      there.push(await b.getByText("Reorder pages").isVisible());
      await b.locator('.cw-nav-tab[title="Marks"]').click();
      await b.getByText("Here", { exact: true }).waitFor();
      return [...there, await b.getByText("Add bookmark").isVisible(), await b.getByTitle("Rename bookmark").isVisible(), await b.getByTitle("Delete bookmark").isVisible()];
    };
    assert.deepEqual(await offered(), [false, false, false, false, false]);
    await b.locator('.cw-nav-tab[title="Pages"]').press("ArrowDown");
    await page.keyboard.press("ArrowDown");
    assert.equal(await page.evaluate(() => document.activeElement.title), "Marks", "the arrows stop at the tab that isn't shown");

    const picture = await page.evaluate(() => {
      const area = document.querySelector("#b .cw-app");
      const [at] = __cw.editor.getLayoutTree().pages[0].blocks.filter((x) => x.blockId === "pic");
      const sheet = area.querySelector("canvas").getBoundingClientRect();
      return { x: sheet.x + at.x + 100, y: sheet.y + at.y + 60 };
    });
    await b.getByLabel("Document editor").focus();
    await page.keyboard.press("Control+a");
    await page.mouse.click(picture.x, picture.y, { button: "right" });
    const copy = page.locator(".cw-menu [role=menuitem]", { hasText: "Copy" });
    assert.equal(await copy.getAttribute("aria-disabled"), null, "nothing can be copied");
    await page.keyboard.press("Escape");
    assert.equal(await page.evaluate(async () => (await reader.whenReady()).getSelection().focus.blockId), "two", "what was selected isn't any more");

    // The same for a writer who has gone over to viewing, and back.
    await page.evaluate(async () => {
      const doc = (await reader.whenReady()).getDocument();
      reader.destroy();
      window.writer = new WordCanvas({ container: document.getElementById("b"), organizePages: true });
      await writer.whenReady();
      await writer.setDocument(doc);
    });
    await b.locator('.cw-nav-tab[title="Styles"]').click();
    await page.evaluate(async () => (await writer.whenReady()).setMode("view"));
    assert.equal(await b.locator(".cw-nav-tab.active").getAttribute("title"), "Headings");
    assert.deepEqual(await offered(), [false, false, false, false, false]);
    await page.evaluate(async () => (await writer.whenReady()).setMode("edit"));
    assert.deepEqual(await offered(), [true, true, true, true, true]);
    await page.evaluate(() => writer.destroy());
  });

  await step("destroy before ready cancels the mount (React StrictMode)", async () => {
    await page.evaluate(async () => {
      const w = new WordCanvas({ container: document.getElementById("b") });
      w.destroy();
      await new Promise((r) => setTimeout(r, 1500));
    });
    assert.equal(await page.locator("#b > *").count(), 0, "an editor mounted after destroy()");
  });

  await step("survives an ordinary bundler, without growing", async () => {
    const app = join(project, "app");
    mkdirSync(app);
    writeFileSync(join(app, "index.html"), '<!doctype html><div id="c" style="position:relative;width:1200px;height:700px"></div><script type="module" src="./main.js"></script>');
    writeFileSync(join(app, "main.js"), 'import { WordCanvas } from "@forevka/wordcanvas";\nwindow.c = new WordCanvas({ container: document.getElementById("c") });');
    // With its defaults, as most embedders have it.
    await build({ root: app, base: "./", configFile: false, logLevel: "error" });
    const size = (dir) => readdirSync(dir, { recursive: true, withFileTypes: true }).filter((f) => f.name.endsWith(".js")).reduce((n, f) => n + statSync(join(f.parentPath, f.name)).size, 0);
    const [before, after] = [size(join(pkgDir, "dist-lib")), size(join(app, "dist"))];
    console.log(`     ${(after / 1e6).toFixed(1)} MB bundled, from ${(before / 1e6).toFixed(1)} MB in the package`);
    assert(after < before * 1.05, "the bundler copied something large; are the fonts constants again?");
    const bundled = await browser.newPage();
    await watch(bundled);
    const failed = [];
    bundled.on("pageerror", (e) => failed.push(String(e)));
    await bundled.goto(`${origin}/app/dist/index.html`);
    await bundled.waitForFunction(() => window.c);
    const magic = await bundled.evaluate(async () => {
      await c.whenReady();
      return String.fromCharCode(...new Uint8Array(await (await c.exportPdf()).slice(0, 4).arrayBuffer()));
    });
    assert.equal(magic, "%PDF");
    assert.deepEqual(failed, []);
    await bundled.close();
  });

  const reading = await browser.newPage({ viewport: { width: 1300, height: 800 } });
  await watch(reading);
  reading.on("pageerror", (e) => errors.push(String(e)));
  await reading.goto(origin);
  await reading.waitForFunction(() => window.loaded);
  await checkCaretInView(reading, step);
  await checkHeaders(reading, step);
  await checkPlaceholders(reading, step);
  await checkCaptions(reading, step);
  await checkEverything(reading, step);
  await checkArrows(reading, step);
  await reading.close();

  await step("nothing left the page's origin, and nothing threw", () => {
    assert.deepEqual(outside, []);
    assert.deepEqual(errors, []);
  });
  assert.equal(page.url(), `${origin}/`, "the editor changed the host's URL");
  console.log("Embed contract: OK");
} finally {
  await browser?.close();
  server?.close();
  rmSync(project, { recursive: true, force: true });
}
