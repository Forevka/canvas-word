// Proves the embed contract (docs/EMBEDDING.md) against the package as published:
// pack the npm tarball, install it into an empty project outside this workspace,
// and drive it in Chromium with every request except the page's own origin blocked.
//
//   npm run build:dist --workspace @forevka/wordcanvas && npm run check:embed
//
// CHROMIUM_PATH selects a browser binary; otherwise Playwright's own is used.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { cpSync, createReadStream, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { dirname, extname, join, normalize } from "node:path";
import { fileURLToPath } from "node:url";
import { gzipSync } from "node:zlib";
import { strToU8, zipSync } from "fflate";
import { build } from "vite-latest";

const here = dirname(fileURLToPath(import.meta.url));
const frontend = join(here, "../../frontend");
const { chromium } = createRequire(join(frontend, "package.json"))("playwright");
// Under `npm run` this names npm's own script. Running that directly needs no shell,
// which on Windows would split a path containing spaces.
const npmCli = process.env.npm_execpath;
if (!npmCli) throw new Error("start this with: npm run check:embed");
const npm = (args, cwd) => execFileSync(process.execPath, [npmCli, ...args], { cwd, encoding: "utf8" });

const project = mkdtempSync(join(tmpdir(), "wordcanvas-embed-"));
let server;
let browser;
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
    assert.equal(fonts.length, 28, "one module per font");
    const editor = js.find((f) => f.startsWith("editorApp-"));
    const workers = readdirSync(join(dist, "assets")).filter((f) => f.startsWith("worker-"));
    assert.equal(workers.length, 2, "each worker is a single file, because bundlers don't split workers by default");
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

  await step("typing edits the document", async () => {
    await setText("a", "Start.");
    await clickInto("a");
    await page.keyboard.press("Control+End");
    await page.keyboard.type(" typed");
    assert.match(await text("a"), /typed/);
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

  await step("a document reviewed in Word opens with its changes and comments, and is saved with them", async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const by = 'w:id="1" w:author="Ada Lovelace" w:date="2026-03-01T10:00:00Z"';
    const reviewed = zipSync(Object.fromEntries(Object.entries({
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
  });

  await step("two editors on one page stay independent", async () => {
    await page.evaluate(async () => {
      window.b = new WordCanvas({ container: document.getElementById("b") });
      await b.whenReady();
    });
    await setText("b", "Second.");
    const palettes = page.locator(".cw-palette");
    await clickInto("a");
    await page.keyboard.press("Control+k");
    await page.waitForTimeout(50);
    assert.equal(await palettes.count(), 1, "one shortcut must open one palette, not one per editor");
    await page.keyboard.press("Escape");
    assert.equal(await palettes.count(), 0);
    await clickInto("b");
    await page.keyboard.press("Control+/");
    const sheet = page.locator(".cw-keys-modal");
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
