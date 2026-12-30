// Proves that @forevka/wordcanvas-server works as published: pack it and the editor,
// install both in an empty project, then run the example in backend/README.md as it is
// printed there, and use it over HTTP and WebSocket.
//
//   npm run build:dist -w @forevka/wordcanvas && npm run build -w @forevka/wordcanvas-server && npm run check:server
//
// Needs Postgres (DATABASE_URL) and the npm registry. With EDITOR_FROM_NPM=1 the editor is the
// published one, as for somebody who installs the server.
import assert from "node:assert/strict";
import { execFileSync, spawn } from "node:child_process";
import { randomUUID } from "node:crypto";
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

const root = join(dirname(fileURLToPath(import.meta.url)), "../..");
const npmCli = process.env.npm_execpath;
if (!npmCli) throw new Error("start this with: npm run check:server");
const run = (cwd, ...args) => execFileSync(process.execPath, args, { cwd, encoding: "utf8", stdio: ["ignore", "pipe", "inherit"] });
const editorFromNpm = process.env.EDITOR_FROM_NPM === "1";
const adminUrl = process.env.DATABASE_URL ?? "postgres://postgres:postgres@127.0.0.1:5544/canvasword";

const project = mkdtempSync(join(tmpdir(), "wordcanvas-server-"));
const database = `cw_check_${randomUUID().replaceAll("-", "")}`;
const port = 20_000 + Math.floor(Math.random() * 20_000);
const base = `http://127.0.0.1:${port}`;
let server;
const step = async (name, fn) => {
  const t = Date.now();
  await fn();
  console.log(`ok   ${name} (${Date.now() - t} ms)`);
};
/** Runs a statement with the package's own Postgres driver. */
const sql = (statement) =>
  execFileSync(process.execPath, ["--input-type=module", "-e",
    `import { createPool } from "@forevka/wordcanvas-server"; const p = createPool(${JSON.stringify(adminUrl)}); await p.query(${JSON.stringify(statement)}); await p.end();`,
  ], { cwd: project });

try {
  await step("installs in an empty project", () => {
    const pack = (dir) => JSON.parse(run(join(root, dir), npmCli, "pack", "--json", "--ignore-scripts", "--pack-destination", project))[0];
    const srv = pack("backend");
    const packed = [srv, ...(editorFromNpm ? [] : [pack("frontend")])].map((p) => `./${p.filename}`);
    const files = srv.files.map((f) => f.path);
    assert(files.includes("dist/index.d.ts") && files.includes("dist/cli.js") && files.includes("README.md") && files.includes("THIRD_PARTY_NOTICES.txt"));
    const migrations = readdirSync(join(root, "backend/sql/migrations"));
    assert.deepEqual(files.filter((f) => f.startsWith("sql/")).sort(), migrations.map((f) => `sql/migrations/${f}`).sort());
    assert(!files.some((f) => f.startsWith("src/") || f.includes(".test.")), "sources in the package");
    writeFileSync(join(project, "package.json"), JSON.stringify({ name: "server-check", private: true, type: "module" }));
    run(project, npmCli, "install", ...packed, "--ignore-scripts", "--no-audit", "--no-fund", editorFromNpm ? "--prefer-online" : "--prefer-offline");
  });

  const readme = readFileSync(join(root, "backend/README.md"), "utf8").replaceAll("\r\n", "\n");
  const example = /```js\n([\s\S]+?)```/.exec(readme)[1];
  writeFileSync(join(project, "server.js"), example);

  await step("its types stand on their own, and fit the example", () => {
    assert(!readFileSync(join(project, "node_modules/@forevka/wordcanvas-server/dist/index.d.ts"), "utf8").includes("@cw/"));
    const tsconfig = {
      compilerOptions: { strict: true, module: "nodenext", target: "es2022", noEmit: true, allowJs: true, checkJs: true, skipLibCheck: false, types: ["node"], typeRoots: [join(root, "node_modules/@types")] },
      files: ["server.js"],
    };
    writeFileSync(join(project, "tsconfig.json"), JSON.stringify(tsconfig));
    try {
      run(project, join(root, "node_modules/typescript/bin/tsc"), "-p", ".");
    } catch (e) {
      throw new Error(`typecheck failed:\n${e.stdout}`);
    }
  });

  await step("the example is under 30 lines and starts", async () => {
    assert(example.trim().split("\n").length < 30, "the example has grown");
    sql(`CREATE DATABASE ${database}`);
    const url = new URL(adminUrl);
    url.pathname = `/${database}`;
    server = spawn(process.execPath, ["server.js"], {
      cwd: project, stdio: ["ignore", "ignore", "inherit"],
      env: { PATH: process.env.PATH, NODE_ENV: "production", DATABASE_URL: url.href, LINK_SECRET: "l".repeat(32), PORT: String(port) },
    });
    let exited = false;
    server.on("exit", () => (exited = true));
    for (;;) {
      if (exited) throw new Error("the server stopped");
      if (await fetch(`${base}/openapi.json`).then((r) => r.ok, () => false)) break;
      await new Promise((r) => setTimeout(r, 100));
    }
  });

  const docId = randomUUID();
  await step("creates, edits and exports a document for a known session only", async () => {
    const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
    const doc = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text: "world", style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } }],
    };
    const call = (path, token, body) =>
      fetch(base + path, { method: body ? "POST" : "GET", headers: { authorization: `Bearer ${token}`, "content-type": "application/json" }, body: body && JSON.stringify(body) });
    const create = { docId, snapshot: { version: 1, doc } };
    assert.equal((await call("/docs", "someone-else", create)).status, 401);
    assert.equal((await call("/docs", "session-of-ada", create)).status, 201);

    const ws = new WebSocket(`${base.replace("http", "ws")}/ws?doc=${docId}`);
    await new Promise((resolve, reject) => {
      ws.onclose = (e) => reject(new Error(`closed ${e.code} ${e.reason}`));
      ws.onopen = () => {
        ws.send(JSON.stringify({ type: "hello", protocol: 1, siteId: "s", token: "session-of-ada" }));
        ws.send(JSON.stringify({ type: "submit", change: { id: "c", docId, baseVersion: 0, siteId: "s", origin: "typing", ts: 0, ops: [{ type: "insertText", at: { blockId: "p", offset: 0 }, text: "hello " }] } }));
      };
      ws.onmessage = (e) => JSON.parse(e.data).type === "change" && resolve();
    });
    ws.onclose = null;
    ws.close();
    const now = await (await call(`/docs/${docId}/document`, "session-of-ada")).json();
    assert.equal(now.doc.blocks[0].runs.map((r) => r.text).join(""), "hello world");
    for (const [path, magic] of [["export.docx", "PK"], ["export.pdf", "%PDF"], ["pages/1/image", "\x89PNG"]]) {
      const res = await call(`/docs/${docId}/${path}`, "session-of-ada");
      assert.equal(res.status, 200, path);
      assert(Buffer.from(await res.arrayBuffer()).toString("latin1").startsWith(magic), path);
    }
  });

  await step("puts a changed Word file in its place, with an API key", async () => {
    const url = new URL(adminUrl);
    url.pathname = `/${database}`;
    const key = execFileSync(process.execPath, ["--input-type=module", "-e",
      `import { createPool, newApiToken, PgChangeStore } from "@forevka/wordcanvas-server"; const p = createPool(${JSON.stringify(url.href)}); const { token, tokenHash, prefix } = newApiToken(); await new PgChangeStore(p).scoped("my-app").createApiToken({ name: "check", tokenHash, prefix }); await p.end(); console.log(token);`,
    ], { cwd: project, encoding: "utf8" }).trim();
    const headers = { "x-api-key": key, "content-type": "application/octet-stream" };
    const exported = await fetch(`${base}/docs/${docId}/export.docx?tracked=keep`, { headers });
    assert.equal(exported.status, 200);
    const file = unzipSync(new Uint8Array(await exported.arrayBuffer()));
    const xml = strFromU8(file["word/document.xml"]);
    assert(xml.includes("world"));
    const body = zipSync({ ...file, "word/document.xml": strToU8(xml.replace("world", "Word")) });
    const replaced = await fetch(`${base}/docs/${docId}/replace?ifTag=${exported.headers.get("x-document-tag")}`, { method: "POST", headers, body });
    const said = await replaced.json();
    assert.equal(replaced.status, 200, JSON.stringify(said));
    assert.equal(said.changed, true);
    const now = await (await fetch(`${base}/docs/${docId}/document`, { headers })).json();
    assert.deepEqual(now.doc.blocks.map((b) => [b.id, b.runs.map((r) => r.text).join("")]), [["p", "hello Word"]]);
  });

  await step("the command line starts too, and refuses to guess who may do what", async () => {
    const bin = join(project, "node_modules/@forevka/wordcanvas-server/dist/cli.js");
    const url = new URL(adminUrl);
    url.pathname = `/${database}`;
    const env = { PATH: process.env.PATH, DATABASE_URL: url.href, NODE_ENV: "production", ADMIN_PASSWORD: "p", ADMIN_TOKEN_SECRET: "s", BACKEND_PORT: String(port + 1) };
    assert.match(execFileSync(process.execPath, [bin, "migrate"], { env, encoding: "utf8" }), /up to date/);
    const refused = spawn(process.execPath, [bin], { env, stdio: ["ignore", "ignore", "pipe"] });
    let said = "";
    refused.stderr.on("data", (d) => (said += d));
    assert.equal(await new Promise((r) => refused.on("exit", r)), 1);
    assert.match(said, /AUTH_MODE must be set/);
  });
  console.log("Server package: OK");
} finally {
  if (server && server.exitCode === null) {
    server.kill("SIGKILL");
    await new Promise((r) => server.on("exit", r));
  }
  try {
    sql(`DROP DATABASE IF EXISTS ${database}`);
  } catch {
    // never installed
  }
  rmSync(project, { recursive: true, force: true });
}
