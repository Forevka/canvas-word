// A host application in miniature: it knows its users and who may do what, and signs
// a token for each document they open. No dependencies; see docs/AUTH.md for other
// languages.
//
//   AUTH_SECRET=<same as the collaboration server> node server.mjs
import { createHmac } from "node:crypto";
import { createReadStream, readFileSync, statSync } from "node:fs";
import { createServer } from "node:http";
import { dirname, extname, join, normalize } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const lib = join(here, "../../frontend/dist-lib");

const USERS = {
  ada: { id: "ada", name: "Ada Lovelace" },
  cy: { id: "cy", name: "Cy Twombly" },
  bob: { id: "bob", name: "Bob Ross" },
  vi: { id: "vi", name: "Vi Hart" },
  eve: { id: "eve", name: "Eve" },
};

/** A standard JWT: header.payload.signature, HMAC-SHA256. */
export function signToken(secret, claims) {
  const enc = (v) => Buffer.from(JSON.stringify(v)).toString("base64url");
  const data = `${enc({ alg: "HS256", typ: "JWT" })}.${enc(claims)}`;
  return `${data}.${createHmac("sha256", secret).update(data).digest("base64url")}`;
}

/** @param documents docId → role per user. A real app has a database here. */
export function createHost({ secret, backendUrl, tokenSeconds = 300, documents = new Map() }) {

  /** What this user may do with this document, by our own rules. */
  const roleOf = (user, docId, create) => {
    // Someone is sharing a new document: they own it, and we decide who else gets in.
    if (create && !documents.has(docId)) documents.set(docId, { cy: "write", bob: "comment", vi: "read", [user.id]: "write" });
    return documents.get(docId)?.[user.id] ?? null;
  };

  return createServer((req, res) => {
    const url = new URL(req.url, "http://host");
    // Stand-in for a session cookie: this demo trusts ?as=<user>. Yours must not.
    const user = USERS[url.searchParams.get("as")];

    if (url.pathname === "/api/doc-token") {
      if (!user) return res.writeHead(401).end("sign in first");
      const docId = url.searchParams.get("doc");
      const role = roleOf(user, docId, url.searchParams.get("create") === "1");
      if (!role) return res.writeHead(403).end("not your document");
      const exp = Math.floor(Date.now() / 1000) + tokenSeconds;
      return res.end(signToken(secret, { sub: user.id, name: user.name, doc: docId, role, exp }));
    }
    if (url.pathname === "/") {
      return res.writeHead(200, { "content-type": "text/html" }).end(readFileSync(join(here, "index.html"), "utf8").replace("%BACKEND_URL%", backendUrl));
    }
    const file = join(lib, normalize(url.pathname.replace(/^\/wordcanvas\//, "")));
    if (!file.startsWith(lib) || !statSync(file, { throwIfNoEntry: false })?.isFile()) return res.writeHead(404).end();
    res.writeHead(200, { "content-type": extname(file) === ".js" ? "text/javascript" : "application/octet-stream" });
    createReadStream(file).on("error", () => res.destroy()).pipe(res);
  });
}

if (import.meta.url === pathToFileURL(process.argv[1]).href) {
  const secret = process.env.AUTH_SECRET;
  if (!secret) throw new Error("set AUTH_SECRET to the collaboration server's");
  const port = Number(process.env.PORT ?? 5180);
  createHost({ secret, backendUrl: process.env.BACKEND_URL ?? "http://localhost:8787" }).listen(port, () => {
    for (const u of Object.keys(USERS)) console.log(`${USERS[u].name.padEnd(14)} http://localhost:${port}/?as=${u}`);
  });
}
