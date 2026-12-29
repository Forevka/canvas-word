// A server, or the host's token endpoint, that takes a request and never answers.
import { createServer, type Server, type ServerResponse } from "node:http";
import type { AddressInfo } from "node:net";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { Backend } from "./backend";
import { loadCollabDocument } from "./collab";

let server: Server;
let url = "";
let answer: (res: ServerResponse) => void;
beforeEach(async () => {
  server = createServer((_, res) => answer(res));
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  url = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
});
afterEach(() => {
  server.closeAllConnections();
  server.close();
});
const limits = { answer: 100, document: 250 };
const wait = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

describe("no answer", () => {
  it("counts as a lost connection, for a document after longer", async () => {
    answer = () => {};
    const b = new Backend(url, undefined, limits);
    await expect(b.request("d", "/x")).rejects.toThrow("the server does not answer");
    const start = Date.now();
    await expect(loadCollabDocument(b, "d")).rejects.toThrow("the server does not answer");
    expect(Date.now() - start).toBeGreaterThan(200);
  });

  it("also when it stops in the middle", async () => {
    answer = (res) => res.writeHead(200, { "content-type": "application/json" }).write('{"doc":');
    await expect(loadCollabDocument(new Backend(url, undefined, limits), "d")).rejects.toThrow("the server does not answer");
  });

  it("is not what a slow line gives, however long it takes in all", async () => {
    const doc = { section: {}, blocks: [] };
    const document = 600; // ten times the pause between two pieces
    answer = (res) => void (async () => {
      res.writeHead(200, { "content-type": "application/json" });
      for (const c of JSON.stringify({ doc, version: 3 }).match(/.{1,3}/g)!) {
        res.write(c);
        await wait(60);
      }
      res.end();
    })();
    const start = Date.now();
    expect(await loadCollabDocument(new Backend(url, undefined, { ...limits, document }), "d")).toMatchObject({ doc, version: 3 });
    expect(Date.now() - start).toBeGreaterThan(document);
  });

  it("from a server that isn't there is told in plain words, and so is one that only fails", async () => {
    answer = (res) => res.writeHead(502, { "content-type": "text/html" }).end("<h1>Bad Gateway</h1>");
    await expect(new Backend(url, undefined, limits).request("d", "/x")).rejects.toThrow("the server has a problem (502)");
    answer = (res) => res.destroy();
    await expect(new Backend(url, undefined, limits).request("d", "/x")).rejects.toThrow("the server can't be reached");
  });

  it("of getAuthToken fails, and the next request asks for a token anew", async () => {
    answer = (res) => res.end("{}");
    let asked = 0;
    const b = new Backend(url, () => (++asked === 1 ? new Promise<string>(() => {}) : "t"), limits);
    await expect(b.request("d", "/x")).rejects.toThrow("getAuthToken does not answer");
    expect((await b.request("d", "/x")).status).toBe(200);
    expect(asked).toBe(2);
  });
});

describe("how long a token still lasts", () => {
  const jwt = (claims: object): string => ["{}", JSON.stringify(claims), "x"].map((x) => Buffer.from(x).toString("base64url")).join(".");
  const left = async (token: string): Promise<number | undefined> => {
    const b = new Backend(url, () => token);
    await b.token("d");
    return b.tokenLeft("d");
  };

  it("is counted from when it came, whatever the clock says", async () => {
    const b = new Backend(url, () => jwt({ iat: 1000, exp: 1300, name: "Zo\u00eb \u{1F600}" }));
    expect(b.tokenLeft("d")).toBeUndefined();
    await b.token("d");
    await wait(50);
    await b.token("d"); // the same one
    expect(b.tokenLeft("d")).toBeLessThan(299_970);
    expect(b.tokenLeft("d")).toBeGreaterThan(299_000);
    expect(b.tokenLeft("other")).toBeUndefined();
  });

  it("isn't known of one that doesn't say when it began, or isn't one of these", async () => {
    for (const token of [jwt({ exp: 1300 }), jwt({ iat: "1", exp: 1300 }), jwt({ iat: 1300, exp: 1300 }), "opaque", "a.b.c", ""]) expect(await left(token)).toBeUndefined();
  });
});
