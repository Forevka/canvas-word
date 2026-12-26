// How connections end: when the server stops, and for editors that are too old for it.
import { connect, type AddressInfo, type Socket } from "node:net";
import { PROTOCOL_VERSION, serializeDocument, WS_CLOSE, WS_MSG, type Document } from "@cw/shared";
import { afterEach, expect, it } from "vitest";
import { WebSocket } from "ws";
import { createApp, type AppOptions } from "./app";
import { MemoryChangeStore } from "./store/memoryStore";

const closing: Array<() => unknown> = [];
afterEach(async () => {
  for (const c of closing.splice(0)) await c();
});

const start = async (opts: AppOptions = {}) => {
  const store = new MemoryChangeStore();
  const { docId } = await store.createDocument(serializeDocument({
    section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
    blocks: [],
  } as Document));
  const { app } = await createApp(store, { authorize: () => ({ namespace: "default", role: "write", docId }), ...opts });
  closing.push(() => app.close());
  await app.listen({ port: 0, host: "127.0.0.1" });
  return { app, store, docId, port: (app.server.address() as AddressInfo).port };
};

it("a server stops although a connection was never used and a tab doesn't answer", async () => {
  const { app, docId, port } = await start({ authorize: null });
  const open = async (): Promise<Socket> => {
    const s = connect(port, "127.0.0.1");
    s.on("error", () => undefined);
    closing.push(() => s.destroy());
    await new Promise((done) => s.once("connect", done));
    return s;
  };
  await open();
  const asleep = await open();
  asleep.write(`GET /ws?doc=${docId} HTTP/1.1\r\nHost: x\r\nConnection: Upgrade\r\nUpgrade: websocket\r\nSec-WebSocket-Version: 13\r\nSec-WebSocket-Key: ${Buffer.alloc(16).toString("base64")}\r\n\r\n`);
  await new Promise((done) => asleep.once("data", done));
  const from = Date.now();
  await app.close();
  expect(Date.now() - from).toBeLessThan(8000);
}, 15_000);

it("a request that is running when the server stops is answered", async () => {
  const { app, store, docId, port } = await start({ authorize: null });
  const versions = store.listVersions.bind(store);
  store.listVersions = async (id) => {
    await new Promise((done) => setTimeout(done, 6500));
    return versions(id);
  };
  const answer = fetch(`http://127.0.0.1:${port}/docs/${docId}/versions`);
  await new Promise((done) => setTimeout(done, 200));
  const from = Date.now();
  await app.close();
  expect(Date.now() - from).toBeLessThan(8000);
  expect((await answer).status).toBe(200);
}, 15_000);

it("an editor older than minProtocol is told to reload, and others are let in", async () => {
  const says = async ({ port, docId }: { port: number; docId: string }, protocol?: number): Promise<number | string> => {
    const ws = new WebSocket(`ws://127.0.0.1:${port}/ws?doc=${docId}`);
    closing.push(() => ws.terminate());
    return new Promise((done) => {
      ws.on("open", () => ws.send(JSON.stringify({ type: WS_MSG.Hello, siteId: "s", ...(protocol ? { protocol } : {}) })));
      ws.on("close", (code) => done(code));
      ws.on("message", (m) => done((JSON.parse(String(m)) as { type: string }).type));
    });
  };
  const strict = await start({ minProtocol: PROTOCOL_VERSION });
  const usual = await start();
  expect([await says(strict), await says(strict, 1)]).toEqual([WS_CLOSE.UpgradeRequired, WS_CLOSE.UpgradeRequired]);
  expect([await says(strict, PROTOCOL_VERSION), await says(usual), await says(usual, 1)]).toEqual([WS_MSG.Ready, WS_MSG.Ready, WS_MSG.Ready]);
  await expect(createApp(new MemoryChangeStore(), { authorize: null, minProtocol: PROTOCOL_VERSION + 1 })).rejects.toThrow(/minProtocol/);
});
