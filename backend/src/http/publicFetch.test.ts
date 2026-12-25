import { createServer, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { isPublicAddress, publicFetch } from "./publicFetch";

describe("isPublicAddress", () => {
  it.each([
    "127.0.0.1", "10.1.2.3", "172.16.0.1", "172.31.255.255", "192.168.1.1", "169.254.169.254", "100.64.0.1", "0.0.0.0",
    "224.0.0.1", "255.255.255.255", "::1", "::", "fe80::1", "fd00::1", "fc00::1", "ff02::1", "::ffff:127.0.0.1",
    "::ffff:7f00:1", "::ffff:a01:203", "64:ff9b::7f00:1", "2002:7f00:1::", "2001:db8::1", "not an address", "",
  ])("%s is not", (a) => expect(isPublicAddress(a)).toBe(false));
  it.each(["1.1.1.1", "172.32.0.1", "8.8.8.8", "::ffff:8.8.8.8", "::ffff:808:808", "2606:4700:4700::1111"])("%s is", (a) => expect(isPublicAddress(a)).toBe(true));
});

describe("publicFetch", () => {
  let server: Server;
  let port = 0;
  let hits = 0;
  beforeAll(async () => {
    server = createServer((_req, res) => {
      hits++;
      res.end("secret");
    });
    await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
    port = (server.address() as AddressInfo).port;
  });
  afterAll(() => server.close());

  // By address, by name, and in the spellings that URL parsing turns into an address.
  it.each(["127.0.0.1", "localhost", "[::1]", "[::ffff:127.0.0.1]", "2130706433", "0x7f.1", "127.1"])("never reaches %s", async (host) => {
    await expect(publicFetch(`http://${host}:${port}/`)).rejects.toThrow("not a public address");
    expect(hits).toBe(0);
  });
});
