// `fetch` for URLs that strangers supply. It refuses to connect to private addresses,
// so nobody can use the server to reach what only the server can: a database, a cloud
// metadata service, a neighbour's admin page. The address is checked as the connection
// is made, which also covers redirects and names that change what they point at.
import { lookup, type LookupAddress } from "node:dns";
import { BlockList, isIP, type LookupFunction } from "node:net";
import { Agent, buildConnector, fetch as undiciFetch } from "undici";

// Everything IANA lists as not globally reachable.
const PRIVATE = new BlockList();
for (const [net, bits] of [
  ["0.0.0.0", 8], ["10.0.0.0", 8], ["100.64.0.0", 10], ["127.0.0.0", 8], ["169.254.0.0", 16], ["172.16.0.0", 12],
  ["192.0.0.0", 24], ["192.0.2.0", 24], ["192.88.99.0", 24], ["192.168.0.0", 16], ["198.18.0.0", 15],
  ["198.51.100.0", 24], ["203.0.113.0", 24], ["224.0.0.0", 4], ["240.0.0.0", 4],
] as const) PRIVATE.addSubnet(net, bits, "ipv4");
// Of IPv6 only 2000::/3 is public; these are the exceptions within it that embed an
// IPv4 address (6to4, Teredo) or are for documentation.
for (const [net, bits] of [["2001::", 23], ["2001:db8::", 32], ["2002::", 16], ["3fff::", 20]] as const) PRIVATE.addSubnet(net, bits, "ipv6");
const PUBLIC6 = new BlockList();
PUBLIC6.addSubnet("2000::", 3, "ipv6");

export function isPublicAddress(address: string): boolean {
  const mapped = /^::ffff:(\d+\.\d+\.\d+\.\d+)$/i.exec(address)?.[1];
  if (mapped) return isPublicAddress(mapped);
  // The same, as new URL() writes it: ::ffff:808:808.
  const hex = /^::ffff:([\da-f]{1,4}):([\da-f]{1,4})$/i.exec(address);
  if (hex) return isPublicAddress(hex.slice(1).flatMap((h) => [parseInt(h, 16) >> 8, parseInt(h, 16) & 255]).join("."));
  if (isIP(address) === 4) return !PRIVATE.check(address, "ipv4");
  return isIP(address) === 6 && PUBLIC6.check(address, "ipv6") && !PRIVATE.check(address, "ipv6");
}

const refuse = (host: string): Error => new Error(`${host} is not a public address`);

const publicLookup: LookupFunction = (hostname, options, callback) => {
  lookup(hostname, { ...options, all: true }, (err, found: LookupAddress[]) => {
    if (err) return callback(err, "", 0);
    const usable = found.filter((a) => isPublicAddress(a.address));
    if (usable.length === 0) return callback(refuse(hostname), "", 0);
    if (options.all) (callback as unknown as (e: null, a: LookupAddress[]) => void)(null, usable);
    else callback(null, usable[0]!.address, usable[0]!.family);
  });
};

const connect = buildConnector({ lookup: publicLookup, timeout: 10_000 });
const agent = new Agent({
  connect: (opts, callback) => {
    // A literal address is never looked up.
    const host = opts.hostname.replace(/^\[|\]$/g, "");
    if (isIP(host) && !isPublicAddress(host)) return callback(refuse(host), null);
    connect(opts, callback);
  },
});

export const publicFetch = (async (input, init) => {
  try {
    return await undiciFetch(input as string, { ...(init as object), dispatcher: agent });
  } catch (e) {
    // undici says "fetch failed" and keeps the reason in `cause`.
    throw e instanceof Error && e.cause instanceof Error ? e.cause : e;
  }
}) as typeof fetch;
