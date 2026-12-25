// Bytes as text and back, without anything from the browser or Node: this also runs in a
// bare JavaScript engine.
const CHARS = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
const VALUES = new Map([...CHARS].map((c, i) => [c.charCodeAt(0), i]));

export function bytesToBase64(bytes: Uint8Array): string {
  const out: string[] = [];
  for (let i = 0; i < bytes.length; i += 3) {
    const n = (bytes[i]! << 16) | ((bytes[i + 1] ?? 0) << 8) | (bytes[i + 2] ?? 0);
    const left = bytes.length - i;
    out.push(CHARS[n >> 18]! + CHARS[(n >> 12) & 63]! + (left > 1 ? CHARS[(n >> 6) & 63]! : "=") + (left > 2 ? CHARS[n & 63]! : "="));
  }
  return out.join("");
}

/** Characters that don't belong are skipped. */
export function base64ToBytes(text: string): Uint8Array {
  const out = new Uint8Array(Math.floor((text.length * 3) / 4));
  let [bits, have, at] = [0, 0, 0];
  for (let i = 0; i < text.length; i++) {
    const v = VALUES.get(text.charCodeAt(i));
    if (v === undefined) continue;
    bits = ((bits << 6) | v) & 0xffffff;
    if ((have += 6) >= 8) out[at++] = (bits >> (have -= 8)) & 255;
  }
  return out.slice(0, at);
}
