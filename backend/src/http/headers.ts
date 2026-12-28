// Small header / value helpers shared across HTTP routes.
import type { UserInfo } from "@cw/shared";
import { cut } from "../export/plainText";

/** First value of a possibly-multi-valued header. */
export function headerStr(h: string | string[] | undefined): string | undefined {
  return Array.isArray(h) ? h[0] : h;
}

/** The bytes of a file that was sent. What was sent as JSON isn't one, and can claim to be of any length. */
export function fileIn(req: { body: unknown }): Buffer {
  if (req.body === undefined) return Buffer.alloc(0);
  if (!Buffer.isBuffer(req.body)) throw Object.assign(new Error("send the file itself, not JSON"), { statusCode: 415 });
  return req.body;
}

/** Parse the X-User header into a UserInfo (ignores malformed input). */
export function safeParseUser(raw: string): UserInfo | undefined {
  try {
    const u = JSON.parse(raw) as Partial<UserInfo>;
    if (u && typeof u.id === "string") {
      return { id: u.id, firstName: u.firstName ?? "", lastName: u.lastName ?? "" };
    }
  } catch {
    // ignore malformed header
  }
  return undefined;
}

/** A title or name as it is stored: one line, not too long. Postgres takes no NUL. */
export const cleanTitle = (title: string): string => cut(title.replace(/\p{Cc}+/gu, " ").trim(), 500);

/** Make a title safe for a file name (no quotes, paths or control characters). */
export function sanitizeFilename(name: string): string {
  const cleaned = name.replace(/[\x00-\x1f\x7f\uD800-\uDFFF"\\/:*?<>|]+/gu, "_").trim();
  // By character, so that an emoji is never cut in half.
  return cleaned.length > 0 ? [...cleaned].slice(0, 120).join("") : "document";
}

/** Content-Disposition for a download. A header holds only Latin letters, so the real name
 *  goes in `filename*` (RFC 6266), with a plain one for clients that don't read that. */
export function attachment(filename: string): string {
  const plain = filename.normalize("NFKD").replace(/\p{M}+/gu, "").replace(/[^\x20-\x7e]+|["\\%]/g, "_");
  const full = encodeURIComponent(filename).replace(/['()*]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
  return `attachment; filename="${plain}"; filename*=UTF-8''${full}`;
}

/** A file name from a request header: percent-encoded, or UTF-8 as curl sends it. */
export function filenameHeader(h: string | string[] | undefined): string | undefined {
  const raw = headerStr(h);
  if (raw === undefined) return undefined;
  try {
    if (raw.includes("%")) return decodeURIComponent(raw);
    return new TextDecoder("utf-8", { fatal: true }).decode(Buffer.from(raw, "latin1"));
  } catch {
    return raw; // a "%" that is part of the name, or Latin-1
  }
}
