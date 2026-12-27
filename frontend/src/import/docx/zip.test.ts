import { describe, expect, it } from "vitest";
import { strFromU8, zipSync } from "fflate";
import { openArchive } from "./zip";
import { ImportError } from "./types";
import { makeDocx } from "./fixture";

const errCode = (fn: () => unknown): string => {
  try {
    fn();
  } catch (e) {
    if (e instanceof ImportError) return e.code;
    throw e;
  }
  throw new Error("expected ImportError");
};

describe("openArchive", () => {
  it("reads parts from a real zip", () => {
    const archive = openArchive(makeDocx({ "word/document.xml": "<w:document/>" }));
    expect(archive.names()).toContain("word/document.xml");
    expect(archive.text("word/document.xml")).toBe("<w:document/>");
    expect(archive.text("nope.xml")).toBeUndefined();
  });

  it("decodes UTF-8 part text", () => {
    const archive = openArchive(makeDocx({ "a.xml": "<t>héllo — 你好</t>" }));
    expect(archive.text("a.xml")).toBe("<t>héllo — 你好</t>");
    expect(strFromU8(archive.part("a.xml")!)).toBe("<t>héllo — 你好</t>");
  });

  it("rejects non-zip bytes with NOT_ZIP", () => {
    expect(errCode(() => openArchive(new Uint8Array([1, 2, 3, 4, 5])))).toBe("NOT_ZIP");
  });

  it("detects password-protected (OLE) files as ENCRYPTED", () => {
    const ole = new Uint8Array(64);
    ole.set([0xd0, 0xcf, 0x11, 0xe0]);
    expect(errCode(() => openArchive(ole))).toBe("ENCRYPTED");
  });

  /** The same file with another number in every entry of its directory. */
  const claiming = (zip: Uint8Array, size: number): Uint8Array => {
    const out = zip.slice();
    const v = new DataView(out.buffer);
    for (let at = v.getUint32(out.length - 6, true); v.getUint32(at, true) === 0x02014b50; at += 46 + v.getUint16(at + 28, true) + v.getUint16(at + 30, true)) v.setUint32(at + 24, size, true);
    return out;
  };
  const text = new TextEncoder().encode("Some words, and some more. ".repeat(400));

  it("counts what comes out, whatever the file says", () => {
    const zip = zipSync({ a: text, b: text });
    for (const size of [0, 1000, text.length, 2 ** 31]) {
      const lying = claiming(zip, size);
      expect(openArchive(lying).part("a")).toEqual(text);
      const both = openArchive(lying, { unpacked: text.length * 2 });
      expect([both.part("a")!.length, both.part("b")!.length, both.part("a")!.length]).toEqual([text.length, text.length, text.length]);
      const one = openArchive(lying, { unpacked: text.length * 2 - 1 });
      expect(one.part("a")).toEqual(text);
      expect(errCode(() => one.part("b"))).toBe("TOO_LARGE");
    }
    expect(errCode(() => openArchive(zipSync({ a: [text, { level: 0 }] }), { unpacked: 1000 }).part("a"))).toBe("TOO_LARGE");
  });

  it("refuses a part or a number of parts that no document has", () => {
    const zeros = zipSync({ a: new Uint8Array(20_000_000) });
    expect(zeros.length).toBeLessThan(40_000);
    expect(errCode(() => openArchive(zeros, { unpacked: 10_000_000 }).part("a"))).toBe("TOO_LARGE");
    // One entry of the directory, again and again.
    const one = zipSync({ a: text });
    const [from, to] = [new DataView(one.buffer).getUint32(one.length - 6, true), one.length - 22];
    const many = (n: number): Uint8Array => Uint8Array.from(Buffer.concat([one.subarray(0, from), ...Array.from({ length: n }, () => one.subarray(from, to)), one.subarray(to)]));
    expect(openArchive(many(50_000)).part("a")).toEqual(text);
    expect(errCode(() => openArchive(many(50_001)))).toBe("TOO_LARGE");
  });

  it("reads a part when it is asked for, so a broken one harms no other", () => {
    const zip = zipSync({ a: text, b: text });
    zip.fill(0xff, 31, 40);
    const archive = openArchive(zip);
    expect(archive.part("b")).toEqual(text);
    expect(errCode(() => archive.part("a"))).toBe("NOT_ZIP");
    expect(errCode(() => openArchive(zip.subarray(0, 200)))).toBe("NOT_ZIP");
  });

  it("reads sizes in the larger form (zip64)", () => {
    // As written by programs that don't know the size beforehand.
    const zip = zipSync({ a: [text, { extra: { 1: new Uint8Array(16) } }] });
    const v = new DataView(zip.buffer);
    const at = v.getUint32(zip.length - 6, true);
    const packed = v.getUint32(at + 20, true);
    v.setUint32(at + 20, 0xffffffff, true);
    v.setUint32(at + 24, 0xffffffff, true);
    v.setUint32(at + 47 + 4, text.length, true);
    v.setUint32(at + 47 + 12, packed, true);
    expect(openArchive(zip).part("a")).toEqual(text);
  });

  it("refuses XML that would fill the memory when it is read", () => {
    const xml = "<w:p/>".repeat(100_000);
    const zip = makeDocx({ "word/document.xml": xml });
    expect(openArchive(zip, { heap: 100_000_000 }).text("word/document.xml")).toBe(xml);
    expect(errCode(() => openArchive(zip, { heap: 50_000_000 }).text("word/document.xml"))).toBe("TOO_LARGE");
    // Plain text of the same length is no problem.
    const prose = makeDocx({ "word/document.xml": `<w:p>${"word ".repeat(120_000)}</w:p>` });
    expect(openArchive(prose, { heap: 50_000_000 }).text("word/document.xml")).toHaveLength(600_011);
  });
});
