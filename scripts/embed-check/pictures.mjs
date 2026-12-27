// Pictures in a PDF, made by the worker as it is published: its zlib isn't Node's, and what
// a browser shows and a PDF can't have is converted on the page.
import assert from "node:assert/strict";
import { crc32, deflateSync, inflateSync } from "node:zlib";

const be = (n) => [n >>> 24, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const chunk = (type, data) => {
  const body = [...Buffer.from(type), ...data];
  return [...be(data.length), ...body, ...be(crc32(Uint8Array.from(body)))];
};
const PASSES = [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]];
const HEIGHT = 20;
/** A PNG as a data: address. `pixel` gives the samples of one. */
const png = (width, bits, colour, pixel, { interlaced = false, more = [] } = {}) => {
  const rows = [];
  for (const [x0, y0, dx, dy] of interlaced ? PASSES : [[0, 0, 1, 1]]) {
    for (let y = y0; y < HEIGHT; y += dy) {
      let line = "";
      for (let x = x0; x < width; x += dx) for (const s of pixel(x, y)) line += s.toString(2).padStart(bits, "0");
      rows.push(0, ...line.match(/.{1,8}/g).map((b) => parseInt(b.padEnd(8, "0"), 2)));
    }
  }
  const file = [0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10, ...chunk("IHDR", [...be(width), ...be(HEIGHT), bits, colour, 0, 0, interlaced ? 1 : 0]), ...more.flatMap(([t, d]) => chunk(t, d)), ...chunk("IDAT", [...deflateSync(Uint8Array.from(rows))]), ...chunk("IEND", [])];
  return `data:image/png;base64,${Buffer.from(file).toString("base64")}`;
};
const logo = (x, y) => [(x * 8) % 256, (y * 12) % 256, 90, [0, 128, 255][(x + y) % 3]];

/** By width, so that each is found again in the PDF. */
const PICTURES = {
  31: png(31, 8, 6, logo),
  32: png(32, 16, 6, (x, y) => logo(x, y).map((v) => v * 257)),
  33: png(33, 4, 3, (x, y) => [(x + y) % 4], { more: [["PLTE", [200, 30, 40, 20, 90, 160, 5, 6, 7, 250, 250, 0]], ["tRNS", [0, 255, 128]]] }),
  34: png(34, 8, 2, (x) => (x % 2 ? [10, 20, 30] : [200, x, 9]), { more: [["tRNS", [0, 10, 0, 20, 0, 30]]] }),
  35: png(35, 8, 6, logo, { interlaced: true }),
  9: "data:image/gif;base64,R0lGODlhCQAFAIEAAMgeKBRaoAAAAAAAACH5BAEAAAIALAAAAAAJAAUAAAgbAAEEECCQ4EAAAgIgVJgQgMOHEA9KJNiwYoCAADs=",
};
const WEBP = 36;
const PHOTO = 37;

/** The pictures in a PDF: the bytes of each, and of what says how much of it is to be seen. */
const picturesIn = (pdf) => {
  const text = pdf.toString("latin1");
  const all = new Map();
  for (const m of text.matchAll(/(\d+) 0 obj\n<<([^>]*)>>\nstream\n/g)) {
    const value = (key) => new RegExp(`/${key} /?(\\w+)`).exec(m[2])?.[1];
    if (value("Subtype") !== "Image") continue;
    const start = m.index + m[0].length;
    all.set(m[1], { width: Number(value("Width")), colours: value("ColorSpace"), filter: value("Filter"), mask: value("SMask"), data: pdf.subarray(start, start + Number(value("Length"))) });
  }
  const masks = new Set([...all.values()].map((p) => p.mask));
  return [...all].filter(([id]) => !masks.has(id)).map(([, p]) => ({ ...p, alpha: p.mask && inflateSync(all.get(p.mask).data) }));
};

export async function checkPictures(page) {
  const seen = await page.evaluate(async ([pictures, WEBP, PHOTO]) => {
    window.files = [];
    window.b = new WordCanvas({ container: document.getElementById("b"), onSave: (f) => void files.push(f) });
    const { width, height } = { width: WEBP, height: 20 };
    const canvas = Object.assign(document.createElement("canvas"), { width, height });
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#1f4e5a";
    ctx.fillRect(4, 4, 20, 12);
    pictures[WEBP] = canvas.toDataURL("image/webp");
    canvas.width = PHOTO;
    ctx.fillStyle = "#c0392b";
    ctx.fillRect(0, 0, PHOTO, height);
    pictures[PHOTO] = canvas.toDataURL("image/webp", 0.8);

    const doc = (await b.whenReady()).getDocument();
    let n = 0;
    const picture = (src) => ({ kind: "image", id: `picture-${n++}`, revision: 0, src, widthPx: 60, heightPx: 40, align: "left" });
    const logo = pictures[31];
    await b.setDocument({
      ...doc,
      section: { ...doc.section, header: [picture(logo)] },
      watermark: { kind: "picture", src: logo, widthPx: 200, heightPx: 120 },
      blocks: [...Object.values(pictures).map(picture), { kind: "table", id: "pictures", revision: 0, rows: [{ cells: [{ id: "cell", blocks: [picture(logo)] }] }] }, ...doc.blocks],
    });
    // As the browser itself reads them.
    const pixels = {};
    for (const [key, src] of Object.entries(pictures)) {
      const img = new Image();
      img.src = src;
      await img.decode();
      const c = Object.assign(document.createElement("canvas"), { width: img.width, height: img.height }).getContext("2d");
      c.drawImage(img, 0, 0);
      pixels[key] = [...c.getImageData(0, 0, img.width, img.height).data];
    }
    return { pixels, kinds: [WEBP, PHOTO].map((k) => atob(pictures[k].split(",")[1]).slice(12, 16)) };
  }, [PICTURES, WEBP, PHOTO]);
  // Browsers differ in how they write one that isn't transparent anywhere.
  assert(seen.kinds[0] === "VP8X" && ["VP8 ", "VP8X"].includes(seen.kinds[1]), `the browser wrote other kinds of WebP than this is about: ${seen.kinds}`);

  const press = async (count) => {
    await page.locator("#b [data-ribbon-tab=file]").click();
    await page.locator('#b button[title="Export to PDF"]').click();
    await page.waitForFunction((n) => window.files.length === n, count);
    // The document that the editor begins with has symbols of Wingdings, which no PDF of ours can draw.
    return page.evaluate(() => ({ bytes: [...files.at(-1).bytes], warnings: files.at(-1).warnings.filter((w) => w.code !== "character-missing") }));
  };
  const notice = page.locator('[role="status"]', { hasText: "pictures couldn't be drawn in the PDF" });

  const { bytes, warnings } = await press(1);
  assert.deepEqual(warnings, []);
  assert.equal(await notice.count(), 0);
  const found = picturesIn(Buffer.from(bytes));
  const count = (width) => found.filter((p) => p.width === width).length;
  assert.equal(count(31), 1, "the picture is in the text, in a cell, and as header and watermark on each page, but once in the file");
  for (const width of [...Object.keys(PICTURES).map(Number), WEBP]) {
    const [p] = found.filter((x) => x.width === width);
    assert(p?.alpha, `${width}: it isn't there, or not transparent`);
    const [colours, n] = [inflateSync(p.data), p.colours === "DeviceRGB" ? 3 : 1];
    const want = seen.pixels[width];
    for (let i = 0; i < want.length / 4; i++) {
      assert(Math.abs(p.alpha[i] - want[i * 4 + 3]) <= 1, `${width}: pixel ${i} is ${p.alpha[i]} opaque and not ${want[i * 4 + 3]}`);
      if (want[i * 4 + 3] < 255) continue; // a canvas rounds the colours of those
      for (let c = 0; c < 3; c++) assert(Math.abs(colours[i * n + (n === 3 ? c : 0)] - want[i * 4 + c]) <= 1, `${width}: pixel ${i} has another colour`);
    }
  }
  assert.equal(found.find((p) => p.width === PHOTO)?.filter, "DCTDecode", "a photograph became no JPEG");

  // Before the file goes out, whoever makes it is told what it lacks.
  await page.evaluate(async () => {
    const doc = (await b.whenReady()).getDocument();
    await b.setDocument({ ...doc, blocks: [{ ...doc.blocks[0], src: "data:image/png;base64,iVBORw0KGgo=" }, ...doc.blocks.slice(1)] });
  });
  assert.deepEqual((await press(2)).warnings.map((w) => w.code), ["image-format-unsupported"]);
  await notice.waitFor();
  await page.evaluate(() => b.destroy());
}
