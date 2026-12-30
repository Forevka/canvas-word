// Does the work of pool.ts, in a process of its own. Plain JavaScript, so that it
// runs as it is from the sources and from dist/.
import { bakeSuggestions, documentText, generateTocIntoDoc, runExport } from "@forevka/wordcanvas/export";
import { installMeasureHost } from "@forevka/wordcanvas/export/measure";
import { runImport } from "@forevka/wordcanvas/import";

/** As much as Word allows in a file. The server has to hold what comes back. */
const MAX_TEXT = 32 * 1024 * 1024;

const refuse = (statusCode, message) => {
  throw Object.assign(new Error(message), { statusCode });
};

const jobs = {
  import: ({ bytes, tracked, limits }) => runImport(bytes, undefined, { collectMediaBytes: true, tracked, limits }),
  export: async ({ doc: model, format, images, fonts, review, bake, toc }) => {
    await installMeasureHost();
    const plain = bake ? bakeSuggestions(model, review, bake).doc : model;
    const doc = toc ? generateTocIntoDoc(plain, toc).doc : plain;
    const { bytes, warnings } = await runExport(doc, format, images, fonts, undefined, bake ? undefined : review);
    return { bytes, warnings: warnings.map((w) => w.code) };
  },
  bake: ({ doc, review, mode }) => {
    const { doc: baked, review: left } = bakeSuggestions(doc, review, mode);
    return { doc: baked, review: left }; // what else it gives can't be sent
  },
  text: ({ doc, review, tracked }) => {
    const said = documentText(doc, review, tracked);
    return said.text.length > MAX_TEXT ? refuse(422, "this document has too much text") : said;
  },
  picture: async (input) => (await import("./picture.js")).picture(input, imagesOf),
  later: async ({ now, file, own, siteId }) => (await import("./later.js")).laterVersion(now, file, own, siteId),
};

/** Pictures of the document, by their ids. Asked for in the middle of a job. */
let supplied;
const imagesOf = (ids) => new Promise((resolve) => {
  supplied = resolve;
  process.send({ wants: ids });
});

process.on("message", async ({ kind, input, images }) => {
  if (images) return supplied(images);
  let answer;
  try {
    answer = { output: await jobs[kind](input) };
  } catch (e) {
    // An ImportError is about the file. Anything else is about us.
    answer = { error: e instanceof Error ? e.message : String(e), refused: e?.name === "ImportError" ? (e.code === "TOO_LARGE" ? 422 : 400) : e?.statusCode };
  }
  process.send(answer);
});
process.on("disconnect", () => process.exit()); // the server is gone
