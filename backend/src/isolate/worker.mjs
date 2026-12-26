// Reads and writes files for pool.ts, in a process of its own. Plain JavaScript, so that it
// runs as it is from the sources and from dist/.
import { runExport } from "@forevka/wordcanvas/export";
import { installMeasureHost } from "@forevka/wordcanvas/export/measure";
import { runImport } from "@forevka/wordcanvas/import";

const jobs = {
  import: ({ bytes, tracked, limits }) => runImport(bytes, undefined, { collectMediaBytes: true, tracked, limits }),
  export: async ({ doc, format, images, fonts, review }) => {
    await installMeasureHost();
    const { bytes, warnings } = await runExport(doc, format, images, fonts, undefined, review);
    return { bytes, warnings: warnings.map((w) => w.code) };
  },
};

process.on("message", async ({ kind, input }) => {
  let answer;
  try {
    answer = { output: await jobs[kind](input) };
  } catch (e) {
    // An ImportError is about the file. Anything else is about us.
    answer = { error: e instanceof Error ? e.message : String(e), ...(e?.name === "ImportError" ? { refused: e.code === "TOO_LARGE" ? 422 : 400 } : {}) };
  }
  process.send(answer);
});
process.on("disconnect", () => process.exit()); // the server is gone
