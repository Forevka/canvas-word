// Reads and writes files for pool.ts, in a process of its own. Plain JavaScript, so that it
// runs as it is from the sources and from dist/.
import { runExport } from "@forevka/wordcanvas/export";
import { installMeasureHost } from "@forevka/wordcanvas/export/measure";
import { runImport } from "@forevka/wordcanvas/import";

const jobs = {
  import: (bytes) => runImport(bytes, undefined, { collectMediaBytes: true }),
  export: async ({ doc, format, images, fonts }) => {
    await installMeasureHost();
    return (await runExport(doc, format, images, fonts)).bytes;
  },
};

process.on("message", async ({ kind, input }) => {
  let answer;
  try {
    answer = { output: await jobs[kind](input) };
  } catch (e) {
    answer = { error: e instanceof Error ? e.message : String(e) };
  }
  process.send(answer);
});
process.on("disconnect", () => process.exit()); // the server is gone
