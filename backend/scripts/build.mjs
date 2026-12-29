// Builds the published package: dist/index.js, dist/cli.js, what the workers run, and one self-contained
// dist/index.d.ts. @cw/shared is private, so it is bundled into all of them; everything
// else stays a dependency.
import { chmod, copyFile, readFile, rm } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";
import { rollup } from "rollup";
import { dts } from "rollup-plugin-dts";

process.chdir(fileURLToPath(new URL("..", import.meta.url)));
const pkg = JSON.parse(await readFile("package.json", "utf8"));
const external = Object.keys(pkg.dependencies).flatMap((d) => [d, `${d}/*`]);

await rm("dist", { recursive: true, force: true });
await build({
  entryPoints: { index: "src/index.ts", cli: "src/cli.ts", later: "src/isolate/later.ts", picture: "src/isolate/picture.ts" }, // the last two are for worker.mjs
  outdir: "dist",
  bundle: true,
  splitting: true,
  platform: "node",
  format: "esm",
  target: "node20",
  sourcemap: true,
  sourcesContent: false,
  external,
  alias: { "@cw/shared": "../shared/src/index.ts" },
});
await chmod("dist/cli.js", 0o755);
await copyFile("src/isolate/worker.mjs", "dist/worker.mjs");

const types = await rollup({
  input: "src/index.ts",
  external: (id) => /^node:/.test(id) || external.some((e) => id === e || id.startsWith(e.replace("*", ""))),
  plugins: [dts({ includeExternal: ["@cw/shared"] })],
});
await types.write({ file: "dist/index.d.ts", format: "es" });
await types.close();
