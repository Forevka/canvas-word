import { fileURLToPath } from "node:url";
import { defineConfig, transformWithEsbuild } from "vite";
import { nodePolyfills } from "vite-plugin-node-polyfills";

// The export worker bundles pdfkit, which expects Node globals/builtins
// (process, buffer, stream, zlib, util, assert). Polyfill them for the BROWSER
// — both dev (`serve`) and prod (`build`). They must NOT be active under vitest,
// which runs on real Node where a faked global Buffer breaks pdfkit's
// `Buffer.isBuffer` checks. vitest sets process.env.VITEST.
const underVitest = process.env.VITEST !== undefined;

// `vite build --mode lib` produces the embeddable @forevka/wordcanvas package
// (entry src/wordcanvas.ts) into dist-lib; the default build produces the dev app
// (index.html) into dist.
export default defineConfig(({ mode }) => {
  const lib = mode === "lib";
  return {
    // Relative asset/worker URLs (`new URL("./assets/…", import.meta.url)`) so the
    // bundle is relocatable: embedders mount dist-lib under an arbitrary subpath
    // (e.g. /live/wordcanvas/) and the editor's import/export workers still
    // resolve against their own location. With the default base "/", worker URLs
    // become origin-absolute (/assets/…) and 404 under any subpath — the worker
    // then fails to load with an opaque error. The dev app keeps the default base.
    base: lib ? "./" : "/",
    // Resolve the shared document core (@cw/shared) straight to its TS source so
    // dev/build/vitest all work without relying on a workspace symlink in
    // node_modules. Mirrors the `paths` entry in tsconfig.json.
    resolve: {
      alias: {
        "@cw/shared": fileURLToPath(new URL("../shared/src/index.ts", import.meta.url)),
      },
    },
    // ES2022: top-level await (font readiness gate) + every browser that runs the
    // editor (canvas, Intl.Segmenter, module workers) supports it.
    build: lib
      ? {
          target: "es2022",
          outDir: "dist-lib",
          emptyOutDir: true,
          lib: {
            // Multi-entry (ES-only, which we already are): the editor package,
            // the standalone builder (@forevka/wordcanvas/builder, which pulls in
            // the import pipeline but none of the editor UI), and the BROWSER
            // variants of the headless pipelines. The pipelines are isomorphic;
            // their Node variants are built separately by scripts/build-node.mjs
            // into dist-node (the `node` export condition), and these browser
            // builds back the `default` condition so the same subpath import
            // (e.g. "@forevka/wordcanvas/export") resolves in a browser bundler
            // too — with pdfkit's Node globals polyfilled and the bundled fonts
            // emitted as assets, exactly like the editor's own export worker.
            entry: {
              wordcanvas: fileURLToPath(new URL("src/wordcanvas.ts", import.meta.url)),
              builder: fileURLToPath(new URL("src/builder/index.ts", import.meta.url)),
              codegen: fileURLToPath(new URL("src/codegen/index.ts", import.meta.url)),
              query: fileURLToPath(new URL("src/query.ts", import.meta.url)),
              import: fileURLToPath(new URL("src/review/ooxml/importReview.ts", import.meta.url)),
              export: fileURLToPath(new URL("src/review/ooxml/exportReview.ts", import.meta.url)),
              measure: fileURLToPath(new URL("src/export/shared/measureHost.ts", import.meta.url)),
              spellcheck: fileURLToPath(new URL("src/spellcheck/local.ts", import.meta.url)),
              citations: fileURLToPath(new URL("src/citations.ts", import.meta.url)),
              "recalc-docx": fileURLToPath(new URL("src/recalc/patchTocDocx.ts", import.meta.url)),
              "generate-toc": fileURLToPath(new URL("src/recalc/generateTocDocx.ts", import.meta.url)),
            },
            formats: ["es"],
          },
        }
      : {
          target: "es2022",
          // Single-page dev app: the editor harness (index.html). The online +
          // collaboration demo lives in examples/embed-live, which consumes the
          // built @forevka/wordcanvas package the way a real embedder would.
        },
    plugins: underVitest
      ? []
      : [nodePolyfills({ include: ["buffer", "stream", "zlib", "util", "assert", "events", "process"] })],
    worker: {
      format: "es",
      // The export worker gets its fonts from the page (see bundledFonts.ts). With them
      // inside, it would weigh 15 MB, or be split into files, which an embedder's bundler
      // can't do to a worker by default.
      plugins: () => [
        {
          name: "no-bundled-fonts-in-workers",
          enforce: "pre" as const,
          load(id: string) {
            if (!/[\\/]bundledFonts\.ts$/.test(id)) return null;
            return 'export const loadBundledFont = (file) => Promise.reject(new Error("the page did not send " + file));';
          },
        },
        {
          // `import` and `require` get a copy of the same polyfill each otherwise.
          name: "one-buffer-in-workers",
          enforce: "pre" as const,
          load(id: string) {
            return /[\\/]shims[\\/]buffer[\\/]dist[\\/]index\.cjs$/.test(id) ? 'export * from "./index.js"; export { default } from "./index.js";' : null;
          },
        },
        {
          // Only the zlib polyfill asks for it, and for no more than these.
          name: "small-assert-in-workers",
          enforce: "pre" as const,
          load(id: string) {
            if (!/[\\/]assert[\\/]build[\\/]assert\.js$/.test(id)) return null;
            return "const ok = (v, m) => { if (!v) throw new Error(m || 'assertion failed'); }; module.exports = ok; ok.ok = ok; ok.equal = (a, b, m) => ok(a == b, m);";
          },
        },
        {
          // fontkit unpacks WOFF2 with it, which exports don't take (docs/FONTS.md). Its dictionary is 50 kB gzipped.
          name: "no-woff2-in-workers",
          enforce: "pre" as const,
          load(id: string) {
            return /[\\/]brotli[\\/]decompress\.js$/.test(id) ? 'export default () => { throw new Error("WOFF2 fonts are not supported: use TTF or OTF"); };' : null;
          },
        },
        {
          // Vite leaves the whitespace in a library, so that apps can still shake it. Nothing shakes a worker.
          name: "no-whitespace-in-workers",
          // After Vite's own minifying, which would write it back.
          async generateBundle(_: unknown, bundle: Record<string, { type: string; code?: string }>) {
            if (!lib) return;
            for (const [name, chunk] of Object.entries(bundle)) {
              if (chunk.type === "chunk") chunk.code = (await transformWithEsbuild(chunk.code!, name, { minifyWhitespace: true, target: "es2022", charset: "utf8", sourcemap: false })).code;
            }
          },
        },
      ],
    },
  };
});
