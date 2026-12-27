// Installs DOM-free text measurement for the layout engine so it runs in the
// export worker and on Node backends. Measurement always goes through the
// fontkit-backed shim over the BUNDLED CLONE FONTS — the exact same path in the
// browser worker and on Node — so an exported PDF is byte-identical across
// environments (no system fonts anywhere). The editor renders the same clones
// (via charStyleToFont + FontFace, see src/export/shared/editorFonts.ts), so the
// on-screen document and the export agree too.
//
// After this resolves, BOTH measurement paths use the shim:
//   - pretext (rich-inline): via globalThis.OffscreenCanvas / document
//   - metrics.ts: via setMeasureContext
// MUST be awaited before the engine measures any text.

import { setMeasureContext } from "../../layout/metrics";
import { FontkitMeasureContext } from "./fontkitContext";
import { builtinsRegistered, registerFont, resolveFont } from "./fontRegistry";
import { lacksCjk } from "../../fonts/cjkMore";
import { loadBundledFont } from "./bundledFonts";
import { ARABIC_FONT_FILE, CJK_FONT_FAMILY, CJK_FONT_FILE, CJK_MORE_FONT_FAMILY, CJK_MORE_FONT_FILE, FONT_FILES, HEBREW_FONT_FILE, MATH_FONT_FILE, SYMBOL_FONT_FILE } from "../../fonts/clones";

/** Fonts this process was handed: see provideFonts. */
const provided = new Map<string, Uint8Array>();

/** Give the bundled fonts' bytes to a place that can't load them itself: the export
 *  worker, which the page sends them to. Call before installMeasureHost. */
export function provideFonts(files: Record<string, Uint8Array>): void {
  for (const [file, bytes] of Object.entries(files)) provided.set(file, bytes);
}

async function readFontBytes(file: string): Promise<Uint8Array> {
  const given = provided.get(file);
  if (given) return given;
  // On Node (backend + vitest) they are files. In the browser the node: import is
  // externalized to a stub whose readFile is undefined. The base is a variable on
  // purpose: bundlers would copy every font for `new URL("./fonts/…", import.meta.url)`.
  try {
    const fs = await import(/* @vite-ignore */ "node:fs/promises");
    const here = import.meta.url;
    if (typeof fs?.readFile === "function") return new Uint8Array(await fs.readFile(new URL(`./fonts/${file}`, here)));
  } catch {
    // not Node
  }
  return loadBundledFont(file);
}

/** Load the second CJK font if `content` has a character for it. Call after installMeasureHost, and
 *  before the layout. A font that fails to load leaves the character to the usual warning. */
export async function loadCjkFor(content: unknown): Promise<void> {
  if (!resolveFont(CJK_MORE_FONT_FAMILY, false, false).substituted) return; // it is there
  const { font } = resolveFont(CJK_FONT_FAMILY, false, false);
  if (!lacksCjk(content, (c) => font.hasGlyphForCodePoint(c))) return;
  try {
    registerFont(CJK_MORE_FONT_FILE, await readFontBytes(CJK_MORE_FONT_FILE));
  } catch (e) {
    console.warn(`[wordcanvas] CJK font ${CJK_MORE_FONT_FILE} failed to load; some Chinese or Japanese characters will be boxes`, e);
  }
}

let installPromise: Promise<void> | null = null;

export function installMeasureHost(): Promise<void> {
  if (installPromise) return installPromise;
  installPromise = (async () => {
    if (!builtinsRegistered()) {
      await Promise.all(FONT_FILES.map(async (f) => registerFont(f, await readFontBytes(f))));
      // The bundled math font (single Regular face) — registered alongside the
      // clones so equations measure + embed identically across editor/export.
      try {
        registerFont(MATH_FONT_FILE, await readFontBytes(MATH_FONT_FILE));
      } catch (e) {
        // Math font missing — equations fall back to the default clone (tofu for
        // math-alphanumeric glyphs), but the rest of the document is unaffected.
        // Surfaced (not silent) so a broken bundle is diagnosable.
        console.warn(`[wordcanvas] math font ${MATH_FONT_FILE} failed to load; equations will not typeset correctly`, e);
      }
      // The bundled CJK fallback (subset of Noto Sans SC) — registered alongside the
      // clones so script-split CJK runs measure + embed identically across editor/
      // export instead of rendering as .notdef/tofu.
      try {
        registerFont(CJK_FONT_FILE, await readFontBytes(CJK_FONT_FILE));
      } catch (e) {
        // CJK font missing — CJK text falls back to a Latin clone (tofu), but the
        // rest of the document is unaffected. Surfaced so a broken bundle is visible.
        console.warn(`[wordcanvas] CJK font ${CJK_FONT_FILE} failed to load; Chinese text will not render correctly`, e);
      }
      // The bundled Arabic fallback (Noto Sans Arabic) — registered so script-split
      // Arabic runs measure + embed identically, with correct joining-form shaping
      // via fontkit's GSUB, instead of rendering as .notdef/tofu.
      try {
        registerFont(ARABIC_FONT_FILE, await readFontBytes(ARABIC_FONT_FILE));
      } catch (e) {
        console.warn(`[wordcanvas] Arabic font ${ARABIC_FONT_FILE} failed to load; Arabic text will not render correctly`, e);
      }
      // The bundled Hebrew fallback (Noto Sans Hebrew) — registered so script-split
      // Hebrew runs measure + embed identically instead of rendering as .notdef/tofu.
      try {
        registerFont(HEBREW_FONT_FILE, await readFontBytes(HEBREW_FONT_FILE));
      } catch (e) {
        console.warn(`[wordcanvas] Hebrew font ${HEBREW_FONT_FILE} failed to load; Hebrew text will not render correctly`, e);
      }
      // The symbols that none of the others has.
      try {
        registerFont(SYMBOL_FONT_FILE, await readFontBytes(SYMBOL_FONT_FILE));
      } catch (e) {
        console.warn(`[wordcanvas] symbol font ${SYMBOL_FONT_FILE} failed to load; some symbols will be boxes`, e);
      }
    }
    // Route pretext + metrics through the fontkit shim over the bundled clones.
    // pretext reads widths from globalThis.OffscreenCanvas; metrics.ts reads from
    // setMeasureContext. This host normally runs off the main thread (export
    // worker / Node), but the PDF export of a REGISTERED custom block runs the
    // pipeline inline on the main thread (see exportDocument → runExportInline),
    // so it can also run on `window`.
    const g = globalThis as unknown as { OffscreenCanvas?: unknown; document?: unknown };
    g.OffscreenCanvas = class {
      constructor(_w?: number, _h?: number) {}
      getContext(): unknown {
        return new FontkitMeasureContext();
      }
    };
    // Point `document` at the DOM-free stub too (pretext reads it for an emoji
    // DOM-probe / createElement fallback). body:null disables that probe;
    // createElement covers pretext's DOM fallback. TOLERATE a read-only document:
    // on the browser main thread — the inline path taken for PDF export of a
    // REGISTERED custom block (exportDocument → runExportInline) — and in the
    // StackBlitz WebContainer worker, `document` is a native read-only accessor
    // with no setter, so assigning throws "Cannot set property document of
    // #<Window> which has only a getter". There we leave the real document in
    // place; pretext still gets correct widths from the fontkit OffscreenCanvas
    // shim above and its probe falls back to the real DOM, which is harmless.
    try {
      g.document = { createElement: () => ({ getContext: () => new FontkitMeasureContext() }), body: null };
    } catch {
      // read-only `document` (browser main thread / StackBlitz worker) — keep it
    }
    setMeasureContext(new FontkitMeasureContext());
  })();
  return installPromise;
}
