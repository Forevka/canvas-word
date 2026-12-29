// Loads fonts as FontFaces on the editor's main thread so the canvas measures &
// paints with the exact faces the exporters embed — identical layout in the editor,
// the browser export, and the Node backend. Two sources:
//   - the BUNDLED metric clones (Carlito, Arimo, …), registered under their clone
//     names; charStyleToFont maps every document family to a clone name.
//   - the embedder's CUSTOM fonts, registered under their own family name (which
//     charStyleToFont also emits verbatim for a registered custom family).
// Call (and await) before the first layout.

import { cjkText } from "../../layout/prepareCache";
import { charactersOf, lacksCjk } from "../../fonts/cjkMore";
import { ARABIC_FONT_FAMILY, ARABIC_FONT_FILE, CJK_FONT_FAMILY, CJK_FONT_FILE, CJK_MORE_FONT_FAMILY, CJK_MORE_FONT_FILE, CLONE_FAMILIES, FONT_STYLES, HEBREW_FONT_FAMILY, HEBREW_FONT_FILE, KERNED, MATH_FONT_FAMILY, MATH_FONT_FILE, SYMBOL_FONT_FAMILY, SYMBOL_FONT_FILE } from "../../fonts/clones";
import { KERNED_ONLY, PLAIN, withoutFeatures } from "../../fonts/features";
import {
  CUSTOM_FONT_STYLES,
  faceUrlForStyle,
  normalizeFamily,
  type FontStyleName,
  type ResolvedFontsConfig,
} from "../../fonts/customRegistry";
import { loadBundledFont } from "./bundledFonts";

const STYLE_ATTRS: Record<string, { weight: string; style: string }> = {
  Regular: { weight: "400", style: "normal" },
  Bold: { weight: "700", style: "normal" },
  Italic: { weight: "400", style: "italic" },
  BoldItalic: { weight: "700", style: "italic" },
};

/** The two faces of a font: without kerning, as Word sets text, and with it (see features.ts). */
function facesOf(family: string, bytes: Uint8Array<ArrayBuffer>, a: { weight: string; style: string }): FontFace[] {
  return [
    new FontFace(family, withoutFeatures(bytes, PLAIN), a),
    new FontFace(family + KERNED, withoutFeatures(bytes, KERNED_ONLY), a),
  ];
}

let builtinStarted: Promise<void> | null = null;
// Per-face memoization (keyed by family∥style∥url) so a SECOND editor instance with
// DIFFERENT custom fonts still loads its faces — a single shared promise would skip
// them. FontFace.add is effectively idempotent at the document level. Resolves to
// whether the face actually loaded.
const customLoaded = new Map<string, Promise<boolean>>();

/** Fetch + register the bundled clones and any custom fonts (idempotent).
 *  `onProgress(loaded, total)` counts the bundled font files (~9 MB in all) as they
 *  arrive; a memoized call fires once at 100%. Resolves to
 *  the set of normalized custom family names whose REQUIRED Regular face loaded — the
 *  caller registers only those, so a family that failed to load (CORS/404) falls back
 *  to a clone consistently in the editor (matching what the exporter does). */
export function loadEditorFonts(
  onProgress?: (loaded: number, total: number) => void,
  customFonts?: ResolvedFontsConfig,
): Promise<Set<string>> {
  if (typeof document === "undefined" || !("fonts" in document)) return Promise.resolve(new Set());
  // The math font and the symbols are awaited alongside the clones so they're in
  // document.fonts before the first paint (no tofu flash). loadSingleFace never rejects (it
  // catches its own errors), so a CDN/asset failure can't break the clone loading.
  return Promise.all([loadBuiltins(onProgress), loadCustom(customFonts), loadMathAndSymbols()]).then(([, loaded]) => loaded);
}

let singleStarted: Promise<unknown> | null = null;

/** Load STIX Two Math and the symbols that no other font has (a single Regular face each). */
const loadMathAndSymbols = (): Promise<unknown> =>
  (singleStarted ??= Promise.all([loadSingleFace(MATH_FONT_FAMILY, MATH_FONT_FILE), loadSingleFace(SYMBOL_FONT_FAMILY, SYMBOL_FONT_FILE)]));

/** Defensive: catches its own errors so it can't reject the editor's font loading. */
async function loadSingleFace(family: string, file: string): Promise<void> {
  try {
    const face = new FontFace(family, await loadBundledFont(file), { weight: "400", style: "normal" });
    await face.load();
    (document as Document & { fonts: FontFaceSet }).fonts.add(face);
  } catch (e) {
    console.warn(`[wordcanvas] failed to load a bundled font (${family}); what it draws falls back to others`, e);
  }
}

let cjkStarted: Promise<boolean> | null = null;

/** Lazily load the bundled CJK fallback face (subset of Noto Sans SC) under family
 *  "NotoSansSC". Deliberately NOT awaited by loadEditorFonts: the face is multi-MB,
 *  so blocking first paint on it would penalize the common Latin-only document. The
 *  caller starts it AFTER mount and calls editor.refreshFonts() when it resolves so
 *  CJK text re-measures against this face (matching the exporters). Registered for
 *  every weight/style from the one buffer (no faux bold/italic) so the canvas paints
 *  the same Regular outlines the single-face exporter embeds. Resolves to whether the
 *  face actually loaded. Defensive: never rejects. */
export function loadCjkFallbackFont(): Promise<boolean> {
  if (cjkStarted) return cjkStarted;
  if (typeof document === "undefined" || !("fonts" in document)) return Promise.resolve(false);
  cjkStarted = (async () => {
    try {
      const buf = await loadBundledFont(CJK_FONT_FILE);
      const faces = Object.values(STYLE_ATTRS).map(
        (a) => new FontFace(CJK_FONT_FAMILY, buf, { weight: a.weight, style: a.style }),
      );
      await Promise.all(faces.map((f) => f.load()));
      for (const f of faces) (document as Document & { fonts: FontFaceSet }).fonts.add(f);
      return true;
    } catch (e) {
      // The browser still falls back to a system CJK face on screen; only export
      // parity (and re-measurement) is lost. Surfaced, not fatal.
      console.warn(`[wordcanvas] failed to load the bundled CJK fallback font (${CJK_FONT_FAMILY})`, e);
      return false;
    }
  })();
  return cjkStarted;
}

const moreArrived = new Set<() => void>();
let firstCjk: Promise<Set<number>> | undefined;
let moreCjk: Promise<void> | undefined;

let pending: ReturnType<typeof setTimeout> | undefined;
/** Counts the documents given up, so that nothing is fetched for one of them. */
let dropped = 0;

/** The document is replaced: what was about to be fetched for it isn't, unless the next needs it too.
 *  With another editor on the page it may be for that one, whose text isn't looked at again. */
export function dropPendingCjk(): void {
  if (moreArrived.size > 1) return;
  clearTimeout(pending);
  pending = undefined;
  dropped++;
}

/** Fetch the second CJK font (NotoSansSCMore) for text that the first one lacks characters of, once
 *  the document has stood for a second (a host may open its own right after the example has mounted),
 *  and call `arrived`. Returns what ends the watching. */
export function watchForMoreCjk(arrived: () => void): () => void {
  if (typeof document === "undefined" || !("fonts" in document)) return () => {};
  moreArrived.add(arrived);
  const fetchMore = (): void => {
    moreCjk ??= loadBundledFont(CJK_MORE_FONT_FILE).then(async (buf) => {
      const faces = Object.values(STYLE_ATTRS).map((a) => new FontFace(CJK_MORE_FONT_FAMILY, buf, a));
      await Promise.all(faces.map((f) => f.load()));
      for (const f of faces) (document as Document & { fonts: FontFaceSet }).fonts.add(f);
      for (const f of moreArrived) f();
    });
    // The browser draws them with a font of the system; the export fetches for itself.
    moreCjk.catch((e) => {
      moreCjk = undefined; // text laid out later tries again
      console.warn(`[wordcanvas] failed to load the second CJK font (${CJK_MORE_FONT_FAMILY})`, e);
    });
  };
  cjkText.seen ??= (text) => {
    if (moreCjk || pending !== undefined || !lacksCjk(text, () => false)) return;
    const of = dropped;
    void (firstCjk ??= loadBundledFont(CJK_FONT_FILE).then(charactersOf))
      .then((has) => {
        if (of !== dropped || moreCjk || pending !== undefined || !lacksCjk(text, (c) => has.has(c))) return;
        pending = setTimeout(() => {
          pending = undefined;
          fetchMore();
        }, 1000);
      })
      .catch((e) => {
        firstCjk = undefined;
        console.warn(`[wordcanvas] failed to load the CJK font (${CJK_FONT_FAMILY})`, e);
      });
  };
  return () => {
    moreArrived.delete(arrived);
    if (moreArrived.size === 0) dropPendingCjk();
  };
}

let arabicStarted: Promise<boolean> | null = null;

/** Lazily load the bundled Arabic fallback face (Noto Sans Arabic) under family
 *  "NotoSansArabic". Mirrors {@link loadCjkFallbackFont}: deliberately NOT awaited
 *  at mount so it doesn't block the first paint of Latin-only documents. The caller
 *  starts it after mount and calls editor.refreshFonts() when it resolves so Arabic
 *  text re-measures against the bundled face (contextual shaping via GSUB, matching
 *  the exporters). Registered for every weight/style from the one buffer (single
 *  Regular face; no faux bold/italic). Resolves to whether the face loaded.
 *  Defensive: never rejects. */
export function loadArabicFallbackFont(): Promise<boolean> {
  if (arabicStarted) return arabicStarted;
  if (typeof document === "undefined" || !("fonts" in document)) return Promise.resolve(false);
  arabicStarted = (async () => {
    try {
      const buf = await loadBundledFont(ARABIC_FONT_FILE);
      const faces = Object.values(STYLE_ATTRS).map(
        (a) => new FontFace(ARABIC_FONT_FAMILY, buf, { weight: a.weight, style: a.style }),
      );
      await Promise.all(faces.map((f) => f.load()));
      for (const f of faces) (document as Document & { fonts: FontFaceSet }).fonts.add(f);
      return true;
    } catch (e) {
      console.warn(`[wordcanvas] failed to load the bundled Arabic fallback font (${ARABIC_FONT_FAMILY})`, e);
      return false;
    }
  })();
  return arabicStarted;
}

let hebrewStarted: Promise<boolean> | null = null;

/** Lazily load the bundled Hebrew fallback face (Noto Sans Hebrew) under family
 *  "NotoSansHebrew". Mirrors {@link loadArabicFallbackFont}: deliberately NOT awaited
 *  at mount so it doesn't block the first paint of Latin-only documents. The caller
 *  starts it after mount and calls editor.refreshFonts() when it resolves so Hebrew
 *  text re-measures against the bundled face (matching the exporters). Registered for
 *  every weight/style from the one buffer (single Regular face; no faux bold/italic).
 *  Resolves to whether the face loaded. Defensive: never rejects. */
export function loadHebrewFallbackFont(): Promise<boolean> {
  if (hebrewStarted) return hebrewStarted;
  if (typeof document === "undefined" || !("fonts" in document)) return Promise.resolve(false);
  hebrewStarted = (async () => {
    try {
      const buf = await loadBundledFont(HEBREW_FONT_FILE);
      const faces = Object.values(STYLE_ATTRS).map(
        (a) => new FontFace(HEBREW_FONT_FAMILY, buf, { weight: a.weight, style: a.style }),
      );
      await Promise.all(faces.map((f) => f.load()));
      for (const f of faces) (document as Document & { fonts: FontFaceSet }).fonts.add(f);
      return true;
    } catch (e) {
      console.warn(`[wordcanvas] failed to load the bundled Hebrew fallback font (${HEBREW_FONT_FAMILY})`, e);
      return false;
    }
  })();
  return hebrewStarted;
}

function loadBuiltins(onProgress?: (loaded: number, total: number) => void): Promise<void> {
  if (builtinStarted) {
    if (onProgress) void builtinStarted.then(() => onProgress(1, 1));
    return builtinStarted;
  }
  builtinStarted = (async () => {
    const specs = CLONE_FAMILIES.flatMap((fam) => FONT_STYLES.map((style) => ({ fam, style })));
    let loaded = 0;
    const buffers = await Promise.all(
      specs.map(async ({ fam, style }) => {
        const bytes = await loadBundledFont(`${fam}-${style}.ttf`);
        onProgress?.(++loaded, specs.length);
        return bytes;
      }),
    );
    const faces = specs.flatMap((s, i) => facesOf(s.fam, buffers[i]!, STYLE_ATTRS[s.style]!));
    await Promise.all(faces.map((f) => f.load()));
    for (const f of faces) (document as Document & { fonts: FontFaceSet }).fonts.add(f);
  })();
  return builtinStarted;
}

function loadCustom(cfg?: ResolvedFontsConfig): Promise<Set<string>> {
  if (!cfg || cfg.fonts.length === 0) return Promise.resolve(new Set());
  const loaded = new Set<string>();
  return Promise.all(
    cfg.fonts.flatMap((f) =>
      CUSTOM_FONT_STYLES.map(async (style) => {
        const ok = await loadCustomFace(f.family, style, faceUrlForStyle(f.faces, style));
        // A family is "loaded" once its required Regular face is in document.fonts.
        if (ok && style === "Regular") loaded.add(normalizeFamily(f.family));
      }),
    ),
  ).then(() => loaded);
}

function loadCustomFace(family: string, style: FontStyleName, url: string): Promise<boolean> {
  const key = `${family}\u0000${style}\u0000${url}`;
  let p = customLoaded.get(key);
  if (!p) {
    p = (async () => {
      try {
        const buf = await (await fetch(url)).arrayBuffer();
        const a = STYLE_ATTRS[style]!;
        // Register under the custom FAMILY name (what charStyleToFont emits) at the
        // style's weight/style. A missing optional face reuses the regular URL, so
        // the browser paints regular glyphs for it — matching the exporter, which
        // also resolves a missing style to the custom Regular (deterministic parity).
        for (const face of facesOf(family, new Uint8Array(buf), a)) {
          await face.load();
          (document as Document & { fonts: FontFaceSet }).fonts.add(face);
        }
        return true;
      } catch (e) {
        // Don't hard-fail the editor for one bad URL — the canvas falls back to the
        // browser's default and resolveFont falls back to a clone in export.
        console.warn(`[wordcanvas] failed to load custom font "${family}" ${style} from ${url}`, e);
        return false;
      }
    })();
    customLoaded.set(key, p);
  }
  return p;
}
