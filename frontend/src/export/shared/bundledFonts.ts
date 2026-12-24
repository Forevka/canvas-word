// The bundled fonts, in a browser: one module per file, fetched when first asked for.
//
// They ship inside JavaScript modules because that is the only kind of asset every
// bundler handles. One module each, and only ever imported dynamically: as constants in a
// shared module, some bundlers copy them to every place that mentions them.
//
// Not for the export worker, which has to stay a single file (bundlers can't split a
// worker by default). vite.config.ts leaves this module out of it, and the page sends the
// bytes along with the first document instead.

/** Fetched bytes, by file name. */
const fetched = new Map<string, Promise<Uint8Array<ArrayBuffer>>>();

export function loadBundledFont(file: string): Promise<Uint8Array<ArrayBuffer>> {
  let bytes = fetched.get(file);
  if (!bytes) {
    // Inside the function: on Node, where the fonts are read from disk, there is no glob.
    const modules = import.meta.glob<string>("./fonts/*.ttf", { query: "?inline", import: "default" });
    const load = modules[`./fonts/${file}`];
    bytes = load ? load().then(decode) : Promise.reject(new Error(`no bundled font ${file}`));
    fetched.set(file, bytes);
    bytes.catch(() => fetched.delete(file)); // try again next time
  }
  return bytes;
}

/** Decoded here rather than by fetch(), which a content security policy may forbid for data: URLs. */
function decode(dataUrl: string): Uint8Array<ArrayBuffer> {
  const text = atob(dataUrl.slice(dataUrl.indexOf(",") + 1));
  const bytes = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i);
  return bytes;
}
