# Embedding the editor

WordCanvas is a package you mount in your own app. You don't need a server, an
account or a licence key.

## Quick start

```sh
npm install @forevka/wordcanvas
```

```js
import { WordCanvas } from "@forevka/wordcanvas";

const editor = new WordCanvas({
  container: document.getElementById("editor"), // any element with a size
  saveTracked: "keep", // with comments and suggestions, so that they are there again next time
  onSave: async ({ blob, format }) => {
    await fetch(`/api/documents/42?format=${format}`, { method: "PUT", body: blob });
  },
});
await editor.openDocx(await (await fetch("/api/documents/42")).arrayBuffer());
```

Call `editor.destroy()` when the element goes away. It is safe to call before the
editor has finished loading, so React's StrictMode double mount works.

## Three ways to run it

Moving between them is a configuration change; the package is the same.

| | You supply | Who runs the server | Adds |
|---|---|---|---|
| **Offline** | `container` | Nobody | Editing, DOCX and PDF; you store the files |
| **Self-hosted** | `backendUrl`, `docId`, [`getAuthToken`](./AUTH.md) | You ([DEPLOY.md](./DEPLOY.md)) | Live collaboration, server export, webhooks |
| **Hosted** (planned) | The same options, with a hosted URL | A hosted service | Nothing to operate |

## The contract

These five rules hold for every release. CI checks rules 1 to 3 against the packed
npm tarball ([`scripts/embed-check`](../scripts/embed-check/run.mjs)).

1. `new WordCanvas({ container })` works with no server, account or licence key,
   and makes no request outside your page's origin.
2. New options are optional, and omitting one keeps the existing behaviour.
   Removing or changing public API needs a major version, after at least one minor
   release in which the old form still works and is marked `@deprecated`.
3. The package has no runtime dependencies, and holds no account, billing or
   hosted-service code.
4. Your app owns identity, storage and navigation. The editor asks through options
   and callbacks.
5. Offline, self-hosted and hosted use the same package.

## Working with a server

- **Permissions** come from your app: see [AUTH.md](./AUTH.md).
- **Lost connections** are handled. Edits stay in the page, the indicator says so, and
  they are sent when the connection returns. Listen to `connectionChanged`
  (`{ state, pending }`) to show it yourself. Closing the tab with unsent edits asks
  the user first.
- **A document that can't be opened** leaves an empty, view-only page and emits
  `loadError`.

## Living inside your page

- **Address bar.** Sharing adds `?collab=<id>` to the page's URL so a reload
  re-joins. If your app has its own routes, pass `manageUrl: false`; the editor then
  never touches `history`, and `onShareLink(url, docId)` gives you the id to build
  your own link.
- **Several editors.** Each instance keeps its own dialogs, undo history and
  shortcuts. A shortcut goes to the editor that has focus, or to the one used last.
- **What is shared by all instances on a page.** Stylesheets, registered fonts,
  registered custom block types, the notice area, the `data-theme` attribute on
  `<html>`, and some UI preferences in `localStorage` (keys starting `cw:`).
- **Fonts.** Bundled fonts load from the package itself. Check
  [`fonts/LICENSES.md`](../frontend/src/export/shared/fonts/LICENSES.md) before
  redistributing them.

- **Keyboard.** Alt+F10 goes from the document to the toolbar, Escape goes back. Escape
  and then Tab leaves the document, for whatever comes next on your page.
- **Spelling** is up to you: `spellcheck: { check(words, language) }` gets the words on
  screen and returns the wrong ones. For a dictionary in the browser, serve a pair of
  Hunspell files (such as those of the npm package `dictionary-en`):

  ```ts
  import { localSpellcheck } from "@forevka/wordcanvas/spellcheck";

  const spellcheck = localSpellcheck({
    dictionaries: { "en-US": { aff: "/dictionaries/en.aff", dic: "/dictionaries/en.dic" } },
    words: savedWords,
    onAddWord: (word) => saveWord(word),
  });
  const editor = new WordCanvas({ container, spellcheck });

  // One spellchecker can serve several editors, so they don't end it. After the last one:
  editor.destroy();
  spellcheck.destroy();
  ```

  It suits English and similar languages. Dictionaries of languages with very many word
  forms, such as Hungarian or Turkish, take it a long time and a lot of memory to read;
  use a service for those.

## Citing sources

Citing works without any setup: sources are kept in the document. The `citations` option adds what only your app can
give. Each part is optional, and what you leave out is not offered.

```ts
new WordCanvas({
  container,
  citations: {
    // Find a source by a DOI, an ISBN, an arXiv id, a web address or a title.
    // The editor makes no request of its own, so ask your backend here.
    lookup: async (query) => (await fetch(`/api/sources?q=${encodeURIComponent(query)}`)).json(),
    // The user's own sources, for all of their documents.
    library: {
      list: (query) => myLibrary.search(query),
      add: (source) => myLibrary.save(source),
    },
    styles: ["apa", "harvard", "ieee"], // default: all seven
    defaultStyle: "harvard",            // for documents that cite nothing yet
  },
});
```

- A `Source` is close to CSL-JSON. `parseCslJson`, `parseBibtex` and `parseRis` of `@forevka/wordcanvas/citations` make
  one from what most services return, and they run on Node too. `readSources` reads any of the three and also says how
  many entries it left out (`skipped`), because nothing in them names a work.
- If a promise is rejected, the user reads that it didn't work right now. Tell them more yourself if you can.
- Sources taken from the library are copied into the document. Changing one there doesn't change the library.

## Changing the public API

- `frontend/api-surface.txt` lists the public API. `npm run typecheck` fails when
  the typings stop matching it or the source. Accept an intended change with
  `npm run api:update` in `frontend/`.
- `frontend/size-budget.json` caps the download size.
- To run the embed check locally (add `--with-deps` on Linux for system libraries, or
  set `CHROMIUM_PATH` to use a browser you already have):

```sh
npx playwright install chromium
npm run build:dist --workspace @forevka/wordcanvas
npm run check:embed
```
