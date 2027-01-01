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
- **What the server refuses** isn't lost. A comment or reply goes back to where it was
  written, or into a message that stays, and `refused` tells you
  (`{ docId, status, message, what, text, settled }`). That text is only on the page, so
  before you replace the editor, wait until the promise `settled` resolves (it was sent
  again, copied or discarded) and `pending` is 0:

  ```js
  const kept = new Set();
  editor.on("refused", ({ settled }) => {
    if (!settled) return; // nothing was written
    kept.add(settled);
    settled.then(() => kept.delete(settled));
  });
  ```

  A refused edit of the text ends the connection: `connectionChanged` says `failed`, with
  `pending` above 0. The document stays on the page. The editor offers a copy, and to undo that edit and
  save the rest, after which it says `online` again. If you offer a copy yourself, use
  `exportDocx({ tracked: "keep" })`; without `tracked`, comments and suggestions are left out.
- **A link to a comment**, for example in a notification: `showComment(threadId)` waits for the
  document and its comments, opens the review pane at that thread and scrolls to its text. It finds
  resolved threads too, and those whose text is gone. The caret and the keyboard stay where they
  are. If you want people to type there next, call `showComment(threadId, { caret: true })` and then
  `focus()`. It answers `false` if there is no such thread, if the user may not see comments, or if the
  document or its comments can't be loaded. You get the ids from `commentAdded` and `getReview()`.

  ```js
  const editor = new WordCanvas({ container, backendUrl, docId });
  if (!(await editor.showComment(threadId))) tellTheUser("This comment is no longer there.");
  ```
- **Names from a Word file** aren't checked: anybody can write any name into a file. Comments and
  suggestions that came with one say "from the file" next to the name. Where you show or use
  authors yourself, `isFileAuthor(comment.author)` tells them from people who signed in.
- **A .docx was opened** with the toolbar or `openDocx`: `imported` has the warnings. One with the code
  `changes-accepted` says that tracked changes in the file couldn't be kept. The file still has them, which the
  message leaves to you to say, so ask before you write the document back over it:

  ```js
  editor.on("imported", ({ warnings }) => {
    const accepted = warnings.find((w) => w.code === "changes-accepted");
    if (accepted) askBeforeSaving(accepted.message); // accepted.count, accepted.places
  });
  ```
- **A document that can't be opened** leaves an empty, view-only page and emits
  `loadError`, also when the server sends nothing for 60 seconds. A slow line is no
  problem as long as something arrives.

## Living inside your page

- **Address bar.** Sharing adds `?collab=<id>` to the page's URL so a reload
  re-joins. If your app has its own routes, pass `manageUrl: false`; the editor then
  never touches `history`, and `onShareLink(url, docId)` gives you the id to build
  your own link.
- **Several editors.** Each instance keeps its own dialogs, undo history and
  shortcuts. A shortcut goes to the editor that has focus, or to the one used last.
- **What is shared by all instances on a page.** Stylesheets, registered fonts,
  registered custom block types, the language of the interface, the notice area, the `data-theme` attribute on
  `<html>`, and some UI preferences in `localStorage` (keys starting `cw:`).
- **Fonts.** Bundled fonts load from the package itself. Check
  [`fonts/LICENSES.md`](../frontend/src/export/shared/fonts/LICENSES.md) before
  redistributing them.

- **Focus.** The editor doesn't take it when it or a document opens, since the user may be typing elsewhere on your page.
  To let them write at once, call `focus()` after `whenReady()`, `openDocx()` or `setDocument()`.
- **Keyboard.** With the focus in the document, the editor uses the shortcuts that Ctrl+/ lists, some of which are
  the browser's (Ctrl+K, Ctrl+R, Ctrl+P). Bind one in `commands` to have it for yourself. Alt+F10 goes from the document to the toolbar, Escape goes back. Tab
  belongs to the text: it puts in a tab, indents at the start of a paragraph and goes from cell to cell. Escape and
  then Tab (or Shift+Tab) leaves the document, for whatever comes next on your page; so does Tab alone in text that can only be read. Coming from your page, Tab first reaches
  "Skip to the document", then the toolbar, which is a single stop with the arrow keys inside.
- **Spelling** is up to you: `spellcheck: { check(words, language) }` gets the words on
  screen, or those of the whole document as the user goes through it with F7, and returns
  the wrong ones. For a dictionary in the browser, serve a pair of Hunspell files (such as those of the npm package `dictionary-en`):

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

  It is for English; try any other language before you ship it. German and others that write
  compounds as one word don't work: it takes "Haustür" for a mistake. Dictionaries with very
  many word forms, such as those of Italian, Portuguese, Hungarian or Turkish, take it too
  long to read. Use a service for those.

- **Phones and tablets.** Two fingers over the document zoom it, not your page. A pull at its top doesn't refresh the page, and where nothing
  of yours scrolls, moving past its end stays in the editor. If your page scrolls, it goes on scrolling as before. The editor sets no styles on `html` or `body`. On a page
  that is all editor, or has the editor in an iframe that fills it, do that yourself: `html { overscroll-behavior: none }`. Inside an iframe the editor leaves
  these gestures alone, as it can't tell whether your page scrolls. With `viewport-fit=cover`, leave room below the
  container: `padding-bottom: env(safe-area-inset-bottom)`. What is known to be missing: [MOBILE.md](./MOBILE.md).

  Holding a word selects it, with two handles and a menu at the text: Cut, Copy, Paste, Comment, and "..." for what a right click offers. Who only
  reads gets Copy and Find. All of this is only there where a finger is the main way to point, so not on a laptop with a touch screen. `touch` changes it:

  ```ts
  new WordCanvas({
    container,
    touch: {
      // What the menu has, in this order. Each is only shown where it can do something.
      menu: ["copy", "paste", { id: "acme.ask", label: "Ask", onClick: (editor) => ask(editor.getSelection()) }, "more"],
      // menu: false      no menu; the bar of `floatingToolbar` stays at the text instead
      // selection: false a finger only taps and scrolls
    },
  });
  ```

  The names are `cut`, `copy`, `paste`, `comment`, `select`, `selectAll`, `find` and `more`. Your own buttons of
  `floatingToolbar` are in it too, unless you choose what it has. What has no room is behind "...", with what a right click offers if `more` is in the menu. While the menu is seen, your `contextToolbars` are not. Style it with
  `.cw-touch-menu`, or set `--cw-touch-menu-bg` and `--cw-touch-menu-fg` on `:root`; the handles take `--cw-touch-accent`. In an iframe, copying and
  pasting need `<iframe allow="clipboard-read; clipboard-write">`.

  On these devices a bar takes the place of the ribbon, the rulers and the status bar. On a phone, a document opens to be read: a tap doesn't call up the
  keyboard, the pencil and a double tap do, and then the bar is above it. Everything of the ribbon is behind "...", by search and by tab. Your own tabs and
  buttons, `customizeRibbon` and `features` work there without a change. In the lists each button has its `tooltip` as its name, so give it one.
  Somebody who may only comment or read, or an editor with `readonly`, gets a bar with what they may do.

  ```ts
  new WordCanvas({
    container,
    touch: {
      bar: {
        pinned: "acme.sign",   // a button of the ribbon, yours or ours, that is always in view (not for those who only read)
        opens: "writing",      // the keyboard comes with the first tap; default "reading"
        zoomsToWrite: false,   // the page keeps its size when somebody begins to write on a phone; default true
        forReaders: [{ id: "acme.keep", label: "Keep a copy", onClick: () => keep() }], // behind "..." for those who only read
      },
      // bar: false            the ribbon and the status bar as with a mouse
    },
  });
  ```

  With `view.toolbar: false` there is no bar either. `view.ruler: true` brings the ruler back. Where the editor is as tall as its document and your page
  scrolls, the bars stay where one looks. A header of yours that stays at the top of the screen covers the upper one: give the editor a height of its own
  then. The colours are `--cw-tb-bg`, `--cw-tb-fg`, `--cw-tb-line` and `--cw-tb-accent` on `.wordcanvas-root`; what you set is also used in the dark, so
  set it there too if you have both. What fits is decided by the width of the
  editor, not of the screen: under 600 points it is a phone's. A narrow one leaves some buttons to "...", never the one in `pinned`.

  When somebody begins to write on a phone, the page goes from the whole width to a size at which its text can be read, and back when they tap "Done". It
  doesn't where you gave a `view.zoom`, or somebody zoomed. In an iframe the tools are in the bar at the top, as nothing tells a frame how much the
  keyboard covers. Inside a dialog of yours, also a `<dialog>`, the menu
  at the text, lists and colours are in front of it. Our own dialogs and messages aren't yet: see [MOBILE.md](./MOBILE.md). Without `review.comments`, "..." still has
  "Comments and suggestions", as the header has it on a computer.

  Where the bar is, everything that opens from it has buttons of at least 44 points too, also what you put into our panels. On a phone a dialog has the
  whole width, and it ends above the keyboard. With `data-theme="dark"` on `<html>`, set before the editor is made, all of it is dark; the web component
  stays light. Your own page and its dialogs are left alone.

## The language of the interface

The editor speaks English. `language` chooses another one:

```ts
new WordCanvas({ container, language: "uk" });
```

Ukrainian comes with the package and is loaded only when it is chosen. **It is being built:** so far everything you see
while writing is in Ukrainian: the ribbon, the minimal bar, the bar for fingers, right-click menus and the small bars at the text, the side panels, the
status bar, the keyboard shortcuts, messages, and what a screen reader is told. Still in English are the dialogs, mail merge, comparing, the version
history and the warnings after a file was opened.

Any other language, or your own words, go in as a table. What is missing in it is as the editor has it, or else in English:

```ts
new WordCanvas({
  container,
  language: {
    locale: "pl", // dates, numbers and plural forms go by it
    texts: () => import("./wordcanvas.pl").then((m) => m.texts), // or the table itself
  },
});

// A single text in another way
new WordCanvas({ container, language: { locale: "en", texts: { "common.close": "Done" } } });
```

- All keys with their English texts are in `types/texts.d.ts` of the package, and `TextKey` is their type. `{name}` in a text stands for what the editor
  puts in. A text that counts something has plural forms: `{ one: "{n} plik", few: "{n} pliki", many: "{n} plików", other: "{n} pliku" }`.
- Keys can come and go with a new minor version. One that no longer exists is ignored, and TypeScript tells you.
- The language is **chosen when an editor is made**. To change it, `destroy()` the editor and make it again.
- It counts for the page. If there are several editors, give all the same: what opens later in any of them is in the language of the one made last. An
  editor without `language` keeps the language the page has.
- If a table can't be loaded within 10 seconds, the editor is in English and says so in the console.
- **It is not the language of the document.** The label of a caption, the heading of the contents and everything else that is written into a document go
  by the document. So does spelling.
- Ids of tabs, groups and buttons in `customizeRibbon` are the same in every language. Texts that you pass yourself are shown as they are.

## Showing people your way

Beside a comment, where one is written and in the list of people to @-mention, the editor shows initials on a colour. `avatar` draws
something else there: a photo, or what an avatar library makes.

```ts
new WordCanvas({
  container,
  avatar: (user, { size, fromFile }) => {
    if (fromFile) return undefined; // initials
    const photo = photos.get(user.id);
    return photo ?? `data:image/svg+xml,${encodeURIComponent(drawAvatar(user.id, size))}`; // the SVG of a library
  },
});
```

- Return the address of a picture or a DOM element, and a new element each time. A text is always taken for an address, never for
  HTML. A promise can't be waited for: load what you need before.
- The editor throws an element away without telling when it draws again. So give it what a React component looks like, for instance
  with `renderToStaticMarkup` as such an address, and not a root of its own in every element.
- Return nothing for the initials. They are also shown if the picture at your address doesn't load, or if your function throws an error.
- It fills a circle of `size` pixels.
- `fromFile` says that the name was in a Word file. Anybody can write any name there, so don't look up a photo by it.
- Comments are drawn again with every change to them. Look things up once and keep them; don't make a request each time.
- A picture that you give by its address is fetched without a referrer, so its server doesn't learn on which page it is.

## Leaving features out

`features` takes whole features out of the editor, wherever it offers them: ribbon, minimal bar, "/" and "+" menus,
context menus, floating bars, command palette, version history. Tabs and groups with nothing left in them go too.

```ts
const editor = new WordCanvas({
  container,
  features: { captions: false, mailMerge: false },
  onFeatureUsed: (feature) => stats.count(feature),
});
await editor.setFeatures({ mailMerge: false }); // later; replaces what was set before
```

| Key | What it is |
| --- | --- |
| `captions` | Captions, lists of figures, cross-references, equation numbers, heading numbers |
| `mailMerge` | The Mailings tab |
| `compare` | Review ▸ Compare, and "Compare with now" of the version history |
| `citations` | Sources, citations, bibliographies |
| `watermark` | Layout ▸ Watermark. In a document that has one, it stays, and only removes it |

- All are on unless they are `false`.
- **Documents stay as they are.** Captions and citations that are in one are shown, numbered, printed and saved as before.
  They can be deleted, and lists of them updated.
- **Your own calls work all the same**: `compareWith()` compares, also with `compare: false`.
- `onFeatureUsed` says that somebody used a feature: put in a caption, list, cross-reference, number, citation,
  bibliography or watermark, finished letters, or saw a comparison, also one of `compareWith()`. It is called at most once for each while the editor
  lives, and not for undo, for opened files or for what others do. It is told the name of the feature, nothing else.
- To move or remove single buttons of the ribbon, see [RIBBON.md](RIBBON.md).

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

- In a collaborative document people can cite once the server speaks version 2 of the [protocol](PROTOCOL.md): an older one
  would lose the sources.
- In the numbered styles people choose whether sources are numbered as they are cited, which is the default, or by the
  alphabet: under "Sources", and on the bar of a selected list. It is kept in the document, for everybody. By the alphabet,
  Ukrainian sources come first, in the order of the Ukrainian alphabet, then others in Cyrillic letters, then those in Latin
  ones, then the rest. An entry goes by what it begins with, so in ДСТУ 8302:2015 a work of four authors by its title. Whether a
  source in Cyrillic letters is Ukrainian is told by its `language`, or else by the letters of its title. Editors and servers up to
  0.19 and 0.5 keep the choice, but number as cited; choosing another style there takes it away.
- Word can make neither ДСТУ 8302:2015 nor a numbered list by the alphabet. In the Word files of such documents the citations and the list
  are locked, so that Word leaves them as they were saved. What it means for people: a source that they add in Word shows there as
  (Зима, 2019), and isn't in the list, until the file is opened here again. Whoever wants Word to work them out presses Ctrl+Shift+F11 on them
  (Ctrl+A for all), and then F9. In all other styles Word updates them as its own. Locks that somebody else put into a file are kept.
- A `Source` is close to CSL-JSON. `parseCslJson`, `parseBibtex` and `parseRis` of `@forevka/wordcanvas/citations` make
  one from what most services return, and they run on Node too. `readSources` reads any of the three and also says how
  many entries it left out (`skipped`), because nothing in them names a work.
- If a promise is rejected, the user reads that it didn't work right now. Tell them more yourself if you can.
- The box that cites has "Keep in my library" for a source that was looked up or typed in. It is ticked until the user
  unticks it, so `add` may be given a source that the library has already.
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
