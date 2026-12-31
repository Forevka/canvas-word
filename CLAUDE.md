# canvas-word

A Word-class editor that paints to canvas, and the server for writing together. Published as `@forevka/wordcanvas` and
`@forevka/wordcanvas-server`. The way a change ships is in [docs/SDLC.md](docs/SDLC.md): follow it, with its Definition of Done. How the layers fit:
[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md). What we do with each element of a Word file: [docs/OOXML_COVERAGE.md](docs/OOXML_COVERAGE.md).

**This repository is public.** No customer, no server address, no key, and no Word file that somebody else wrote, in code, tests, issues, pull
requests or logs. Services built on these packages aren't mentioned outside `docs/` and `.github/`; CI checks that. Dependencies go one way.

| | |
|---|---|
| `shared` | The document model, its operations, and how operations of several people are merged. Editor and server both run it |
| `frontend` | The editor: layout, painting, Word and PDF files, the builder. The demo |
| `backend` | The server: stores changes, merges them, exports. Postgres, Redis when there are several |
| `dotnet` | The same builder for C# |

## Working

On a fresh Linux machine run `bash scripts/cloud.sh` first, and export what it prints. Then:

```bash
npm run typecheck
(cd frontend && npx vitest run src/layout)          # one folder or file while you work; the same in shared and backend
npm test                                            # everything
npm run build:dist -w @forevka/wordcanvas           # before the next four
npm run check:embed                                 # the package as an embedder gets it, in a browser
npm run check:collab                                # several browsers in one document
npm run check:touch                                 # fingers, zoom and canvas sizes, at the size of phones and tablets (docs/MOBILE.md);
                                                    # wants `npx playwright install --with-deps webkit` once
npm run build -w @forevka/wordcanvas-server && npm run check:server
```

`shared`, `frontend` and `backend` can be tested side by side. The packages take part in each other through npm workspaces: `build:dist` wants an
`npm ci` made in this very checkout, not links into another one.

## What must hold

- **Nothing anybody typed disappears without a word.** Two people in one paragraph, undo, a lost connection, a version restored. Where text can't be
  kept, the person is told. The random tests in `shared` (`*.fuzz.test.ts`) look for this: a change of an operation runs them.
- **A document is read by older editors too.** A new kind of operation or a new meaning of an old one needs a higher protocol, or old tabs lose text.
- **What we can't show, we keep.** A part of a Word file that we don't understand goes back into the file as it was, or there is a warning.
- **Word opens what we save.** Our own importer forgives too much to prove it. CI validates against the schema; for a new construct, try real Word where
  there is one, and say so in the pull request when nobody has.
- **The host decides.** Whoever embeds the editor can switch off, replace or style what it brings. A new thing on screen gets a setting, a type in
  `frontend/types`, and a line in [docs/EMBEDDING.md](docs/EMBEDDING.md).
- Pages break in the same places on every machine. Layout measures the fonts that come with the package, so a font that is missing or late moves text.

## What we learned the hard way

- Page counts are only comparable for files that Word itself wrote. Files of other programs have quirks, and prove that we open and keep them.
- Word wants a full GUID in `w15:docId`, relationships beside every part that has links, and elements in the order of the schema. It refuses the
  whole file otherwise, without saying why.
- Text runs from right to left need their own `w:rtl`. Merging runs that differ in it changes the order of words.
- A test that waits a number of milliseconds fails on GitHub. Wait for the thing itself.
- Dragging can't be driven from a script here; clicks and keys can. See "Known harness constraints" in the SDLC.

## Releasing

A merged pull request that raises the version in `frontend/package.json` or `backend/package.json` publishes that package. A higher version in
`frontend/package.json` also puts the demo online. Don't raise one unless it is meant to go out, and never push a tag. [docs/DEPLOY.md](docs/DEPLOY.md)
