# @forevka/wordcanvas-server

The collaboration server for [@forevka/wordcanvas](https://www.npmjs.com/package/@forevka/wordcanvas):
live editing, comments, version history, images, and DOCX/PDF import and export.
MIT licensed. Needs Node 20 and Postgres.

The editor works without it. Add it when several people edit the same document, or when
your backend has to read, create or convert documents.

## Run it

```bash
npm install @forevka/wordcanvas-server
export DATABASE_URL=postgres://user:password@localhost:5432/canvasword
export AUTH_MODE=token AUTH_SECRET=$(openssl rand -hex 32)
npx wordcanvas-server migrate
npx wordcanvas-server
```

Every setting is an environment variable, described in
[env.example](https://github.com/Forevka/canvas-word/blob/main/env.example).
There is also a Docker image, `ghcr.io/forevka/wordcanvas-server`.

| Command | |
|---|---|
| `wordcanvas-server` | Start. `MIGRATE_ON_START=1` updates the database first. |
| `wordcanvas-server migrate` | Update the database. Safe to repeat, and to run while the server runs. |
| `wordcanvas-server move-media` | Move images from Postgres to the S3 storage you configured. |

## Mount it in your own app

`createApp` takes everything a host may want to replace. Here your own sessions decide
who may do what, instead of signed tokens:

```js
import { createApp, createPool, migrate, PgChangeStore } from "@forevka/wordcanvas-server";

const pool = createPool(process.env.DATABASE_URL);
await migrate(pool);

// Stands in for your session store.
const sessions = new Map([["session-of-ada", { id: "u1", firstName: "Ada", lastName: "Lovelace" }]]);

const { app } = await createApp(new PgChangeStore(pool), {
  // `token` is whatever the editor's getAuthToken returned.
  authorize: async ({ token, docId }) => {
    const user = sessions.get(token ?? "");
    if (!user || !docId) return null;
    return { namespace: "my-app", docId, role: "write", user, expiresAt: Date.now() + 3_600_000 };
  },
  admin: false, // no admin panel
  linkSecret: process.env.LINK_SECRET, // signs download links; at least 32 random characters
  onEvent: (event) => console.log(event.type, event.docId),
});
await app.listen({ port: Number(process.env.PORT ?? 8787) });
```

`app` is a [Fastify](https://fastify.dev) instance. Add your own routes, hooks and
plugins in the `configure` option; hooks added there also run for the server's routes.

| Option | Replaces |
|---|---|
| `authorize` | Who may open which document, in which role and namespace |
| `restrict` | Nothing: it sees every valid credential, API keys included, and can lessen or refuse it |
| `mayDeliver` | Nothing: it is asked before every call of a webhook, with the namespace, and answers `false` to [hold it back](#webhooks) |
| `recheckMs` | A minute: an open connection's credential goes through `authorize` and `restrict` again, so that revoking it reaches whoever is connected. 0 turns it off, for tokens that work only once |
| `minProtocol` | 1: editors of every version may connect. Raise it when all of yours are updated ([DEPLOY.md](../docs/DEPLOY.md#closing-tabs-with-an-old-editor)) |
| `rooms` | How instances find each other: `new RedisRooms(url)` to run more than one |
| `onEvent` | Nothing: it tells you about sessions, documents, Word files put in their place, exports and images |
| `onError` | Nothing: it tells you what failed on the server's side, for error tracking |
| `fetch` | How webhooks and fonts are fetched. Pass `publicFetch` if strangers choose the URLs |
| `admin`, `linkSecret`, `publicUrl`, `cors`, `docs`, `trustProxy`, `sessionEndMs`, `suggestionQuietMs` | The settings of the same meaning in env.example |

The store decides where documents are kept. `new PgChangeStore(pool, { media: new S3MediaStorage({ … }) })`
keeps images in object storage. `MemoryChangeStore` forgets everything when the process
ends, which is what you want in tests.

`startMaintenance(created)` empties the trash and removes unused images every few hours;
the command line does this for you.

## Create a document

An id of your choosing (a UUID to keep with your own record), a title, and a token or API
key that allows writing:

```bash
curl -X POST http://localhost:8787/docs -H "X-API-Key: cwk_…" -H "content-type: application/json" \
  -d '{ "docId": "7c0e4a52-8f0b-4c39-9d5e-2f6c1f0f7a11", "title": "Offer", "page": "a4" }'
```

Then open it in the editor with that `docId`. `POST /upload` makes one from a Word file.

`POST /docs/:id/copy` makes one from another: text, styles, settings, headers, sources, fonts and
images, but no history. Everything in the body is optional:

```json
{ "docId": "…", "title": "Offer for Bob", "version": 12, "tracked": "accept", "comments": false, "createdBy": "u1" }
```

`tracked` says what becomes of suggestions: `keep` (default), `accept` or `reject`. Comments stay
behind unless you ask for them. The images stay when the original is deleted. In your own code,
`copyDocument(store, id, options)` does the same.

## Keep a document in step with a Word file

If the file is stored somewhere else and was changed there, put it in the place of the document. People
can have it open meanwhile:

```bash
curl -D - -o report.docx -H "X-API-Key: cwk_…" "http://localhost:8787/docs/$ID/export.docx?tracked=keep"
# x-document-version: 41
# x-document-tag: q0Yw7Hn1cT4mZbX2vK8sLd

# Somebody changes report.docx in Word and saves it.

curl -X POST -H "X-API-Key: cwk_…" --data-binary @report.docx \
  -H "Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document" \
  "http://localhost:8787/docs/$ID/replace?ifTag=q0Yw7Hn1cT4mZbX2vK8sLd"
# {"docId":"…","version":42,"tag":"Zr3kP0sWq8uLx5NfYb1GhA","changed":true,"before":"…","warnings":[]}
```

- **It takes an API key**, or a dashboard admin. A user's token never allows it: your backend answers for the file.
- **What was written or suggested here since the file was saved** isn't in the file, so it goes. With `ifTag`, the
  `x-document-tag` of the export, the answer is 409 instead, with the `version` and `tag` that the document has now.
  The tag changes with the text and with the suggestions, but not with comments, which stay anyway. To go on, export again.
  A document that is deleted and made again with the same id has another tag.
- **The next time that file changes**, send the `tag` of the last answer as `ifTag`, without another export. It is the tag
  of what was stored, so it also tells what people wrote right after that. This holds for `changed: false` too. If you
  sent the file without `ifTag`, export again instead: what people wrote while it was read is in the document, but not
  in your file.
- **Tracked changes that couldn't be kept** as suggestions were accepted. Then `warnings` has one with the code
  `changes-accepted`, here and in the answer of `/upload`: `message` is a sentence for people, `count` says how many,
  and `places` where, such as `[{"place":"text-box","count":3}]`. The message doesn't say that
  the file still has them until you save over it: ask before you do.
- **What people write while the file is being read** is kept, also in a paragraph that the file doesn't have any more.
- **Undo**: `before` is the id of a named version of what there was. Restore it with
  `POST /docs/:id/versions/<version - 1>/restore?named=<before>`.
- **Nothing new in the file**: `changed` is false, there is no `before`, and the version stays.
- **Paragraphs, tables and cells** that are the same as before, or a later form of it, stay the same ones.
- **Comments** stay, with their text and status as they are here. New ones and new replies are added. Those
  deleted here don't come back, and those deleted in Word stay. If the words of a comment are gone, it is where they were.
  If the file gives the time of a comment in another time zone than before, it is the same one only at the same place.
  Otherwise it can be there twice, and one that was deleted here can come back: better than losing a new one.
  The same goes for comments for which the file gives no time.
- **With `&tracked=accept`** the changes tracked in the file are taken as made, and its comments and replies are left out;
  `warnings` says so. Those that are here stay. By default (`keep`) both are read.
- **Suggestions** become those of the file. An export without `tracked=keep` has none, so they go.
- **The authors** of comments and suggestions in a file are names that the file gives, not people that anybody has
  verified. Whoever can edit the file can put any name there.
- **What a Word file can't hold**, such as blocks of your own, stays where it was. To tell that from what was deleted in
  Word, the document is written as a file for comparison. If that fails, nothing is replaced: 503 if it is worth
  trying again, 422 if this document can't be written as a file at all.
- **Webhooks**: none for the comments and suggestions that come with a file, or that it settles.

In code it is `replaceWithDocx`, and `onEvent` gets `document.replaced`.

## Ask about documents

| | | Needs |
|---|---|---|
| `GET /docs/:id/text` | `{ docId, version, text, words, truncated }`, for a search index. A line for each paragraph and table row, tabs between cells, notes at the end; no hidden text, headers or footers. Counts what is suggested as accepted, or with `?tracked=reject` as rejected. `?max=` limits the characters | `read` |
| `GET /docs/:id/info` | Title, creator, size in bytes (snapshots, changes, images), versions, last change and who made it, open connections | an API key |
| `POST /docs/info` | The same for up to 200 documents: `{ "ids": ["…"] }` gives `{ "documents": […] }`, without those that don't exist | an API key |
| `GET /docs/:id/pages/:page/image` | [A page as a picture](#show-a-page-as-a-picture) | `read` |

The text of a document that hasn't changed comes from memory, so asking again is cheap. An answer of 422 means that
this version of the document has no text to give, because it takes over 20 seconds to work out or is too long: leave it
until its version changes. 503 means that the server is busy, or that it failed once and isn't sure why: try again in a
minute.

## Show a page as a picture

For a list of documents in which people see what each one looks like:

```bash
curl -D - -o page.png -H "Authorization: Bearer $TOKEN" "http://localhost:8787/docs/$ID/pages/1/image?width=480"
# content-type: image/png
# etag: "q0Yw7Hn1cT4mZbX2vK8sLdU3aEf-1-480"
# x-document-version: 41
```

- **It looks like the page in `/export.pdf`**: without suggestions and comments, and with the same fonts. `width` is 64 to
  1600 pixels (480 if you don't say), and the height follows from the page. A page that is more than four times as high as
  wide gives a narrower picture.
- **Keep it with its `ETag`** and send that as `If-None-Match`: the answer is 304 until somebody changes the document,
  comments included, and costs next to nothing. A date in a header is the one of the day the picture was drawn. There is no
  `ETag` as long as an image of the page hasn't been uploaded, or one of the document's own fonts can't be had: all of them
  together have 5 seconds, and one that failed is tried again after a minute.
- **Only the beginning of a long document is laid out**, as far as the page takes it, so the first page of 300 is there about as
  soon as that of one. Where the page says "1 of 300", the picture says "1 of …". If that page or one before it
  has a table of contents or a reference to another page, or headers of the document show the name of the chapter, all of it is
  laid out, and the numbers are right. `x-page-count` is there if the number of pages came to light, and `x-page-empty: true`
  if nothing is to be seen on the page: you may want to show something else than a white sheet then.
- **Pictures are drawn one after another** and share the processes for files (`EXPORT_CONCURRENCY`), so that a page full of them
  doesn't slow down those who write. Load them as they come into view, and stop the requests that nobody needs any more:
  they aren't drawn.
- **503** comes with `Retry-After`, in seconds: 40 are waiting already, it would take over half a minute, or this one failed and it
  isn't sure why. **422** means that this version of the document can't be drawn, because it took over 15 seconds twice, or takes too much
  memory: leave it until the document changes. That goes for every width, and mostly for the pages after this one too. **404** has the `code` `no-such-page` if there is a document, but no such page.
- **The server keeps no pictures.** It remembers in memory which ones it couldn't draw, as a hash of the document's id and
  revision with the number of the page, for up to 10,000 and until it is restarted. That says nothing about the document, and a new document with the
  id of a deleted one has other hashes.
- **Suggestions are left out for everybody**, whatever they may see: what somebody suggests to insert isn't there, and what
  somebody suggests to delete still is.
- **Very large images are left out**, as an empty box: more than 53 million pixels, a PNG of more than 20 million, and what goes
  beyond 64 MB on one page.

A [download link](../docs/AUTH.md) is for the files and doesn't open pictures. In a browser, `<img>` can't send a token: fetch the
picture and use `URL.createObjectURL`, or let your backend pass it on.

## Webhooks

Add one in the dashboard or with `POST /admin/webhooks` (`{ "url", "secret", "events" }`). It gets the
events it lists, or all of them, those of later versions included, with `["*"]`. Without `events` it
gets `document.session_ended` only. `PATCH /admin/webhooks/:id` changes them.

| Event | When |
|---|---|
| `document.session_ended` | The last person left. With download links |
| `comment.created` | A new thread. Not for a copy of one, pasted with its text |
| `comment.replied` | A reply. It also opens a resolved thread again, without `comment.reopened` |
| `comment.resolved`, `comment.reopened` | |
| `comment.mention` | A new comment mentions somebody. Sent besides `comment.created` or `comment.replied` |
| `suggestion.created` | Somebody made suggestions, and has stopped |
| `suggestion.resolved` | Somebody accepted or rejected suggestions, and has stopped |

An event about a comment says whom to tell:

```json
{
  "id": "5f0c…", "event": "comment.replied", "docId": "7c0e…", "title": "Offer", "createdBy": "u1",
  "threadId": "t1", "commentId": "c2",
  "by": { "id": "u2", "name": "Bob" },
  "text": "Is this still right?", "quote": "due in May",
  "participants": ["u1"], "mentions": [],
  "ts": 1790000000000
}
```

- `participants` are the ids of those who had written in the thread before, `by` possibly among them.
  `mentions` are the ids of those the new comment mentions. The client names them, so check that they may open the document.
- `quote` is the passage the thread is about. It ends after 500 characters and `text` after 2000, with "…". When a thread is resolved or
  reopened, `text` and `commentId` are those of its first comment.
- `id` and `name` in `by` are empty if nobody is known: a request with an API key that names no author.
- `comment.mention` has the same fields, but `mentions` has whole people (`id`, `firstName`, `lastName`),
  and there are `author` and `body`, the text in full.

Suggestions are counted, not listed: `{ id, event, docId, title, createdBy, by, count, authors, ts }`.
`authors` are the ids of those whose suggestions they are. The event comes when the person in `by` has
left the document alone for two minutes (`SUGGESTION_QUIET_MS`), or when the session ends. What they
took back in the meantime isn't counted. It doesn't say whether suggestions were accepted or rejected.

Verify a request with its `X-CW-Signature` header: `sha256=` and the HMAC-SHA256 of the body with your
secret, in hex. However many servers you run, each event comes from one of them.

Answer with a 2xx within 15 seconds. **If you are away**, it is tried again: after 1 s, 5 s, 25 s, 2 min and
10 min, so six times within about 13 minutes.

- That goes for no connection, no answer in time, 408, 429 and 5xx. Anything else is final. A `Retry-After`
  can make a pause longer, up to 10 minutes. `WEBHOOK_MAX_ATTEMPTS`, `WEBHOOK_BACKOFF_BASE_MS` and
  `WEBHOOK_BACKOFF_MAX_MS` change the number and the pauses, each five times as long as the one before.
- **An event can arrive twice**, when your answer got lost. Its `id` and body are the same each time, so remember the `id`.
- **An event can arrive before an earlier one** that is being tried again. Go by its `ts`, or fetch what is true now.
- What waits is in the database, not in memory. It survives a restart of this server, and another instance takes
  over what one left behind. Each instance tries again at most 5 at a time for one webhook, 20 for one namespace
  and 100 in all. Namespaces take turns, so one whose receivers don't answer doesn't hold up the others. After a
  day they are given up.
- A webhook that you delete or switch off isn't called any more, nor for an event it no longer lists, nor about a
  document that was deleted or put in the trash meanwhile.
- **To hold back what a suspended customer would get**, pass `mayDeliver: (namespace) => boolean` to `createApp`; it can
  be async. It is asked before every call: the first, later ones, tests, and those sent again by hand. `restrict`
  only sees requests to the server, not these. After `false` the event is dropped: the log says "not sent: webhooks are
  held back here", nothing sends it later by itself, but `resend` can while its contents are kept. If `mayDeliver` throws,
  takes over 15 seconds or answers with anything but `true` and `false`, `onError` hears of it, and the event waits a minute without that counting as a try, for a
  day at most. It is called often, so answer from memory.
- `GET /admin/webhooks/:id/deliveries` and the dashboard show each delivery with the number of tries, how the last
  one went, and when the next is (`retryAt`). `POST /admin/deliveries/:id/resend` sends one again at once.

## Namespaces

Each document, user, image, webhook and API key belongs to a namespace, and nothing of
one can be reached from another. Use them to keep customers or environments apart.
`store.scoped("customer-7")` gives you the store of one.

## More

- [Permissions and tokens](https://github.com/Forevka/canvas-word/blob/main/docs/AUTH.md)
- [Deploying: backups, several instances, object storage](https://github.com/Forevka/canvas-word/blob/main/docs/DEPLOY.md)
- [The protocol](https://github.com/Forevka/canvas-word/blob/main/docs/PROTOCOL.md), and the HTTP API at `/swagger` on a running server
