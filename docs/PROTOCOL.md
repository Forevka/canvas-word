# The collaboration protocol

What the editor and the server say to each other, for anyone who writes another client,
puts a proxy in between, or changes either side. The HTTP API is described by the server
itself: `/swagger`, or `/openapi.json`.

Types named here (`Change`, `Op`, `ReviewOp`, …) are defined in [`shared/src`](../shared/src).

## The model

A document is a **snapshot** plus a numbered list of **changes**. A change is a list of
operations made on some version of the document. The server decides the order: it accepts
a change, rewrites its operations if others came first, and gives it the next number,
`seq`. Applying the changes in that order gives everyone the same document.

`version` counts the changes a document contains, so the change with `seq` 7 turns
version 7 into version 8. The newest version is the `head`.

An operation whose target no longer exists does nothing. Every client and the server
must agree on this, because it is what makes the result the same for everyone.

A stored document can hold something malformed, such as `null` in place of a block. It
stays as it is in the snapshot and in what the server sends. Whoever shows, exports or
compares the document puts it right first (`soundDocument`), and so does an operation that
fails because of it, which is then tried once more on the document put right.

The server refuses an operation that lacks what it can't do without, such as an
`insertText` without a place, and one on comments and suggestions likewise. It also refuses
one whose blocks, rows, cells or runs aren't any, such as `null` in place of a block in a
cell: older editors could change nothing in the document after it. It accepts other malformed
content, such as a style without a font, because an editor copies that from the document, and
types of operations that it doesn't know.

A `setParaStyle` with the record of a section (`sectionBreak`) names in `breakChanges` which
properties of it the edit changes. The server uses that to keep what somebody else changed in
the same section meanwhile. What it stores is the whole record, so a version that doesn't know
the field gets the same document. Without the field, the later record replaces the earlier one.
`changes` in `setSectionProps` is the same for the last section, whose setup is the document's.

An `insertBlock` names in `after` and `before` the blocks it goes between, with `null` for the start
and the end. If others have changed the document meanwhile, the server uses them to work out `index`
anew before it stores the operation. Carrying it out goes by `index` alone. Without the names, a block
can land beside its place when somebody divides, joins or removes paragraphs further up.

`setTableStructure` and `setTableRow` carry the rows of a table with all the text in them. What
others did in the table meanwhile is worked into those rows, or carrying the operation out
would undo it. `change` says what in the rows is new: properties of cells, blocks, added rows,
settings of the row, which cells were merged, or a row or column that goes out or comes in.
The server and the editors use it to combine two such operations. Applying one doesn't look at
it, so a version that doesn't know the field gets the same document. Without it, all of the
rows count as new, and the later of two replaces the earlier. When two people merge or divide
cells at the same time, the later one's cells stay, with the text of both. No operation names a
paragraph in a table within a table: `blocks` names that table, and `texts` holds, in order, the
`deleteRange`, `insertRuns` and `setRuns` that make its new text of the old. With `texts` in both,
both are carried out, and comments and suggestions there move along.

Known limits: when two people merge the same cells and both undo it at once, a word can be there
twice, or stay though it was undone. When somebody joins two paragraphs while another person moves
the page that one of them is on, the joined paragraph can stay behind, also when joining them undoes
an Enter. No text is lost. Pasting over a cell replaces what somebody types in it at that
moment. `insertTableColumn` and `removeTableColumn` count the cells of each row, without those that a cell
of an earlier row covers, and `insertTableRow` doesn't make a cell go on through the new row: that is
how they were released. So where cells are merged, the editor and the `DocumentEditor` send a
`setTableStructure` with the right rows instead (`lineOpFor` in `shared/src/transformTables.ts`).
Column widths can depend on who was first when two people change columns at once. If the last two
columns are deleted at the same time, one of them stays: the server leaves the later operation out.

Undoing the formatting of some words puts back how they were, also what somebody else has set on the
same words since: a `setRuns` carries whole styles, not single properties.

An editor up to 0.13 doesn't know `change`, so while a tab with it is open, what is typed in a table
can get lost when somebody else changes that table at the same moment. Setting
[`minProtocol`](DEPLOY.md#closing-tabs-with-an-old-editor) to 2 closes such tabs.

A block is moved with a `removeBlock` and an `insertBlock` that both say `moved`. What others do
in the block meanwhile is worked into the one that is put in again, and comments and bookmarks
stay on it. If two people move the same block, it goes where the later one puts it; if one of them
deletes it, it is gone. A paragraph that somebody joins with another one meanwhile is not moved,
nor is a block that somebody puts between the moved ones at that moment.
`index` in a `removeBlock` or `splitParagraph` is the place of that block, for finding the right
place of others that are moved or inserted at the same time. A version that doesn't know these
fields gets the same blocks, but its bookmarks on a moved block go to the next one until it loads
the document again.

Two people can insert text at the same place at the same moment. The one who was first gets the front, unless
one of the operations says `continues`: then that text goes first. Set it on an `insertText` or `insertRuns` right
behind what the same person has typed before, if that text is still there, and only to a server of version 2. Without it, the
letters of two people who type at one spot get mixed. For the same reason, leave a caret that is at the end of its
owner's text in front of what others insert there, and let any other caret go along. Applying an operation doesn't look at `continues`.

An `insertRuns` with `back` puts text back that was deleted: comments and bookmarks that were on it
are on it again ([REVIEW.md](REVIEW.md#51-anchor-rebasing--mirror-rebasebookmarks)). Set it only when undoing a `deleteRange`.

Comments and suggestions are a separate layer with its own list of operations. Each says
which version its positions refer to (`dependsOnSeq`). If that is an old one, the server moves
them to a newer one before it stores the operation, or refuses it with 409 if their text is gone.

Restoring a version is a `setDocument` whose `siteId` is `server`, followed by the operations that
open its suggestions again, remove later ones, and put comments where their words are in it. All of
that is stored together. What somebody did to a suggestion before that, or suggested, and arrives
after it is refused with 409: they have to look at the suggestions again.

Its `replaced` names the paragraphs and tables that say something else than right before. An edit
from before the restore takes no text away in those, since its positions mean nothing there; what
its author typed stays, and only that can still be deleted by them, unless the restored version
doesn't have that paragraph: then it is lost, and the editor shows it to them so that they can copy
it. `kept` says what those paragraphs still have of their text before: `length` letters of it, and the
`stretches` of it (`was`: where in the old text, `is`: where in the new one). What was typed goes between the
same words by that. Whoever has edits of their own waiting when such a `setDocument` arrives takes back what they
decided about suggestions meanwhile and loads the comments and suggestions again. (An editor from
before version 2 doesn't, so let people reload it after the update.)

If others keep storing something in the document, or finding out where comments were at a version
from very long ago takes more than a minute, the restore is answered with 503 and changes nothing.

`POST /docs/:id/replace` puts a Word file in the place of the document, and everybody gets the same as for
a restore: one `setDocument` by the site `server` with `replaced` and `kept`, and what makes the suggestions
those of the file and adds its comments. Only a server-side credential may send it. `?ifTag=` takes the
`x-document-tag` of an export, and the answer is 409 if the document or its suggestions have changed since:
suggestions don't raise the version, so that alone wouldn't tell. The comparison and the storing are one step.
A document made again with the id of a deleted one has other tags. The answer has the `tag` of what was stored, or of
what is there if the file said nothing new, before anybody changes it again: the next form of the same file can be sent
with that, if this one was sent with `?ifTag=`.

## Opening a document

1. `GET /docs/:id/document` returns `{ doc, version, role, cursor }`, and `history: false` or
   `comments: false` if you may not have those.
2. Connect to `/ws?doc=<id>` and send `hello`.
3. On `ready`, fetch `GET /docs/:id/changes?since=<version>&protocol=2&cursor=<cursor>` if `head` is
   not your version, then `GET /docs/:id/review`.

The cursor stands for the version it came with, and stays valid. With `history: false`,
`/changes` answers 403 without one, or if `since` is before its version. Keep the first one:
it is good for every later version too. `POST /docs` returns one as well.

With `comments: false` you get no `review` messages about comments, only those about
suggestions. When `comments` changes, fetch `/review` again.

From `ready` on, nothing is missed: what happens before it is in the changes you fetch,
and what happens after it arrives on the socket. The two can overlap; skip any change
whose `seq` is below your version. If one arrives whose `seq` is above it, fetch the ones
between. That is normal when several server instances work together.

`protocol` is the version that you speak ([below](#versions-of-the-protocol)). Without it you get
what version 1 knows.

## What a document looks like

`GET /docs/:id/pages/:page/image?width=480` gives a page as a PNG, for a list of documents. Pages count from 1. It takes
the right to read, and shows what `/export.pdf` does: no suggestions and no comments. It isn't live. The `ETag` is
another one after every change, comment and suggestion, though the picture shows only the first of these, and
`If-None-Match` is answered with 304 before anything is loaded. The server draws one picture at a time: ask again after
`Retry-After` on 503, and not before the document has changed on 422 ([the server's README](../backend/README.md#show-a-page-as-a-picture)).

## Messages

JSON objects with a `type`, one per WebSocket message. Ignore types and fields you don't
know.

### Client to server

| `type` | Fields | |
|---|---|---|
| `hello` | `protocol`, `siteId`, `token?`, `user?` | The first message. `siteId` identifies this tab. The server uses `user` only if it is open; otherwise the token says who you are. |
| `auth` | `token` | A fresh token for the same user, before the current one expires. |
| `submit` | `change` | One at a time: wait until it comes back before sending the next. |
| `review` | `review` | `{ id, op, dependsOnSeq, seen? }`. `seen` goes with a `setThreadStatus` that resolves a thread: the ids of the comments you show in it. If somebody has added another, the thread stays as it is, and the server stores the status that it has instead of yours. |
| `presence` | `selection` | Your caret, or null. Put `ahead: true` in it while it counts edits of yours that aren't confirmed. |

### Server to client

| `type` | Fields | |
|---|---|---|
| `ready` | `protocol`, `role`, `head`, `maxMessage`, `seen?`, `history?`, `comments?`, `expiresAt?`, `expiresIn?` | You are in. `expiresIn` is how many ms your token still lasts: go by that and not by `expiresAt`, since the clock of a computer can be wrong. `@forevka/wordcanvas-server` up to 0.3.0 doesn't say it. `maxMessage` is how many bytes a message may have; servers before 0.14 don't say it, and take 16 MiB. `seen` is `true` if the server heeds the `seen` of a review op; one that doesn't say so stores `resolved` all the same, and you have to open the thread again. Sent again after `auth`, and when your `role`, `history` or `comments` changes. The latter two are only there when `false`. |
| `roster` | `entries` | Who else is here, in answer to `hello`. |
| `change` | `change` | Accepted, with its `seq`. Your own come back too, which is the confirmation. |
| `review` | `review` | Somebody else's. Ignore one that resolves a thread and has a `seen` in which a comment is missing that you have: either it was stored before that comment, which has opened the thread again, or the thread was already resolved and it changed nothing. |
| `reviewAck` | `reviewId` | Yours is stored. |
| `presence` | `siteId`, `user`, `selection` | Move it along with the changes that come later, but one with `ahead` not with those of the same `siteId`: it counts them already. |
| `leave` | `siteId` | |
| `error` | `code`, `message`, `changeId?`, `reviewId?` | See below. |

### Losing the connection

Send whatever was not confirmed again, **with the same `id`**. The server stores each id
once and confirms a repeat without telling the others again.

An `error` with a code of 500 or above means the server failed: keep the edit and try
again, waiting longer each time but no more than half a minute, for as long as it takes. Say
that it isn't saved, and after some minutes offer people a copy. Below 500 it refused, and
sending the same thing again will not help: what can never be stored gets a 400. A server of
version 1 answers 500 to that as well, so there give up after half an hour.

### What is too large

A server closes the connection with 1009 when a message is larger than `maxMessage`, and so may a
proxy with a lower limit. Don't send the same again. `POST /docs/:id/changes` takes a change with the same `id`,
`POST /docs/:id/review/ops` a comment or suggestion, also with `content-encoding: gzip`. They allow 256 MiB
(`BACKEND_BODY_LIMIT`), and answer 413 above that: then it can't be saved. An editor of version 1
would send it for ever, so when it comes back it gets 4426.

Nothing of a refused change is stored. If yours holds several edits, as after a time without a
connection, send them in smaller changes with new ids, until the one that is refused is by itself.

### Close codes

| Code | Meaning | What to do |
|---|---|---|
| 4401 | No valid token, or it expired | Reconnect with a new one |
| 4403 | The token doesn't cover this document | Stop |
| 4404 | No such document, or it was deleted | Stop |
| 4426 | This client is too old for the server | Stop, and ask the user to reload |
| 1009 | Your message was too large | Reconnect, and send it [another way](#what-is-too-large) |
| 1012 | The server restarts, or wants you to catch up | Reconnect |
| 1013 | The server can't let you in right now, for example because of a limit | Reconnect after a while |

Reconnect after anything else as well, waiting longer each time.

## Versions of the protocol

`hello` and `ready` each carry the sender's `protocol`. The current version is **2**, and
a client that sends none is taken to speak version 1.

| Version | New in it |
| --- | --- |
| 2 | The operations `setWordGoal`, `setTocList`, `setWatermark`, `setSource`, `setCitationSettings`, `setStyle` and `setDefaultStyle`. A `setBookmark` is rewritten for edits that came first, as positions are; when a paragraph is split as somebody gives it a section break, that stays with the second half only. The runs of a `setRuns` can be longer or shorter than its `range`, as when a note's number goes from 9 to 10, and positions after them move along. Text without a `style` that is inserted at the edge of a `setRuns` with a `range` gets the style it would have had after it, if the `setRuns` keeps the length. Operations that carry rows of a table, or move a block, are rewritten with what others did in it. An `insertText` or `insertRuns` can name the suggested insertion that its text is part of (`suggestion`), and a suggestion can have `parts` and `exact` ([REVIEW.md](REVIEW.md#51-anchor-rebasing--mirror-rebasebookmarks)): text typed beside or within a suggestion is no longer part of it. An older client makes the same document of it; until it is reloaded, accepting or rejecting there takes that text along. Text that `continues` what its author typed goes before what others insert there. An older client never says it, and moves its own text as the server does. |

- **Servers support older clients.** People keep a tab open for days, and embedders update
  the editor when it suits them. A server refuses a client only below its
  `MIN_PROTOCOL_VERSION`, or the [`minProtocol`](DEPLOY.md#closing-tabs-with-an-old-editor) that
  its host has set, with close code 4426.
- **A new version is needed** for a change that an older peer would get wrong: a new
  operation type, a different meaning for a field, a different result from rewriting
  operations. A new optional field or message that can be ignored needs none.
- **What an operation does to something new needs a new operation.** An older peer leaves an
  operation that it doesn't know, but carries out one that it knows without looking at new
  fields. Stored documents and logs keep both for good.
- **An older client gets a document that it can follow.** When a change has an operation that version 1
  doesn't know, the server closes the connection of such a client with 1012. In the `/changes` that it
  then fetches, those operations are left out, and the last change ends with a `setDocument` that
  has everything. Versions stay the same, and its own unsent edits stay on top.
- **Styles go one at a time** in version 2. An editor of version 1 sends all that it knows
  with `setStylesheet`. A style that somebody else makes at that very moment is lost then. The text keeps its look.
- **What a 0.13 editor costs while it is open** in a document that others edit at the same moment. It
  moves its own edits past those of others by its old rules before it sends them, and the server can't
  tell the result from what somebody wanted. Text gets lost and cells are doubled more often where
  all have 0.13; with only 0.14, neither came up in thousands of random sessions.
  - Somebody types in a table while it changes another cell, a setting of a row or the lines of that table: the
    typed text is lost.
  - It undoes an edit of a table that others have changed since: a cell or a word can be there twice.
  - Somebody types right beside the number of a note: it shows that as part of the number until it is reloaded.
  - Something changes in a row: "allow row to break" and repeated header rows are gone from it.
  - It adds a column while somebody adds a row: the new cells can be one row off.

  So once all pages of a host have the new editor, set [`minProtocol: 2`](DEPLOY.md#closing-tabs-with-an-old-editor).
  Tabs that are still old are then told to reload.
- **Update the server first,** then the editor. An editor that finds an older server in
  `ready` must not send it anything that version doesn't know.

The numbers are `PROTOCOL_VERSION` and `MIN_PROTOCOL_VERSION` in
[`shared/src/protocol.ts`](../shared/src/protocol.ts).
