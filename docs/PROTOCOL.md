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
cells at the same time, the later one's cells stay, with the text of both.

Known limits: when two people merge the same cells and both undo it at once, a word can be there
twice, or stay though it was undone. When somebody joins two paragraphs while another person moves
the page that one of them is on, the joined paragraph can stay behind, also when joining them undoes
an Enter. No text is lost. Pasting over a cell replaces what somebody types in it at that
moment. `insertTableColumn` and `removeTableColumn` count the cells of each row, without those that a cell
of an earlier row covers, and `insertTableRow` doesn't make a cell go on through the new row: that is
how they were released. So where cells are merged, the editor and the `DocumentEditor` send a
`setTableStructure` with the right rows instead (`lineOpFor` in `shared/src/transformTables.ts`).
Column widths can depend on who was first when two people change columns at once.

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
its author typed stays, and only that can still be deleted by them. Whoever has edits of their own
waiting when such a `setDocument` arrives takes back what they decided about suggestions meanwhile
and loads the comments and suggestions again. (An editor from before version 2 doesn't, so
let people reload it after the update.)

If others keep storing something in the document, or finding out where comments were at a version
from very long ago takes more than a minute, the restore is answered with 503 and changes nothing.

## Opening a document

1. `GET /docs/:id/document` returns `{ doc, version, role, cursor }`, and `history: false` or
   `comments: false` if you may not have those.
2. Connect to `/ws?doc=<id>` and send `hello`.
3. On `ready`, fetch `GET /docs/:id/changes?since=<version>&cursor=<cursor>` if `head` is not
   your version, then `GET /docs/:id/review`.

The cursor stands for the version it came with, and stays valid. With `history: false`,
`/changes` answers 403 without one, or if `since` is before its version. Keep the first one:
it is good for every later version too. `POST /docs` returns one as well.

With `comments: false` you get no `review` messages about comments, only those about
suggestions. When `comments` changes, fetch `/review` again.

From `ready` on, nothing is missed: what happens before it is in the changes you fetch,
and what happens after it arrives on the socket. The two can overlap; skip any change
whose `seq` is below your version. If one arrives whose `seq` is above it, fetch the ones
between. That is normal when several server instances work together.

## Messages

JSON objects with a `type`, one per WebSocket message. Ignore types and fields you don't
know.

### Client to server

| `type` | Fields | |
|---|---|---|
| `hello` | `protocol`, `siteId`, `token?`, `user?` | The first message. `siteId` identifies this tab. The server uses `user` only if it is open; otherwise the token says who you are. |
| `auth` | `token` | A fresh token for the same user, before the current one expires. |
| `submit` | `change` | One at a time: wait until it comes back before sending the next. |
| `review` | `review` | `{ id, op, dependsOnSeq }` |
| `presence` | `selection` | Your caret, or null. |

### Server to client

| `type` | Fields | |
|---|---|---|
| `ready` | `protocol`, `role`, `head`, `history?`, `comments?`, `expiresAt?` | You are in. Sent again after `auth`, and when your `role`, `history` or `comments` changes. The latter two are only there when `false`. |
| `roster` | `entries` | Who else is here, in answer to `hello`. |
| `change` | `change` | Accepted, with its `seq`. Your own come back too, which is the confirmation. |
| `review` | `review` | Somebody else's. |
| `reviewAck` | `reviewId` | Yours is stored. |
| `presence` | `siteId`, `user`, `selection` | |
| `leave` | `siteId` | |
| `error` | `code`, `message`, `changeId?`, `reviewId?` | See below. |

### Losing the connection

Send whatever was not confirmed again, **with the same `id`**. The server stores each id
once and confirms a repeat without telling the others again.

An `error` with a code of 500 or above means the server failed: keep the edit and try
again, waiting longer each time. If the same one keeps failing for minutes while you get
in, it always will: say so, and let people save their text. Below 500 it refused, and sending the same thing again will not help.

### Close codes

| Code | Meaning | What to do |
|---|---|---|
| 4401 | No valid token, or it expired | Reconnect with a new one |
| 4403 | The token doesn't cover this document | Stop |
| 4404 | No such document, or it was deleted | Stop |
| 4426 | This client is too old for the server | Stop, and ask the user to reload |
| 1012 | The server restarts, or wants you to catch up | Reconnect |
| 1013 | The server can't let you in right now, for example because of a limit | Reconnect after a while |

Reconnect after anything else as well, waiting longer each time.

## Versions of the protocol

`hello` and `ready` each carry the sender's `protocol`. The current version is **2**, and
a client that sends none is taken to speak version 1.

| Version | New in it |
| --- | --- |
| 2 | The operations `setWordGoal`, `setTocList`, `setWatermark`, `setSource` and `setCitationSettings`. A `setBookmark` is rewritten for edits that came first, as positions are; when a paragraph is split as somebody gives it a section break, that stays with the second half only. The runs of a `setRuns` can be longer or shorter than its `range`, as when a note's number goes from 9 to 10, and positions after them move along. Operations that carry rows of a table, or move a block, are rewritten with what others did in it. An `insertText` or `insertRuns` can name the suggested insertion that its text is part of (`suggestion`), and a suggestion can have `parts` and `exact` ([REVIEW.md](REVIEW.md#51-anchor-rebasing--mirror-rebasebookmarks)): text typed beside or within a suggestion is no longer part of it. An older client makes the same document of it; until it is reloaded, accepting or rejecting there takes that text along. |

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
- **Update the server first,** then the editor. An editor that finds an older server in
  `ready` must not send it anything that version doesn't know.

The numbers are `PROTOCOL_VERSION` and `MIN_PROTOCOL_VERSION` in
[`shared/src/protocol.ts`](../shared/src/protocol.ts).
