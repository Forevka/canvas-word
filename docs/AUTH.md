# Who can open a document

The collaboration server has no user accounts. Your app already knows its users, so
it decides who may open a document and tells the server with a signed token. The
editor only carries the token across.

```
 your page ──getAuthToken──▶ your backend ──signs──▶ token
     │                                                 │
     └──▶ editor ───────── token ─────────▶ collaboration server ── checks, enforces
```

## Choose a mode

Set `AUTH_MODE` on the server. In production it won't start until you do.

| `AUTH_MODE` | Who can open a document |
|---|---|
| `token` | Whoever your backend signs a token for |
| `open` | Anyone who knows its id, with full write access, under whatever name they give. For demos and development |

With `token`, also set `AUTH_SECRET` to at least 32 random characters
(`openssl rand -hex 32`) and give your backend the same value. Keep it off the page.

If the editor runs on another origin than the server, set `CORS_ORIGIN` as well.

## In the page

```js
new WordCanvas({
  container,
  backendUrl: "https://docs.example.com",
  docId,
  getAuthToken: async ({ docId, create }) => {
    const res = await fetch(`/api/doc-token?doc=${docId}&create=${create}`);
    return res.ok ? res.text() : "";
  },
});
```

The editor calls it when it opens or shares a document, and again before the token
expires, so tokens can be short-lived without interrupting anyone.

Answer within 30 seconds. After that the editor takes it for a lost connection: opening the
document fails with `loadError`, and an open one reconnects and asks again. If somebody
has to sign in first, return `""` and do that on `authError`, instead of waiting for them here.

`create: true` means the user is sharing a document that isn't on the server yet,
under an id the editor just made up. Record who owns it, then sign for `write`.

Events tell your page what happened: `authError` (401: sign in again, 403: no access),
`loadError`, `connectionChanged`, and `refused` for a comment that the server didn't take
([EMBEDDING.md](./EMBEDDING.md#working-with-a-server)).

## The token

A standard JWT signed with HS256, so any JWT library can make one.

| Claim | | |
|---|---|---|
| `sub` | required | The user's id in your app |
| `doc` | required | The document id. `"*"` covers every document in the namespace; don't give that to a browser |
| `role` | required | `read`, `comment` or `write` |
| `exp` | required | Expiry in seconds since 1970, at most 24 hours ahead. A few minutes is plenty |
| `name` | | Shown on the caret, comments and history. Or `given_name` and `family_name` |
| `ns` | | Namespace, if you keep several apps or customers apart on one server |
| `history` | | `false`: only the document as it is now. See [below](#without-the-history-or-the-comments) |
| `comments` | | `false`: no comments. Only together with the role `read` |

The clock of the user's computer doesn't matter. The editor renews a token half a minute before it
runs out, or two thirds through if it lasts less than 90 seconds. With `@forevka/wordcanvas-server` up to 0.3.0, give it
an `iat` (when it was made, in seconds) as well. Without that a wrong clock renews it too often or
too late, and one that lasts less than a minute can run out.

**Node.js**

```js
import { createHmac } from "node:crypto";

const enc = (v) => Buffer.from(JSON.stringify(v)).toString("base64url");
export function docToken(user, docId, role) {
  const claims = { sub: user.id, name: user.name, doc: docId, role, exp: Math.floor(Date.now() / 1000) + 300 };
  const data = `${enc({ alg: "HS256", typ: "JWT" })}.${enc(claims)}`;
  return `${data}.${createHmac("sha256", process.env.AUTH_SECRET).update(data).digest("base64url")}`;
}
```

**C#** (`System.IdentityModel.Tokens.Jwt`)

```csharp
var key = new SymmetricSecurityKey(Encoding.UTF8.GetBytes(config["AUTH_SECRET"]));
var token = new JwtSecurityToken(
    claims: new[] {
        new Claim("sub", user.Id), new Claim("name", user.Name),
        new Claim("doc", docId), new Claim("role", "write"),
    },
    expires: DateTime.UtcNow.AddMinutes(5),
    signingCredentials: new SigningCredentials(key, SecurityAlgorithms.HmacSha256));
return new JwtSecurityTokenHandler().WriteToken(token);
```

[`examples/embed-auth`](../examples/embed-auth/server.mjs) is a complete host app.

## What each role can do

| | `read` | `comment` | `write` |
|---|---|---|---|
| See the document, comments, history; export | ✓ | ✓ | ✓ |
| Comment, resolve threads; edit and delete own comments | | ✓ | ✓ |
| Edit; suggest, accept and reject; add images; name and restore versions | | | ✓ |
| Delete anybody's comments and threads (never reword them) | | | ✓ |

The server enforces these for every request and socket message, and takes the author
of each edit and comment from the token, whatever the client claims. Putting a Word file in the place of a
document isn't up to a role: that takes an API key or a dashboard admin (see below).

**Suggest-only is not enforced by the server.** You can restrict the editor with
`allowedModes: ["suggest", "view"]`, but a suggested insertion is ordinary text in the
document until it is accepted, so the server can't tell it from a direct edit. Someone
with a `write` token and their own client could edit directly.

## Without the history or the comments

A role says what somebody may do, and `read` includes everything there is to see: also text
that was removed long ago, the names of versions, who edited when, and the comments. For a
public link that is often too much. Two claims leave it out:

```js
{ sub: "guest:…", doc: docId, role: "read", history: false, comments: false, exp }
```

- **`history: false`** goes with any role. Versions, activity, `GET /docs/:id` and copies of an
  earlier version answer 403, and so does `/changes` for anything before the version the
  editor was given. Edits still arrive live, so what is removed while somebody has the
  document open, they have seen. The editor hides the version history, the activity and
  "Compare with an earlier version". Notes, fields and content controls of removed text are
  left out of the document as well. So is a source that came with a citation once no text
  cites it, unless the bibliography lists all sources. Sources that somebody added under
  "Sources", imported or brought in with a file are always there, cited or not. Three things
  show such a left-out source after all: correcting, merging or deleting it, which arrives
  live like any edit; bringing back an earlier version, which keeps every source; and a
  writer without the history who cites it by its tag or lists all sources, since everybody
  has to see the same list. In a document that was opened from a Word file and stored by 0.13
  or before, Word's own list of sources goes to everybody whole until somebody adds a source.
- **`comments: false`** leaves comments out of the document, its exports and what arrives
  live. Suggestions stay, including the text they would delete, since the document can't be
  read without them. To keep those back too, give out an export instead.
- Without a claim, or with `true`, everything is as before. Any other value, or
  `comments: false` with a role above `read`, makes the token invalid.
- **Upgrade every server before you use them.** One that doesn't know the claims ignores them.
  Give `history: false` only to people whose editor is this version too: an earlier one that
  lost its connection asks for what it missed, is refused, and asks again without end. With
  an editor of an earlier version, undoing a deletion also brings back text without its note.
- An image that was removed can still be fetched by whoever knows its hash.

`authorize` and `restrict` can set `history` and `comments` on what they return.
`GET /docs/:id/info` then says nothing about the last change and the named versions.
What a token withholds, `restrict` can't give back. With `comments: false` the role counts as `read`.

## Guests

Somebody without an account, who came by a public link, gets a token like anyone else. Give
each their own random `sub` that starts with `guest:`, and keep it with them, in a cookie for example:

```js
const id = (cookies.guest ??= `guest:${crypto.randomUUID()}`);
docToken({ id, name: `${askedName || "Guest"} (guest)` }, docId, "comment");
```

- **The server tells people apart by `sub` only.** Two people with the same one are the same person
  to it: each can edit and delete what the other wrote. So never use one `sub` for all
  guests, and never one that a guest can choose.
- **A name proves nothing.** If guests type their own, one can call themselves "Ada Lovelace". Add
  something that a guest can't leave out, as above. Without a name they appear as "Anonymous".
- **Don't let your own users' ids start with `guest:` or `word:`.** The authors in a Word file
  are `word:` and their name.
- Someone who loses the cookie comes back as somebody else, and can't edit what they wrote before.
- Pass the same id and name to the editor as `user`, so that it shows their comments as theirs right away.
- Any number of guests may have a document open. Those who can only read or comment aren't
  added to the server's list of users.

## Your backend talking to the server

Create an API key in the dashboard and send it as `X-API-Key`. It can upload, read,
export, replace and delete every document in its namespace, so keep it on your backend. Deleting a
document, and putting a Word file in its place (`POST /docs/:id/replace`), are
only possible this way: a user's token never allows it, whatever the role. The authors of comments and
suggestions in a Word file are names that the file gives, not people you have verified, so your
backend answers for what it sends. The dashboard's
own login works the same way, and so do size, versions and open connections of documents
(`GET /docs/:id/info`, `POST /docs/info`).

## Several keys, several apps

`AUTH_KEYS` replaces `AUTH_SECRET` with a list. A token names its key in the `kid`
header; without one, every key is tried.

```
AUTH_KEYS=[{"kid":"2026-a","secret":"…"},{"kid":"billing","secret":"…","namespace":"billing"}]
```

- **To rotate a key**, add the new one, switch your backend to it, and remove the old
  one after the longest token lifetime.
- **A `namespace`** is a separate set of documents, images, users, webhooks and API
  keys. A key pinned to one can never reach another. An unpinned key can reach any
  namespace its tokens name, so share it with one party only.
- Dashboard requests act on the namespace in the `X-CW-Namespace` header, or `default`.

**Taking access away.** An open connection's token or API key is checked again every minute
(`AUTH_RECHECK_MS`), so removing a key from the list, revoking an API key or a changed
answer from your own function also reaches whoever is connected. If the check itself fails,
they stay.

To check credentials some other way, start the server from code with your own function
(see the [server package](../backend/README.md)):

```ts
createApp(store, {
  authorize: async ({ token, docId, headers }) => {
    const session = await lookUp(token);
    return session && { namespace: "default", docId: docId!, role: "write", user: session.user };
  },
});
```

## Other things worth setting

- **`EXPORT_LINK_SECRET`** (or else `ADMIN_TOKEN_SECRET`) also signs what lets an editor without
  a right to the history catch up. When it changes, those have to load the document again.
- **Download links in webhooks** are signed and expire after 24 hours
  (`EXPORT_LINK_TTL_MS`). They work without any other credential until then, but give
  the document without its comments and suggestions: `?tracked=keep` needs a token or key.
- **`DOCUMENT_RETENTION_DAYS`** deletes documents nobody has touched for that long.
  Off by default. Use it on an open demo server.

## Switching an existing server to tokens

Existing documents and images stay available in the `default` namespace. Deploy your
token endpoint and `getAuthToken` first, since an open server ignores tokens; then
change `AUTH_MODE`. Editors that are open at that moment lose access until reloaded.
