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
| `recheckMs` | A minute: an open connection's credential goes through `authorize` and `restrict` again, so that revoking it reaches whoever is connected. 0 turns it off, for tokens that work only once |
| `rooms` | How instances find each other: `new RedisRooms(url)` to run more than one |
| `onEvent` | Nothing: it tells you about sessions, documents, exports and images |
| `onError` | Nothing: it tells you what failed on the server's side, for error tracking |
| `fetch` | How webhooks and fonts are fetched. Pass `publicFetch` if strangers choose the URLs |
| `admin`, `linkSecret`, `publicUrl`, `cors`, `docs`, `trustProxy`, `sessionEndMs` | The settings of the same meaning in env.example |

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

## Namespaces

Each document, user, image, webhook and API key belongs to a namespace, and nothing of
one can be reached from another. Use them to keep customers or environments apart.
`store.scoped("customer-7")` gives you the store of one.

## More

- [Permissions and tokens](https://github.com/Forevka/canvas-word/blob/main/docs/AUTH.md)
- [Deploying: backups, several instances, object storage](https://github.com/Forevka/canvas-word/blob/main/docs/DEPLOY.md)
- [The protocol](https://github.com/Forevka/canvas-word/blob/main/docs/PROTOCOL.md), and the HTTP API at `/swagger` on a running server
