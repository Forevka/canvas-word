# Deploying the full stack

The whole app (editor + examples, the Node backend, Postgres) deploys to a single
VPS as Docker containers, served by an in-container Caddy that the **host** Caddy
fronts for TLS. One script does it: [`deploy.ps1`](./deploy.ps1).

## Usage

```powershell
.\deploy.ps1 -RemoteHost root@your-server -Domain doc-editor.example.com
```

`-RemoteHost` and `-Domain` can also come from `$env:CW_DEPLOY_HOST` /
`$env:CW_DEPLOY_DOMAIN` (so no host is hard-coded in this public repo). Optional:
`-RemotePath` (default `/opt/canvas-word`), `-EdgePort` (host port the web edge
binds on `127.0.0.1`, default `3003`).

## The public demo

doc-editor.forevka.dev doesn't use that script. [`release.yml`](../.github/workflows/release.yml) deploys it for a
version tag such as `v0.13.0`, and then publishes `@forevka/wordcanvas` to npm:

- **Merge a new version** in `frontend/package.json` into `main`. Once all checks have passed it goes online, and the
  tag is created.
- Or **push the tag** yourself, on a commit that has `release.yml`. It has to match `frontend/package.json`. Do one or
  the other: both deploy twice. A version older than the newest tag is refused.
- For a change to the landing page or an example without a new version: Actions, Release, Run workflow, on `main`. On an
  earlier tag, from v0.13.0 on, it goes back to that version, unless the database has changed in between (see below).

Other merges don't deploy anything, also when they change something else in that file. If a version doesn't start, the
one before runs again. After fixing what was wrong, run the workflow by hand on `main`: it deploys and creates the tag. If
you pushed the tag yourself, it stays where it is, so release a new version instead.
Only one deployment can wait for another, so a third one cancels the second.

A version goes to npm only after it is online, and only once. If just that part failed, run the workflow by hand on
`main`: it publishes what the tag points to, provided that commit has passed CI on `main`. If it
hasn't, run it on the tag, which checks that commit. Prereleases such as `0.14.0-beta.1` are left out; publish those by hand with
`npm publish -w @forevka/wordcanvas --tag beta`. There is no npm token: npm trusts `release.yml` in the GitHub
environment `npm`, which only `main` and tags `v*` and `server-v*` may use. That is set in the package's settings under Trusted
publishing, where `npm publish` has to be allowed too. Renaming the file or the environment breaks it.

The server is released in the same way, on its own: a new version in `backend/package.json` on `main`, or a tag such as
`server-v0.1.0`, publishes the image `ghcr.io/forevka/wordcanvas-server` and then `@forevka/wordcanvas-server` on npm
([`server-release.yml`](../.github/workflows/server-release.yml)). If it needs a new version of the editor too, release
that first. This doesn't touch the demo. The npm package needs a trusted publisher of its own, for `server-release.yml`
in the environment `npm`, and npm only takes one for a package that exists: until then only the image can be published.
If the npm part of a release failed, finish it before you release the next version; an older one is refused.

On the server everything is in `/opt/wordcanvas-demo`: copies of [`deploy/`](../deploy), `server.env` with settings named
as in [env.example](../env.example) but secrets of its own, `postgres.env`, and the five newest backups, one from before each deployment. The key
in the GitHub environment `production` can only run `deploy.sh` there, so changes to `deploy/` have to be copied to the
server by hand.

## Who can open documents

A new deployment gets `AUTH_MODE=open` in its `.env`: **anyone who knows a document id
can edit it.** That suits a public demo. For anything else set `AUTH_MODE=token` and
`AUTH_SECRET` there, as described in [AUTH.md](./AUTH.md), and redeploy.

On an open server, consider `DOCUMENT_RETENTION_DAYS=30` (any number of days): it
deletes documents nobody has touched for that long. It is off by default.

## Several server instances

One instance is enough for most installations. To run more behind a load balancer:

- Point them all at the same database, and set the same `REDIS_URL` on each. Redis is how
  people on different instances see each other's edits as they happen. Without it their
  documents still agree, but only after a reconnect.
- Use the same `ADMIN_TOKEN_SECRET`, `EXPORT_LINK_SECRET`, `AUTH_SECRET` or `AUTH_KEYS`, and `PUBLIC_BASE_URL`.
- Let the balancer pass WebSocket upgrades on `/ws`. Sticky sessions are not needed.

Redis holds nothing that has to be backed up. If it stops, people keep editing and nothing
is lost; they just stop seeing each other live until it returns. Redis Cluster is not
supported.

## Images in object storage

Images are kept in Postgres unless `S3_BUCKET` is set, along with the other `S3_` variables
in [env.example](../env.example). Any S3-compatible service works. The bucket should be
private: the server checks permissions and passes the images on.

To move an existing installation, set the variables and restart. New images go to the
bucket, and old ones are still read from Postgres. Then move those, while the server runs:

```bash
docker compose exec backend node backend/dist/cli.js move-media
```

From then on, **a backup needs both** the database and the bucket.

## Deleted documents

`DELETE /docs/:id` with an API key moves a document to the trash, where nobody can open it.
`POST /docs/:id/restore` brings it back. After `TRASH_RETENTION_DAYS` (30) it is deleted for
good, along with images no other document uses. Contents of webhook deliveries are kept for
30 days too, so that they can be sent again.

## Files from strangers

Importing, exporting, drawing pictures of pages, working out a document's text and accepting or rejecting all
suggestions for a copy happen in
separate processes, `EXPORT_CONCURRENCY` (2) at a time, so that a damaged or malicious file can't hold up or bring down
the server. A text may take 20 seconds, a picture 15, and only one picture is drawn at a time, so with an
`EXPORT_CONCURRENCY` of 2 or more a picture never takes the last process. A file is refused
when it takes longer than `FILE_JOB_TIMEOUT_MS`
(60000), needs more memory than `FILE_JOB_MEMORY_MB` (1024), or unpacks to more than `FILE_MAX_UNPACKED_MB`
(300). The answer is 422 then, with the reason. For a very long text the memory is what counts: 1024 MB are enough for about 66 MB
of text and formatting (`word/document.xml` in the file, unpacked), and a higher `FILE_JOB_MEMORY_MB` allows more. It limits JavaScript's heap. Images and unpacked files are held outside of it, so a process can
take that much more: count on `FILE_JOB_MEMORY_MB` plus twice `FILE_MAX_UNPACKED_MB` for each, next to the server. Where
the machine can't have that, set a memory limit on the container too.

Pictures of pages have one more process, which counts for `EXPORT_CONCURRENCY` while it works and stays when it doesn't, like
the others. Its heap is limited to 512 MB, or to `FILE_JOB_MEMORY_MB` if that is less. Outside of it are the images of the
page, up to 64 MB, and what draws, up to 384 MB. A document that needs more has no pictures, but can still be exported.

Embedded objects of a .docx (a MathType formula, a spreadsheet, any other file) are kept as they are, up to 2 MB for each
document, and go back into the .docx that is saved. The server never runs, unpacks or serves them on their own, but a
stored document can carry a stranger's file this way. A virus scan has to look at the exported .docx: in the database the
bytes are base64 inside the document's JSON.

## Documents with very many edits

Known limit: in a document with tens of thousands of edits, a rare request stops the server for seconds, for everybody. With
40,000 edits in 2,000 paragraphs, a tab that came back with 200 edits took 5 to 6 s. Opening, typing and exporting
kept others waiting for less than 0.3 s, though the PDF itself took 6 s.

## Going back to an earlier server version

Migration V7 changes what makes a user or an image unique, and older servers rely on
the old rule. **A server from before it can't run on a migrated database:** some of its
writes fail, and it ignores permissions. So before upgrading, back up the database
(`pg_dump`). To go back, stop the new server and restore that backup along with the old
version; edits made in between are lost, so export anything you need first.

Migrations V10 to V13 only add: a table, `review_batches`, a column that says when a webhook is
tried again, one that says which version of the protocol a snapshot was written with, and one that
says which suggestions there were when a version was named. A server
from 0.13 runs on that database too, so going back to it needs no backup, and both can run during an
upgrade. V13 waits for a backup that is running, and whoever opens a list of versions waits for V13,
so don't make one during the update. A server from 0.13 leaves out what it doesn't know: watermarks, word goals, sources, the citation style and
what a list of figures collects. Whoever opens a document through it doesn't see those, but they
stay in the history, and the new server shows them again. Two things keep only what the old server
knew, so do them again on the new one: a copy of a document, and going back to an earlier version.
And a line break within a paragraph, which Word files now keep when they are opened, makes a `.docx` that Word can't
open when a 0.13 server or editor saves it.
This lists the documents that an old server created after the upgrade, copies among them:

```sql
SELECT doc_id FROM snapshots WHERE version = 0 AND protocol IS NULL;
```

### Closing tabs with an old editor

A tab that was opened before the upgrade keeps its old editor until somebody reloads it. It
can go on working, and the server gives it the whole document anew when somebody uses what it doesn't
know, such as sources or new styles. But when several people change the same table or move the same page, words
can get lost while one of them has a 0.13 editor. To end that:

1. Upgrade the server.
2. Update the editor in every app that connects to it.
3. Set `MIN_PROTOCOL=2` (or the option `minProtocol`) and restart the server.

Old tabs then become read-only and ask for a reload. What somebody had not sent yet stays in
the tab, and they can download a copy; reloading loses it, and the browser asks first. So wait a day or
two before step 3: most tabs are reloaded by then. If an app still has the old editor, a reload doesn't help and
nobody can edit there, so leave the setting at 1 until all are updated. It concerns
editors only, not calls of the HTTP API. The server doesn't start with a number above its own
version of the protocol, so lower it before you go back to an older server.

### Editors from before 0.13

Update the editor in your app at the same time. An editor from before 0.13 works with this
server, but if somebody there rejects a formatting change that came from a Word file, the
formatting can stay.

The webhook for the end of a session can be missed when a server is stopped, and so can one about
a comment when it crashes before the first try. One that was tried is
[tried again](../backend/README.md#webhooks) by the next server. Suggestions are announced with the
end of the next session instead. Like every webhook, they can arrive twice when an answer got lost. One instance on its own forgets the
sessions that were open, or had just ended, when it stops. With Redis another instance takes
over, except in the moment between noting the end and sending it. Documents are not affected.

## What it does

1. **Pack** the working tree with `tar` (excludes `node_modules`, `dist*`,
   `.git`, `.env`, `local-db-data`, fixtures/`*.docx`, etc.).
2. **Upload** the tarball over `scp`.
3. **Extract + build** on the VPS: untar (preserving `.env` and `local-db-data`),
   seed `.env` with a generated DB password + admin login on first run, then
   `docker compose --profile app up -d --build`. Migrations run via the `flyway`
   service against the `postgres` service before `backend`/`web` start.
4. **Smoke test** `https://<domain>/openapi.json` (expects `200`).

> The script deploys the **local working tree**, not a git ref — commit (and ideally
> push) before deploying so what's live matches origin.

## Caching / cache-busting (important)

The in-container Caddy ([`web/Caddyfile`](./web/Caddyfile)) sets an explicit cache
policy so a new deployment is picked up **without a hard reload**:

- **HTML entry documents and SPA fallbacks → `Cache-Control: no-cache`.** Always
  revalidated, so each deploy's new content-hashed asset references are seen on the
  next normal load.
- **Content-hashed bundles under `assets/` → `Cache-Control: public, max-age=31536000, immutable`.**
  Safe because Vite fingerprints every JS/CSS/**worker** chunk — the filename
  changes on every rebuild — so old chunks (including the export/import web workers)
  are never requested again, and the multi-MB worker bundle isn't re-fetched on
  repeat visits.
- Backend paths (`/docs`, `/media`, `/ws`, `/admin`, `/upload`, `/openapi.json`,
  `/swagger`) are left to the backend's own headers.

Without this, `file_server` sent no `Cache-Control`, browsers heuristically cached
`index.html`, and after a deploy they kept loading the old hashed chunks + worker
from cache (running stale worker code) until a hard reload.

**One-time caveat:** clients that cached the old `index.html` *before* this policy
shipped may need one more load (until their heuristic-freshness window lapses) to
switch over. Every deploy after that invalidates cleanly.

After changing `web/Caddyfile`, validate before deploying:

```powershell
docker run --rm -v "${PWD}/web/Caddyfile:/etc/caddy/Caddyfile:ro" `
  caddy:2-alpine caddy validate --config /etc/caddy/Caddyfile --adapter caddyfile
```
