# Platform plan

How canvas-word grows from an embeddable editor into an editor with an optional
hosted service, without making the editor harder to embed.

**The product is the embeddable editor.** Developers who need "Word in the
browser" install a package and mount it in their app. The hosted service is an
extension for teams that would rather not run the collaboration server
themselves. When the two conflict, embedding wins.

Work is tracked in the milestone issues below, labelled
[`platform-roadmap`](https://github.com/Forevka/canvas-word/issues?q=label%3Aplatform-roadmap).
The issues hold the tasks and acceptance criteria; this page holds the reasoning
and boundaries.

## The embed contract

Every milestone must preserve all five:

1. `new WordCanvas({ container })` works with no server, account, licence key or
   call to our infrastructure.
2. New options are additive and optional. Omitting them keeps today's behaviour.
3. The package keeps zero runtime dependencies and contains no account, billing,
   tenant or hosted-URL code.
4. The host app owns identity, storage and navigation. The editor asks through
   callbacks.
5. Moving between the three modes below is a configuration change, never a
   different package.

| Mode | Host app supplies | Who runs the server |
|---|---|---|
| Offline | `container` | Nobody; the host saves through `onSave` / `exportDocx()` |
| Self-hosted | `backendUrl`, `docId`, `getAuthToken` | The embedder |
| Hosted | The same three options, with our URL | Us |

M0 turns this contract into a required CI check that installs the packed npm
tarball in a clean project with outside network access blocked.

## Repository split

| canvas-word (public, MIT) | wordcanvas-cloud (new, private) |
|---|---|
| Editor package | Accounts, organisations, login |
| Collaboration server and wire protocol | Customer dashboard |
| Small admin panel for self-hosters | Staff dashboard |
| .NET package, desktop app, examples | Billing, quotas, hosted deployment |

```
host app ──installs──> @forevka/wordcanvas ──protocol──> collaboration server
                                                                ▲
wordcanvas-cloud ──installs @forevka/wordcanvas-server──────────┘
```

Dependencies point one way: the cloud repo installs published packages, and
canvas-word never depends on it.

**Why the collaboration server stays here.** `backendUrl` is a documented feature
of the embed. If the server moved, self-hosters would lose the working backend
that makes the option useful. Only the parts that exist because we charge money
move out.

**When to split.** In M3, once the server accepts a custom `authorize` function,
storage and event listener. Splitting earlier would force the cloud repo to fork
the server.

## Authentication boundary

The host's backend signs a short-lived token saying who the user is, which
document they may open and with what role. The editor obtains it from an optional
`getAuthToken` callback and passes it to the server. The editor doesn't know what
an account is.

The open server understands one opaque `namespace` per token. A self-hoster can
use it to separate apps or environments. The hosted service maps each customer
project to a namespace. "Organisation" and "plan" don't exist in this repo.

## Milestones

| | Milestone | Repo | Depends on |
|---|---|---|---|
| M0 | Embed contract and CI guard (#264) | canvas-word | none |
| M1 | Host-supplied auth and permissions (#265) | canvas-word | M0 |
| M2 | Reliable collaboration (#266) | canvas-word | M0 |
| M3 | Server package and repo split (#267) | both | M1 |
| M4 | Word comments and tracked changes (#268) | canvas-word | M0 |
| M5 | Accounts and tenant isolation (#269) | cloud | M1, M3 |
| M6 | Customer dashboard (#270) | cloud | M5 |
| M7 | Plans, limits and billing (#271) | cloud | M6 |
| M8 | Staff console, operations, launch (#272) | cloud | M2, M5; public launch also needs M7 |
| M9 | Fidelity, spellcheck, accessibility (#273) | canvas-word | M0 |
| M10 | Demand-gated extensions (#274) | mostly cloud | launch |

```
M0 ─┬─ M1 ── M3 ── M5 ─┬─ M6 ── M7 ─┐
    ├─ M2 ─────────────┴─────────── M8 ── M10
    ├─ M4   (independent)
    └─ M9   (independent, delivered in parts)
```

M0–M4 and M9 improve the free package and are worth doing even if the hosted
service never launches.

## Checkpoints

| After | Question | If the answer is no |
|---|---|---|
| M3 | Do developers self-host the server package or ask us to run it? | Keep improving the open package; pause the cloud work |
| M6 | Will pilot customers use it in production and pay a manual invoice? | Fix what blocks them before building billing |
| M8 | Do customers keep asking for the same extension? | Leave M10 closed |

## Open decisions

| Decision | Suggested default | Needed by |
|---|---|---|
| Collaboration server licence | Stay MIT | M3 |
| Bundled Times New Roman | Return to Tinos; licensees supply the original through `fonts` | M0 |
| Server-enforced suggest-only role | Not in the first release: pending insertions are ordinary text in the core document | M1 |
| Billable unit | Decide from pilot usage | M7 |

## Out of scope

Spreadsheet and presentation engines. M10 records what evidence would change that.

An end-user file workspace is not part of the engine or the hosted service. Since December
2026 it is a separate app, WordCanvas Docs, which uses the hosted service like any other
customer. What it needs from the engine becomes public API here, so that every customer
gets it too.
