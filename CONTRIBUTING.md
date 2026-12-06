# Contributing to inboxjs

Thanks for helping. This guide covers setup, how the code is organized, what makes a good change, and how versions and releases work.

## Setup

You need Node 20 or newer and pnpm (`corepack enable` installs the version this repo pins).

```sh
pnpm install
pnpm test           # Vitest
pnpm typecheck      # TypeScript 7's native compiler, through oxlint
pnpm lint           # oxlint (type-aware rules) and an oxfmt format check
pnpm format         # oxfmt: format everything
pnpm build          # tsdown: ESM, CommonJS and type declarations in dist/
pnpm check:package  # build, then check the published exports and types (publint, attw)
```

The toolchain is the VoidZero one: oxlint, oxfmt, tsdown (Rolldown) and Vitest, with TypeScript 7 for types. Every check runs in about a second.

The tests run against a fake `fetch`. You don't need a Gmail or Outlook account to work on inboxjs.

## How the code is organized

```
src/
  index.ts          the public API: everything exported here is covered by semver
  types.ts          the provider-neutral types (Email, Inbox, options...)
  errors.ts         InboxError and its codes
  gmail/            the Gmail provider: inbox, parsing, search query, errors, push
  outlook/          the Outlook provider (Microsoft Graph): the same pieces
  mime/             building and reading email: addresses, encoded headers, HTML to text
  internal/         shared machinery: HTTP transport, retries, token refresh, paging
  test/             test helpers (a fake fetch, a small MIME reader)
```

Each provider implements the `Inbox` interface in `src/types.ts`. Features only one provider has go on its own object (`inbox.gmail`, `inbox.outlook`).

## What makes a good change

- **Keep the API small.** One way to do each thing. A new option or method has to be worth explaining in the README to every user, not just useful once.
- **Make Gmail and Outlook behave the same.** When they can't, document the difference in the README's "Where Gmail and Outlook differ" table.
- **Handle the provider's quirks inside the SDK**, and put the reason in a comment next to the code, so the next person doesn't undo it. The README's "What it handles for you" list is the promise we keep.
- **Never log.** Report through `hooks` or errors.
- **No new runtime dependencies** without discussing it in an issue first. inboxjs runs on edge runtimes, so code uses web APIs (`fetch`, `TextDecoder`, `atob`), not Node-only ones.
- **Test the behavior.** A bug fix comes with a test that fails without it. Tests go next to the code (`foo.ts`, `foo.test.ts`) and use the fake fetch in `src/test/helpers.ts`.

Formatting is oxfmt's job and lint is oxlint's: run `pnpm format` and `pnpm lint` before you push. Markdown is not auto-formatted, because changesets start with YAML frontmatter that formatters have broken.

## Versioning

inboxjs follows [Semantic Versioning](https://semver.org). The version tells users whether an upgrade can break their code, so getting the bump right matters as much as the code.

### What counts as the public API

- Everything exported from `inboxjs`: functions, classes and their public members, and types.
- Error codes (`InboxError.code`) and the documented `reason` values.
- Documented behavior: defaults, what is retried, what `sync` returns, what is left out of results.

Not covered: anything not exported (all of `src/internal`), and the raw Gmail and Graph types (`GmailMessage`, `GraphMessage`...), which mirror the providers' own APIs and gain fields when they do.

### Which bump to pick

| Change                                                                                                                                                                                                                                                                                                                          | Before 1.0 | From 1.0 |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------- | -------- |
| Something that can break code that compiles and works today: removing or renaming an export, method or option; making an optional option required; changing a default, a return shape or a documented behavior; accepting less input; returning a different error code for the same situation; raising the minimum Node version | minor      | major    |
| A new method, option, export or optional field on a returned object; a new error code or `reason`                                                                                                                                                                                                                               | patch      | minor    |
| A bug fix, performance work, or a clearer error message                                                                                                                                                                                                                                                                         | patch      | patch    |

Before 1.0, a breaking change bumps the minor version (0.1.x to 0.2.0) and everything else bumps the patch. npm's `^0.1.0` only accepts 0.1.x, so users never get a breaking change without asking for it.

From 1.0, deprecate before you remove: mark the old API `@deprecated` in a minor release, pointing at its replacement, and remove it in the next major.

### Changesets

Every pull request that changes `src/` carries a changeset: a small file in `.changeset/` that says the bump and the changelog line. CI checks for it.

```sh
pnpm changeset
```

Pick the bump from the table above, and write the summary for someone upgrading: what changes for them, and what to do about it if it's breaking. Example:

```md
---

## 'inboxjs': minor

`getThread` now returns emails oldest first on Outlook too. If you reversed them yourself, stop.
```

If your change to `src/` doesn't affect users (tests, comments, internal refactors with no behavior change), add an empty one: `pnpm changeset --empty`.

## Pull requests

- One change per pull request, with a description of what changes for users and why.
- CI runs Lint, Typecheck, Test (on Node 20, 22 and 24), Package (the published exports and types) and Changeset as separate checks.

## Releasing (maintainers)

Releases are automated with [Changesets](https://github.com/changesets/changesets):

1. Merging pull requests with changesets into `main` makes the Release workflow open (or update) a "Version packages" pull request. It bumps the version and writes `CHANGELOG.md` from the changesets.
2. Merging that pull request publishes to npm and creates the tag and GitHub release.

The workflow publishes with [npm trusted publishing](https://docs.npmjs.com/trusted-publishers), so there is no npm token. On npmjs.com, the package's trusted publisher is GitHub Actions, repository `raymondhechen/inboxjs`, workflow `release.yml`. The repository setting that lets GitHub Actions create pull requests must stay on.

## Adding a provider

1. Create `src/<provider>/` with an inbox class implementing `Inbox`, and a factory like `gmail()` and `outlook()`.
2. Send every request through `HttpTransport` (`src/internal/transport.ts`). You get token refresh, the concurrency limit, retries and hooks for free.
3. Map the provider's errors to `InboxError` codes, the way `src/gmail/errors.ts` and `src/outlook/errors.ts` do.
4. Parse its messages into `Email`, and test the parser against real-world shapes (multipart bodies, legacy charsets, missing headers).
5. Export it from `src/index.ts`, and add it to the README, including the differences table.
