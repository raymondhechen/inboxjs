# inboxjs

One email SDK for Gmail and Outlook. You get clean emails back (plain text, parsed addresses, attachments), send with a few fields, and sync new mail. Each provider's rate limits, token refreshes, encodings and sync traps are handled for you.

```ts
import { gmail, outlook } from 'inboxjs'

const inbox = gmail({ accessToken }) // or outlook({ accessToken })

const { emails } = await inbox.search({ from: 'amazon.com', unread: true })
console.log(emails[0].from, emails[0].subject, emails[0].text)

await inbox.reply(emails[0], { text: 'Thanks!' })
```

The same code works for both providers. Anything only one provider has lives on `inbox.gmail` or `inbox.outlook`.

## Contents

- [Install](#install)
- [Connect an account](#connect-an-account)
- [The `Email` object](#the-email-object)
- [Reading mail](#reading-mail)
- [Sending mail](#sending-mail)
- [Drafts](#drafts)
- [Organizing mail](#organizing-mail)
- [Attachments](#attachments)
- [New mail: sync and push](#new-mail-sync-and-push)
- [Errors](#errors)
- [Rate limits, retries and hooks](#rate-limits-retries-and-hooks)
- [Gmail-only features](#gmail-only-features)
- [Outlook-only features](#outlook-only-features)
- [Where Gmail and Outlook differ](#where-gmail-and-outlook-differ)
- [What it handles for you](#what-it-handles-for-you)
- [Development](#development)

## Install

```sh
npm install inboxjs
```

It runs anywhere with a global `fetch`: Node 20+, Bun, Deno and edge runtimes such as Cloudflare Workers. Its only dependency is `html-to-text`.

## Connect an account

You handle the OAuth sign-in. inboxjs takes the tokens it produces, in one of three forms.

**1. An access token.** Fine for scripts and short jobs. When it expires, requests fail with `unauthorized`.

```ts
const inbox = gmail({ accessToken })
```

**2. A refresh token and your OAuth client.** inboxjs refreshes before the token expires and again if the provider refuses it. Save the new tokens it hands to `onTokens`. Microsoft replaces the refresh token on most refreshes.

```ts
const inbox = gmail({
  clientId: process.env.GOOGLE_CLIENT_ID,
  clientSecret: process.env.GOOGLE_CLIENT_SECRET,
  refreshToken,
  accessToken, // optional: the current one, if you have it
  expiresAt, // optional: when it expires (Date or epoch ms)
  onTokens: async ({ accessToken, expiresAt, refreshToken }) => {
    await db.saveTokens({ accessToken, expiresAt, refreshToken: refreshToken ?? undefined })
  }
})

const inbox = outlook({
  clientId: process.env.MICROSOFT_CLIENT_ID,
  clientSecret: process.env.MICROSOFT_CLIENT_SECRET, // leave out for a public client
  refreshToken,
  tenant: 'common', // or 'organizations', 'consumers', or a tenant id
  onTokens: saveTokens
})
```

**3. Your own token store.** Use this when tokens live in your database and several servers share them. inboxjs calls `getAccessToken` before requests. If the provider refuses the token, it calls it once more with `forceRefresh: true`. Refresh it then, or return a token another server already refreshed. Errors you throw reach the caller unchanged.

```ts
const inbox = gmail({
  getAccessToken: async ({ forceRefresh }) => {
    const connection = await db.getConnection(userId)
    return forceRefresh ? (await refreshWithLock(connection)).accessToken : connection.accessToken
  }
})
```

Scopes to request when the user signs in:

| Provider | Scopes |
| --- | --- |
| Gmail | `https://www.googleapis.com/auth/gmail.modify` (read, send, labels, trash) |
| Outlook | `Mail.ReadWrite`, `Mail.Send`, `User.Read`, `offline_access` |

Every option both providers take:

```ts
gmail({
  accessToken,
  fetch, // your own fetch; defaults to the global one
  maxConcurrency: 4, // requests in flight per mailbox
  retry: { maxAttempts: 4, initialDelayMs: 1000, maxDelayMs: 8000 }, // or false
  includeLinkUrls: false, // keep link URLs in text made from HTML
  hooks: { beforeRequest, onRetry, onEmailSkipped } // see "Rate limits, retries and hooks"
})
```

One inbox object is one mailbox. Create one per account. They are cheap.

## The `Email` object

```ts
interface Email {
  id: string // the provider's id; pass it to get, reply, trash...
  threadId: string // Gmail thread id, Outlook conversation id
  internetMessageId: string | null // the Message-ID header
  subject: string
  from: { name: string | null; email: string } | null
  to: { name: string | null; email: string }[]
  cc: EmailAddress[]
  bcc: EmailAddress[]
  replyTo: EmailAddress[]
  receivedAt: Date // when the mailbox got it
  sentAt: Date | null // the sender's Date header
  snippet: string // short preview, entities decoded
  labels: string[] // Gmail label ids; Outlook categories
  isUnread: boolean
  headers: { name: string; value: string }[]
  text: string // the plain-text body, or the HTML turned into text
  html: string | null // the HTML body, if there is one
  attachments: Attachment[]
}

interface Attachment {
  emailId: string
  id: string
  filename: string | null
  mimeType: string
  size: number
  contentId: string | null // for inline images referenced as cid:...
  isInline: boolean
}
```

`text` is always readable text. For an email with both a plain and an HTML version you get the plain one, once. HTML-only mail is converted, with images dropped and headings left in the sender's own case. Link URLs are left out unless you pass `includeLinkUrls: true`, since most links in email are tracking noise. Turn it on when you need to follow a confirmation or reset link.

## Reading mail

### `search(options)`

```ts
const page = await inbox.search({
  from: 'amazon.com',
  to: 'me@example.com',
  subject: 'your order',
  after: new Date('2026-11-01'), // received at or after
  before: new Date('2026-12-01'), // received before
  unread: true,
  hasAttachment: true,
  label: 'Receipts', // a Gmail label or Outlook category name
  in: 'inbox', // 'inbox' | 'sent' | 'drafts' | 'spam' | 'trash' | 'starred' | 'important' | 'anywhere'
  query: 'invoice OR receipt', // raw provider search syntax, combined with the rest
  limit: 25, // 1 to 500
  pageToken, // from the previous page
  includeLinkUrls: false
})

page.emails // Email[], newest first
page.nextPageToken // pass it back for the next page; null on the last
```

All fields are optional and combine with AND. Without `in`, Gmail searches everything but spam and trash, and Outlook searches every folder.

For a list view, ask for summaries. You get the same object without `text`, `html` and `attachments`, and it is much lighter to fetch:

```ts
const { emails } = await inbox.search({ in: 'inbox', format: 'summary' })
```

### `searchAll(options)`

Walks every page for you. `limit` is the total.

```ts
for await (const email of inbox.searchAll({ from: 'bank.com', limit: 200 })) {
  console.log(email.subject)
}
```

### `get(id)` and `getThread(threadId)`

```ts
const email = await inbox.get(id)
const thread = await inbox.getThread(email.threadId) // { id, emails }, oldest first
```

### `getProfile()`

```ts
const { email } = await inbox.getProfile()
```

## Sending mail

### `send(email)`

```ts
await inbox.send({
  to: 'Ann <ann@example.com>, bob@example.com', // a string, { name, email }, or an array of either
  cc: { name: 'Carl', email: 'carl@example.com' },
  bcc: ['boss@example.com'],
  replyTo: 'support@example.com',
  from: 'alias@example.com', // a send-as alias set up on the account
  subject: 'Hello',
  text: 'Plain text body',
  html: '<p>HTML body</p>', // send either or both
  headers: { 'X-Campaign': 'welcome' },
  attachments: [
    { filename: 'report.pdf', content: pdfBytes }, // Uint8Array, ArrayBuffer or a string
    { filename: 'logo.png', content: pngBytes, contentId: 'logo' } // inline: <img src="cid:logo">
  ]
})
// => { id, threadId }   (id is null on Outlook)
```

An HTML-only email is sent with a plain-text version made from it. File types are guessed from the extension unless you pass `mimeType`. On Outlook, files of 3 MB and up go through Graph's upload sessions automatically.

### `reply(email, reply)`

```ts
await inbox.reply(email, { text: 'Sounds good!' }) // email or its id
await inbox.reply(email, {
  html: '<p>Adding Dana.</p>',
  replyAll: true, // everyone on the email except you
  cc: 'dana@example.com',
  attachments: [{ filename: 'notes.txt', content: 'hi' }]
})
```

The reply stays in the same thread for everyone. It goes to the `Reply-To` address if there is one, otherwise the sender. Replying to an email you sent goes to its original recipients. The body is only what you pass, without the quoted original.

## Drafts

```ts
const draft = await inbox.createDraft({ to: 'ann@example.com', subject: 'Hi', text: 'Draft' })
const replyDraft = await inbox.draftReply(email, { text: 'Let me check' })
// => { id, emailId, threadId }

const { drafts, nextPageToken } = await inbox.listDrafts({ limit: 10 }) // drafts: { id, email }[]
await inbox.sendDraft(draft.id) // => { id, threadId }
await inbox.deleteDraft(draft.id)
```

## Organizing mail

Each takes one id or an array.

```ts
await inbox.markRead(ids)
await inbox.markUnread(ids)
await inbox.archive(ids) // Gmail: out of the inbox. Outlook: to the Archive folder.
await inbox.trash(ids)
await inbox.untrash(ids)
```

Labels (Gmail) and categories (Outlook) are under the provider objects. See [Gmail-only features](#gmail-only-features) and [Outlook-only features](#outlook-only-features).

## Attachments

```ts
const email = await inbox.get(id)
for (const attachment of email.attachments) {
  const bytes = await inbox.downloadAttachment(attachment) // Uint8Array
}

// Or later, from ids you stored:
const bytes = await inbox.downloadAttachment({ emailId, id: attachmentId })
```

## New mail: sync and push

### `sync({ cursor })`

Sync tells you what arrived since last time. Store the cursor it returns and pass it to the next call.

```ts
// Once, when the user connects: a cursor for "from now on", with no emails.
const { cursor } = await inbox.sync()
await db.saveCursor(cursor)

// Every time you check (on a timer, or when a push notification arrives):
const result = await inbox.sync({ cursor: await db.getCursor() })
result.emails // new emails received since the cursor, oldest first
result.deletedIds // ids of emails removed since the cursor
result.hasMore // true if `limit` stopped it early; sync again for the rest
await db.saveCursor(result.cursor)
```

Options: `limit` (stop once about this many new emails are found), `onlyReceived` (Gmail; default true, which leaves out drafts, sent mail, chats, spam and trash) and `includeLinkUrls`.

If any new email cannot be read, the whole call throws and you keep your old cursor, so nothing is skipped. Retry with the same cursor.

A cursor can expire: Gmail keeps about a week of history, and Outlook can drop a sync state. Then `sync` throws `stale_cursor`. Start over with `sync()` and use `search({ after })` to catch up on the gap.

```ts
try {
  result = await inbox.sync({ cursor })
} catch (error) {
  if (isInboxError(error, 'stale_cursor')) {
    const fresh = await inbox.sync()
    const missed = await inbox.search({ after: lastSyncedAt, in: 'inbox' })
    // handle missed.emails, then save fresh.cursor
  }
}
```

### Push notifications

Push tells you when to sync, so you don't have to poll. Both providers can send duplicate, late or out-of-order notifications, so treat each one only as a cue to call `sync` with your stored cursor.

**Gmail** publishes to a Google Cloud Pub/Sub topic. Create the topic, grant `gmail-api-push@system.gserviceaccount.com` the Publisher role on it, and point a push subscription at your webhook.

```ts
import { parseGmailPushNotification } from 'inboxjs'

// When the user connects, and again every day (a watch lasts about a week):
const { cursor, expiresAt } = await inbox.gmail.watch({ topicName: 'projects/my-project/topics/gmail' })
// Use this cursor only if you have none yet. When renewing, keep your existing
// cursor: replacing it skips every email since your last sync.

// In your webhook:
const notification = parseGmailPushNotification(await request.json())
if (notification) {
  // notification.emailAddress tells you which mailbox; sync it with its stored cursor
}

// When the user disconnects:
await inbox.gmail.stopWatch()
```

`parseGmailPushNotification` does not check who sent the request. Turn on authentication for the Pub/Sub push subscription and verify its token in your webhook.

**Outlook** posts change notifications straight to your webhook. When you subscribe, Graph first checks the webhook with a `validationToken` query parameter. Echo it back as `text/plain`.

```ts
import { parseOutlookNotifications } from 'inboxjs'

// Your webhook:
const url = new URL(request.url)
const validationToken = url.searchParams.get('validationToken')
if (validationToken) {
  return new Response(validationToken, { status: 200, headers: { 'content-type': 'text/plain' } })
}
for (const { subscriptionId, emailId } of parseOutlookNotifications(await request.json(), {
  clientState: process.env.OUTLOOK_CLIENT_STATE
})) {
  // look up the mailbox by subscriptionId and sync it
}
return new Response(null, { status: 202 })

// When the user connects (the webhook must already answer the check above):
const { id, expiresAt } = await inbox.outlook.subscribe({
  notificationUrl: 'https://example.com/webhooks/outlook',
  clientState: process.env.OUTLOOK_CLIENT_STATE, // a secret; forged notifications are dropped
  folder: 'inbox'
})
// Before it expires (about three days):
await inbox.outlook.renewSubscription(id)
// When the user disconnects:
await inbox.outlook.unsubscribe(id)
```

## Errors

Everything throws `InboxError`, with a `code` you can branch on. Cancelling a request with an `AbortSignal` throws the signal's reason instead.

```ts
import { InboxError, isInboxError } from 'inboxjs'

try {
  await inbox.send(email)
} catch (error) {
  if (isInboxError(error, 'unauthorized')) {
    // ask the user to reconnect
  } else if (isInboxError(error, 'rate_limited')) {
    // error.retryAt says when the provider will accept requests again, if it said
  } else {
    throw error
  }
}
```

| `code` | Meaning | What to do |
| --- | --- | --- |
| `unauthorized` | The token was refused and there is no fresher one, or the refresh token was revoked (`reason: 'invalid_grant'`). | Ask the user to sign in again. |
| `forbidden` | The token works but cannot do this: a missing scope, an account without a mailbox (`mail_service_not_enabled`, `mailbox_not_enabled`) or an admin policy. | Ask for the right scopes, or tell the user. |
| `not_found` | The email, thread, draft or label does not exist (any more). | Refresh your list. |
| `rate_limited` | The provider refused the request on quota. Already retried within the backoff. | Wait until `retryAt` (or a while) and try again. |
| `invalid_request` | The request was wrong. A mangled id has `reason: 'invalid_id'`, a mangled page token `'invalid_page_token'`. | Fix the input. Pass ids exactly as returned. |
| `message_too_large` | The email is over the provider's size limit. | Send smaller attachments. |
| `stale_cursor` | The sync cursor is too old. | Start over with `sync()`. |
| `unavailable` | The provider or the network failed. Reads were already retried. | Try again later. |

`error.status` has the HTTP status, `error.reason` the provider's own reason, and `error.retryable` is true for `rate_limited` and `unavailable`.

Every method takes an optional `{ signal }` (an `AbortSignal`) as its last argument or option, which cancels the request and any waiting retries.

## Rate limits, retries and hooks

Gmail and Outlook both refuse more than a handful of requests in flight per mailbox. Each inbox object keeps at most `maxConcurrency` (default 4) running and queues the rest, so a burst of 50 reads waits its turn instead of failing.

Refused requests are retried with exponential backoff and jitter:

- Reads, label changes, moves and deletes retry on rate limits, 5xx and network errors.
- Sends and draft creates retry only on rate limits, which the provider refuses before doing anything. After a 5xx the email may already be sent, and retrying would deliver it twice.
- If the provider names a wait longer than `maxDelayMs`, the error comes straight back with `retryAt` instead of retrying into the penalty and spending more quota.

A background job can afford to wait longer than a request a person is waiting on:

```ts
const inbox = gmail({ getAccessToken, retry: { maxAttempts: 6, initialDelayMs: 2000, maxDelayMs: 60_000 } })
```

Hooks let you count and budget requests. inboxjs never logs on its own.

```ts
const inbox = gmail({
  accessToken,
  hooks: {
    // Runs before every request. Throw to refuse it (a per-user budget, a kill switch).
    beforeRequest: ({ operation }) => budget.take(userId),
    // Runs before each retry's wait.
    onRetry: ({ operation, attempt, delayMs, error }) => metrics.increment('gmail_retry', { operation }),
    // An email listed by a search or sync was deleted before it could be read, and was left out.
    onEmailSkipped: ({ emailId, reason }) => metrics.increment('email_skipped')
  }
})
```

`operation` names the API call (`messages.get`, `messages.send`, `history.list`, ...).

## Gmail-only features

```ts
// Labels: by name or id. Gmail itself only takes ids; inboxjs looks names up.
const labels = await inbox.gmail.listLabels()
await inbox.gmail.modifyLabels(ids, { add: ['Receipts'], remove: ['INBOX'] })

// Push notifications: see "New mail: sync and push".
await inbox.gmail.watch({ topicName, labelIds: ['INBOX'] })
await inbox.gmail.stopWatch()

// Any Gmail endpoint, with the same auth, concurrency limit and retries.
// Paths are relative to https://gmail.googleapis.com/gmail/v1/users/me/
const thread = await inbox.gmail.request<GmailThread>({
  path: `threads/${threadId}`,
  query: { format: 'metadata', fields: 'messages(id,labelIds,internalDate)' }
})
```

`getProfile()` on Gmail also returns `messagesTotal`, `threadsTotal` and `historyId`.

## Outlook-only features

```ts
const folders = await inbox.outlook.listFolders()
await inbox.outlook.move(ids, 'archive') // a folder id or well-known name: inbox, archive, deleteditems, junkemail...

// Categories, Outlook's labels.
await inbox.outlook.modifyCategories(ids, { add: ['Receipts'], remove: ['Todo'] })

// Change notifications: see "New mail: sync and push".
await inbox.outlook.subscribe({ notificationUrl, clientState })
await inbox.outlook.renewSubscription(subscriptionId)
await inbox.outlook.unsubscribe(subscriptionId)

// Any Graph endpoint, relative to https://graph.microsoft.com/v1.0/
const rules = await inbox.outlook.request({ path: 'me/mailFolders/inbox/messageRules' })
```

`getProfile()` on Outlook also returns `name`.

## Where Gmail and Outlook differ

inboxjs makes the two behave the same wherever it can. These are the places it can't:

| | Gmail | Outlook |
| --- | --- | --- |
| `labels` on an email | Label ids (`INBOX`, `UNREAD`, `Label_12`) | Category names |
| `send` / `reply` return `id` | The sent email's id | `null` (Graph does not say) |
| `search` without `in` | Everything but spam and trash | Every folder |
| Dates in a search with text (`query`, `from`, `to`, `subject`) | Exact to the second | By day (Graph's search compares dates by day) |
| `in: 'starred'` with a text search | Works | Throws `invalid_request` |
| `archive` | Removes the `INBOX` label | Moves to the Archive folder |
| `sync` covers | The whole mailbox, filtered to received mail | The Inbox folder |
| `deletedIds` from `sync` | Deleted emails | Emails removed from the Inbox, including moves |
| Custom `headers` when sending | Any | Only names starting with `X-` |
| `contentId` on attachments | Set | Always `null` |
| `headers` on emails | Always | Received mail only, and not in summaries |
| Push notifications | Pub/Sub topic, renew daily | Webhook subscription, renew every ~3 days |

## What it handles for you

Gmail:

- No more than 4 requests in flight per mailbox. Gmail refuses the rest with "Too many concurrent requests for user".
- Quota refusals that arrive as 403s are read as rate limits, not as broken accounts. The `Retry after` time is read from Gmail's error message.
- A token refresh that fails because Google is down or busy is retried, and is never reported as a revoked grant.
- An email with both a plain and an HTML version is read once. Bodies are decoded in their own charset (ISO-8859-1, Windows-1252, Shift_JIS...). Nested `multipart/related` and forwarded emails are walked.
- Encoded subjects and names (`=?UTF-8?B?...?=`) are decoded, including characters split across two encoded words. HTML entities in snippets are decoded.
- HTML is converted to text in linear time, with limits on input size and nesting depth, so a 1 MB marketing email cannot stall your server.
- Sync leaves out draft autosaves (each one is a new message id in Gmail's history), sent mail, spam and trash. It never moves the cursor past an email it could not read.
- Label names are resolved to the ids Gmail requires.
- Searches with `after` and `before` use exact timestamps. Gmail reads `after:2026/11/01` as midnight Pacific time.
- Outgoing mail is checked for header injection (a line break in a subject or file name), encodes non-ASCII subjects, names and file names, and stays under Gmail's 35 MB limit.
- A small attachment that arrives inside the email is read without another request. A stored attachment reference still works later, because the part is looked up again.

Outlook:

- No more than 4 requests in flight per mailbox. Exchange refuses the rest (`MailboxConcurrency`). `Retry-After` is honored.
- Ids are immutable, so they don't change when an email is archived or trashed.
- Graph can't combine `$search` with `$filter`, so a search with any text term goes entirely into KQL, and one without stays an exact `$filter`. Dates are sent in UTC so a `+` offset can't break the query.
- Attachments of 3 MB and up go through upload sessions in 320 KiB-multiple chunks. Graph refuses request bodies over 4 MB.
- A send that fails halfway deletes the draft it created, so drafts don't pile up.
- Sync uses Graph's delta query, but delta also reports emails that only changed (marked read, flagged). inboxjs reports an email as new only when it arrived since the last one reported, and only once.
- Refresh tokens rotate, and `onTokens` hands you the new one.
- Mangled ids come back as `invalid_request` with `reason: 'invalid_id'`, and mailboxes Graph can't reach come back as `forbidden` with `reason: 'mailbox_not_enabled'`.

Both:

- Next-page links are only followed on the provider's own API host, so a token is never sent anywhere else.
- Every request can be cancelled with an `AbortSignal`, including while it waits to retry.

## Development

```sh
pnpm install
pnpm test        # vitest
pnpm typecheck   # tsc
pnpm build       # tsup: ESM, CommonJS and type declarations in dist/
```

The tests run against a fake `fetch`. No account is needed.

## License

MIT
