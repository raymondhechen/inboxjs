import type { Paginated } from './internal/paginated'

export interface EmailAddress {
  /** The display name, or null when the address has none. */
  name: string | null
  email: string
}

export interface EmailHeader {
  name: string
  value: string
}

export interface Attachment {
  /** The email this attachment belongs to. */
  emailId: string
  /** Stable for as long as the email exists. */
  id: string
  /** The file name the sender gave, or null when they gave none. */
  filename: string | null
  mimeType: string
  /** Size in bytes, as the provider reports it. */
  size: number
  /** The `Content-ID` an HTML body references as `cid:...`, or null. Always null on Outlook. */
  contentId: string | null
  /** Whether the sender placed it inside the body (an inline image) rather than attaching it. */
  isInline: boolean
}

/** An email's envelope: everything but the body and attachments. */
export interface EmailSummary {
  /** The provider's id for this email. */
  id: string
  threadId: string
  /** The RFC 5322 `Message-ID` header, which other mail clients use for replies. */
  internetMessageId: string | null
  subject: string
  from: EmailAddress | null
  to: EmailAddress[]
  cc: EmailAddress[]
  bcc: EmailAddress[]
  replyTo: EmailAddress[]
  /** When the mailbox received it. */
  receivedAt: Date
  /** When the sender says they sent it (the `Date` header), or null when missing or unreadable. */
  sentAt: Date | null
  /** The provider's short preview of the body, as plain text. */
  snippet: string
  /**
   * Label names. Gmail includes its system labels (`INBOX`, `UNREAD`,
   * `CATEGORY_PROMOTIONS`); Outlook's are its categories.
   */
  labels: string[]
  isUnread: boolean
  /**
   * Every header, in order, as the provider returned them. Outlook returns
   * headers only for received mail, and none in summaries.
   */
  headers: EmailHeader[]
}

export interface Email extends EmailSummary {
  /**
   * The body as plain text: the sender's plain-text version when there is one,
   * otherwise the HTML converted to text.
   */
  text: string
  /** The sender's HTML version, or null when the email has none. */
  html: string | null
  attachments: Attachment[]
}

/** An email, or just its id. */
export type EmailRef = string | { id: string }

export interface EmailThread {
  id: string
  /** Oldest first. */
  emails: Email[]
}

export interface EmailPage<T extends EmailSummary = Email> {
  emails: T[]
  /** Pass to the next `search` as `pageToken`; null on the last page. */
  nextPageToken: string | null
}

export interface Draft {
  id: string
  email: Email
}

export interface DraftPage {
  drafts: Draft[]
  nextPageToken: string | null
}

export interface Label {
  id: string
  name: string
}

/** One address, an array of them, or a header-style list like `"Ann <a@x.com>, b@y.com"`. */
export type Recipients = string | EmailAddress | readonly (string | EmailAddress)[]

export interface OutgoingAttachment {
  filename: string
  /** Bytes, or a string sent as UTF-8 text. */
  content: Uint8Array | ArrayBuffer | string
  /** Guessed from the file extension when omitted. */
  mimeType?: string
  /** Set to embed the file in the HTML body, referenced as `<img src="cid:...">`. */
  contentId?: string
}

export interface OutgoingEmail {
  /** A send-as alias. Defaults to the mailbox's own address. */
  from?: string | EmailAddress
  to: Recipients
  cc?: Recipients
  bcc?: Recipients
  replyTo?: Recipients
  subject: string
  text?: string
  /** Sent with a plain-text version made from it, unless `text` is given too. */
  html?: string
  attachments?: readonly OutgoingAttachment[]
  /** Extra headers, such as `List-Unsubscribe`. Outlook only accepts names starting with `X-`. */
  headers?: Record<string, string>
}

export interface ReplyInput {
  text?: string
  html?: string
  attachments?: readonly OutgoingAttachment[]
  /** Also reply to everyone else on the email. Defaults to false. */
  replyAll?: boolean
  cc?: Recipients
  bcc?: Recipients
  headers?: Record<string, string>
}

export interface SentEmail {
  /** The sent email's id. Null on Outlook, which does not say what id the sent copy got. */
  id: string | null
  threadId: string
}

export interface RequestOptions {
  /** Cancels the request, including any wait before a retry. */
  signal?: AbortSignal
}

export type Mailbox = 'inbox' | 'sent' | 'drafts' | 'spam' | 'trash' | 'starred' | 'important' | 'anywhere'

export interface SearchOptions extends RequestOptions {
  /** Raw provider search syntax, combined with the fields below. */
  query?: string
  from?: string
  to?: string
  subject?: string
  /** Received at or after this instant. */
  after?: Date
  /** Received before this instant. */
  before?: Date
  unread?: boolean
  hasAttachment?: boolean
  /** A label (Gmail) or category (Outlook) name. */
  label?: string
  /** Where to look. Without it, Gmail searches all but spam and trash; Outlook, every folder. */
  in?: Mailbox
  /** Emails per page, 1 to 500. Defaults to 25. */
  limit?: number
  /** Start from this page, as a previous page's `nextPageToken`. */
  pageToken?: string
  /** `summary` leaves out the body and attachments, for lighter lists. Defaults to `full`. */
  format?: 'full' | 'summary'
}

export interface SyncOptions extends RequestOptions {
  /** The cursor from the last sync. Leave it out to get a starting cursor. */
  cursor?: string | null
  /** Stop once about this many new emails are found; `hasMore` says when more are waiting. */
  limit?: number
}

export interface SyncResult {
  /** Store this and pass it to the next sync. */
  cursor: string
  /** Mail received since the last cursor, oldest first. */
  emails: Email[]
  /** Ids of emails deleted since the last cursor (Outlook: removed from the Inbox, which includes moves). */
  deletedIds: string[]
  /** Whether `limit` stopped the sync early; sync again with the new cursor for the rest. */
  hasMore: boolean
}

export interface RetryOptions {
  /** Attempts per request, the first included. Defaults to 4. */
  maxAttempts?: number
  /** The first backoff wait, doubled per retry, plus up to a second of jitter. Defaults to 1000. */
  initialDelayMs?: number
  /**
   * The longest single wait. A rate limit whose penalty runs past it is not
   * retried; the error carries `retryAt` instead. Defaults to 8000.
   */
  maxDelayMs?: number
}

/** Callbacks for metrics, logs and request budgets. The SDK itself never logs. */
export interface InboxHooks {
  /** Runs before every request is sent. Throw to refuse it (a caller-side budget). */
  beforeRequest?(info: { operation: string }): void | Promise<void>
  /** Runs before each retry's wait. */
  onRetry?(info: { operation: string; attempt: number; delayMs: number; error: unknown }): void
  /** Runs when a listed email was deleted before it could be read, and was left out. */
  onEmailSkipped?(info: { emailId: string }): void
}

/** Options every provider takes. */
export interface InboxOptions {
  /** A `fetch` to send requests with. Defaults to the global one. */
  fetch?: typeof fetch
  /** Requests this mailbox keeps in flight at once. Defaults to 4, which both Gmail and Outlook tolerate. */
  maxConcurrency?: number
  /** Backoff for refused requests, or false to never retry. */
  retry?: RetryOptions | false
  /**
   * Keep link URLs in text made from HTML, each after its link text in square
   * brackets. Off by default: tracking links are mostly noise, but a reader
   * following a confirmation or reset link needs them.
   */
  includeLinkUrls?: boolean
  hooks?: InboxHooks
}

export interface InboxDrafts {
  create(email: OutgoingEmail, options?: RequestOptions): Promise<Draft>
  /** A reply saved as a draft; see `Inbox.reply`. */
  reply(to: EmailRef, reply: ReplyInput, options?: RequestOptions): Promise<Draft>
  /** Await it for one page, or iterate it with `for await` for every draft. */
  list(options?: RequestOptions & { limit?: number; pageToken?: string }): Paginated<Draft, DraftPage>
  send(draft: Draft | string, options?: RequestOptions): Promise<SentEmail>
  delete(draft: Draft | string, options?: RequestOptions): Promise<void>
}

/** What every provider offers. Provider-only features live on `inbox.gmail` or `inbox.outlook`. */
export interface Inbox {
  readonly provider: 'gmail' | 'outlook'
  readonly drafts: InboxDrafts
  getProfile(options?: RequestOptions): Promise<{ email: string }>
  /** Await it for one page, or iterate it with `for await` for every match across pages. */
  search(options: SearchOptions & { format: 'summary' }): Paginated<EmailSummary, EmailPage<EmailSummary>>
  search(options?: SearchOptions & { format?: 'full' }): Paginated<Email, EmailPage>
  get(id: string, options?: RequestOptions): Promise<Email>
  getThread(threadId: string, options?: RequestOptions): Promise<EmailThread>
  send(email: OutgoingEmail, options?: RequestOptions): Promise<SentEmail>
  reply(to: EmailRef, reply: ReplyInput, options?: RequestOptions): Promise<SentEmail>
  markRead(emails: EmailRef | readonly EmailRef[], options?: RequestOptions): Promise<void>
  markUnread(emails: EmailRef | readonly EmailRef[], options?: RequestOptions): Promise<void>
  archive(emails: EmailRef | readonly EmailRef[], options?: RequestOptions): Promise<void>
  trash(emails: EmailRef | readonly EmailRef[], options?: RequestOptions): Promise<void>
  untrash(emails: EmailRef | readonly EmailRef[], options?: RequestOptions): Promise<void>
  listLabels(options?: RequestOptions): Promise<Label[]>
  addLabels(emails: EmailRef | readonly EmailRef[], labels: readonly string[], options?: RequestOptions): Promise<void>
  removeLabels(
    emails: EmailRef | readonly EmailRef[],
    labels: readonly string[],
    options?: RequestOptions
  ): Promise<void>
  downloadAttachment(attachment: Pick<Attachment, 'emailId' | 'id'>, options?: RequestOptions): Promise<Uint8Array>
  sync(options?: SyncOptions): Promise<SyncResult>
}
