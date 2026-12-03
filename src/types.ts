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
  /** The attachment's part id: stable for as long as the email exists. */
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
  /** Gmail: label ids, such as `INBOX`, `UNREAD` or `Label_12`. Outlook: category names. */
  labels: string[]
  isUnread: boolean
  /**
   * Every header, in order, as the provider returned them. Outlook returns
   * headers only for received mail, and none in `summary` results.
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

export interface EmailThread {
  id: string
  /** Oldest first. */
  emails: Email[]
}

export interface EmailPage<T extends EmailSummary = Email> {
  emails: T[]
  /** Pass to the next `search` for the following page; null on the last page. */
  nextPageToken: string | null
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

export interface DraftRef {
  id: string
  emailId: string
  threadId: string
}

export interface Draft {
  id: string
  email: Email
}

export interface DraftPage {
  drafts: Draft[]
  nextPageToken: string | null
}

export interface RequestOptions {
  signal?: AbortSignal
}

export interface ReadOptions extends RequestOptions {
  /**
   * Keep link URLs in text converted from HTML, each after its link text in
   * square brackets. Off by default: tracking links are mostly noise, but a
   * reader following a confirmation or reset link needs them.
   */
  includeLinkUrls?: boolean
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

/** Options every provider takes. */
export interface InboxOptions {
  /** A `fetch` to send requests with. Defaults to the global one. */
  fetch?: typeof fetch
  /** Requests this mailbox keeps in flight at once. Defaults to 4, which both Gmail and Outlook tolerate. */
  maxConcurrency?: number
  /** Backoff for refused requests, or false to never retry. */
  retry?: RetryOptions | false
  /** The default for `includeLinkUrls` on reads. */
  includeLinkUrls?: boolean
  hooks?: InboxHooks
}

/** Callbacks for metrics, logs and request budgets. The SDK itself never logs. */
export interface InboxHooks {
  /** Runs before every request is sent. Throw to refuse it (a caller-side budget). */
  beforeRequest?(info: { operation: string }): void | Promise<void>
  /** Runs before each retry's wait. */
  onRetry?(info: {
    operation: string
    attempt: number
    delayMs: number
    error: unknown
  }): void
  /** Runs when a listed email vanished before it could be read, and was left out. */
  onEmailSkipped?(info: { emailId: string; reason: 'deleted' }): void
}

export type Mailbox =
  | 'inbox'
  | 'sent'
  | 'drafts'
  | 'spam'
  | 'trash'
  | 'starred'
  | 'important'
  | 'anywhere'

export interface SearchOptions extends ReadOptions {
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
  /** A label name, such as `Receipts` or `Work/Projects`. */
  label?: string
  /** Where to look. Without it, everywhere but spam and trash. */
  in?: Mailbox
  /** Emails per page, 1 to 500. Defaults to 25. With `searchAll`, the most emails in total. */
  limit?: number
  pageToken?: string
}

export type SearchFormat = 'full' | 'summary'

export interface SyncOptions extends ReadOptions {
  /** The cursor from the last sync. Leave it out to get a starting cursor. */
  cursor?: string | null
  /** The most new emails to return; `hasMore` says when more are waiting. */
  limit?: number
  /**
   * Only return mail the user received: no drafts, chats, spam, trash or mail
   * they sent (unless they sent it to themselves). Defaults to true. Outlook
   * syncs the Inbox folder, which only ever holds received mail.
   */
  onlyReceived?: boolean
}

export interface SyncResult {
  /** Store this and pass it to the next sync. */
  cursor: string
  /** New emails since the last cursor, oldest first. */
  emails: Email[]
  /** Ids of emails deleted since the last cursor (Outlook: removed from the Inbox, which includes moves). */
  deletedIds: string[]
  /** Whether `limit` stopped the sync early; sync again with the new cursor for the rest. */
  hasMore: boolean
}

/** What every provider offers. Provider-only features live on the provider's own object. */
export interface Inbox {
  readonly provider: string
  getProfile(options?: RequestOptions): Promise<{ email: string }>
  search(
    options: SearchOptions & { format: 'summary' }
  ): Promise<EmailPage<EmailSummary>>
  search(options?: SearchOptions & { format?: 'full' }): Promise<EmailPage>
  searchAll(
    options: SearchOptions & { format: 'summary' }
  ): AsyncGenerator<EmailSummary>
  searchAll(options?: SearchOptions & { format?: 'full' }): AsyncGenerator<Email>
  get(id: string, options?: ReadOptions): Promise<Email>
  getThread(id: string, options?: ReadOptions): Promise<EmailThread>
  send(email: OutgoingEmail, options?: RequestOptions): Promise<SentEmail>
  reply(
    to: EmailSummary | string,
    reply: ReplyInput,
    options?: RequestOptions
  ): Promise<SentEmail>
  createDraft(email: OutgoingEmail, options?: RequestOptions): Promise<DraftRef>
  draftReply(
    to: EmailSummary | string,
    reply: ReplyInput,
    options?: RequestOptions
  ): Promise<DraftRef>
  listDrafts(
    options?: ReadOptions & { limit?: number; pageToken?: string }
  ): Promise<DraftPage>
  sendDraft(id: string, options?: RequestOptions): Promise<SentEmail>
  deleteDraft(id: string, options?: RequestOptions): Promise<void>
  markRead(ids: string | readonly string[], options?: RequestOptions): Promise<void>
  markUnread(
    ids: string | readonly string[],
    options?: RequestOptions
  ): Promise<void>
  archive(ids: string | readonly string[], options?: RequestOptions): Promise<void>
  trash(ids: string | readonly string[], options?: RequestOptions): Promise<void>
  untrash(ids: string | readonly string[], options?: RequestOptions): Promise<void>
  downloadAttachment(
    attachment: Pick<Attachment, 'emailId' | 'id'>,
    options?: RequestOptions
  ): Promise<Uint8Array>
  sync(options?: SyncOptions): Promise<SyncResult>
}
