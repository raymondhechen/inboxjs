import { InboxError, isInboxError } from '../errors'
import { base64ToBytes, bytesToBase64Url, utf8ToBytes } from '../internal/bytes'
import { toAddresses } from '../mime/address'
import { hasRecipients, normalizeOutgoing } from '../internal/outgoing'
import { searchAllPages } from '../internal/searchAll'
import { buildMimeMessage, type MimeMessageInput } from '../mime/compose'
import { findHeader } from '../mime/headers'
import type {
  Attachment,
  Draft,
  DraftPage,
  DraftRef,
  Email,
  EmailAddress,
  EmailPage,
  EmailSummary,
  EmailThread,
  Inbox,
  InboxHooks,
  InboxOptions,
  OutgoingEmail,
  ReadOptions,
  ReplyInput,
  RequestOptions,
  SearchFormat,
  SearchOptions,
  SentEmail,
  SyncOptions,
  SyncResult
} from '../types'
import type {
  GmailDraft,
  GmailDraftList,
  GmailHistoryList,
  GmailLabel,
  GmailMessage,
  GmailMessageList,
  GmailProfile,
  GmailThread,
  GmailWatchResponse
} from './api'
import { createTokenSource, type InboxAuth } from '../internal/oauth'
import { DEFAULT_MAX_CONCURRENCY, HttpTransport, type InboxRequest } from '../internal/transport'
import { gmailErrorFromResponse } from './errors'
import { findPart, getAttachmentSource, parseGmailMessage, parseGmailSummary } from './parse'
import { buildGmailQuery } from './query'

export type GmailInit = InboxAuth & InboxOptions

const GMAIL_API_URL = 'https://gmail.googleapis.com/gmail/v1/users/me/'
const GOOGLE_TOKEN_URL = 'https://oauth2.googleapis.com/token'

/**
 * Gmail's message-size ceiling, before transport encoding.
 * @see https://developers.google.com/workspace/gmail/api/guides/uploads
 */
const MAX_MESSAGE_BYTES = 35 * 1024 * 1024

const MAX_PAGE_SIZE = 500
const DEFAULT_PAGE_SIZE = 25
const BATCH_MODIFY_MAX_IDS = 1000
const HISTORY_PAGE_SIZE = 500

/** Label ids Gmail defines itself, which never need a lookup. */
const SYSTEM_LABEL_IDS = new Set([
  'INBOX',
  'UNREAD',
  'STARRED',
  'IMPORTANT',
  'SPAM',
  'TRASH',
  'SENT',
  'DRAFT',
  'CHAT',
  'CATEGORY_PERSONAL',
  'CATEGORY_SOCIAL',
  'CATEGORY_PROMOTIONS',
  'CATEGORY_UPDATES',
  'CATEGORY_FORUMS'
])

/**
 * Labels marking a message as something other than received mail. A watch
 * scoped to INBOX still gets the whole account's history, and every draft
 * autosave is a new message id, so without this filter a sync returns drafts
 * as new mail.
 */
const NOT_RECEIVED_LABELS = new Set(['DRAFT', 'CHAT', 'SPAM', 'TRASH'])

const isReceived = ({ labels }: EmailSummary) =>
  !labels.some((label) => NOT_RECEIVED_LABELS.has(label)) &&
  (!labels.includes('SENT') || labels.includes('INBOX'))

const toIdList = (ids: string | readonly string[]) =>
  typeof ids === 'string' ? [ids] : [...ids]

const sameAddress = (a: EmailAddress, b: EmailAddress) =>
  a.email.toLowerCase() === b.email.toLowerCase()

/** Drops repeats and anyone in `exclude`, keeping first appearances in order. */
const uniqueAddresses = (addresses: readonly EmailAddress[], exclude: readonly EmailAddress[] = []) =>
  addresses.filter(
    (address, index) =>
      !exclude.some((excluded) => sameAddress(excluded, address)) &&
      addresses.findIndex((other) => sameAddress(other, address)) === index
  )

const assertPageSize = (limit: number) => {
  if (!Number.isInteger(limit) || limit < 1 || limit > MAX_PAGE_SIZE) {
    throw new InboxError('invalid_request', `limit must be a whole number from 1 to ${MAX_PAGE_SIZE}`)
  }
}

const path = (...segments: string[]) => segments.map(encodeURIComponent).join('/')

/** Gmail-only features, and a way to call any Gmail endpoint with the SDK's auth, limits and retries. */
export class GmailApi {
  private readonly transport: HttpTransport

  public constructor(transport: HttpTransport) {
    this.transport = transport
  }

  /**
   * Calls any Gmail endpoint, such as `threads/{id}` with `fields`, through
   * the same token handling, concurrency limit and retries as everything else.
   */
  public async request<T>(request: Omit<InboxRequest, 'operation'> & { operation?: string }) {
    return await this.transport.request<T>({ operation: 'custom', ...request })
  }

  public async listLabels({ signal }: RequestOptions = {}) {
    const { labels } = await this.transport.request<{ labels?: GmailLabel[] }>({
      operation: 'labels.list',
      path: 'labels',
      signal
    })
    return labels ?? []
  }

  /**
   * Adds and removes labels. Takes label names (`Receipts`, `Work/Projects`)
   * or ids; Gmail itself only takes ids.
   */
  public async modifyLabels(
    ids: string | readonly string[],
    { add = [], remove = [] }: { add?: readonly string[]; remove?: readonly string[] },
    { signal }: RequestOptions = {}
  ) {
    const emailIds = toIdList(ids)
    if (emailIds.length === 0 || (add.length === 0 && remove.length === 0)) {
      return
    }
    const [addLabelIds, removeLabelIds] = await this.resolveLabelIds([add, remove], signal)
    for (let start = 0; start < emailIds.length; start += BATCH_MODIFY_MAX_IDS) {
      await this.transport.request({
        operation: 'messages.batchModify',
        method: 'POST',
        path: 'messages/batchModify',
        body: {
          ids: emailIds.slice(start, start + BATCH_MODIFY_MAX_IDS),
          addLabelIds,
          removeLabelIds
        },
        // Setting the same labels twice leaves the same result.
        idempotent: true,
        signal
      })
    }
  }

  /**
   * Asks Gmail to notify a Pub/Sub topic when the mailbox changes. A watch
   * lasts about a week; renew it daily.
   *
   * The returned `cursor` is only for a mailbox you have no sync cursor for
   * yet. On renewal keep your existing cursor: replacing it with the new one
   * skips every email that arrived since your last sync.
   * @see https://developers.google.com/workspace/gmail/api/guides/push
   */
  public async watch({
    topicName,
    labelIds = ['INBOX'],
    signal
  }: RequestOptions & { topicName: string; labelIds?: readonly string[] }) {
    const response = await this.transport.request<GmailWatchResponse>({
      operation: 'watch',
      method: 'POST',
      path: 'watch',
      body: { topicName, labelIds },
      idempotent: true,
      signal
    })
    return { cursor: response.historyId, expiresAt: new Date(Number(response.expiration)) }
  }

  public async stopWatch({ signal }: RequestOptions = {}) {
    await this.transport.request({
      operation: 'stop',
      method: 'POST',
      path: 'stop',
      idempotent: true,
      signal
    })
  }

  private async resolveLabelIds(groups: readonly (readonly string[])[], signal?: AbortSignal) {
    const needsLookup = groups.some((names) =>
      names.some((name) => !SYSTEM_LABEL_IDS.has(name.toUpperCase()))
    )
    const labels = needsLookup ? await this.listLabels({ signal }) : []
    return groups.map((names) =>
      names.map((name) => {
        const upperName = name.toUpperCase()
        if (SYSTEM_LABEL_IDS.has(upperName)) {
          return upperName
        }
        const match =
          labels.find((label) => label.id === name) ??
          labels.find((label) => label.name.toLowerCase() === name.toLowerCase())
        if (!match) {
          throw new InboxError('not_found', `No Gmail label named "${name}"`)
        }
        return match.id
      })
    )
  }
}

export class GmailInbox implements Inbox {
  public readonly provider = 'gmail'
  /** Gmail-only features: labels, push notifications and raw requests. */
  public readonly gmail: GmailApi
  private readonly transport: HttpTransport
  private readonly includeLinkUrls: boolean
  private readonly hooks: InboxHooks
  private selfEmail: Promise<string> | null = null

  public constructor(init: GmailInit) {
    const fetchImpl: typeof fetch =
      init.fetch ?? ((input, requestInit) => globalThis.fetch(input, requestInit))
    this.hooks = init.hooks ?? {}
    this.includeLinkUrls = init.includeLinkUrls ?? false
    this.transport = new HttpTransport({
      baseUrl: GMAIL_API_URL,
      providerName: 'Gmail',
      toError: gmailErrorFromResponse,
      tokens: createTokenSource(
        init,
        { url: GOOGLE_TOKEN_URL, providerName: 'Google' },
        fetchImpl
      ),
      fetch: fetchImpl,
      maxConcurrency: init.maxConcurrency ?? DEFAULT_MAX_CONCURRENCY,
      retry: init.retry ?? {},
      hooks: this.hooks
    })
    this.gmail = new GmailApi(this.transport)
  }

  public async getProfile({ signal }: RequestOptions = {}) {
    const profile = await this.transport.request<GmailProfile>({
      operation: 'getProfile',
      path: 'profile',
      signal
    })
    return {
      email: profile.emailAddress,
      messagesTotal: profile.messagesTotal,
      threadsTotal: profile.threadsTotal,
      /** The mailbox's current history id: a sync cursor for "from now on". */
      historyId: profile.historyId
    }
  }

  public search(options: SearchOptions & { format: 'summary' }): Promise<EmailPage<EmailSummary>>
  public search(options?: SearchOptions & { format?: 'full' }): Promise<EmailPage>
  public async search(
    options: SearchOptions & { format?: SearchFormat } = {}
  ): Promise<EmailPage<EmailSummary> | EmailPage> {
    const { limit = DEFAULT_PAGE_SIZE, pageToken, format = 'full', signal } = options
    assertPageSize(limit)
    const query = buildGmailQuery(options)
    const list = await this.transport.request<GmailMessageList>({
      operation: 'messages.list',
      path: 'messages',
      // Gmail calls the request parameter `pageToken`; a token sent under the
      // response's name, `nextPageToken`, is ignored and returns page one again.
      query: { q: query || undefined, maxResults: limit, pageToken },
      signal
    })
    const ids = (list.messages ?? []).map(({ id }) => id)
    const messages = await this.fetchMessages(ids, format === 'full' ? 'full' : 'metadata', signal)
    return {
      emails: messages.map((message) =>
        format === 'full' ? this.parse(message, options) : parseGmailSummary(message)
      ),
      nextPageToken: list.nextPageToken ?? null
    }
  }

  public searchAll(options: SearchOptions & { format: 'summary' }): AsyncGenerator<EmailSummary>
  public searchAll(options?: SearchOptions & { format?: 'full' }): AsyncGenerator<Email>
  public searchAll(
    options: SearchOptions & { format?: SearchFormat } = {}
  ): AsyncGenerator<EmailSummary> {
    const { format = 'full' } = options
    return searchAllPages<EmailSummary>(
      (pageOptions) =>
        format === 'summary'
          ? this.search({ ...pageOptions, format: 'summary' })
          : this.search({ ...pageOptions, format: 'full' }),
      options
    )
  }

  public async get(id: string, options: ReadOptions = {}) {
    return this.parse(await this.fetchMessage(id, 'full', options.signal), options)
  }

  public async getThread(id: string, options: ReadOptions = {}): Promise<EmailThread> {
    const thread = await this.transport.request<GmailThread>({
      operation: 'threads.get',
      path: path('threads', id),
      query: { format: 'full' },
      signal: options.signal
    })
    return {
      id: thread.id,
      emails: (thread.messages ?? []).map((message) => this.parse(message, options))
    }
  }

  public async send(email: OutgoingEmail, { signal }: RequestOptions = {}): Promise<SentEmail> {
    const outgoing = normalizeOutgoing(email)
    if (!hasRecipients(outgoing)) {
      throw new InboxError('invalid_request', 'An email needs at least one recipient')
    }
    return await this.sendRaw({ raw: this.encode({ ...outgoing, inReplyTo: null, references: [] }) }, signal)
  }

  /**
   * Replies in the email's thread, to its `Reply-To` or sender (or, on an
   * email you sent, to its original recipients). Sets `Re:`, `In-Reply-To`
   * and `References` so every mail client threads it.
   */
  public async reply(to: EmailSummary | string, reply: ReplyInput, { signal }: RequestOptions = {}) {
    const { input, threadId } = await this.buildReply(to, reply, signal)
    return await this.sendRaw({ raw: this.encode(input), threadId }, signal)
  }

  public async createDraft(email: OutgoingEmail, { signal }: RequestOptions = {}) {
    return await this.saveDraft({ raw: this.encode(this.toMimeInput(email)) }, signal)
  }

  public async draftReply(to: EmailSummary | string, reply: ReplyInput, { signal }: RequestOptions = {}) {
    const { input, threadId } = await this.buildReply(to, reply, signal)
    return await this.saveDraft({ raw: this.encode(input), threadId }, signal)
  }

  public async listDrafts({
    limit = DEFAULT_PAGE_SIZE,
    pageToken,
    signal,
    ...readOptions
  }: ReadOptions & { limit?: number; pageToken?: string } = {}): Promise<DraftPage> {
    assertPageSize(limit)
    const list = await this.transport.request<GmailDraftList>({
      operation: 'drafts.list',
      path: 'drafts',
      query: { maxResults: limit, pageToken },
      signal
    })
    const drafts = await Promise.all(
      (list.drafts ?? []).map(async ({ id }): Promise<Draft | null> => {
        try {
          const draft = await this.transport.request<GmailDraft>({
            operation: 'drafts.get',
            path: path('drafts', id),
            query: { format: 'full' },
            signal
          })
          return draft.message ? { id: draft.id, email: this.parse(draft.message, readOptions) } : null
        } catch (error) {
          // Sent or deleted between the listing and this read.
          if (isInboxError(error, 'not_found')) {
            this.hooks.onEmailSkipped?.({ emailId: id, reason: 'deleted' })
            return null
          }
          throw error
        }
      })
    )
    return {
      drafts: drafts.filter((draft): draft is Draft => draft !== null),
      nextPageToken: list.nextPageToken ?? null
    }
  }

  public async sendDraft(id: string, { signal }: RequestOptions = {}): Promise<SentEmail> {
    const message = await this.transport.request<GmailMessage>({
      operation: 'drafts.send',
      method: 'POST',
      path: 'drafts/send',
      body: { id },
      idempotent: false,
      signal
    })
    return { id: message.id, threadId: message.threadId }
  }

  public async deleteDraft(id: string, { signal }: RequestOptions = {}) {
    await this.transport.request({
      operation: 'drafts.delete',
      method: 'DELETE',
      path: path('drafts', id),
      idempotent: true,
      signal
    })
  }

  public async markRead(ids: string | readonly string[], options?: RequestOptions) {
    await this.gmail.modifyLabels(ids, { remove: ['UNREAD'] }, options)
  }

  public async markUnread(ids: string | readonly string[], options?: RequestOptions) {
    await this.gmail.modifyLabels(ids, { add: ['UNREAD'] }, options)
  }

  /** Takes emails out of the inbox without deleting them. */
  public async archive(ids: string | readonly string[], options?: RequestOptions) {
    await this.gmail.modifyLabels(ids, { remove: ['INBOX'] }, options)
  }

  public async trash(ids: string | readonly string[], { signal }: RequestOptions = {}) {
    await this.moveTrash(ids, 'trash', signal)
  }

  public async untrash(ids: string | readonly string[], { signal }: RequestOptions = {}) {
    await this.moveTrash(ids, 'untrash', signal)
  }

  /**
   * An attachment's bytes. Works from an `Attachment` this SDK returned, or a
   * stored `{ emailId, id }`: small attachments arrive inside the email, and
   * an attachment id Gmail no longer accepts is looked up again.
   */
  public async downloadAttachment(
    attachment: Pick<Attachment, 'emailId' | 'id'>,
    { signal }: RequestOptions = {}
  ) {
    const source = getAttachmentSource(attachment)
    if (source?.data) {
      return base64ToBytes(source.data)
    }
    if (source?.attachmentId) {
      try {
        return await this.fetchAttachment(attachment.emailId, source.attachmentId, signal)
      } catch (error) {
        if (!isInboxError(error, 'not_found') && !isInboxError(error, 'invalid_request')) {
          throw error
        }
      }
    }
    const message = await this.fetchMessage(attachment.emailId, 'full', signal)
    const part = findPart(message.payload, attachment.id)
    if (part?.body?.data) {
      return base64ToBytes(part.body.data)
    }
    if (part?.body?.attachmentId) {
      return await this.fetchAttachment(attachment.emailId, part.body.attachmentId, signal)
    }
    throw new InboxError('not_found', `Email ${attachment.emailId} has no attachment ${attachment.id}`)
  }

  /**
   * New and deleted emails since `cursor`. Without a cursor, returns one for
   * "from now on" and no emails.
   *
   * If any new email cannot be read the whole call throws, so the cursor is
   * never moved past mail you did not get: retry with the same cursor. A
   * cursor older than Gmail's history (about a week) throws `stale_cursor`.
   * @see https://developers.google.com/workspace/gmail/api/guides/sync
   */
  public async sync(options: SyncOptions = {}): Promise<SyncResult> {
    const { cursor, limit, onlyReceived = true, signal } = options
    if (limit !== undefined && (!Number.isInteger(limit) || limit < 1)) {
      throw new InboxError('invalid_request', 'limit must be a positive whole number')
    }
    if (!cursor) {
      const { historyId } = await this.getProfile({ signal })
      return { cursor: historyId, emails: [], deletedIds: [], hasMore: false }
    }

    // Ordered sets: history arrives oldest first.
    const addedIds = new Set<string>()
    const deletedIds = new Set<string>()
    let nextCursor = cursor
    let hasMore = false
    let pageToken: string | undefined

    pages: do {
      let page: GmailHistoryList
      try {
        page = await this.transport.request<GmailHistoryList>({
          operation: 'history.list',
          path: 'history',
          query: {
            startHistoryId: cursor,
            historyTypes: ['messageAdded', 'messageDeleted'],
            maxResults: HISTORY_PAGE_SIZE,
            pageToken
          },
          signal
        })
      } catch (error) {
        if (isInboxError(error, 'not_found')) {
          throw new InboxError(
            'stale_cursor',
            'Gmail no longer keeps history back to this cursor. Call sync({}) for a new one and fetch what you missed with search.',
            { status: 404, cause: error }
          )
        }
        throw error
      }

      const records = page.history ?? []
      for (const [index, record] of records.entries()) {
        for (const { message } of record.messagesAdded ?? []) {
          addedIds.add(message.id)
        }
        // A draft autosave adds a new message and deletes the last one, so
        // most drafts cancel out here.
        for (const { message } of record.messagesDeleted ?? []) {
          addedIds.delete(message.id)
          deletedIds.add(message.id)
        }
        if (limit !== undefined && addedIds.size >= limit) {
          const isLastRecord = index === records.length - 1 && !page.nextPageToken
          if (!isLastRecord) {
            // Later records start after this one, so its id resumes exactly here.
            nextCursor = record.id
            hasMore = true
            break pages
          }
        }
      }
      nextCursor = page.historyId ?? nextCursor
      pageToken = page.nextPageToken
    } while (pageToken)

    const messages = await this.fetchMessages([...addedIds], 'full', signal)
    const emails = messages
      .map((message) => this.parse(message, options))
      .filter((email) => !onlyReceived || isReceived(email))
    return { cursor: nextCursor, emails, deletedIds: [...deletedIds], hasMore }
  }

  private parse(message: GmailMessage, { includeLinkUrls }: ReadOptions) {
    return parseGmailMessage(message, { includeLinkUrls: includeLinkUrls ?? this.includeLinkUrls })
  }

  private async fetchMessage(id: string, format: 'full' | 'metadata', signal?: AbortSignal) {
    return await this.transport.request<GmailMessage>({
      operation: 'messages.get',
      path: path('messages', id),
      query: { format },
      signal
    })
  }

  /**
   * Reads listed messages, in order, through the mailbox's in-flight limit.
   * One deleted or moved since it was listed is left out rather than failing
   * the rest: the listing just answered, so only that message is gone.
   */
  private async fetchMessages(ids: readonly string[], format: 'full' | 'metadata', signal?: AbortSignal) {
    const messages = await Promise.all(
      ids.map(async (id) => {
        try {
          return await this.fetchMessage(id, format, signal)
        } catch (error) {
          if (isInboxError(error, 'not_found')) {
            this.hooks.onEmailSkipped?.({ emailId: id, reason: 'deleted' })
            return null
          }
          throw error
        }
      })
    )
    return messages.filter((message): message is GmailMessage => message !== null)
  }

  private async fetchAttachment(emailId: string, attachmentId: string, signal?: AbortSignal) {
    const { data } = await this.transport.request<{ data?: string }>({
      operation: 'messages.attachments.get',
      path: path('messages', emailId, 'attachments', attachmentId),
      signal
    })
    return base64ToBytes(data ?? '')
  }

  private async moveTrash(ids: string | readonly string[], action: 'trash' | 'untrash', signal?: AbortSignal) {
    await Promise.all(
      toIdList(ids).map((id) =>
        this.transport.request({
          operation: `messages.${action}`,
          method: 'POST',
          path: path('messages', id, action),
          idempotent: true,
          signal
        })
      )
    )
  }

  private async sendRaw(message: { raw: string; threadId?: string }, signal?: AbortSignal): Promise<SentEmail> {
    const sent = await this.transport.request<GmailMessage>({
      operation: 'messages.send',
      method: 'POST',
      path: 'messages/send',
      body: message,
      idempotent: false,
      signal
    })
    return { id: sent.id, threadId: sent.threadId }
  }

  private async saveDraft(message: { raw: string; threadId?: string }, signal?: AbortSignal): Promise<DraftRef> {
    const draft = await this.transport.request<GmailDraft>({
      operation: 'drafts.create',
      method: 'POST',
      path: 'drafts',
      body: { message },
      idempotent: false,
      signal
    })
    return {
      id: draft.id,
      emailId: draft.message?.id ?? '',
      threadId: draft.message?.threadId ?? ''
    }
  }

  private toMimeInput(email: OutgoingEmail): MimeMessageInput {
    return { ...normalizeOutgoing(email), inReplyTo: null, references: [] }
  }

  private encode(input: MimeMessageInput) {
    // Every byte of the built message is ASCII, so its length is its size.
    const mime = buildMimeMessage(input)
    if (mime.length > MAX_MESSAGE_BYTES) {
      throw new InboxError(
        'message_too_large',
        `The email is ${mime.length} bytes, over Gmail's limit of ${MAX_MESSAGE_BYTES}`
      )
    }
    return bytesToBase64Url(utf8ToBytes(mime))
  }

  private async getSelfEmail(signal?: AbortSignal) {
    this.selfEmail ??= this.getProfile({ signal }).then(
      ({ email }) => email.toLowerCase(),
      (error: unknown) => {
        this.selfEmail = null
        throw error
      }
    )
    return await this.selfEmail
  }

  private async buildReply(to: EmailSummary | string, reply: ReplyInput, signal?: AbortSignal) {
    const original =
      typeof to === 'string'
        ? parseGmailSummary(await this.fetchMessage(to, 'metadata', signal))
        : to
    const self = await this.getSelfEmail(signal)
    const isSelf = (address: EmailAddress) => address.email.toLowerCase() === self
    const sentByMe = original.from !== null && isSelf(original.from)

    const primary = sentByMe
      ? original.to
      : original.replyTo.length > 0
        ? original.replyTo
        : original.from
          ? [original.from]
          : []
    const primaryOthers = primary.filter((address) => !isSelf(address))
    // Someone replying to an email they sent themselves still reaches themselves.
    const recipients = uniqueAddresses(primaryOthers.length > 0 ? primaryOthers : primary)
    if (recipients.length === 0) {
      throw new InboxError('invalid_request', `Email ${original.id} has no sender to reply to`)
    }
    const everyoneElse = reply.replyAll
      ? sentByMe
        ? original.cc
        : [...original.to, ...original.cc]
      : []
    const cc = uniqueAddresses(
      [...everyoneElse, ...toAddresses(reply.cc)].filter((address) => !isSelf(address)),
      recipients
    )

    const references = [
      ...(findHeader(original.headers, 'References')?.split(/\s+/).filter(Boolean) ?? []),
      ...(original.internetMessageId ? [original.internetMessageId] : [])
    ]
    const input: MimeMessageInput = {
      from: null,
      to: recipients,
      cc,
      bcc: toAddresses(reply.bcc),
      replyTo: [],
      subject: /^re:/i.test(original.subject) ? original.subject : `Re: ${original.subject}`,
      text: reply.text ?? null,
      html: reply.html ?? null,
      attachments: reply.attachments ?? [],
      inReplyTo: original.internetMessageId,
      references: [...new Set(references)],
      headers: reply.headers ?? {}
    }
    return { input, threadId: original.threadId }
  }
}

/**
 * A Gmail inbox.
 *
 * ```ts
 * const inbox = gmail({ accessToken })
 * const { emails } = await inbox.search({ from: 'amazon.com', unread: true })
 * ```
 */
export const gmail = (init: GmailInit) => new GmailInbox(init)
