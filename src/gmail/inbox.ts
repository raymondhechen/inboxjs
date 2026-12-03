import { InboxError, isInboxError } from '../errors'
import { base64ToBytes, bytesToBase64Url, utf8ToBytes } from '../internal/bytes'
import { createTokenSource, type InboxAuth } from '../internal/oauth'
import { hasRecipients, normalizeOutgoing } from '../internal/outgoing'
import { Paginated } from '../internal/paginated'
import { apiPath, assertPageSize, assertSyncLimit, DEFAULT_PAGE_SIZE, toIds } from '../internal/refs'
import { DEFAULT_MAX_CONCURRENCY, HttpTransport, type InboxRequest } from '../internal/transport'
import { toAddresses } from '../mime/address'
import { buildMimeMessage, type MimeMessageInput } from '../mime/compose'
import { findHeader } from '../mime/headers'
import type {
  Attachment,
  Draft,
  DraftPage,
  Email,
  EmailAddress,
  EmailPage,
  EmailRef,
  EmailSummary,
  EmailThread,
  Inbox,
  InboxDrafts,
  InboxHooks,
  InboxOptions,
  Label,
  OutgoingEmail,
  ReplyInput,
  RequestOptions,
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
import { gmailErrorFromResponse } from './errors'
import { findPart, getAttachmentSource, type LabelNameOf, parseGmailMessage, parseGmailSummary } from './parse'
import { buildGmailQuery } from './query'

export type GmailInit = InboxAuth & InboxOptions

const GMAIL_API_URL = 'https://gmail.googleapis.com/gmail/v1/users/me/'
const GOOGLE_TOKEN_URL = 'https://oauth2.googleapis.com/token'

/**
 * Gmail's message-size ceiling, before transport encoding.
 * @see https://developers.google.com/workspace/gmail/api/guides/uploads
 */
const MAX_MESSAGE_BYTES = 35 * 1024 * 1024

const BATCH_MODIFY_MAX_IDS = 1000
const HISTORY_PAGE_SIZE = 500

/** Label ids Gmail defines itself. Their names are their ids. */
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

const isReceived = ({ labelIds = [] }: GmailMessage) =>
  !labelIds.some((label) => NOT_RECEIVED_LABELS.has(label)) &&
  (!labelIds.includes('SENT') || labelIds.includes('INBOX'))

const sameAddress = (a: EmailAddress, b: EmailAddress) => a.email.toLowerCase() === b.email.toLowerCase()

/** Drops repeats and anyone in `exclude`, keeping first appearances in order. */
const uniqueAddresses = (addresses: readonly EmailAddress[], exclude: readonly EmailAddress[] = []) =>
  addresses.filter(
    (address, index) =>
      !exclude.some((excluded) => sameAddress(excluded, address)) &&
      addresses.findIndex((other) => sameAddress(other, address)) === index
  )

/** Whether `to` already carries what a reply needs, or is only an id. */
const isSummary = (to: EmailRef): to is EmailSummary =>
  typeof to !== 'string' && 'threadId' in to && 'headers' in to && 'from' in to

const draftId = (draft: Draft | string) => (typeof draft === 'string' ? draft : draft.id)

/** Gmail-only features, and a way to call any Gmail endpoint with the SDK's auth, limits and retries. */
export class GmailApi {
  private readonly transport: HttpTransport

  public constructor(transport: HttpTransport) {
    this.transport = transport
  }

  /**
   * Calls any Gmail endpoint, relative to
   * `https://gmail.googleapis.com/gmail/v1/users/me/` (such as `threads/{id}`),
   * through the same token handling, concurrency limit and retries.
   */
  public async request<T>(request: Omit<InboxRequest, 'operation'> & { operation?: string }) {
    return await this.transport.request<T>({ operation: 'custom', ...request })
  }

  /**
   * Asks Gmail to notify a Pub/Sub topic when the mailbox changes. A watch
   * lasts about a week; call this again daily to renew it.
   * @see https://developers.google.com/workspace/gmail/api/guides/push
   */
  public async watch({
    topicName,
    labelIds = ['INBOX'],
    signal
  }: RequestOptions & { topicName: string; labelIds?: readonly string[] }) {
    // Gmail also returns a history id here. It is left out on purpose: taking
    // it as the sync cursor on a renewal skips every email since the last sync.
    const { expiration } = await this.transport.request<GmailWatchResponse>({
      operation: 'watch',
      method: 'POST',
      path: 'watch',
      body: { topicName, labelIds },
      idempotent: true,
      signal
    })
    return { expiresAt: new Date(Number(expiration)) }
  }

  public async stopWatch({ signal }: RequestOptions = {}) {
    await this.transport.request({ operation: 'stop', method: 'POST', path: 'stop', idempotent: true, signal })
  }
}

export class GmailInbox implements Inbox {
  public readonly provider = 'gmail'
  /** Gmail-only features: push notifications and raw requests. */
  public readonly gmail: GmailApi
  public readonly drafts: InboxDrafts = {
    create: async (email, { signal } = {}) =>
      await this.saveDraft(
        { raw: this.encode({ ...normalizeOutgoing(email), inReplyTo: null, references: [] }) },
        signal
      ),
    reply: async (to, reply, { signal } = {}) => {
      const { input, threadId } = await this.buildReply(to, reply, signal)
      return await this.saveDraft({ raw: this.encode(input), threadId }, signal)
    },
    list: ({ limit = DEFAULT_PAGE_SIZE, pageToken, signal } = {}) =>
      new Paginated<Draft, DraftPage>({
        pageToken,
        itemsOf: (page) => page.drafts,
        fetchPage: async (token) => {
          assertPageSize(limit)
          const list = await this.transport.request<GmailDraftList>({
            operation: 'drafts.list',
            path: 'drafts',
            query: { maxResults: limit, pageToken: token },
            signal
          })
          const drafts = await Promise.all((list.drafts ?? []).map(({ id }) => this.getDraft(id, signal)))
          return {
            drafts: drafts.filter((draft): draft is Draft => draft !== null),
            nextPageToken: list.nextPageToken ?? null
          }
        }
      }),
    send: async (draft, { signal } = {}) => {
      const message = await this.transport.request<GmailMessage>({
        operation: 'drafts.send',
        method: 'POST',
        path: 'drafts/send',
        body: { id: draftId(draft) },
        idempotent: false,
        signal
      })
      return { id: message.id, threadId: message.threadId }
    },
    delete: async (draft, { signal } = {}) => {
      await this.transport.request({
        operation: 'drafts.delete',
        method: 'DELETE',
        path: apiPath('drafts', draftId(draft)),
        idempotent: true,
        signal
      })
    }
  }

  private readonly transport: HttpTransport
  private readonly includeLinkUrls: boolean
  private readonly hooks: InboxHooks
  private selfEmail: Promise<string> | null = null
  private labelNames: Map<string, string> | null = null

  public constructor(init: GmailInit) {
    const fetchImpl: typeof fetch = init.fetch ?? ((input, requestInit) => globalThis.fetch(input, requestInit))
    this.hooks = init.hooks ?? {}
    this.includeLinkUrls = init.includeLinkUrls ?? false
    this.transport = new HttpTransport({
      baseUrl: GMAIL_API_URL,
      providerName: 'Gmail',
      toError: gmailErrorFromResponse,
      tokens: createTokenSource(init, { url: GOOGLE_TOKEN_URL, providerName: 'Google' }, fetchImpl),
      fetch: fetchImpl,
      maxConcurrency: init.maxConcurrency ?? DEFAULT_MAX_CONCURRENCY,
      retry: init.retry ?? {},
      hooks: this.hooks
    })
    this.gmail = new GmailApi(this.transport)
  }

  public async getProfile({ signal }: RequestOptions = {}) {
    const { emailAddress } = await this.fetchProfile(signal)
    return { email: emailAddress }
  }

  public search(options: SearchOptions & { format: 'summary' }): Paginated<EmailSummary, EmailPage<EmailSummary>>
  public search(options?: SearchOptions & { format?: 'full' }): Paginated<Email, EmailPage>
  public search(
    options: SearchOptions = {}
  ): Paginated<Email, EmailPage> | Paginated<EmailSummary, EmailPage<EmailSummary>> {
    const { limit = DEFAULT_PAGE_SIZE, format = 'full', signal } = options
    return new Paginated<EmailSummary, EmailPage<EmailSummary>>({
      pageToken: options.pageToken,
      itemsOf: (page) => page.emails,
      fetchPage: async (pageToken) => {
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
        const messages = await this.fetchMessages(
          (list.messages ?? []).map(({ id }) => id),
          format === 'full' ? 'full' : 'metadata',
          signal
        )
        const labelNameOf = await this.labelNamesFor(messages, signal)
        return {
          emails: messages.map((message) =>
            format === 'full' ? this.parse(message, labelNameOf) : parseGmailSummary(message, labelNameOf)
          ),
          nextPageToken: list.nextPageToken ?? null
        }
      }
    })
  }

  public async get(id: string, { signal }: RequestOptions = {}) {
    const message = await this.fetchMessage(id, 'full', signal)
    return this.parse(message, await this.labelNamesFor([message], signal))
  }

  public async getThread(threadId: string, { signal }: RequestOptions = {}): Promise<EmailThread> {
    const thread = await this.transport.request<GmailThread>({
      operation: 'threads.get',
      path: apiPath('threads', threadId),
      query: { format: 'full' },
      signal
    })
    const messages = thread.messages ?? []
    const labelNameOf = await this.labelNamesFor(messages, signal)
    return { id: thread.id, emails: messages.map((message) => this.parse(message, labelNameOf)) }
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
  public async reply(to: EmailRef, reply: ReplyInput, { signal }: RequestOptions = {}) {
    const { input, threadId } = await this.buildReply(to, reply, signal)
    return await this.sendRaw({ raw: this.encode(input), threadId }, signal)
  }

  public async markRead(emails: EmailRef | readonly EmailRef[], options?: RequestOptions) {
    await this.modifyLabelIds(emails, { remove: ['UNREAD'] }, options)
  }

  public async markUnread(emails: EmailRef | readonly EmailRef[], options?: RequestOptions) {
    await this.modifyLabelIds(emails, { add: ['UNREAD'] }, options)
  }

  /** Takes emails out of the inbox without deleting them. */
  public async archive(emails: EmailRef | readonly EmailRef[], options?: RequestOptions) {
    await this.modifyLabelIds(emails, { remove: ['INBOX'] }, options)
  }

  public async trash(emails: EmailRef | readonly EmailRef[], { signal }: RequestOptions = {}) {
    await this.moveTrash(emails, 'trash', signal)
  }

  public async untrash(emails: EmailRef | readonly EmailRef[], { signal }: RequestOptions = {}) {
    await this.moveTrash(emails, 'untrash', signal)
  }

  /** Every label, Gmail's system labels (`INBOX`, `STARRED`...) included. */
  public async listLabels({ signal }: RequestOptions = {}): Promise<Label[]> {
    const { labels = [] } = await this.transport.request<{ labels?: GmailLabel[] }>({
      operation: 'labels.list',
      path: 'labels',
      signal
    })
    this.labelNames = new Map(labels.map(({ id, name }) => [id, name]))
    return labels.map(({ id, name }) => ({ id, name }))
  }

  /** Adds labels by name, creating any that do not exist yet. */
  public async addLabels(
    emails: EmailRef | readonly EmailRef[],
    labels: readonly string[],
    { signal }: RequestOptions = {}
  ) {
    const add = await this.resolveLabelIds(labels, { create: true, signal })
    await this.modifyLabelIds(emails, { add }, { signal })
  }

  /** Removes labels by name. A label that does not exist is already removed. */
  public async removeLabels(
    emails: EmailRef | readonly EmailRef[],
    labels: readonly string[],
    { signal }: RequestOptions = {}
  ) {
    const remove = await this.resolveLabelIds(labels, { create: false, signal })
    await this.modifyLabelIds(emails, { remove }, { signal })
  }

  /**
   * An attachment's bytes. Works from an `Attachment` this SDK returned, or a
   * stored `{ emailId, id }`: small attachments arrive inside the email, and
   * an attachment id Gmail no longer accepts is looked up again.
   */
  public async downloadAttachment(attachment: Pick<Attachment, 'emailId' | 'id'>, { signal }: RequestOptions = {}) {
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
   * Mail received since `cursor`, and emails deleted since. Without a cursor,
   * returns one for "from now on" and no emails. Drafts, sent mail, chats,
   * spam and trash are left out.
   *
   * If any new email cannot be read the whole call throws, so the cursor is
   * never moved past mail you did not get: retry with the same cursor. A
   * cursor older than Gmail's history (about a week) throws `stale_cursor`.
   * @see https://developers.google.com/workspace/gmail/api/guides/sync
   */
  public async sync({ cursor, limit, signal }: SyncOptions = {}): Promise<SyncResult> {
    assertSyncLimit(limit)
    if (!cursor) {
      const { historyId } = await this.fetchProfile(signal)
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
            'Gmail no longer keeps history back to this cursor. Call sync() for a new one and search for what you missed.',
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

    const messages = (await this.fetchMessages([...addedIds], 'full', signal)).filter(isReceived)
    const labelNameOf = await this.labelNamesFor(messages, signal)
    return {
      cursor: nextCursor,
      emails: messages.map((message) => this.parse(message, labelNameOf)),
      deletedIds: [...deletedIds],
      hasMore
    }
  }

  private parse(message: GmailMessage, labelNameOf: LabelNameOf) {
    return parseGmailMessage(message, { includeLinkUrls: this.includeLinkUrls, labelNameOf })
  }

  private async fetchProfile(signal?: AbortSignal) {
    return await this.transport.request<GmailProfile>({ operation: 'getProfile', path: 'profile', signal })
  }

  /**
   * Names for the label ids on these messages. The label list is read once
   * per inbox, and again only when a message carries a label created since.
   */
  private async labelNamesFor(messages: readonly GmailMessage[], signal?: AbortSignal): Promise<LabelNameOf> {
    const userLabelIds = messages.flatMap(({ labelIds = [] }) => labelIds.filter((id) => !SYSTEM_LABEL_IDS.has(id)))
    if (userLabelIds.some((id) => !this.labelNames?.has(id))) {
      await this.listLabels({ signal })
    }
    return (labelId) => this.labelNames?.get(labelId) ?? labelId
  }

  private async resolveLabelIds(
    names: readonly string[],
    { create, signal }: { create: boolean; signal?: AbortSignal }
  ) {
    const needsLookup = names.some((name) => !SYSTEM_LABEL_IDS.has(name.toUpperCase()))
    const labels = needsLookup ? await this.listLabels({ signal }) : []
    const ids: string[] = []
    for (const name of names) {
      const upperName = name.toUpperCase()
      if (SYSTEM_LABEL_IDS.has(upperName)) {
        ids.push(upperName)
        continue
      }
      const match =
        labels.find((label) => label.id === name) ??
        labels.find((label) => label.name.toLowerCase() === name.toLowerCase())
      if (match) {
        ids.push(match.id)
      } else if (create) {
        const created = await this.transport.request<GmailLabel>({
          operation: 'labels.create',
          method: 'POST',
          path: 'labels',
          body: { name },
          idempotent: false,
          signal
        })
        this.labelNames?.set(created.id, created.name)
        ids.push(created.id)
      }
    }
    return ids
  }

  private async modifyLabelIds(
    emails: EmailRef | readonly EmailRef[],
    { add = [], remove = [] }: { add?: readonly string[]; remove?: readonly string[] },
    { signal }: RequestOptions = {}
  ) {
    const ids = toIds(emails)
    if (ids.length === 0 || (add.length === 0 && remove.length === 0)) {
      return
    }
    for (let start = 0; start < ids.length; start += BATCH_MODIFY_MAX_IDS) {
      await this.transport.request({
        operation: 'messages.batchModify',
        method: 'POST',
        path: 'messages/batchModify',
        body: { ids: ids.slice(start, start + BATCH_MODIFY_MAX_IDS), addLabelIds: add, removeLabelIds: remove },
        // Setting the same labels twice leaves the same result.
        idempotent: true,
        signal
      })
    }
  }

  private async fetchMessage(id: string, format: 'full' | 'metadata', signal?: AbortSignal) {
    return await this.transport.request<GmailMessage>({
      operation: 'messages.get',
      path: apiPath('messages', id),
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
            this.hooks.onEmailSkipped?.({ emailId: id })
            return null
          }
          throw error
        }
      })
    )
    return messages.filter((message): message is GmailMessage => message !== null)
  }

  /** A draft with its email, or null when it was sent or deleted since it was listed. */
  private async getDraft(id: string, signal?: AbortSignal): Promise<Draft | null> {
    let draft: GmailDraft
    try {
      draft = await this.transport.request<GmailDraft>({
        operation: 'drafts.get',
        path: apiPath('drafts', id),
        query: { format: 'full' },
        signal
      })
    } catch (error) {
      if (isInboxError(error, 'not_found')) {
        this.hooks.onEmailSkipped?.({ emailId: id })
        return null
      }
      throw error
    }
    if (!draft.message) {
      return null
    }
    return { id: draft.id, email: this.parse(draft.message, await this.labelNamesFor([draft.message], signal)) }
  }

  private async fetchAttachment(emailId: string, attachmentId: string, signal?: AbortSignal) {
    const { data } = await this.transport.request<{ data?: string }>({
      operation: 'messages.attachments.get',
      path: apiPath('messages', emailId, 'attachments', attachmentId),
      signal
    })
    return base64ToBytes(data ?? '')
  }

  private async moveTrash(emails: EmailRef | readonly EmailRef[], action: 'trash' | 'untrash', signal?: AbortSignal) {
    await Promise.all(
      toIds(emails).map((id) =>
        this.transport.request({
          operation: `messages.${action}`,
          method: 'POST',
          path: apiPath('messages', id, action),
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

  private async saveDraft(message: { raw: string; threadId?: string }, signal?: AbortSignal) {
    const { id } = await this.transport.request<GmailDraft>({
      operation: 'drafts.create',
      method: 'POST',
      path: 'drafts',
      body: { message },
      idempotent: false,
      signal
    })
    const draft = await this.getDraft(id, signal)
    if (!draft) {
      throw new InboxError('not_found', `Draft ${id} was gone right after it was created`)
    }
    return draft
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
    this.selfEmail ??= this.fetchProfile(signal).then(
      ({ emailAddress }) => emailAddress.toLowerCase(),
      (error: unknown) => {
        this.selfEmail = null
        throw error
      }
    )
    return await this.selfEmail
  }

  private async buildReply(to: EmailRef, reply: ReplyInput, signal?: AbortSignal) {
    const original = isSummary(to)
      ? to
      : parseGmailSummary(await this.fetchMessage(typeof to === 'string' ? to : to.id, 'metadata', signal))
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
    const everyoneElse = reply.replyAll ? (sentByMe ? original.cc : [...original.to, ...original.cc]) : []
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
