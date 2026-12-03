import { InboxError, isInboxError } from '../errors'
import { base64ToBytes, bytesToBase64, bytesToBase64Url, bytesToUtf8, utf8ToBytes } from '../internal/bytes'
import { createTokenSource, type InboxAuth } from '../internal/oauth'
import { hasRecipients, type NormalizedOutgoing, normalizeOutgoing } from '../internal/outgoing'
import { Paginated } from '../internal/paginated'
import { apiPath, assertPageSize, assertSyncLimit, DEFAULT_PAGE_SIZE, toIds } from '../internal/refs'
import { DEFAULT_MAX_CONCURRENCY, HttpTransport, type InboxRequest } from '../internal/transport'
import { formatAddress, toAddresses } from '../mime/address'
import { guessMimeType, toBytes } from '../mime/compose'
import { assertSingleLine } from '../mime/headers'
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
  OutgoingAttachment,
  OutgoingEmail,
  ReplyInput,
  RequestOptions,
  SearchOptions,
  SentEmail,
  SyncOptions,
  SyncResult
} from '../types'
import type {
  GraphAttachment,
  GraphCollection,
  GraphItemBody,
  GraphMailFolder,
  GraphMessage,
  GraphRecipient,
  GraphSubscription
} from './api'
import { outlookErrorFromResponse } from './errors'
import { parseOutlookMessage, parseOutlookSummary } from './parse'
import { buildOutlookSearch, odataString, toGraphDateTime } from './query'

export type OutlookInit = InboxAuth &
  InboxOptions & {
    /**
     * The Microsoft Entra tenant to refresh tokens against: `common` (the
     * default), `organizations`, `consumers` or a tenant id.
     */
    tenant?: string
    /** Scopes to ask for on refresh. Defaults to what the user consented to, plus `offline_access`. */
    scope?: string
  }

const GRAPH_API_URL = 'https://graph.microsoft.com/v1.0/'
const DEFAULT_SCOPE = 'https://graph.microsoft.com/.default offline_access'

const SUMMARY_SELECT = [
  'id',
  'conversationId',
  'internetMessageId',
  'subject',
  'bodyPreview',
  'from',
  'sender',
  'toRecipients',
  'ccRecipients',
  'bccRecipients',
  'replyTo',
  'receivedDateTime',
  'sentDateTime',
  'isRead',
  'categories',
  'hasAttachments'
].join(',')
const FULL_SELECT = `${SUMMARY_SELECT},body,internetMessageHeaders`
// Without a $select, an expanded attachment carries all of its bytes.
const ATTACHMENTS_EXPAND = 'attachments($select=id,name,contentType,size,isInline)'
const FULL_QUERY = { $select: FULL_SELECT, $expand: ATTACHMENTS_EXPAND }

/**
 * Graph refuses request bodies over 4 MB, and base64 grows a file by a third,
 * so a file this size or larger goes up through an upload session instead.
 * @see https://learn.microsoft.com/graph/outlook-large-attachments
 */
const INLINE_ATTACHMENT_MAX_BYTES = 3 * 1024 * 1024
/** Upload chunks must be a multiple of 320 KiB. */
const UPLOAD_CHUNK_BYTES = 320 * 1024 * 10

/** Within Graph's lifetime limit for mail subscriptions. Renew before it ends. */
const SUBSCRIPTION_DEFAULT_MINUTES = 4230

/**
 * How far back of the newest email it reported a sync still accepts new ones,
 * for mail that shows up in the folder a little after its receipt time.
 */
const SYNC_MARGIN_MS = 5 * 60_000
const SYNC_RECENT_MAX = 500

const draftId = (draft: Draft | string) => (typeof draft === 'string' ? draft : draft.id)

const toRecipient = (address: EmailAddress): GraphRecipient => {
  // Refuses anything that is not an address, the same as a Gmail send would.
  formatAddress(address)
  return { emailAddress: { address: address.email, ...(address.name ? { name: address.name } : {}) } }
}

const toBody = ({ text, html }: { text?: string | null; html?: string | null }): GraphItemBody =>
  html != null ? { contentType: 'html', content: html } : { contentType: 'text', content: text ?? '' }

/** Graph accepts only `X-` headers, and only when the message is created. */
const toInternetHeaders = (headers: Readonly<Record<string, string>> | undefined) => {
  const entries = Object.entries(headers ?? {})
  for (const [name, value] of entries) {
    if (!/^x-[!-9;-~]+$/i.test(name)) {
      throw new InboxError('invalid_request', `Outlook only sends custom headers named X-..., not "${name}"`)
    }
    assertSingleLine(`The ${name} header`, value)
  }
  return entries.length > 0 ? { internetMessageHeaders: entries.map(([name, value]) => ({ name, value })) } : {}
}

const toGraphMessage = (outgoing: NormalizedOutgoing) => {
  assertSingleLine('The subject', outgoing.subject)
  return {
    subject: outgoing.subject,
    body: toBody(outgoing),
    toRecipients: outgoing.to.map(toRecipient),
    ccRecipients: outgoing.cc.map(toRecipient),
    bccRecipients: outgoing.bcc.map(toRecipient),
    replyTo: outgoing.replyTo.map(toRecipient),
    ...(outgoing.from ? { from: toRecipient(outgoing.from) } : {}),
    ...toInternetHeaders(outgoing.headers)
  }
}

interface DeltaItem {
  id: string
  receivedDateTime?: string
  '@removed'?: { reason?: string }
}

/** What an Outlook sync cursor carries; opaque to callers. */
interface SyncState {
  v: 1
  /** The delta or next link to resume from. */
  link: string
  /** The newest receipt time reported so far, in ms. */
  watermark: number
  /** Emails received within the margin of the watermark, already reported or already there. */
  recent: [string, number][]
}

const encodeCursor = (state: SyncState) => bytesToBase64Url(utf8ToBytes(JSON.stringify(state)))

const decodeCursor = (cursor: string): SyncState => {
  try {
    const state = JSON.parse(bytesToUtf8(base64ToBytes(cursor))) as Partial<SyncState>
    if (
      state.v === 1 &&
      typeof state.link === 'string' &&
      typeof state.watermark === 'number' &&
      Array.isArray(state.recent)
    ) {
      return state as SyncState
    }
  } catch {
    // Fall through to the error below.
  }
  throw new InboxError('invalid_request', 'Not an Outlook sync cursor')
}

/** Outlook-only features, and a way to call any Graph endpoint with the SDK's auth, limits and retries. */
export class OutlookApi {
  private readonly transport: HttpTransport

  public constructor(transport: HttpTransport) {
    this.transport = transport
  }

  /**
   * Calls any Graph endpoint, relative to `https://graph.microsoft.com/v1.0/`
   * (such as `me/mailFolders`), through the same token handling, concurrency
   * limit and retries.
   */
  public async request<T>(request: Omit<InboxRequest, 'operation'> & { operation?: string }) {
    return await this.transport.request<T>({ operation: 'custom', ...request })
  }

  public async listFolders({ signal }: RequestOptions = {}) {
    const folders: GraphMailFolder[] = []
    let page = await this.transport.request<GraphCollection<GraphMailFolder>>({
      operation: 'mailFolders.list',
      path: 'me/mailFolders',
      query: { $top: 100 },
      signal
    })
    folders.push(...page.value)
    while (page['@odata.nextLink']) {
      page = await this.transport.request<GraphCollection<GraphMailFolder>>({
        operation: 'mailFolders.list',
        url: page['@odata.nextLink'],
        signal
      })
      folders.push(...page.value)
    }
    return folders
  }

  /**
   * Moves emails to a folder: a folder id, or a well-known name such as
   * `inbox`, `archive`, `deleteditems` or `junkemail`. Ids stay the same
   * after the move.
   */
  public async move(emails: EmailRef | readonly EmailRef[], folder: string, { signal }: RequestOptions = {}) {
    await Promise.all(
      toIds(emails).map((id) =>
        this.transport.request({
          operation: 'messages.move',
          method: 'POST',
          path: apiPath('me', 'messages', id, 'move'),
          body: { destinationId: folder },
          idempotent: true,
          signal
        })
      )
    )
  }

  /**
   * Asks Graph to POST to your webhook when mail arrives in a folder. Graph
   * checks the webhook while this call runs, so it must already answer the
   * `validationToken` handshake (see `parseOutlookNotifications`).
   * Subscriptions last about three days; renew them before `expiresAt`.
   */
  public async subscribe({
    notificationUrl,
    clientState,
    folder = 'inbox',
    expiresAt = new Date(Date.now() + SUBSCRIPTION_DEFAULT_MINUTES * 60_000),
    signal
  }: RequestOptions & {
    notificationUrl: string
    /** A secret Graph echoes in every notification, so you can tell them from forgeries. */
    clientState: string
    folder?: string
    expiresAt?: Date
  }) {
    const subscription = await this.transport.request<GraphSubscription>({
      operation: 'subscriptions.create',
      method: 'POST',
      path: 'subscriptions',
      body: {
        changeType: 'created',
        notificationUrl,
        resource: `me/mailFolders(${odataString(folder)})/messages`,
        expirationDateTime: toGraphDateTime(expiresAt),
        clientState
      },
      idempotent: false,
      signal
    })
    return { id: subscription.id, expiresAt: new Date(subscription.expirationDateTime) }
  }

  public async renewSubscription(
    id: string,
    {
      expiresAt = new Date(Date.now() + SUBSCRIPTION_DEFAULT_MINUTES * 60_000),
      signal
    }: RequestOptions & { expiresAt?: Date } = {}
  ) {
    const subscription = await this.transport.request<GraphSubscription>({
      operation: 'subscriptions.update',
      method: 'PATCH',
      path: apiPath('subscriptions', id),
      body: { expirationDateTime: toGraphDateTime(expiresAt) },
      idempotent: true,
      signal
    })
    return { id: subscription.id, expiresAt: new Date(subscription.expirationDateTime) }
  }

  public async unsubscribe(id: string, { signal }: RequestOptions = {}) {
    await this.transport.request({
      operation: 'subscriptions.delete',
      method: 'DELETE',
      path: apiPath('subscriptions', id),
      idempotent: true,
      signal
    })
  }
}

export class OutlookInbox implements Inbox {
  public readonly provider = 'outlook'
  /** Outlook-only features: folders, change notifications and raw requests. */
  public readonly outlook: OutlookApi
  public readonly drafts: InboxDrafts = {
    create: async (email, { signal } = {}) => {
      const draft = await this.createDraftMessage(normalizeOutgoing(email), signal)
      return await this.readDraft(draft.id, signal)
    },
    reply: async (to, reply, { signal } = {}) => {
      const draft = await this.createReplyDraft(to, reply, signal)
      return await this.readDraft(draft.id, signal)
    },
    list: ({ limit = DEFAULT_PAGE_SIZE, pageToken, signal } = {}) =>
      new Paginated<Draft, DraftPage>({
        pageToken,
        itemsOf: (page) => page.drafts,
        fetchPage: async (token) => {
          assertPageSize(limit)
          const page = await this.fetchPage(token, {
            operation: 'drafts.list',
            path: 'me/mailFolders/drafts/messages',
            query: { $top: limit, ...FULL_QUERY },
            signal
          })
          return {
            drafts: page.value.map((message): Draft => ({ id: message.id, email: this.parse(message) })),
            nextPageToken: page['@odata.nextLink'] ?? null
          }
        }
      }),
    send: async (draft, { signal } = {}) => {
      const message = await this.transport.request<GraphMessage>({
        operation: 'messages.get',
        path: apiPath('me', 'messages', draftId(draft)),
        query: { $select: 'id,conversationId' },
        signal
      })
      return await this.sendDraftMessage(message, signal, { discardOnFailure: false })
    },
    delete: async (draft, { signal } = {}) => {
      await this.transport.request({
        operation: 'messages.delete',
        method: 'DELETE',
        path: apiPath('me', 'messages', draftId(draft)),
        idempotent: true,
        signal
      })
    }
  }

  private readonly transport: HttpTransport
  private readonly fetchImpl: typeof fetch
  private readonly includeLinkUrls: boolean
  private readonly hooks: InboxHooks

  public constructor(init: OutlookInit) {
    this.fetchImpl = init.fetch ?? ((input, requestInit) => globalThis.fetch(input, requestInit))
    this.hooks = init.hooks ?? {}
    this.includeLinkUrls = init.includeLinkUrls ?? false
    this.transport = new HttpTransport({
      baseUrl: GRAPH_API_URL,
      providerName: 'Outlook',
      toError: outlookErrorFromResponse,
      // Outlook ids change when an email moves folders (archive, trash) unless
      // you ask for immutable ones.
      defaultHeaders: { prefer: 'IdType="ImmutableId"' },
      tokens: createTokenSource(
        init,
        {
          url: `https://login.microsoftonline.com/${encodeURIComponent(init.tenant ?? 'common')}/oauth2/v2.0/token`,
          extraParams: { scope: init.scope ?? DEFAULT_SCOPE },
          providerName: 'Microsoft'
        },
        this.fetchImpl
      ),
      fetch: this.fetchImpl,
      maxConcurrency: init.maxConcurrency ?? DEFAULT_MAX_CONCURRENCY,
      retry: init.retry ?? {},
      hooks: this.hooks
    })
    this.outlook = new OutlookApi(this.transport)
  }

  public async getProfile({ signal }: RequestOptions = {}) {
    const user = await this.transport.request<{ mail?: string | null; userPrincipalName?: string }>({
      operation: 'me.get',
      path: 'me',
      query: { $select: 'mail,userPrincipalName' },
      signal
    })
    return { email: user.mail || user.userPrincipalName || '' }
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
        const { path, query } = buildOutlookSearch(options)
        const page = await this.fetchPage(pageToken, {
          operation: 'messages.list',
          path,
          query: { ...query, $top: limit, ...(format === 'full' ? FULL_QUERY : { $select: SUMMARY_SELECT }) },
          signal
        })
        return {
          emails: page.value.map((message) => (format === 'full' ? this.parse(message) : parseOutlookSummary(message))),
          nextPageToken: page['@odata.nextLink'] ?? null
        }
      }
    })
  }

  public async get(id: string, { signal }: RequestOptions = {}) {
    return this.parse(await this.fetchMessage(id, signal))
  }

  /** A conversation's emails, oldest first. `threadId` is an email's `threadId`. */
  public async getThread(threadId: string, { signal }: RequestOptions = {}): Promise<EmailThread> {
    const messages: GraphMessage[] = []
    let nextLink: string | undefined
    do {
      const page = await this.fetchPage(nextLink, {
        operation: 'messages.list',
        path: 'me/messages',
        // Graph refuses an $orderby that is not also the first $filter term,
        // so the order is set here instead.
        query: { $filter: `conversationId eq ${odataString(threadId)}`, $top: 100, ...FULL_QUERY },
        signal
      })
      messages.push(...page.value)
      nextLink = page['@odata.nextLink']
    } while (nextLink)
    return {
      id: threadId,
      emails: messages
        .map((message) => this.parse(message))
        .toSorted((a, b) => a.receivedAt.getTime() - b.receivedAt.getTime())
    }
  }

  public async send(email: OutgoingEmail, { signal }: RequestOptions = {}): Promise<SentEmail> {
    const outgoing = normalizeOutgoing(email)
    if (!hasRecipients(outgoing)) {
      throw new InboxError('invalid_request', 'An email needs at least one recipient')
    }
    // Sent as a draft first: that is the only way to attach files over 3 MB,
    // and the only way to learn the conversation id.
    const draft = await this.createDraftMessage(outgoing, signal)
    return await this.sendDraftMessage(draft, signal)
  }

  /**
   * Replies in the email's conversation. Outlook picks the recipients (with
   * `replyAll`, everyone but you) and sets the threading headers; the body is
   * only what you pass, without the quoted original.
   */
  public async reply(to: EmailRef, reply: ReplyInput, { signal }: RequestOptions = {}) {
    const draft = await this.createReplyDraft(to, reply, signal)
    return await this.sendDraftMessage(draft, signal)
  }

  public async markRead(emails: EmailRef | readonly EmailRef[], { signal }: RequestOptions = {}) {
    await this.setRead(emails, true, signal)
  }

  public async markUnread(emails: EmailRef | readonly EmailRef[], { signal }: RequestOptions = {}) {
    await this.setRead(emails, false, signal)
  }

  /** Moves emails to the Archive folder. */
  public async archive(emails: EmailRef | readonly EmailRef[], options?: RequestOptions) {
    await this.outlook.move(emails, 'archive', options)
  }

  /** Moves emails to Deleted Items. */
  public async trash(emails: EmailRef | readonly EmailRef[], options?: RequestOptions) {
    await this.outlook.move(emails, 'deleteditems', options)
  }

  /** Moves emails back to the Inbox. */
  public async untrash(emails: EmailRef | readonly EmailRef[], options?: RequestOptions) {
    await this.outlook.move(emails, 'inbox', options)
  }

  /** The mailbox's categories, Outlook's labels. */
  public async listLabels({ signal }: RequestOptions = {}): Promise<Label[]> {
    const { value } = await this.transport.request<GraphCollection<{ id: string; displayName: string }>>({
      operation: 'masterCategories.list',
      path: 'me/outlook/masterCategories',
      signal
    })
    return value.map(({ id, displayName }) => ({ id, name: displayName }))
  }

  /** Adds categories by name. Outlook takes any name, listed in the mailbox's categories or not. */
  public async addLabels(emails: EmailRef | readonly EmailRef[], labels: readonly string[], options?: RequestOptions) {
    await this.modifyCategories(emails, { add: labels }, options)
  }

  public async removeLabels(
    emails: EmailRef | readonly EmailRef[],
    labels: readonly string[],
    options?: RequestOptions
  ) {
    await this.modifyCategories(emails, { remove: labels }, options)
  }

  public async downloadAttachment(attachment: Pick<Attachment, 'emailId' | 'id'>, { signal }: RequestOptions = {}) {
    const attachmentPath = apiPath('me', 'messages', attachment.emailId, 'attachments', attachment.id)
    const found = await this.transport.request<GraphAttachment>({
      operation: 'attachments.get',
      path: attachmentPath,
      signal
    })
    if (found.contentBytes !== undefined) {
      return base64ToBytes(found.contentBytes)
    }
    // An attached email or calendar item has no contentBytes; its raw form
    // (MIME for an email) comes from $value.
    return await this.transport.request<Uint8Array>({
      operation: 'attachments.getValue',
      path: `${attachmentPath}/$value`,
      responseType: 'bytes',
      signal
    })
  }

  /**
   * New and removed Inbox emails since `cursor`, from Graph's delta query.
   * Without a cursor, returns one for "from now on" and no emails.
   *
   * Delta also reports emails that only changed (read, flagged), so only
   * emails received since the last reported one count as new. If any new
   * email cannot be read the whole call throws: retry with the same cursor.
   * @see https://learn.microsoft.com/graph/delta-query-messages
   */
  public async sync({ cursor, limit, signal }: SyncOptions = {}): Promise<SyncResult> {
    assertSyncLimit(limit)
    if (!cursor) {
      return await this.startSync(signal)
    }

    const state = decodeCursor(cursor)
    const recent = new Map(state.recent)
    const floor = state.watermark - SYNC_MARGIN_MS
    const newIds = new Map<string, number>()
    const deletedIds = new Set<string>()
    let link = state.link
    let hasMore = false

    for (;;) {
      const page = await this.transport.request<GraphCollection<DeltaItem>>({
        operation: 'messages.delta',
        url: link,
        signal
      })
      for (const item of page.value) {
        if (item['@removed']) {
          newIds.delete(item.id)
          deletedIds.add(item.id)
          continue
        }
        const receivedMs = Date.parse(item.receivedDateTime ?? '')
        if (Number.isFinite(receivedMs) && receivedMs > floor && !recent.has(item.id)) {
          newIds.set(item.id, receivedMs)
        }
      }
      if (page['@odata.deltaLink']) {
        link = page['@odata.deltaLink']
        break
      }
      link = this.nextDeltaLink(page)
      if (limit !== undefined && newIds.size >= limit) {
        hasMore = true
        break
      }
    }

    const messages = await this.fetchMessages([...newIds.keys()], signal)
    let watermark = state.watermark
    for (const receivedMs of newIds.values()) {
      watermark = Math.max(watermark, receivedMs)
    }
    const nextRecent = [...recent, ...newIds]
      .filter(([, receivedMs]) => receivedMs > watermark - SYNC_MARGIN_MS)
      .slice(-SYNC_RECENT_MAX)
    return {
      cursor: encodeCursor({ v: 1, link, watermark, recent: nextRecent }),
      emails: messages.map((message) => this.parse(message)),
      deletedIds: [...deletedIds],
      hasMore
    }
  }

  private async startSync(signal?: AbortSignal): Promise<SyncResult> {
    const watermark = Date.now()
    // Starting a little in the past, and remembering what is already there,
    // keeps mail that lands during the clock skew between here and Exchange
    // from being reported as new when it later changes.
    const since = new Date(watermark - SYNC_MARGIN_MS)
    const recent: [string, number][] = []
    let page = await this.transport.request<GraphCollection<DeltaItem>>({
      operation: 'messages.delta',
      path: 'me/mailFolders/inbox/messages/delta',
      query: { $select: 'id,receivedDateTime', $filter: `receivedDateTime ge ${toGraphDateTime(since)}` },
      signal
    })
    for (;;) {
      for (const item of page.value) {
        const receivedMs = Date.parse(item.receivedDateTime ?? '')
        if (!item['@removed'] && Number.isFinite(receivedMs)) {
          recent.push([item.id, receivedMs])
        }
      }
      const deltaLink = page['@odata.deltaLink']
      if (deltaLink) {
        return {
          cursor: encodeCursor({ v: 1, link: deltaLink, watermark, recent: recent.slice(-SYNC_RECENT_MAX) }),
          emails: [],
          deletedIds: [],
          hasMore: false
        }
      }
      page = await this.transport.request<GraphCollection<DeltaItem>>({
        operation: 'messages.delta',
        url: this.nextDeltaLink(page),
        signal
      })
    }
  }

  private nextDeltaLink(page: GraphCollection<unknown>) {
    const next = page['@odata.nextLink']
    if (!next) {
      throw new InboxError('unavailable', 'Outlook ended a delta page without a next or delta link')
    }
    return next
  }

  private parse(message: GraphMessage) {
    return parseOutlookMessage(message, { includeLinkUrls: this.includeLinkUrls })
  }

  /** The first page of a listing, or the page a next link names (which already holds the whole query). */
  private async fetchPage(
    nextLink: string | undefined,
    request: Omit<InboxRequest, 'url'>
  ): Promise<GraphCollection<GraphMessage>> {
    return await this.transport.request<GraphCollection<GraphMessage>>(
      nextLink ? { operation: request.operation, url: nextLink, signal: request.signal } : request
    )
  }

  private async fetchMessage(id: string, signal?: AbortSignal) {
    return await this.transport.request<GraphMessage>({
      operation: 'messages.get',
      path: apiPath('me', 'messages', id),
      query: FULL_QUERY,
      signal
    })
  }

  /** Reads messages in order; one deleted since it was listed is left out rather than failing the rest. */
  private async fetchMessages(ids: readonly string[], signal?: AbortSignal) {
    const messages = await Promise.all(
      ids.map(async (id) => {
        try {
          return await this.fetchMessage(id, signal)
        } catch (error) {
          if (isInboxError(error, 'not_found')) {
            this.hooks.onEmailSkipped?.({ emailId: id })
            return null
          }
          throw error
        }
      })
    )
    return messages.filter((message): message is GraphMessage => message !== null)
  }

  private async readDraft(id: string, signal?: AbortSignal): Promise<Draft> {
    return { id, email: this.parse(await this.fetchMessage(id, signal)) }
  }

  private async setRead(emails: EmailRef | readonly EmailRef[], isRead: boolean, signal?: AbortSignal) {
    await Promise.all(
      toIds(emails).map((id) =>
        this.transport.request({
          operation: 'messages.update',
          method: 'PATCH',
          path: apiPath('me', 'messages', id),
          body: { isRead },
          idempotent: true,
          signal
        })
      )
    )
  }

  private async modifyCategories(
    emails: EmailRef | readonly EmailRef[],
    { add = [], remove = [] }: { add?: readonly string[]; remove?: readonly string[] },
    { signal }: RequestOptions = {}
  ) {
    const removing = new Set(remove.map((category) => category.toLowerCase()))
    await Promise.all(
      toIds(emails).map(async (id) => {
        const { categories = [] } = await this.transport.request<GraphMessage>({
          operation: 'messages.get',
          path: apiPath('me', 'messages', id),
          query: { $select: 'categories' },
          signal
        })
        const kept = categories.filter((category) => !removing.has(category.toLowerCase()))
        const added = add.filter(
          (category) => !kept.some((existing) => existing.toLowerCase() === category.toLowerCase())
        )
        await this.transport.request({
          operation: 'messages.update',
          method: 'PATCH',
          path: apiPath('me', 'messages', id),
          body: { categories: [...kept, ...added] },
          idempotent: true,
          signal
        })
      })
    )
  }

  private async createDraftMessage(outgoing: NormalizedOutgoing, signal?: AbortSignal) {
    const draft = await this.transport.request<GraphMessage>({
      operation: 'messages.create',
      method: 'POST',
      path: 'me/messages',
      body: toGraphMessage(outgoing),
      idempotent: false,
      signal
    })
    await this.withDraftCleanup(draft.id, () => this.attachAll(draft.id, outgoing.attachments, signal))
    return draft
  }

  private async createReplyDraft(to: EmailRef, reply: ReplyInput, signal?: AbortSignal) {
    const [id] = toIds(to)
    const bcc = toAddresses(reply.bcc)
    const extraCc = toAddresses(reply.cc)
    // Headers can only be set while the reply is being created.
    const message = {
      ...(bcc.length > 0 ? { bccRecipients: bcc.map(toRecipient) } : {}),
      ...toInternetHeaders(reply.headers)
    }
    const action = reply.replyAll ? 'createReplyAll' : 'createReply'
    const draft = await this.transport.request<GraphMessage>({
      operation: `messages.${action}`,
      method: 'POST',
      path: apiPath('me', 'messages', id ?? '', action),
      body: Object.keys(message).length > 0 ? { message } : {},
      idempotent: false,
      signal
    })
    await this.withDraftCleanup(draft.id, async () => {
      // Replacing the body drops the quoted original Outlook put there.
      await this.transport.request({
        operation: 'messages.update',
        method: 'PATCH',
        path: apiPath('me', 'messages', draft.id),
        body: {
          body: toBody(reply),
          ...(extraCc.length > 0 ? { ccRecipients: [...(draft.ccRecipients ?? []), ...extraCc.map(toRecipient)] } : {})
        },
        idempotent: true,
        signal
      })
      await this.attachAll(draft.id, reply.attachments ?? [], signal)
    })
    return draft
  }

  private async sendDraftMessage(
    draft: GraphMessage,
    signal?: AbortSignal,
    { discardOnFailure = true }: { discardOnFailure?: boolean } = {}
  ): Promise<SentEmail> {
    const send = () =>
      this.transport.request({
        operation: 'messages.send',
        method: 'POST',
        path: apiPath('me', 'messages', draft.id, 'send'),
        idempotent: false,
        signal
      })
    await (discardOnFailure ? this.withDraftCleanup(draft.id, send) : send())
    // Graph does not say what id the sent copy got.
    return { id: null, threadId: draft.conversationId ?? '' }
  }

  /** Runs `step`; if it fails, deletes the half-built draft so it does not linger in Drafts. */
  private async withDraftCleanup(id: string, step: () => Promise<unknown>) {
    try {
      await step()
    } catch (error) {
      await this.transport
        .request({
          operation: 'messages.delete',
          method: 'DELETE',
          path: apiPath('me', 'messages', id),
          idempotent: true
        })
        .catch(() => undefined)
      throw error
    }
  }

  private async attachAll(id: string, attachments: readonly OutgoingAttachment[], signal?: AbortSignal) {
    for (const attachment of attachments) {
      await this.attach(id, attachment, signal)
    }
  }

  private async attach(
    messageId: string,
    { filename, content, mimeType, contentId }: OutgoingAttachment,
    signal?: AbortSignal
  ) {
    assertSingleLine('An attachment file name', filename)
    const bytes = toBytes(content)
    const contentType = mimeType ?? guessMimeType(filename)
    const inline = contentId ? { isInline: true, contentId } : { isInline: false }
    const attachmentsPath = apiPath('me', 'messages', messageId, 'attachments')

    if (bytes.length < INLINE_ATTACHMENT_MAX_BYTES) {
      await this.transport.request({
        operation: 'attachments.create',
        method: 'POST',
        path: attachmentsPath,
        body: {
          '@odata.type': '#microsoft.graph.fileAttachment',
          name: filename,
          contentType,
          contentBytes: bytesToBase64(bytes),
          ...inline
        },
        idempotent: false,
        signal
      })
      return
    }

    const { uploadUrl } = await this.transport.request<{ uploadUrl: string }>({
      operation: 'attachments.createUploadSession',
      method: 'POST',
      path: `${attachmentsPath}/createUploadSession`,
      body: { AttachmentItem: { attachmentType: 'file', name: filename, size: bytes.length, contentType, ...inline } },
      idempotent: false,
      signal
    })
    if (!uploadUrl?.startsWith('https://')) {
      throw new InboxError('unavailable', 'Outlook returned no upload URL for a large attachment')
    }
    for (let start = 0; start < bytes.length; start += UPLOAD_CHUNK_BYTES) {
      const chunk = bytes.subarray(start, Math.min(start + UPLOAD_CHUNK_BYTES, bytes.length))
      let response: Response
      try {
        // The upload URL carries its own credential: Graph refuses chunks
        // that also send the bearer token.
        response = await this.fetchImpl(uploadUrl, {
          method: 'PUT',
          headers: {
            'content-type': 'application/octet-stream',
            'content-range': `bytes ${start}-${start + chunk.length - 1}/${bytes.length}`
          },
          body: chunk,
          signal
        })
      } catch (error) {
        if (signal?.aborted) {
          throw signal.reason
        }
        throw new InboxError('unavailable', 'Could not reach Outlook to upload an attachment', { cause: error })
      }
      if (!response.ok) {
        throw await outlookErrorFromResponse(response)
      }
      await response.body?.cancel()
    }
  }
}

/**
 * An Outlook (Microsoft 365 or Outlook.com) inbox, through Microsoft Graph.
 *
 * ```ts
 * const inbox = outlook({ accessToken })
 * const { emails } = await inbox.search({ from: 'amazon.com', unread: true })
 * ```
 */
export const outlook = (init: OutlookInit) => new OutlookInbox(init)
