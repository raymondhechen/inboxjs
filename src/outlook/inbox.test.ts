import { describe, expect, test, vi } from 'vitest'
import { bytesToBase64 } from '../internal/bytes'
import { createFakeFetch, type FakeRequest, json } from '../test/helpers'
import type { GraphMessage } from './api'
import { outlook } from './inbox'
import { parseOutlookNotifications } from './notifications'

const graphError = (status: number, code: string, message = code, headers: Record<string, string> = {}) =>
  json({ error: { code, message } }, { status, headers })

const graphMessage = (id: string, extra: Partial<GraphMessage> = {}): GraphMessage => ({
  id,
  conversationId: `conv-${id}`,
  internetMessageId: `<${id}@outlook.com>`,
  subject: 'Hello',
  bodyPreview: 'Hi there',
  body: { contentType: 'html', content: '<html><body><p>Hi <b>there</b></p></body></html>' },
  from: { emailAddress: { name: 'Ann', address: 'ann@example.com' } },
  toRecipients: [{ emailAddress: { name: 'me@example.com', address: 'me@example.com' } }],
  receivedDateTime: '2026-11-24T10:00:00Z',
  sentDateTime: '2026-11-24T09:59:58Z',
  isRead: false,
  categories: ['Receipts'],
  hasAttachments: false,
  attachments: [],
  ...extra
})

const graphPath = (request: FakeRequest) => request.url.pathname.replace('/v1.0/', '')

const createInbox = (handler: (request: FakeRequest) => Response | Promise<Response>, hooks = {}) => {
  const { fetch, requests } = createFakeFetch(handler)
  return { inbox: outlook({ accessToken: 'token', fetch, hooks, retry: false }), requests }
}

describe('reading', () => {
  test('parses Graph messages into emails, asking for immutable ids', async () => {
    const { inbox, requests } = createInbox(() => json(graphMessage('m1')))
    const email = await inbox.get('m1')
    expect(email).toMatchObject({
      id: 'm1',
      threadId: 'conv-m1',
      internetMessageId: '<m1@outlook.com>',
      from: { name: 'Ann', email: 'ann@example.com' },
      // Graph repeats the address as the name when there is none.
      to: [{ name: null, email: 'me@example.com' }],
      text: 'Hi there',
      receivedAt: new Date('2026-11-24T10:00:00Z'),
      sentAt: new Date('2026-11-24T09:59:58Z'),
      labels: ['Receipts'],
      isUnread: true
    })
    expect(requests[0]!.headers.get('prefer')).toBe('IdType="ImmutableId"')
    expect(requests[0]!.url.searchParams.get('$expand')).toBe('attachments($select=id,name,contentType,size,isInline)')
  })

  test('search sends a $filter or a $search and pages by next link', async () => {
    const nextLink = 'https://graph.microsoft.com/v1.0/me/messages?$skiptoken=abc'
    const { inbox, requests } = createInbox(() =>
      json({ value: [graphMessage('a'), graphMessage('b')], '@odata.nextLink': nextLink })
    )
    const page = await inbox.search({ unread: true, limit: 2 })
    expect(page.emails.map(({ id }) => id)).toEqual(['a', 'b'])
    expect(page.nextPageToken).toBe(nextLink)
    expect(requests[0]!.url.searchParams.get('$filter')).toBe('isRead eq false')
    expect(requests[0]!.url.searchParams.get('$top')).toBe('2')

    await inbox.search({ pageToken: nextLink })
    expect(requests[1]!.url.href).toBe(nextLink)

    await inbox.search({ from: 'ann@example.com', format: 'summary' })
    expect(requests[2]!.url.searchParams.get('$search')).toBe('"from:\\"ann@example.com\\""')
    expect(requests[2]!.url.searchParams.get('$expand')).toBeNull()
  })

  test('getThread returns a conversation oldest first', async () => {
    const { inbox, requests } = createInbox(() =>
      json({
        value: [
          graphMessage('late', { receivedDateTime: '2026-11-24T12:00:00Z' }),
          graphMessage('early', { receivedDateTime: '2026-11-24T08:00:00Z' })
        ]
      })
    )
    const thread = await inbox.getThread("conv'1")
    expect(thread.emails.map(({ id }) => id)).toEqual(['early', 'late'])
    expect(requests[0]!.url.searchParams.get('$filter')).toBe("conversationId eq 'conv''1'")
  })

  test('downloads file attachments, and attached emails through $value', async () => {
    const { inbox, requests } = createInbox((request) => {
      const path = graphPath(request)
      if (path === 'me/messages/m1/attachments/file') {
        return json({ id: 'file', contentBytes: bytesToBase64(new Uint8Array([1, 2, 3])) })
      }
      if (path === 'me/messages/m1/attachments/item') {
        return json({ id: 'item', '@odata.type': '#microsoft.graph.itemAttachment' })
      }
      return new Response(new Uint8Array([9, 9]))
    })
    expect(await inbox.downloadAttachment({ emailId: 'm1', id: 'file' })).toEqual(new Uint8Array([1, 2, 3]))
    expect(await inbox.downloadAttachment({ emailId: 'm1', id: 'item' })).toEqual(new Uint8Array([9, 9]))
    expect(graphPath(requests[2]!)).toBe('me/messages/m1/attachments/item/$value')
  })
})

describe('sending', () => {
  test('creates a draft, attaches files (large ones by upload session), then sends it', async () => {
    const uploads: { range: string | null; auth: string | null; size: number }[] = []
    const { inbox, requests } = createInbox((request) => {
      if (request.url.host === 'upload.outlook.example') {
        uploads.push({
          range: request.headers.get('content-range'),
          auth: request.headers.get('authorization'),
          size: (request.body as Uint8Array).length
        })
        return new Response(null, { status: 200 })
      }
      const path = graphPath(request)
      if (path === 'me/messages') {
        return json(graphMessage('draft-1', { conversationId: 'conv-new' }))
      }
      if (path.endsWith('createUploadSession')) {
        return json({ uploadUrl: 'https://upload.outlook.example/session' })
      }
      return new Response(null, { status: 202 })
    })

    const big = new Uint8Array(5 * 1024 * 1024)
    const sent = await inbox.send({
      to: ['Ann <ann@example.com>'],
      bcc: 'boss@example.com',
      subject: 'Report',
      html: '<p>Attached</p>',
      headers: { 'X-Campaign': 'weekly' },
      attachments: [
        { filename: 'notes.txt', content: 'hello' },
        { filename: 'big.pdf', content: big }
      ]
    })

    expect(sent).toEqual({ id: null, threadId: 'conv-new' })
    expect(requests[0]!.body).toEqual({
      subject: 'Report',
      body: { contentType: 'html', content: '<p>Attached</p>' },
      toRecipients: [{ emailAddress: { address: 'ann@example.com', name: 'Ann' } }],
      ccRecipients: [],
      bccRecipients: [{ emailAddress: { address: 'boss@example.com' } }],
      replyTo: [],
      internetMessageHeaders: [{ name: 'X-Campaign', value: 'weekly' }]
    })
    expect(requests[1]!.body).toMatchObject({
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: 'notes.txt',
      contentType: 'text/plain',
      contentBytes: btoa('hello'),
      isInline: false
    })
    expect(requests[2]!.body).toEqual({
      AttachmentItem: {
        attachmentType: 'file',
        name: 'big.pdf',
        size: big.length,
        contentType: 'application/pdf',
        isInline: false
      }
    })
    expect(uploads.map(({ range }) => range)).toEqual(['bytes 0-3276799/5242880', 'bytes 3276800-5242879/5242880'])
    expect(uploads.every(({ auth }) => auth === null)).toBe(true)
    expect(graphPath(requests.at(-1)!)).toBe('me/messages/draft-1/send')
  })

  test('a failed send deletes its half-built draft', async () => {
    const { inbox, requests } = createInbox((request) => {
      const path = graphPath(request)
      if (path === 'me/messages') {
        return json(graphMessage('draft-1'))
      }
      if (path.endsWith('/attachments')) {
        return graphError(400, 'ErrorAttachmentSizeShouldNotBeLessThanMinimumSize')
      }
      return new Response(null, { status: 204 })
    })
    await expect(
      inbox.send({ to: 'a@example.com', subject: 'x', text: 'x', attachments: [{ filename: 'a.txt', content: '' }] })
    ).rejects.toMatchObject({ code: 'invalid_request' })
    expect(requests.map((request) => `${request.method} ${graphPath(request)}`).at(-1)).toBe(
      'DELETE me/messages/draft-1'
    )
  })

  test('refuses custom headers Graph would reject', async () => {
    const { inbox, requests } = createInbox(() => json({}))
    await expect(
      inbox.send({ to: 'a@example.com', subject: 'x', text: 'x', headers: { 'List-Unsubscribe': '<x>' } })
    ).rejects.toMatchObject({ code: 'invalid_request' })
    expect(requests).toHaveLength(0)
  })

  test('replies through createReplyAll, replacing the quoted body and adding cc', async () => {
    const { inbox, requests } = createInbox((request) => {
      const path = graphPath(request)
      if (path.endsWith('createReplyAll')) {
        return json(
          graphMessage('reply-draft', {
            conversationId: 'conv-orig',
            ccRecipients: [{ emailAddress: { address: 'bob@example.com' } }]
          })
        )
      }
      return new Response(null, { status: 202 })
    })
    const sent = await inbox.reply('orig', { text: 'Sounds good', replyAll: true, cc: 'carl@example.com' })
    expect(sent).toEqual({ id: null, threadId: 'conv-orig' })
    expect(requests.map((request) => `${request.method} ${graphPath(request)}`)).toEqual([
      'POST me/messages/orig/createReplyAll',
      'PATCH me/messages/reply-draft',
      'POST me/messages/reply-draft/send'
    ])
    expect(requests[1]!.body).toEqual({
      body: { contentType: 'text', content: 'Sounds good' },
      ccRecipients: [
        { emailAddress: { address: 'bob@example.com' } },
        { emailAddress: { address: 'carl@example.com' } }
      ]
    })
  })

  test('a draft comes back with its email, attachments included', async () => {
    const { inbox, requests } = createInbox((request) =>
      request.method === 'POST'
        ? json(graphMessage('draft-1'))
        : json(
            graphMessage('draft-1', { attachments: [{ id: 'att', name: 'a.txt', contentType: 'text/plain', size: 2 }] })
          )
    )
    const draft = await inbox.drafts.create({
      to: 'a@example.com',
      subject: 'Hi',
      text: 'x',
      attachments: [{ filename: 'a.txt', content: 'hi' }]
    })
    expect(draft.id).toBe('draft-1')
    expect(draft.email.attachments.map(({ filename }) => filename)).toEqual(['a.txt'])
    expect(requests.map((request) => `${request.method} ${graphPath(request)}`)).toEqual([
      'POST me/messages',
      'POST me/messages/draft-1/attachments',
      'GET me/messages/draft-1'
    ])
  })

  test('labels are categories: listed from the mailbox, added and removed per email', async () => {
    const { inbox, requests } = createInbox((request) => {
      const path = graphPath(request)
      if (path === 'me/outlook/masterCategories') {
        return json({ value: [{ id: 'c1', displayName: 'Receipts', color: 'preset0' }] })
      }
      if (request.method === 'GET') {
        return json({ id: 'm1', categories: ['Receipts', 'Todo'] })
      }
      return json({})
    })
    expect(await inbox.listLabels()).toEqual([{ id: 'c1', name: 'Receipts' }])
    await inbox.addLabels({ id: 'm1' }, ['receipts', 'Travel'])
    expect(requests[2]!.body).toEqual({ categories: ['Receipts', 'Todo', 'Travel'] })
    await inbox.removeLabels('m1', ['TODO'])
    expect(requests[4]!.body).toEqual({ categories: ['Receipts'] })
  })

  test('archive, trash and untrash move between well-known folders', async () => {
    const { inbox, requests } = createInbox(() => json({}))
    await inbox.archive('a')
    await inbox.trash('b')
    await inbox.untrash('b')
    await inbox.markRead(['a', 'b'])
    expect(requests.map(({ body }) => body)).toEqual([
      { destinationId: 'archive' },
      { destinationId: 'deleteditems' },
      { destinationId: 'inbox' },
      { isRead: true },
      { isRead: true }
    ])
  })
})

describe('sync', () => {
  const deltaUrl = (token: string) =>
    `https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages/delta?$deltatoken=${token}`

  test('starts from now, remembering mail already there', async () => {
    vi.useFakeTimers({ now: new Date('2026-12-01T12:00:00Z') })
    try {
      const { inbox, requests } = createInbox(() =>
        json({
          value: [{ id: 'just-before', receivedDateTime: '2026-12-01T11:58:00Z' }],
          '@odata.deltaLink': deltaUrl('t1')
        })
      )
      const result = await inbox.sync()
      expect(result).toMatchObject({ emails: [], deletedIds: [], hasMore: false })
      expect(requests[0]!.url.searchParams.get('$filter')).toBe('receivedDateTime ge 2026-12-01T11:55:00Z')

      // A later change to that email is not reported as new mail.
      const { inbox: next } = createInbox(() =>
        json({
          value: [{ id: 'just-before', receivedDateTime: '2026-12-01T11:58:00Z' }],
          '@odata.deltaLink': deltaUrl('t2')
        })
      )
      expect((await next.sync({ cursor: result.cursor })).emails).toEqual([])
    } finally {
      vi.useRealTimers()
    }
  })

  test('reports new mail once, ignores changes to old mail, and lists removals', async () => {
    vi.useFakeTimers({ now: new Date('2026-12-01T12:00:00Z') })
    try {
      const start = await createInbox(() => json({ value: [], '@odata.deltaLink': deltaUrl('t1') })).inbox.sync()

      const round = (value: unknown[]) =>
        createInbox((request) =>
          graphPath(request).includes('/delta')
            ? json({ value, '@odata.deltaLink': deltaUrl('t-next') })
            : json(graphMessage(graphPath(request).split('/')[2]!))
        ).inbox

      const first = await round([
        { id: 'new', receivedDateTime: '2026-12-01T12:10:00Z' },
        { id: 'read-toggled', receivedDateTime: '2026-11-20T08:00:00Z' },
        { id: 'moved-out', '@removed': { reason: 'deleted' } }
      ]).sync({ cursor: start.cursor })
      expect(first.emails.map(({ id }) => id)).toEqual(['new'])
      expect(first.deletedIds).toEqual(['moved-out'])

      // The same email changing again later is not new a second time.
      const second = await round([
        { id: 'new', receivedDateTime: '2026-12-01T12:10:00Z' },
        { id: 'newer', receivedDateTime: '2026-12-01T12:20:00Z' }
      ]).sync({ cursor: first.cursor })
      expect(second.emails.map(({ id }) => id)).toEqual(['newer'])
    } finally {
      vi.useRealTimers()
    }
  })

  test('with a limit, stops at a page and resumes from its next link', async () => {
    vi.useFakeTimers({ now: new Date('2026-12-01T12:00:00Z') })
    try {
      const start = await createInbox(() => json({ value: [], '@odata.deltaLink': deltaUrl('t1') })).inbox.sync()
      const nextLink = 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages/delta?$skiptoken=p2'
      const { inbox } = createInbox((request) =>
        graphPath(request).includes('/delta')
          ? json({
              value: [{ id: 'a', receivedDateTime: '2026-12-01T12:05:00Z' }],
              '@odata.nextLink': nextLink
            })
          : json(graphMessage('a'))
      )
      const result = await inbox.sync({ cursor: start.cursor, limit: 1 })
      expect(result.emails.map(({ id }) => id)).toEqual(['a'])
      expect(result.hasMore).toBe(true)
      const resumed = createInbox(() => json({ value: [], '@odata.deltaLink': deltaUrl('t3') }))
      await resumed.inbox.sync({ cursor: result.cursor })
      expect(resumed.requests[0]!.url.href).toBe(nextLink)
    } finally {
      vi.useRealTimers()
    }
  })

  test('an expired delta link is stale_cursor; a made-up cursor is invalid_request', async () => {
    vi.useFakeTimers({ now: new Date('2026-12-01T12:00:00Z') })
    try {
      const start = await createInbox(() => json({ value: [], '@odata.deltaLink': deltaUrl('t1') })).inbox.sync()
      const { inbox } = createInbox(() => graphError(410, 'SyncStateNotFound'))
      await expect(inbox.sync({ cursor: start.cursor })).rejects.toMatchObject({ code: 'stale_cursor' })
      await expect(inbox.sync({ cursor: 'garbage' })).rejects.toMatchObject({ code: 'invalid_request' })
    } finally {
      vi.useRealTimers()
    }
  })
})

describe('errors', () => {
  test.each([
    [graphError(429, 'ApplicationThrottled', 'throttled', { 'retry-after': '3600' }), 'rate_limited'],
    [graphError(400, 'ErrorInvalidIdMalformed', 'Id is malformed.'), 'invalid_request'],
    [graphError(404, 'ErrorItemNotFound'), 'not_found'],
    [graphError(404, 'MailboxNotEnabledForRESTAPI'), 'forbidden'],
    [graphError(403, 'ErrorAccessDenied'), 'forbidden'],
    [graphError(413, 'ErrorMessageSizeExceeded'), 'message_too_large']
  ])('%#: maps to %s', async (response, code) => {
    const { inbox } = createInbox(() => response.clone())
    await expect(inbox.get('m1')).rejects.toMatchObject({ code })
  })
})

describe('notifications', () => {
  test('keeps only notifications carrying your client state', () => {
    const body = {
      value: [
        {
          subscriptionId: 'sub-1',
          clientState: 'secret',
          changeType: 'created',
          resource: 'Users/u1/Messages/AAMk1',
          resourceData: { id: 'AAMk1' }
        },
        {
          subscriptionId: 'sub-1',
          clientState: 'forged',
          changeType: 'created',
          resourceData: { id: 'AAMk2' }
        }
      ]
    }
    expect(parseOutlookNotifications(body, { clientState: 'secret' })).toEqual([
      { subscriptionId: 'sub-1', changeType: 'created', emailId: 'AAMk1' }
    ])
    expect(parseOutlookNotifications(null, { clientState: 'secret' })).toEqual([])
  })

  test('subscribe watches a folder until the given time', async () => {
    const { inbox, requests } = createInbox(() => json({ id: 'sub-1', expirationDateTime: '2026-12-04T00:00:00Z' }))
    const subscription = await inbox.outlook.subscribe({
      notificationUrl: 'https://example.com/hooks/outlook',
      clientState: 'secret',
      expiresAt: new Date('2026-12-04T00:00:00Z')
    })
    expect(subscription).toEqual({ id: 'sub-1', expiresAt: new Date('2026-12-04T00:00:00Z') })
    expect(graphPath(requests[0]!)).toBe('subscriptions')
    expect(requests[0]!.body).toEqual({
      changeType: 'created',
      notificationUrl: 'https://example.com/hooks/outlook',
      resource: "me/mailFolders('inbox')/messages",
      expirationDateTime: '2026-12-04T00:00:00Z',
      clientState: 'secret'
    })
  })
})

describe('auth', () => {
  test('refreshes against the tenant with Graph scopes, without a client secret', async () => {
    const onTokens = vi.fn()
    const { fetch, requests } = createFakeFetch((request) =>
      request.url.host === 'login.microsoftonline.com'
        ? json({ access_token: 'fresh', expires_in: 3600, refresh_token: 'rotated' })
        : json({ mail: null, userPrincipalName: 'me@contoso.com', displayName: 'Me' })
    )
    const inbox = outlook({ clientId: 'app', refreshToken: 'old', tenant: 'contoso.com', onTokens, fetch })
    expect(await inbox.getProfile()).toEqual({ email: 'me@contoso.com' })
    expect(requests[0]!.url.href).toBe('https://login.microsoftonline.com/contoso.com/oauth2/v2.0/token')
    const form = requests[0]!.body as URLSearchParams
    expect(form.get('client_secret')).toBeNull()
    expect(form.get('scope')).toBe('https://graph.microsoft.com/.default offline_access')
    expect(onTokens).toHaveBeenCalledWith(expect.objectContaining({ accessToken: 'fresh', refreshToken: 'rotated' }))
  })
})
