import { describe, expect, test, vi } from 'vitest'
import { InboxError } from '../errors'
import { bytesToBase64Url, utf8ToBytes } from '../internal/bytes'
import { decodeEncodedWords } from '../mime/headers'
import {
  b64,
  createFakeFetch,
  decodeRaw,
  entityHeader,
  type FakeRequest,
  gmailError,
  json,
  parseMime,
  textMessage
} from '../test/helpers'
import type { GmailMessage } from './api'
import { gmail } from './inbox'
import { parseGmailNotification } from './push'

const createInbox = (handler: (request: FakeRequest) => Response | Promise<Response>, hooks = {}) => {
  const { fetch, requests } = createFakeFetch(handler)
  return { inbox: gmail({ accessToken: 'token', fetch, hooks, retry: false }), requests }
}

describe('search', () => {
  test('lists, then reads each email in order, leaving out one deleted in between', async () => {
    const onEmailSkipped = vi.fn()
    const { inbox, requests } = createInbox(
      (request) => {
        if (request.path === 'messages') {
          return json({
            messages: [{ id: 'a' }, { id: 'gone' }, { id: 'b' }],
            nextPageToken: 'page-2'
          })
        }
        if (request.path === 'messages/gone') {
          return gmailError(404, 'Requested entity was not found.', 'notFound')
        }
        return json(textMessage({ id: request.path.split('/')[1]! }))
      },
      { onEmailSkipped }
    )

    const page = await inbox.search({ from: 'ann@example.com', unread: true, limit: 3, pageToken: 'page-1' })

    expect(page.emails.map(({ id }) => id)).toEqual(['a', 'b'])
    expect(page.nextPageToken).toBe('page-2')
    expect(onEmailSkipped).toHaveBeenCalledWith({ emailId: 'gone' })
    const list = requests[0]!
    expect(Object.fromEntries(list.url.searchParams)).toEqual({
      q: 'from:ann@example.com is:unread',
      maxResults: '3',
      pageToken: 'page-1'
    })
    expect(requests[1]!.url.searchParams.get('format')).toBe('full')
  })

  test('summary results read metadata only', async () => {
    const { inbox, requests } = createInbox((request) =>
      request.path === 'messages' ? json({ messages: [{ id: 'a' }] }) : json(textMessage({ id: 'a' }))
    )
    const page = await inbox.search({ format: 'summary' })
    expect(page.emails[0]).not.toHaveProperty('text')
    expect(requests[1]!.url.searchParams.get('format')).toBe('metadata')
  })

  test('iterating a search walks every page, and stops fetching when the loop stops', async () => {
    const { inbox, requests } = createInbox((request) => {
      if (request.path === 'messages') {
        const page = Number(request.url.searchParams.get('pageToken') ?? '1')
        return json({
          messages: [{ id: `p${page}a` }, { id: `p${page}b` }],
          nextPageToken: page < 3 ? String(page + 1) : undefined
        })
      }
      return json(textMessage({ id: request.path.split('/')[1]! }))
    })
    const ids: string[] = []
    for await (const email of inbox.search({ limit: 2 })) {
      ids.push(email.id)
    }
    expect(ids).toEqual(['p1a', 'p1b', 'p2a', 'p2b', 'p3a', 'p3b'])

    requests.length = 0
    for await (const email of inbox.search({ limit: 2 })) {
      if (email.id === 'p1b') {
        break
      }
    }
    expect(requests.filter(({ path }) => path === 'messages')).toHaveLength(1)
  })

  test('nothing is fetched until the search is awaited or iterated, and awaiting then iterating reuses page one', async () => {
    const { inbox, requests } = createInbox((request) =>
      request.path === 'messages' ? json({ messages: [{ id: 'a' }] }) : json(textMessage({ id: 'a' }))
    )
    const search = inbox.search()
    expect(requests).toHaveLength(0)
    const page = await search
    expect(page.emails.map(({ id }) => id)).toEqual(['a'])
    const ids: string[] = []
    for await (const email of search) {
      ids.push(email.id)
    }
    expect(ids).toEqual(['a'])
    expect(requests).toHaveLength(2)
  })

  test('labels come back as names, read once per inbox', async () => {
    const { inbox, requests } = createInbox((request) => {
      if (request.path === 'labels') {
        return json({ labels: [{ id: 'Label_7', name: 'Receipts', type: 'user' }] })
      }
      return json(textMessage({ id: request.path.split('/')[1]!, labelIds: ['INBOX', 'Label_7'] }))
    })
    expect((await inbox.get('a')).labels).toEqual(['INBOX', 'Receipts'])
    expect((await inbox.get('b')).labels).toEqual(['INBOX', 'Receipts'])
    expect(requests.filter(({ path }) => path === 'labels')).toHaveLength(1)
  })

  test('refuses a page size Gmail would reject', async () => {
    const { inbox } = createInbox(() => json({}))
    await expect(inbox.search({ limit: 501 })).rejects.toMatchObject({ code: 'invalid_request' })
  })

  test('encodes ids into the path', async () => {
    const { inbox, requests } = createInbox(() => json(textMessage({ id: 'x' })))
    await inbox.get('../labels')
    expect(requests[0]!.url.pathname).toBe('/gmail/v1/users/me/messages/..%2Flabels')
  })
})

describe('sync', () => {
  test('without a cursor, returns the current history id and no emails', async () => {
    const { inbox } = createInbox(() =>
      json({ emailAddress: 'me@example.com', messagesTotal: 1, threadsTotal: 1, historyId: '500' })
    )
    expect(await inbox.sync()).toEqual({ cursor: '500', emails: [], deletedIds: [], hasMore: false })
  })

  test('returns received mail only, and the new cursor', async () => {
    const labelsById: Record<string, string[]> = {
      received: ['INBOX', 'UNREAD'],
      draft: ['DRAFT'],
      sent: ['SENT'],
      toSelf: ['SENT', 'INBOX'],
      spam: ['SPAM']
    }
    const { inbox, requests } = createInbox((request) => {
      if (request.path === 'history') {
        return json({
          historyId: '900',
          history: [
            {
              id: '501',
              messagesAdded: Object.keys(labelsById).map((id) => ({ message: { id, threadId: id } }))
            },
            {
              id: '502',
              messagesAdded: [{ message: { id: 'autosave', threadId: 'd' } }],
              messagesDeleted: [
                { message: { id: 'autosave', threadId: 'd' } },
                { message: { id: 'old', threadId: 'o' } }
              ]
            }
          ]
        })
      }
      const id = request.path.split('/')[1]!
      return json(textMessage({ id, labelIds: labelsById[id] }))
    })

    const result = await inbox.sync({ cursor: '500' })

    expect(result.emails.map(({ id }) => id)).toEqual(['received', 'toSelf'])
    expect(result.deletedIds).toEqual(['autosave', 'old'])
    expect(result.cursor).toBe('900')
    expect(result.hasMore).toBe(false)
    expect(requests[0]!.url.searchParams.getAll('historyTypes')).toEqual(['messageAdded', 'messageDeleted'])
    // The autosaved draft was added and deleted in the same window, so it is never read.
    expect(requests.some(({ path }) => path === 'messages/autosave')).toBe(false)
  })

  test('with a limit, stops at a history record and resumes from it', async () => {
    const { inbox } = createInbox((request) =>
      request.path === 'history'
        ? json({
            historyId: '900',
            history: [
              { id: '501', messagesAdded: [{ message: { id: 'a', threadId: 'a' } }] },
              { id: '502', messagesAdded: [{ message: { id: 'b', threadId: 'b' } }] },
              { id: '503', messagesAdded: [{ message: { id: 'c', threadId: 'c' } }] }
            ]
          })
        : json(textMessage({ id: request.path.split('/')[1]! }))
    )
    const result = await inbox.sync({ cursor: '500', limit: 2 })
    expect(result.emails.map(({ id }) => id)).toEqual(['a', 'b'])
    expect(result).toMatchObject({ cursor: '502', hasMore: true })
  })

  test('a cursor older than Gmail keeps is stale_cursor', async () => {
    const { inbox } = createInbox(() => gmailError(404, 'Requested entity was not found.', 'notFound'))
    await expect(inbox.sync({ cursor: '1' })).rejects.toMatchObject({ code: 'stale_cursor' })
  })

  test('an email that cannot be read fails the sync, so the cursor never skips it', async () => {
    const { inbox } = createInbox((request) =>
      request.path === 'history'
        ? json({ historyId: '900', history: [{ id: '501', messagesAdded: [{ message: { id: 'a', threadId: 'a' } }] }] })
        : gmailError(429, 'Too many requests')
    )
    await expect(inbox.sync({ cursor: '500' })).rejects.toMatchObject({ code: 'rate_limited' })
  })
})

describe('send and reply', () => {
  const profile = { emailAddress: 'Me@Example.com', messagesTotal: 0, threadsTotal: 0, historyId: '1' }

  test('sends a composed email and returns its ids', async () => {
    const { inbox, requests } = createInbox(() => json({ id: 'sent-1', threadId: 'thread-1', labelIds: ['SENT'] }))
    const sent = await inbox.send({ to: 'Ann <ann@example.com>', subject: 'Hi', text: 'Hello' })
    expect(sent).toEqual({ id: 'sent-1', threadId: 'thread-1' })
    const raw = parseMime(decodeRaw(requests[0]!.body.raw))
    expect(entityHeader(raw, 'To')).toBe('Ann <ann@example.com>')
    expect(requests[0]!.body.threadId).toBeUndefined()
  })

  test('refuses an email with no recipients', async () => {
    const { inbox, requests } = createInbox(() => json({}))
    await expect(inbox.send({ to: [], subject: 'Hi', text: 'Hello' })).rejects.toMatchObject({
      code: 'invalid_request'
    })
    expect(requests).toHaveLength(0)
  })

  test('replies in the thread to Reply-To, with Re: and the threading headers', async () => {
    const original = textMessage({
      id: 'orig',
      threadId: 'thread-9',
      from: 'Ann <ann@example.com>',
      subject: 'Lunch?',
      headers: [
        { name: 'Reply-To', value: 'Ann Work <ann@work.com>' },
        { name: 'References', value: '<root@mail.example.com>' }
      ]
    })
    const { inbox, requests } = createInbox((request) =>
      request.path === 'profile' ? json(profile) : json({ id: 'r1', threadId: 'thread-9' })
    )
    await inbox.reply(await parseFromFetch(original), { text: 'Sure!' })

    const send = requests.find(({ path }) => path === 'messages/send')!
    expect(send.body.threadId).toBe('thread-9')
    const raw = parseMime(decodeRaw(send.body.raw))
    expect(entityHeader(raw, 'To')).toBe('Ann Work <ann@work.com>')
    expect(entityHeader(raw, 'Subject')).toBe('Re: Lunch?')
    expect(entityHeader(raw, 'In-Reply-To')).toBe('<orig@mail.example.com>')
    expect(entityHeader(raw, 'References')).toBe('<root@mail.example.com> <orig@mail.example.com>')
  })

  test('reply-all copies everyone else once, never yourself', async () => {
    const original = textMessage({
      id: 'orig',
      from: 'ann@example.com',
      to: 'me@example.com, Bob <bob@example.com>, ann@example.com',
      headers: [{ name: 'Cc', value: 'carl@example.com, BOB@example.com' }]
    })
    const { inbox, requests } = createInbox((request) =>
      request.path === 'profile' ? json(profile) : json({ id: 'r1', threadId: 't' })
    )
    await inbox.reply(await parseFromFetch(original), { text: 'All good', replyAll: true })
    const raw = parseMime(decodeRaw(requests.find(({ path }) => path === 'messages/send')!.body.raw))
    expect(entityHeader(raw, 'To')).toBe('ann@example.com')
    expect(entityHeader(raw, 'Cc')).toBe('Bob <bob@example.com>, carl@example.com')
  })

  test('a reply to your own sent email goes to its recipients', async () => {
    const original = textMessage({ id: 'orig', from: 'Me <me@example.com>', to: 'dan@example.com' })
    const { inbox, requests } = createInbox((request) =>
      request.path === 'profile' ? json(profile) : json({ id: 'r1', threadId: 't' })
    )
    await inbox.reply(await parseFromFetch(original), { text: 'Following up' })
    const raw = parseMime(decodeRaw(requests.find(({ path }) => path === 'messages/send')!.body.raw))
    expect(entityHeader(raw, 'To')).toBe('dan@example.com')
  })

  test('replying by id reads the original first; drafts use the drafts endpoint', async () => {
    const { inbox, requests } = createInbox((request) => {
      if (request.path === 'profile') {
        return json(profile)
      }
      if (request.path === 'messages/orig') {
        return json(textMessage({ id: 'orig', subject: 'Re: Plans' }))
      }
      if (request.path === 'drafts/draft-1') {
        return json({ id: 'draft-1', message: textMessage({ id: 'm-draft', threadId: 'thread-orig' }) })
      }
      return json({ id: 'draft-1', message: { id: 'm-draft', threadId: 'thread-orig' } })
    })
    const draft = await inbox.drafts.reply('orig', { html: '<p>Maybe</p>' })
    expect(draft.id).toBe('draft-1')
    expect(draft.email.threadId).toBe('thread-orig')
    expect(requests[0]!.url.searchParams.get('format')).toBe('metadata')
    const create = requests.find(({ path }) => path === 'drafts')!
    const raw = parseMime(decodeRaw(create.body.message.raw))
    expect(decodeEncodedWords(entityHeader(raw, 'Subject')!)).toBe('Re: Plans')
  })

  test('a send is not repeated after a server error', async () => {
    const { inbox, requests } = createInbox(() => gmailError(500, 'Backend Error'))
    const { fetch } = createFakeFetch(() => gmailError(500, 'Backend Error'))
    const retrying = gmail({ accessToken: 'token', fetch, retry: { initialDelayMs: 0, maxDelayMs: 0 } })
    await expect(retrying.send({ to: 'a@x.com', subject: 'Hi', text: 'x' })).rejects.toBeInstanceOf(InboxError)
    await expect(inbox.send({ to: 'a@x.com', subject: 'Hi', text: 'x' })).rejects.toMatchObject({
      code: 'unavailable'
    })
    expect(requests).toHaveLength(1)
  })
})

describe('labels and moves', () => {
  test('adds labels by name, takes emails or ids, and skips the lookup for system labels', async () => {
    const { inbox, requests } = createInbox((request) =>
      request.path === 'labels' ? json({ labels: [{ id: 'Label_7', name: 'Receipts', type: 'user' }] }) : json({})
    )
    await inbox.addLabels([{ id: 'a' }, 'b'], ['receipts', 'starred'])
    expect(requests.map(({ path }) => path)).toEqual(['labels', 'messages/batchModify'])
    expect(requests[1]!.body).toEqual({ ids: ['a', 'b'], addLabelIds: ['Label_7', 'STARRED'], removeLabelIds: [] })

    requests.length = 0
    await inbox.markRead({ id: 'c' })
    expect(requests.map(({ path }) => path)).toEqual(['messages/batchModify'])
    expect(requests[0]!.body).toEqual({ ids: ['c'], addLabelIds: [], removeLabelIds: ['UNREAD'] })
  })

  test('adding a label that does not exist creates it; removing one is a no-op', async () => {
    const { inbox, requests } = createInbox((request) => {
      if (request.path === 'labels' && request.method === 'GET') {
        return json({ labels: [] })
      }
      if (request.path === 'labels') {
        return json({ id: 'Label_9', name: request.body.name })
      }
      return json({})
    })
    await inbox.addLabels('a', ['Follow up'])
    expect(requests.map(({ method, path }) => `${method} ${path}`)).toEqual([
      'GET labels',
      'POST labels',
      'POST messages/batchModify'
    ])
    expect(requests[2]!.body.addLabelIds).toEqual(['Label_9'])

    requests.length = 0
    await inbox.removeLabels('a', ['Never existed'])
    expect(requests.map(({ method, path }) => `${method} ${path}`)).toEqual(['GET labels'])
  })

  test('trash and untrash each email', async () => {
    const { inbox, requests } = createInbox(() => json({}))
    await inbox.trash(['a', 'b'])
    await inbox.untrash('a')
    expect(requests.map(({ method, path }) => `${method} ${path}`)).toEqual([
      'POST messages/a/trash',
      'POST messages/b/trash',
      'POST messages/a/untrash'
    ])
  })
})

describe('attachments', () => {
  const withAttachments: GmailMessage = {
    id: 'm1',
    threadId: 't1',
    internalDate: '1764000000000',
    payload: {
      mimeType: 'multipart/mixed',
      parts: [
        { partId: '0', mimeType: 'text/plain', filename: '', body: { data: b64('see attached') } },
        { partId: '1', mimeType: 'text/csv', filename: 'small.csv', body: { size: 3, data: b64('a,b') } },
        { partId: '2', mimeType: 'application/pdf', filename: 'big.pdf', body: { size: 9, attachmentId: 'att-old' } }
      ]
    }
  }

  test('reads small attachments from the email and large ones by id', async () => {
    const { inbox, requests } = createInbox((request) =>
      request.path === 'messages/m1' ? json(withAttachments) : json({ data: bytesToBase64Url(utf8ToBytes('%PDF-1.7')) })
    )
    const email = await inbox.get('m1')
    const [small, big] = email.attachments
    expect(new TextDecoder().decode(await inbox.downloadAttachment(small!))).toBe('a,b')
    expect(new TextDecoder().decode(await inbox.downloadAttachment(big!))).toBe('%PDF-1.7')
    expect(requests.map(({ path }) => path)).toEqual(['messages/m1', 'messages/m1/attachments/att-old'])
  })

  test('a stored attachment reference is looked up again', async () => {
    const { inbox, requests } = createInbox((request) => {
      if (request.path === 'messages/m1') {
        return json({
          ...withAttachments,
          payload: {
            ...withAttachments.payload,
            parts: withAttachments.payload!.parts!.map((part) =>
              part.partId === '2' ? { ...part, body: { size: 9, attachmentId: 'att-new' } } : part
            )
          }
        })
      }
      return json({ data: bytesToBase64Url(utf8ToBytes('%PDF')) })
    })
    const bytes = await inbox.downloadAttachment({ emailId: 'm1', id: '2' })
    expect(new TextDecoder().decode(bytes)).toBe('%PDF')
    expect(requests.map(({ path }) => path)).toEqual(['messages/m1', 'messages/m1/attachments/att-new'])
  })
})

describe('watch and push', () => {
  test('watch returns only its expiry, never a cursor to misuse', async () => {
    const { inbox, requests } = createInbox(() => json({ historyId: '777', expiration: '1764600000000' }))
    expect(await inbox.gmail.watch({ topicName: 'projects/p/topics/gmail' })).toEqual({
      expiresAt: new Date(1764600000000)
    })
    expect(requests[0]!.body).toEqual({ topicName: 'projects/p/topics/gmail', labelIds: ['INBOX'] })
  })

  test('parses a Pub/Sub push body', () => {
    const data = btoa(JSON.stringify({ emailAddress: 'me@example.com', historyId: 1234 }))
    expect(parseGmailNotification({ message: { data, messageId: '1' } })).toEqual({
      emailAddress: 'me@example.com',
      historyId: '1234'
    })
    expect(parseGmailNotification({ message: { data: 'not json' } })).toBeNull()
    expect(parseGmailNotification(null)).toBeNull()
  })
})

/** The summary `reply` takes, as a search would return it. */
const parseFromFetch = async (message: GmailMessage) => {
  const { inbox } = createInbox(() => json(message))
  return await inbox.get(message.id)
}
