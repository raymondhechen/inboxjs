import type { GmailMessage, GmailMessagePart } from '../gmail/api'
import { base64ToBytes, bytesToBase64Url, utf8ToBytes } from '../internal/bytes'

export interface FakeRequest {
  method: string
  url: URL
  /** The path after `/gmail/v1/users/me/`, or the full path for other hosts. */
  path: string
  headers: Headers
  body: any
}

export const json = (
  body: unknown,
  { status = 200, headers = {} }: { status?: number; headers?: Record<string, string> } = {}
) =>
  new Response(JSON.stringify(body), {
    status,
    headers: { 'content-type': 'application/json', ...headers }
  })

export const gmailError = (status: number, message: string, reason?: string) =>
  json(
    { error: { code: status, message, errors: reason ? [{ reason, message }] : [] } },
    { status }
  )

export const createFakeFetch = (
  handler: (request: FakeRequest) => Response | Promise<Response>
) => {
  const requests: FakeRequest[] = []
  const fakeFetch = (async (input: string | URL | Request, init?: RequestInit): Promise<Response> => {
    const url = new URL(String(input))
    const request: FakeRequest = {
      method: init?.method ?? 'GET',
      url,
      path: url.pathname.replace('/gmail/v1/users/me/', ''),
      headers: new Headers(init?.headers),
      body: typeof init?.body === 'string' ? JSON.parse(init.body) : init?.body
    }
    requests.push(request)
    init?.signal?.throwIfAborted()
    return await handler(request)
  }) as typeof fetch
  return { fetch: fakeFetch, requests }
}

export const b64 = (text: string) => bytesToBase64Url(utf8ToBytes(text))

export const textMessage = ({
  id,
  threadId = `thread-${id}`,
  labelIds = ['INBOX', 'UNREAD'],
  from = 'Ann <ann@example.com>',
  to = 'me@example.com',
  subject = 'Hello',
  text = 'Hi there',
  headers = []
}: {
  id: string
  threadId?: string
  labelIds?: string[]
  from?: string
  to?: string
  subject?: string
  text?: string
  headers?: { name: string; value: string }[]
}): GmailMessage => ({
  id,
  threadId,
  labelIds,
  internalDate: '1764000000000',
  snippet: text,
  payload: {
    partId: '',
    mimeType: 'text/plain',
    filename: '',
    headers: [
      { name: 'From', value: from },
      { name: 'To', value: to },
      { name: 'Subject', value: subject },
      { name: 'Message-ID', value: `<${id}@mail.example.com>` },
      ...headers
    ],
    body: { size: text.length, data: b64(text) }
  }
})

interface ParsedEntity {
  headers: { name: string; value: string }[]
  body: string
  parts: ParsedEntity[]
}

/** A minimal MIME reader for checking what `buildMimeMessage` wrote. */
export const parseMime = (raw: string): ParsedEntity => {
  const separator = raw.indexOf('\r\n\r\n')
  const headerText = separator === -1 ? raw : raw.slice(0, separator)
  const body = separator === -1 ? '' : raw.slice(separator + 4)
  const headers = headerText
    .replace(/\r\n[ \t]/g, ' ')
    .split('\r\n')
    .filter(Boolean)
    .map((line) => {
      const colon = line.indexOf(':')
      return { name: line.slice(0, colon), value: line.slice(colon + 1).trim() }
    })
  const contentType =
    headers.find((header) => header.name.toLowerCase() === 'content-type')?.value ?? ''
  const boundary = /boundary="([^"]+)"/.exec(contentType)?.[1]
  if (!boundary) {
    return { headers, body, parts: [] }
  }
  const sections = body.split(`--${boundary}`)
  return {
    headers,
    body: '',
    parts: sections
      .slice(1, -1)
      .map((section) => parseMime(section.replace(/^\r\n/, '').replace(/\r\n$/, '')))
  }
}

export const entityHeader = (entity: ParsedEntity, name: string) =>
  entity.headers.find((header) => header.name.toLowerCase() === name.toLowerCase())?.value

export const decodeEntityBody = (entity: ParsedEntity) =>
  base64ToBytes(entity.body.replace(/\r\n/g, ''))

const filenameOf = (entity: ParsedEntity) => {
  const disposition = entityHeader(entity, 'Content-Disposition') ?? ''
  const extended = /filename\*=UTF-8''([^;]+)/i.exec(disposition)?.[1]
  if (extended) {
    return decodeURIComponent(extended)
  }
  return /filename="((?:[^"\\]|\\.)*)"/.exec(disposition)?.[1]?.replace(/\\(.)/g, '$1') ?? ''
}

/** Turns a built MIME message into the part tree Gmail would return for it. */
export const toGmailPart = (entity: ParsedEntity, partId = ''): GmailMessagePart => {
  const mimeType = (entityHeader(entity, 'Content-Type') ?? 'text/plain').split(';')[0]!.trim()
  if (entity.parts.length > 0) {
    return {
      partId,
      mimeType,
      filename: '',
      headers: entity.headers,
      body: { size: 0 },
      parts: entity.parts.map((part, index) =>
        toGmailPart(part, partId === '' ? String(index) : `${partId}.${index}`)
      )
    }
  }
  const bytes = decodeEntityBody(entity)
  return {
    partId,
    mimeType,
    filename: filenameOf(entity),
    headers: entity.headers,
    body: { size: bytes.length, data: bytesToBase64Url(bytes) }
  }
}

/** The MIME text of a `raw` field Gmail was sent. */
export const decodeRaw = (raw: string) => new TextDecoder().decode(base64ToBytes(raw))
