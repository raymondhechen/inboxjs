import { InboxError } from '../errors'
import type { EmailAddress, OutgoingAttachment } from '../types'
import { bytesToBase64, utf8ToBytes } from '../internal/bytes'
import { formatAddress } from './address'
import { assertSingleLine, encodeHeaderValue } from './headers'
import { htmlToText } from './html'

export interface MimeMessageInput {
  from: EmailAddress | null
  to: readonly EmailAddress[]
  cc: readonly EmailAddress[]
  bcc: readonly EmailAddress[]
  replyTo: readonly EmailAddress[]
  subject: string
  text: string | null
  html: string | null
  attachments: readonly OutgoingAttachment[]
  inReplyTo: string | null
  references: readonly string[]
  headers: Readonly<Record<string, string>>
}

type MimeEntity =
  | { headers: [string, string][]; content: string }
  | { headers: [string, string][]; boundary: string; parts: MimeEntity[] }

const BASE64_LINE_LENGTH = 76

const MIME_TYPES_BY_EXTENSION: Record<string, string> = {
  pdf: 'application/pdf',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  heic: 'image/heic',
  svg: 'image/svg+xml',
  txt: 'text/plain',
  csv: 'text/csv',
  html: 'text/html',
  ics: 'text/calendar',
  json: 'application/json',
  zip: 'application/zip',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: 'application/vnd.ms-powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  mp3: 'audio/mpeg',
  m4a: 'audio/mp4',
  mp4: 'video/mp4',
  mov: 'video/quicktime'
}

export const guessMimeType = (filename: string) =>
  MIME_TYPES_BY_EXTENSION[filename.split('.').pop()?.toLowerCase() ?? ''] ??
  'application/octet-stream'

const wrapBase64 = (base64: string) =>
  base64.match(new RegExp(`.{1,${BASE64_LINE_LENGTH}}`, 'g'))?.join('\r\n') ?? ''

const newBoundary = () => {
  const bytes = crypto.getRandomValues(new Uint8Array(12))
  return `inboxjs-${Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('')}`
}

const multipart = (subtype: string, parts: MimeEntity[]): MimeEntity => {
  const boundary = newBoundary()
  return {
    headers: [['Content-Type', `multipart/${subtype}; boundary="${boundary}"`]],
    boundary,
    parts
  }
}

const textEntity = (subtype: 'plain' | 'html', text: string): MimeEntity => ({
  headers: [
    ['Content-Type', `text/${subtype}; charset=utf-8`],
    ['Content-Transfer-Encoding', 'base64']
  ],
  content: wrapBase64(bytesToBase64(utf8ToBytes(text)))
})

/** RFC 2231 percent-encoding: `encodeURIComponent` leaves `'()*` alone, which it may not. */
const encodeRfc2231 = (value: string) =>
  encodeURIComponent(value).replace(
    /['()*]/g,
    (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`
  )

const quoteParameter = (value: string) => `"${value.replace(/(["\\])/g, '\\$1')}"`

export const toBytes = (content: OutgoingAttachment['content']) => {
  if (typeof content === 'string') {
    return utf8ToBytes(content)
  }
  return content instanceof Uint8Array ? content : new Uint8Array(content)
}

const attachmentEntity = ({
  filename,
  content,
  mimeType,
  contentId
}: OutgoingAttachment): MimeEntity => {
  assertSingleLine('An attachment file name', filename)
  const type = mimeType ?? guessMimeType(filename)
  assertSingleLine('An attachment MIME type', type)
  if (!/^[\w.+-]+\/[\w.+-]+$/.test(type)) {
    throw new InboxError('invalid_request', `"${type}" is not a MIME type`)
  }

  const isAscii = /^[\x20-\x7e]*$/.test(filename)
  const headers: [string, string][] = [
    [
      'Content-Type',
      `${type}; name=${isAscii ? quoteParameter(filename) : `"${encodeHeaderValue(filename)}"`}`
    ],
    [
      'Content-Disposition',
      `${contentId ? 'inline' : 'attachment'}; ${
        isAscii ? `filename=${quoteParameter(filename)}` : `filename*=UTF-8''${encodeRfc2231(filename)}`
      }`
    ],
    ['Content-Transfer-Encoding', 'base64']
  ]
  if (contentId) {
    assertSingleLine('An attachment content id', contentId)
    headers.push(['Content-ID', `<${contentId.replace(/^<|>$/g, '')}>`])
  }
  return { headers, content: wrapBase64(bytesToBase64(toBytes(content))) }
}

const renderEntity = (entity: MimeEntity, lines: string[]) => {
  for (const [name, value] of entity.headers) {
    lines.push(`${name}: ${value}`)
  }
  lines.push('')
  if ('content' in entity) {
    lines.push(entity.content)
    return
  }
  for (const part of entity.parts) {
    lines.push(`--${entity.boundary}`)
    renderEntity(part, lines)
  }
  lines.push(`--${entity.boundary}--`)
}

const HEADER_NAME = /^[!-9;-~]+$/

/**
 * An RFC 5322 message, ready to send. Every byte is ASCII: bodies and
 * attachments go as base64, and non-ASCII header text as encoded words.
 *
 * An HTML-only email gets a plain-text version made from its HTML, so it reads
 * in every client and spam filters do not mark it down for missing one.
 */
export const buildMimeMessage = (input: MimeMessageInput) => {
  const { subject, html, attachments, inReplyTo, references } = input
  assertSingleLine('The subject', subject)

  const text = input.text ?? (html === null ? '' : htmlToText(html, { includeLinkUrls: true }))
  const textPart = textEntity('plain', text)
  let body = html === null
    ? textPart
    : multipart('alternative', [textPart, textEntity('html', html)])

  const inline = attachments.filter((attachment) => attachment.contentId)
  const attached = attachments.filter((attachment) => !attachment.contentId)
  if (inline.length > 0) {
    body = multipart('related', [body, ...inline.map(attachmentEntity)])
  }
  if (attached.length > 0) {
    body = multipart('mixed', [body, ...attached.map(attachmentEntity)])
  }

  const headers: [string, string][] = []
  const addAddresses = (name: string, addresses: readonly EmailAddress[]) => {
    if (addresses.length > 0) {
      headers.push([name, addresses.map(formatAddress).join(', ')])
    }
  }
  if (input.from) {
    headers.push(['From', formatAddress(input.from)])
  }
  addAddresses('To', input.to)
  addAddresses('Cc', input.cc)
  // Gmail delivers to Bcc recipients and strips the header from what it sends.
  addAddresses('Bcc', input.bcc)
  addAddresses('Reply-To', input.replyTo)
  headers.push(['Subject', encodeHeaderValue(subject)])
  if (inReplyTo) {
    assertSingleLine('In-Reply-To', inReplyTo)
    headers.push(['In-Reply-To', inReplyTo])
  }
  if (references.length > 0) {
    references.forEach((reference) => assertSingleLine('References', reference))
    headers.push(['References', references.join(' ')])
  }
  for (const [name, value] of Object.entries(input.headers)) {
    if (!HEADER_NAME.test(name)) {
      throw new InboxError('invalid_request', `"${name}" is not a header name`)
    }
    assertSingleLine(`The ${name} header`, value)
    headers.push([name, encodeHeaderValue(value)])
  }
  headers.push(['MIME-Version', '1.0'])

  const lines: string[] = []
  renderEntity({ ...body, headers: [...headers, ...body.headers] }, lines)
  return lines.join('\r\n')
}
