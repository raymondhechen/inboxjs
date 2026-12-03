import { base64ToBytes, decodeCharset } from '../internal/bytes'
import { parseAddressList } from '../mime/address'
import { decodeEncodedWords, findHeader, getCharset, getDispositionType } from '../mime/headers'
import { decodeHtmlEntities, htmlToText } from '../mime/html'
import type { Attachment, Email, EmailHeader, EmailSummary } from '../types'
import type { GmailMessage, GmailMessagePart } from './api'

/** Where an attachment's bytes are, kept off the public object. */
export interface AttachmentSource {
  attachmentId: string | null
  data: string | null
}

const attachmentSources = new WeakMap<Attachment, AttachmentSource>()

export const getAttachmentSource = (attachment: object) => attachmentSources.get(attachment as Attachment)

const toHeaders = (part: GmailMessagePart | undefined): EmailHeader[] =>
  (part?.headers ?? []).map(({ name, value }) => ({ name, value }))

const parseDate = (value: string | undefined) => {
  if (!value) {
    return null
  }
  const ms = Date.parse(value)
  return Number.isNaN(ms) ? null : new Date(ms)
}

const stripAngles = (value: string | undefined) => value?.trim().replace(/^<|>$/g, '') || null

/** Gmail hands out label ids (`Label_12`); this turns one into its name. */
export type LabelNameOf = (labelId: string) => string

const sameLabel: LabelNameOf = (labelId) => labelId

export const parseGmailSummary = (message: GmailMessage, labelNameOf: LabelNameOf = sameLabel): EmailSummary => {
  const headers = toHeaders(message.payload)
  const header = (name: string) => findHeader(headers, name)
  const labelIds = message.labelIds ?? []
  const sentAt = parseDate(header('Date'))
  const internalDateMs = Number(message.internalDate)

  return {
    id: message.id,
    threadId: message.threadId,
    internetMessageId: header('Message-ID')?.trim() || null,
    subject: decodeEncodedWords(header('Subject') ?? '').trim(),
    from: parseAddressList(header('From'))[0] ?? null,
    to: parseAddressList(header('To')),
    cc: parseAddressList(header('Cc')),
    bcc: parseAddressList(header('Bcc')),
    replyTo: parseAddressList(header('Reply-To')),
    // Gmail stamps internalDate on receipt; the Date header is whatever the
    // sender's clock said.
    receivedAt:
      message.internalDate && Number.isFinite(internalDateMs)
        ? new Date(internalDateMs)
        : (sentAt ?? new Date(Number.NaN)),
    sentAt,
    snippet: decodeHtmlEntities(message.snippet ?? ''),
    labels: labelIds.map(labelNameOf),
    isUnread: labelIds.includes('UNREAD'),
    headers
  }
}

const partHeader = (part: GmailMessagePart, name: string) => findHeader(toHeaders(part), name)

const decodePartText = (part: GmailMessagePart) => {
  const data = part.body?.data
  if (!data) {
    return ''
  }
  try {
    // Gmail undoes the transfer encoding but keeps the sender's charset.
    return decodeCharset(base64ToBytes(data), getCharset(partHeader(part, 'Content-Type')))
  } catch {
    return ''
  }
}

const isBodyText = (part: GmailMessagePart, mimeType: string) =>
  (mimeType === 'text/plain' || mimeType === 'text/html') &&
  !part.filename &&
  getDispositionType(partHeader(part, 'Content-Disposition')) !== 'attachment'

interface Bodies {
  text: string[]
  html: string[]
}

/**
 * Collects body text and attachments from a message's part tree.
 *
 * A `multipart/alternative` holds the same content in several forms, least
 * preferred first. Taking every form would repeat the body (plain text, then
 * the same words again from the HTML), so each type comes from the last
 * alternative that has it. Every other multipart concatenates its parts.
 */
const walkParts = (part: GmailMessagePart, bodies: Bodies, attachments: { part: GmailMessagePart }[]) => {
  const mimeType = part.mimeType?.toLowerCase() ?? ''

  if (mimeType === 'multipart/alternative') {
    const alternatives = (part.parts ?? []).map((child) => {
      const childBodies: Bodies = { text: [], html: [] }
      walkParts(child, childBodies, attachments)
      return childBodies
    })
    bodies.text.push(...(alternatives.findLast((alt) => alt.text.length > 0)?.text ?? []))
    bodies.html.push(...(alternatives.findLast((alt) => alt.html.length > 0)?.html ?? []))
    return
  }
  if (mimeType.startsWith('multipart/')) {
    for (const child of part.parts ?? []) {
      walkParts(child, bodies, attachments)
    }
    return
  }
  if (isBodyText(part, mimeType)) {
    bodies[mimeType === 'text/html' ? 'html' : 'text'].push(decodePartText(part))
    return
  }
  // A forwarded email without a file name is read as part of this body.
  if (!part.filename && !part.body?.attachmentId && part.parts) {
    for (const child of part.parts) {
      walkParts(child, bodies, attachments)
    }
    return
  }
  if (part.filename || part.body?.attachmentId || part.body?.data) {
    attachments.push({ part })
  }
}

const toAttachment = (emailId: string, part: GmailMessagePart): Attachment => {
  const contentId = stripAngles(partHeader(part, 'Content-ID'))
  const disposition = getDispositionType(partHeader(part, 'Content-Disposition'))
  const attachment: Attachment = {
    emailId,
    id: part.partId ?? '',
    filename: part.filename || null,
    mimeType: part.mimeType?.toLowerCase() || 'application/octet-stream',
    size: part.body?.size ?? 0,
    contentId,
    isInline: disposition === 'inline' || (disposition === null && contentId !== null)
  }
  attachmentSources.set(attachment, {
    attachmentId: part.body?.attachmentId ?? null,
    data: part.body?.data ?? null
  })
  return attachment
}

export const parseGmailMessage = (
  message: GmailMessage,
  { includeLinkUrls = false, labelNameOf = sameLabel }: { includeLinkUrls?: boolean; labelNameOf?: LabelNameOf } = {}
): Email => {
  const bodies: Bodies = { text: [], html: [] }
  const attachmentParts: { part: GmailMessagePart }[] = []
  if (message.payload) {
    walkParts(message.payload, bodies, attachmentParts)
  }
  const html = bodies.html.length > 0 ? bodies.html.join('\n') : null
  const plainText = bodies.text.join('\n').trim()

  return {
    ...parseGmailSummary(message, labelNameOf),
    text: plainText || (html === null ? '' : htmlToText(html, { includeLinkUrls })),
    html,
    attachments: attachmentParts.map(({ part }) => toAttachment(message.id, part))
  }
}

/** Finds a part by id anywhere in a message's part tree. */
export const findPart = (part: GmailMessagePart | undefined, partId: string): GmailMessagePart | undefined => {
  if (!part) {
    return undefined
  }
  if ((part.partId ?? '') === partId) {
    return part
  }
  for (const child of part.parts ?? []) {
    const found = findPart(child, partId)
    if (found) {
      return found
    }
  }
  return undefined
}
