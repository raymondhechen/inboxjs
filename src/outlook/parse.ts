import { htmlToText } from '../mime/html'
import type { Attachment, Email, EmailAddress, EmailSummary } from '../types'
import type { GraphMessage, GraphRecipient } from './api'

const toAddress = (recipient: GraphRecipient | null | undefined): EmailAddress | null => {
  const email = recipient?.emailAddress?.address?.trim()
  if (!email) {
    return null
  }
  const name = recipient?.emailAddress?.name?.trim()
  // Graph fills a missing display name with the address itself.
  return { name: name && name.toLowerCase() !== email.toLowerCase() ? name : null, email }
}

const toAddressList = (recipients: GraphRecipient[] | undefined) =>
  (recipients ?? []).flatMap((recipient) => {
    const address = toAddress(recipient)
    return address ? [address] : []
  })

const toDate = (value: string | null | undefined) => {
  if (!value) {
    return null
  }
  const ms = Date.parse(value)
  return Number.isNaN(ms) ? null : new Date(ms)
}

export const parseOutlookSummary = (message: GraphMessage): EmailSummary => {
  const sentAt = toDate(message.sentDateTime)
  return {
    id: message.id,
    threadId: message.conversationId ?? '',
    internetMessageId: message.internetMessageId ?? null,
    subject: (message.subject ?? '').trim(),
    from: toAddress(message.from ?? message.sender),
    to: toAddressList(message.toRecipients),
    cc: toAddressList(message.ccRecipients),
    bcc: toAddressList(message.bccRecipients),
    replyTo: toAddressList(message.replyTo),
    receivedAt: toDate(message.receivedDateTime) ?? sentAt ?? new Date(Number.NaN),
    sentAt,
    snippet: message.bodyPreview ?? '',
    labels: message.categories ?? [],
    isUnread: message.isRead === false,
    headers: (message.internetMessageHeaders ?? []).map(({ name, value }) => ({ name, value }))
  }
}

export const parseOutlookMessage = (
  message: GraphMessage,
  { includeLinkUrls = false }: { includeLinkUrls?: boolean } = {}
): Email => {
  const content = message.body?.content ?? ''
  const isHtml = message.body?.contentType?.toLowerCase() === 'html'
  return {
    ...parseOutlookSummary(message),
    text: isHtml ? htmlToText(content, { includeLinkUrls }) : content.trim(),
    html: isHtml ? content : null,
    attachments: (message.attachments ?? []).map(
      (attachment): Attachment => ({
        emailId: message.id,
        id: attachment.id,
        filename: attachment.name || null,
        mimeType: attachment.contentType?.toLowerCase() || 'application/octet-stream',
        size: attachment.size ?? 0,
        contentId: attachment.contentId ?? null,
        isInline: attachment.isInline ?? false
      })
    )
  }
}
