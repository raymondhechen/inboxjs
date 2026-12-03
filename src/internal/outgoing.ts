import { toAddresses } from '../mime/address'
import type { EmailAddress, OutgoingAttachment, OutgoingEmail } from '../types'

export interface NormalizedOutgoing {
  from: EmailAddress | null
  to: EmailAddress[]
  cc: EmailAddress[]
  bcc: EmailAddress[]
  replyTo: EmailAddress[]
  subject: string
  text: string | null
  html: string | null
  attachments: readonly OutgoingAttachment[]
  headers: Readonly<Record<string, string>>
}

/** Any accepted `OutgoingEmail` shape, with every recipient as a parsed address. */
export const normalizeOutgoing = (email: OutgoingEmail): NormalizedOutgoing => ({
  from: email.from === undefined ? null : (toAddresses(email.from)[0] ?? null),
  to: toAddresses(email.to),
  cc: toAddresses(email.cc),
  bcc: toAddresses(email.bcc),
  replyTo: toAddresses(email.replyTo),
  subject: email.subject,
  text: email.text ?? null,
  html: email.html ?? null,
  attachments: email.attachments ?? [],
  headers: email.headers ?? {}
})

export const hasRecipients = ({ to, cc, bcc }: NormalizedOutgoing) =>
  to.length + cc.length + bcc.length > 0
