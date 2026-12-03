import type { Mailbox, SearchOptions } from '../types'

const MAILBOX_TERMS: Record<Mailbox, string> = {
  inbox: 'in:inbox',
  sent: 'in:sent',
  drafts: 'in:drafts',
  spam: 'in:spam',
  trash: 'in:trash',
  starred: 'is:starred',
  important: 'is:important',
  anywhere: 'in:anywhere'
}

/**
 * A value Gmail reads as one term. Quotes cannot be escaped inside a Gmail
 * phrase, so they are dropped rather than let a value end its own phrase and
 * add operators.
 */
const quote = (value: string) => {
  const cleaned = value.replace(/"/g, '').trim()
  return /[\s(){}:]/.test(cleaned) ? `"${cleaned}"` : cleaned
}

/** Gmail writes label names with spaces and slashes as hyphens: `Work/Q1 plans` is `work-q1-plans`. */
const labelTerm = (label: string) =>
  quote(
    label
      .trim()
      .replace(/[\s/]+/g, '-')
      .toLowerCase()
  )

/** Whole seconds since the epoch. Gmail reads `after:2026/11/01` as midnight Pacific; seconds are exact. */
const epochSeconds = (date: Date) => Math.floor(date.getTime() / 1000)

/** Structured search options as one Gmail search string. */
export const buildGmailQuery = ({
  query,
  from,
  to,
  subject,
  after,
  before,
  unread,
  hasAttachment,
  label,
  in: mailbox
}: SearchOptions) => {
  const terms: string[] = []
  if (from) {
    terms.push(`from:${quote(from)}`)
  }
  if (to) {
    terms.push(`to:${quote(to)}`)
  }
  if (subject) {
    terms.push(`subject:${quote(subject)}`)
  }
  if (after) {
    terms.push(`after:${epochSeconds(after)}`)
  }
  if (before) {
    terms.push(`before:${epochSeconds(before)}`)
  }
  if (unread !== undefined) {
    terms.push(unread ? 'is:unread' : '-is:unread')
  }
  if (hasAttachment !== undefined) {
    terms.push(hasAttachment ? 'has:attachment' : '-has:attachment')
  }
  if (label) {
    terms.push(`label:${labelTerm(label)}`)
  }
  if (mailbox) {
    terms.push(MAILBOX_TERMS[mailbox])
  }
  if (query?.trim()) {
    terms.push(`(${query.trim()})`)
  }
  return terms.join(' ')
}
