import { InboxError } from '../errors'
import type { Mailbox, SearchOptions } from '../types'

/** Graph's well-known folder names. */
const FOLDER_PATHS: Partial<Record<Mailbox, string>> = {
  inbox: 'me/mailFolders/inbox/messages',
  sent: 'me/mailFolders/sentitems/messages',
  drafts: 'me/mailFolders/drafts/messages',
  spam: 'me/mailFolders/junkemail/messages',
  trash: 'me/mailFolders/deleteditems/messages'
}

const ALL_MESSAGES_PATH = 'me/messages'

/**
 * The same instant in UTC without milliseconds. A numeric offset would carry a
 * `+`, which a query string can decode as a space, and Graph rejects the
 * whole filter.
 */
export const toGraphDateTime = (date: Date) => date.toISOString().replace(/\.\d{3}Z$/, 'Z')

/** OData string literals escape a single quote by doubling it. */
export const odataString = (value: string) => `'${value.replace(/'/g, "''")}'`

const kqlValue = (value: string) => `"${value.replace(/"/g, '').trim()}"`

const kqlDay = (date: Date) => date.toISOString().slice(0, 10)

const isMidnightUtc = (date: Date) => date.toISOString().endsWith('T00:00:00.000Z')

/**
 * Wraps KQL for `$search`. Graph reads the whole search as one quoted string,
 * so quotes and backslashes inside it are escaped.
 */
const searchParameter = (kql: string) => `"${kql.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`

/**
 * Structured search options as a Graph request.
 *
 * Graph cannot combine `$search` with `$filter`, so any text term (`query`,
 * `from`, `to`, `subject`) moves every other constraint into the KQL search
 * as well. KQL compares dates by day: `after` and `before` lose their time of
 * day there. Without text terms everything is an exact `$filter`.
 */
export const buildOutlookSearch = ({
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
  const path = (mailbox && FOLDER_PATHS[mailbox]) ?? ALL_MESSAGES_PATH
  const rawQuery = query?.trim()

  if (rawQuery || from || to || subject) {
    if (mailbox === 'starred') {
      throw new InboxError(
        'invalid_request',
        "Outlook cannot search text within flagged mail; drop query, from, to and subject, or in: 'starred'"
      )
    }
    const terms: string[] = []
    if (rawQuery) {
      terms.push(rawQuery)
    }
    if (from) {
      terms.push(`from:${kqlValue(from)}`)
    }
    if (to) {
      terms.push(`to:${kqlValue(to)}`)
    }
    if (subject) {
      terms.push(`subject:${kqlValue(subject)}`)
    }
    if (unread !== undefined) {
      terms.push(`isRead:${!unread}`)
    }
    if (hasAttachment !== undefined) {
      terms.push(`hasAttachments:${hasAttachment}`)
    }
    if (after) {
      terms.push(`received>=${kqlDay(after)}`)
    }
    if (before) {
      // Midnight means "before that day"; any later time keeps that day in.
      terms.push(isMidnightUtc(before) ? `received<${kqlDay(before)}` : `received<=${kqlDay(before)}`)
    }
    if (label) {
      terms.push(`category:${kqlValue(label)}`)
    }
    if (mailbox === 'important') {
      terms.push('importance:high')
    }
    return { path, query: { $search: searchParameter(terms.join(' AND ')) } }
  }

  const filters: string[] = []
  if (unread !== undefined) {
    filters.push(`isRead eq ${!unread}`)
  }
  if (hasAttachment !== undefined) {
    filters.push(`hasAttachments eq ${hasAttachment}`)
  }
  if (after) {
    filters.push(`receivedDateTime ge ${toGraphDateTime(after)}`)
  }
  if (before) {
    filters.push(`receivedDateTime lt ${toGraphDateTime(before)}`)
  }
  if (label) {
    filters.push(`categories/any(c:c eq ${odataString(label)})`)
  }
  if (mailbox === 'starred') {
    filters.push("flag/flagStatus eq 'flagged'")
  }
  if (mailbox === 'important') {
    filters.push("importance eq 'high'")
  }
  return {
    path,
    query: filters.length > 0 ? { $filter: filters.join(' and ') } : {}
  }
}
