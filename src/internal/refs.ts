import { InboxError } from '../errors'
import type { EmailRef } from '../types'

const MAX_PAGE_SIZE = 500
export const DEFAULT_PAGE_SIZE = 25

/** Ids from one email or id, or a list of them. */
export const toIds = (emails: EmailRef | readonly EmailRef[]) =>
  (Array.isArray(emails) ? (emails as readonly EmailRef[]) : [emails as EmailRef]).map((email) =>
    typeof email === 'string' ? email : email.id
  )

/** A URL path from segments, each encoded so an id cannot reach another endpoint. */
export const apiPath = (...segments: string[]) => segments.map(encodeURIComponent).join('/')

export const assertPageSize = (limit: number) => {
  if (!Number.isInteger(limit) || limit < 1 || limit > MAX_PAGE_SIZE) {
    throw new InboxError('invalid_request', `limit must be a whole number from 1 to ${MAX_PAGE_SIZE}`)
  }
}

export const assertSyncLimit = (limit: number | undefined) => {
  if (limit !== undefined && (!Number.isInteger(limit) || limit < 1)) {
    throw new InboxError('invalid_request', 'limit must be a positive whole number')
  }
}
