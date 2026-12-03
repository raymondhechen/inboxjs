import { InboxError } from '../errors'
import type { EmailPage, EmailSummary, SearchOptions } from '../types'

const SEARCH_ALL_PAGE_SIZE = 100

/** Walks `search` page by page, yielding emails until `limit` in total or the last page. */
export async function* searchAllPages<T extends EmailSummary>(
  search: (options: SearchOptions) => Promise<EmailPage<T>>,
  options: SearchOptions
): AsyncGenerator<T> {
  const total = options.limit ?? Number.POSITIVE_INFINITY
  if (total !== Number.POSITIVE_INFINITY && (!Number.isInteger(total) || total < 1)) {
    throw new InboxError('invalid_request', 'limit must be a positive whole number')
  }
  let yielded = 0
  let pageToken = options.pageToken
  do {
    const page = await search({
      ...options,
      limit: Math.min(SEARCH_ALL_PAGE_SIZE, total - yielded),
      pageToken
    })
    // A next-page link can carry the first page's size (Outlook's does), so
    // the total is enforced here rather than trusted to the provider.
    for (const email of page.emails.slice(0, total - yielded)) {
      yield email
      yielded++
    }
    pageToken = page.nextPageToken ?? undefined
  } while (pageToken && yielded < total)
}
