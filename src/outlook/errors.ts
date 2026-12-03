import { InboxError } from '../errors'

interface GraphErrorBody {
  error?: { code?: string; message?: string }
}

/** Graph and Exchange codes for throttling, including the per-mailbox concurrency limit. */
const RATE_LIMIT_CODES = new Set([
  'ApplicationThrottled',
  'MailboxConcurrency',
  'TooManyRequests',
  'ErrorServerBusy'
])

/** A mailbox Graph cannot reach: on-premises, inactive, or without an Exchange Online license. */
const MAILBOX_UNAVAILABLE_CODES = new Set([
  'MailboxNotEnabledForRESTAPI',
  'MailboxNotSupportedForRESTAPI'
])

/**
 * A corrupted ("The Id is invalid.") or truncated ("Id is malformed.") id.
 * Outlook ids run past 130 characters and repeat chunks, so they get mangled
 * when copied by hand or by a model; the remedy is the id exactly as listed.
 */
const INVALID_ID_CODES = new Set(['ErrorInvalidId', 'ErrorInvalidIdMalformed'])

/** A delta link Graph no longer honors; the caller has to start a fresh sync. */
const STALE_SYNC_CODES = new Set(['SyncStateNotFound', 'SyncStateInvalid', 'resyncRequired'])

/** Graph sends `Retry-After` in seconds on 429s and many 503s. */
const parseRetryAfter = (header: string | null) => {
  if (!header) {
    return null
  }
  const seconds = Number(header)
  const at = Number.isFinite(seconds) ? Date.now() + seconds * 1000 : Date.parse(header)
  return Number.isNaN(at) ? null : new Date(at)
}

/** Graph's refusal as an `InboxError` with a code the caller can act on. */
export const outlookErrorFromResponse = async (response: Response) => {
  const { status } = response
  const body = ((await response.json().catch(() => null)) ?? {}) as GraphErrorBody
  const code = body.error?.code ?? null
  const message = body.error?.message || `Outlook answered ${status}`
  const retryAt = parseRetryAfter(response.headers.get('retry-after'))

  if (status === 429 || (code !== null && RATE_LIMIT_CODES.has(code))) {
    return new InboxError('rate_limited', message, { status, reason: code, retryAt })
  }
  if (code !== null && MAILBOX_UNAVAILABLE_CODES.has(code)) {
    return new InboxError('forbidden', message, { status, reason: 'mailbox_not_enabled' })
  }
  if (code === 'ErrorMessageSizeExceeded' || status === 413) {
    return new InboxError('message_too_large', message, { status, reason: code })
  }
  if (code !== null && INVALID_ID_CODES.has(code)) {
    return new InboxError('invalid_request', message, { status, reason: 'invalid_id' })
  }
  if (status === 410 || (code !== null && STALE_SYNC_CODES.has(code))) {
    return new InboxError(
      'stale_cursor',
      'Outlook no longer honors this sync cursor. Call sync({}) for a new one and fetch what you missed with search.',
      { status, reason: code }
    )
  }
  if (status === 400) {
    return new InboxError('invalid_request', message, { status, reason: code })
  }
  if (status === 401) {
    return new InboxError('unauthorized', message, { status, reason: code })
  }
  if (status === 403) {
    return new InboxError('forbidden', message, { status, reason: code })
  }
  if (status === 404) {
    return new InboxError('not_found', message, { status, reason: code })
  }
  if (status >= 500) {
    return new InboxError('unavailable', message, { status, reason: code, retryAt })
  }
  return new InboxError('invalid_request', message, { status, reason: code })
}
