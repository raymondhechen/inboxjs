import { InboxError } from '../errors'

interface GoogleErrorBody {
  error?: {
    code?: number
    message?: string
    status?: string
    errors?: { reason?: string; message?: string }[]
  }
}

/**
 * Reasons Google gives for per-user, per-project and concurrency limits. Google
 * refuses these before running the request, so even a send is safe to repeat.
 */
const RATE_LIMIT_REASONS = new Set([
  'rateLimitExceeded',
  'userRateLimitExceeded',
  'quotaExceeded',
  'dailyLimitExceeded',
  'concurrentLimitExceeded'
])

/**
 * Gmail names the end of a per-user penalty in the refusal itself:
 * "User-rate limit exceeded.  Retry after 2026-11-15T09:09:43.541Z".
 */
const RETRY_AFTER_IN_MESSAGE = /Retry after (\S+)/

const parseRetryAt = (retryAfterHeader: string | null, message: string) => {
  if (retryAfterHeader) {
    const seconds = Number(retryAfterHeader)
    const at = Number.isFinite(seconds)
      ? Date.now() + seconds * 1000
      : Date.parse(retryAfterHeader)
    if (!Number.isNaN(at)) {
      return new Date(at)
    }
  }
  const fromMessage = RETRY_AFTER_IN_MESSAGE.exec(message)?.[1]
  const at = fromMessage ? Date.parse(fromMessage) : Number.NaN
  return Number.isNaN(at) ? null : new Date(at)
}

const isRateLimit = (status: number, body: GoogleErrorBody, reasons: string[]) => {
  if (status === 429 || body.error?.status === 'RESOURCE_EXHAUSTED') {
    return true
  }
  if (reasons.some((reason) => RATE_LIMIT_REASONS.has(reason))) {
    return true
  }
  // Quota refusals sometimes arrive as a bare 403. Reading one as a permission
  // failure would tell the caller the account is broken when it only has to
  // wait.
  const message = body.error?.message?.toLowerCase() ?? ''
  return (
    status === 403 &&
    (message.includes('rate limit') ||
      message.includes('quota') ||
      message.includes('too many concurrent requests'))
  )
}

/** Gmail's refusal as an `InboxError` with a code the caller can act on. */
export const gmailErrorFromResponse = async (response: Response) => {
  const { status } = response
  const body = ((await response.json().catch(() => null)) ?? {}) as GoogleErrorBody
  const message = body.error?.message ?? `Gmail answered ${status}`
  const reasons = (body.error?.errors ?? []).flatMap(({ reason }) =>
    reason ? [reason] : []
  )
  const reason = reasons[0] ?? body.error?.status ?? null
  const lowerMessage = message.toLowerCase()

  if (isRateLimit(status, body, reasons)) {
    return new InboxError('rate_limited', message, {
      status,
      reason,
      retryAt: parseRetryAt(response.headers.get('retry-after'), message)
    })
  }
  // An account without Gmail (some Workspace users) answers 400
  // failedPrecondition. Nothing about the request can fix that.
  if (lowerMessage.includes('mail service not enabled')) {
    return new InboxError('forbidden', message, {
      status,
      reason: 'mail_service_not_enabled'
    })
  }
  if (status === 400) {
    // A page token or id the caller changed. Named, so a caller (or a model)
    // can resend the value exactly as Gmail gave it.
    const specificReason = lowerMessage.includes('invalid page token')
      ? 'invalid_page_token'
      : lowerMessage.includes('invalid id value')
        ? 'invalid_id'
        : reason
    return new InboxError('invalid_request', message, { status, reason: specificReason })
  }
  if (status === 401) {
    return new InboxError('unauthorized', message, { status, reason })
  }
  if (status === 403) {
    return new InboxError('forbidden', message, { status, reason })
  }
  if (status === 404) {
    return new InboxError('not_found', message, { status, reason })
  }
  if (status === 413) {
    return new InboxError('message_too_large', message, { status, reason })
  }
  if (status >= 500) {
    return new InboxError('unavailable', message, { status, reason })
  }
  return new InboxError('invalid_request', message, { status, reason })
}
