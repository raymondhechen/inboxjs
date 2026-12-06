/**
 * What went wrong, in words you can branch on:
 *
 * - `unauthorized`: the access token was refused and no fresher one exists, or
 *   the refresh token was revoked. The user has to sign in again.
 * - `forbidden`: the token works but cannot do this: a missing scope, an
 *   account without a mailbox, or an admin policy.
 * - `not_found`: the email, thread, draft or label does not exist (any more).
 * - `rate_limited`: the provider refused the request on quota. `retryAt` says
 *   when it will accept requests again, when it said.
 * - `invalid_request`: the request itself was wrong (a bad id, page token or
 *   address). Sending it again will not help.
 * - `message_too_large`: the email is over the provider's size limit.
 * - `stale_cursor`: the sync cursor is older than the history the provider
 *   keeps. Start over with `sync()` and fetch what you need with `search`.
 * - `unavailable`: the provider or the network failed. Usually fine to retry
 *   later.
 */
export type InboxErrorCode =
  | 'unauthorized'
  | 'forbidden'
  | 'not_found'
  | 'rate_limited'
  | 'invalid_request'
  | 'message_too_large'
  | 'stale_cursor'
  | 'unavailable'

export class InboxError extends Error {
  public readonly code: InboxErrorCode
  /** The HTTP status the provider answered with, or null when none. */
  public readonly status: number | null
  /** The provider's own reason, such as `userRateLimitExceeded` or `invalid_grant`. */
  public readonly reason: string | null
  /** When a rate-limited request may be sent again, when the provider said. */
  public readonly retryAt: Date | null

  public constructor(
    code: InboxErrorCode,
    message: string,
    {
      status = null,
      reason = null,
      retryAt = null,
      cause
    }: {
      status?: number | null
      reason?: string | null
      retryAt?: Date | null
      cause?: unknown
    } = {}
  ) {
    super(message, cause === undefined ? undefined : { cause })
    this.name = 'InboxError'
    this.code = code
    this.status = status
    this.reason = reason
    this.retryAt = retryAt
  }

  /** Whether the same request could succeed if sent again later. */
  public get retryable() {
    return this.code === 'rate_limited' || this.code === 'unavailable'
  }
}

/** Whether `error` is an `InboxError`, optionally with the given code. */
export const isInboxError = (error: unknown, code?: InboxErrorCode): error is InboxError =>
  error instanceof InboxError && (code === undefined || error.code === code)
