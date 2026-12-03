import { InboxError } from '../errors'
import type { InboxHooks, RetryOptions } from '../types'
import { createInFlightLimit, sleep } from './async'
import type { TokenSource } from './oauth'

/**
 * Both Gmail and Outlook count a user's concurrent requests and refuse the
 * rest outright ("Too many concurrent requests for user", Exchange's
 * `MailboxConcurrency`), so a burst of reads waits here instead of being
 * refused there. Retrying is no substitute: every refused call backs off
 * together and sends the same burst again.
 */
export const DEFAULT_MAX_CONCURRENCY = 4

const DEFAULT_MAX_ATTEMPTS = 4
const DEFAULT_INITIAL_DELAY_MS = 1_000
const DEFAULT_MAX_DELAY_MS = 8_000
const RETRY_JITTER_MAX_MS = 1_000

type QueryValue = string | number | boolean | readonly string[] | undefined | null

export interface InboxRequest {
  /** A stable name for hooks and metrics, such as `messages.get`. */
  operation: string
  method?: 'GET' | 'POST' | 'PUT' | 'PATCH' | 'DELETE'
  /** Relative to the provider's API root, such as `messages/abc`. */
  path?: string
  /** An absolute URL on the provider's API host, such as a next-page link it returned. */
  url?: string
  query?: Record<string, QueryValue>
  /** Sent as JSON. */
  body?: unknown
  headers?: Record<string, string>
  signal?: AbortSignal
  /**
   * Whether sending the request twice does no harm. Defaults to true for GET.
   * A non-idempotent request (a send) is retried only on rate limits, which
   * the provider refuses before running anything. A 5xx leaves the outcome
   * unknown: the email may already be out, and sending again would deliver it
   * twice.
   */
  idempotent?: boolean
  /** `bytes` for a binary download. Defaults to JSON. */
  responseType?: 'json' | 'bytes'
}

export interface TransportConfig {
  /** The provider's API root, ending in `/`. */
  baseUrl: string
  /** For error messages: `Gmail`, `Outlook`. */
  providerName: string
  toError: (response: Response) => Promise<InboxError>
  defaultHeaders?: Record<string, string>
  tokens: TokenSource
  fetch: typeof fetch
  maxConcurrency: number
  retry: RetryOptions | false
  hooks: InboxHooks
}

export class HttpTransport {
  private readonly config: TransportConfig
  private readonly maxAttempts: number
  private readonly initialDelayMs: number
  private readonly maxDelayMs: number
  /**
   * Providers cap concurrency per mailbox and one transport serves one
   * mailbox, so the bound lives on the instance.
   */
  private readonly limitInFlight: <T>(run: () => Promise<T>) => Promise<T>

  public constructor(config: TransportConfig) {
    const { maxConcurrency, retry } = config
    if (!Number.isInteger(maxConcurrency) || maxConcurrency < 1) {
      throw new InboxError('invalid_request', 'maxConcurrency must be a positive integer')
    }
    this.config = config
    this.maxAttempts = retry === false ? 1 : (retry.maxAttempts ?? DEFAULT_MAX_ATTEMPTS)
    this.initialDelayMs = retry === false ? 0 : (retry.initialDelayMs ?? DEFAULT_INITIAL_DELAY_MS)
    this.maxDelayMs = retry === false ? 0 : (retry.maxDelayMs ?? DEFAULT_MAX_DELAY_MS)
    if (!Number.isInteger(this.maxAttempts) || this.maxAttempts < 1) {
      throw new InboxError('invalid_request', 'retry.maxAttempts must be a positive integer')
    }
    this.limitInFlight = createInFlightLimit(maxConcurrency)
  }

  /** One request: queued behind the mailbox's in-flight limit, retried while the provider refuses it. */
  public async request<T>(request: InboxRequest): Promise<T> {
    const { operation, method = 'GET', signal, idempotent = method === 'GET' } = request
    const url = this.buildUrl(request)
    for (let attempt = 1; ; attempt++) {
      signal?.throwIfAborted()
      try {
        return await this.limitInFlight(async () => {
          await this.config.hooks.beforeRequest?.({ operation })
          return await this.send<T>(url, request)
        })
      } catch (error) {
        // A cancelled request reports the cancellation, not whatever failure
        // it happened to be handling when the caller gave up.
        if (signal?.aborted) {
          throw signal.reason
        }
        const delayMs = this.retryDelay(error, { attempt, idempotent, signal })
        if (delayMs === null) {
          throw error
        }
        this.config.hooks.onRetry?.({ operation, attempt, delayMs, error })
        await sleep(delayMs, signal)
      }
    }
  }

  private buildUrl({ path, url: absoluteUrl, query }: InboxRequest) {
    const base = new URL(this.config.baseUrl)
    let url: URL
    if (absoluteUrl) {
      url = new URL(absoluteUrl)
      // A next-page link comes back from the provider, but it still carries
      // the user's token: never send that anywhere but the provider's API.
      if (url.origin !== base.origin) {
        throw new InboxError(
          'invalid_request',
          `Refusing to send ${this.config.providerName} credentials to ${url.origin}`
        )
      }
    } else {
      url = new URL((path ?? '').replace(/^\//, ''), base)
    }
    for (const [key, value] of Object.entries(query ?? {})) {
      if (value === undefined || value === null) {
        continue
      }
      if (Array.isArray(value)) {
        for (const item of value) {
          url.searchParams.append(key, item)
        }
      } else {
        url.searchParams.set(key, String(value))
      }
    }
    return url
  }

  /** How long to wait before the next attempt, or null to give up now. */
  private retryDelay(
    error: unknown,
    { attempt, idempotent, signal }: { attempt: number; idempotent: boolean; signal?: AbortSignal }
  ) {
    if (signal?.aborted || attempt >= this.maxAttempts || !(error instanceof InboxError)) {
      return null
    }
    const retryable =
      error.code === 'rate_limited' || (idempotent && error.code === 'unavailable')
    if (!retryable) {
      return null
    }
    if (error.retryAt) {
      // A penalty longer than the backoff ever sleeps: every retry inside it
      // is refused again and spends quota, so hand it back with `retryAt` for
      // the caller to wait out.
      const waitMs = error.retryAt.getTime() - Date.now()
      if (waitMs > this.maxDelayMs) {
        return null
      }
      return Math.max(0, waitMs) + Math.floor(Math.random() * RETRY_JITTER_MAX_MS)
    }
    const backoffMs = Math.min(this.maxDelayMs, this.initialDelayMs * 2 ** (attempt - 1))
    return backoffMs + Math.floor(Math.random() * RETRY_JITTER_MAX_MS)
  }

  private async send<T>(
    url: URL,
    { method = 'GET', body, headers, signal, responseType = 'json' }: InboxRequest
  ): Promise<T> {
    const { tokens, fetch, defaultHeaders, providerName, toError } = this.config
    let token = await tokens.getToken()
    for (let refreshed = false; ; refreshed = true) {
      let response: Response
      try {
        response = await fetch(url, {
          method,
          headers: {
            ...defaultHeaders,
            ...headers,
            authorization: `Bearer ${token}`,
            ...(body === undefined ? {} : { 'content-type': 'application/json' })
          },
          body: body === undefined ? undefined : JSON.stringify(body),
          signal,
          redirect: 'error'
        })
      } catch (error) {
        if (signal?.aborted) {
          throw signal.reason
        }
        throw new InboxError('unavailable', `Could not reach ${providerName}`, { cause: error })
      }

      // A 401 is not a revoked grant yet: the token may have expired, or a
      // parallel request may already hold a fresher one. Only a 401 on a
      // token that cannot be replaced means the user must sign in again.
      if (response.status === 401 && !refreshed) {
        await response.body?.cancel()
        const fresher = await tokens.replaceRejected(token)
        if (fresher !== null) {
          token = fresher
          continue
        }
        throw new InboxError(
          'unauthorized',
          `${providerName} refused the access token and there is no fresher one`,
          { status: 401 }
        )
      }
      if (!response.ok) {
        throw await toError(response)
      }
      if (responseType === 'bytes') {
        return new Uint8Array(await response.arrayBuffer()) as T
      }
      const text = await response.text()
      return (text ? JSON.parse(text) : undefined) as T
    }
  }
}
