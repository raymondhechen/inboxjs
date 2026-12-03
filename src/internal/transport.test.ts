import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest'
import { gmailErrorFromResponse } from '../gmail/errors'
import { createFakeFetch, type FakeRequest, gmailError, json } from '../test/helpers'
import type { InboxHooks } from '../types'
import { createTokenSource, type InboxAuth } from './oauth'
import { HttpTransport } from './transport'

const GOOGLE_TOKEN_URL = 'https://oauth2.googleapis.com/token'

const createTransport = (
  handler: (request: FakeRequest) => Response | Promise<Response>,
  {
    auth = { accessToken: 'token-1' },
    hooks = {},
    maxConcurrency = 4
  }: { auth?: InboxAuth; hooks?: InboxHooks; maxConcurrency?: number } = {}
) => {
  const { fetch, requests } = createFakeFetch(handler)
  const transport = new HttpTransport({
    baseUrl: 'https://gmail.googleapis.com/gmail/v1/users/me/',
    providerName: 'Gmail',
    toError: gmailErrorFromResponse,
    tokens: createTokenSource(auth, { url: GOOGLE_TOKEN_URL, providerName: 'Google' }, fetch),
    fetch,
    maxConcurrency,
    retry: {},
    hooks
  })
  return { transport, requests }
}

/** Runs `promise` to completion while fake timers fire every backoff. */
const settle = async <T>(promise: Promise<T>) => {
  const outcome = promise.then(
    (value) => ({ value }),
    (error: unknown) => ({ error })
  )
  await vi.runAllTimersAsync()
  return await outcome
}

beforeEach(() => {
  vi.useFakeTimers()
})

afterEach(() => {
  vi.useRealTimers()
})

describe('retries', () => {
  test('a read is retried through a 503 and reports each retry', async () => {
    const onRetry = vi.fn()
    let calls = 0
    const { transport } = createTransport(() => (++calls < 3 ? gmailError(503, 'Backend Error') : json({ ok: true })), {
      hooks: { onRetry }
    })
    const { value } = (await settle(transport.request({ operation: 'messages.get', path: 'messages/a' }))) as {
      value: unknown
    }
    expect(value).toEqual({ ok: true })
    expect(calls).toBe(3)
    expect(onRetry.mock.calls.map(([info]) => [info.operation, info.attempt])).toEqual([
      ['messages.get', 1],
      ['messages.get', 2]
    ])
  })

  test('a send is not retried on a 5xx, which may have delivered it', async () => {
    const { transport, requests } = createTransport(() => gmailError(500, 'Backend Error'))
    const { error } = (await settle(
      transport.request({ operation: 'messages.send', method: 'POST', path: 'messages/send', body: {} })
    )) as { error: unknown }
    expect(error).toMatchObject({ code: 'unavailable', status: 500 })
    expect(requests).toHaveLength(1)
  })

  test('a send is retried on a rate limit, which Gmail refuses before running it', async () => {
    let calls = 0
    const { transport } = createTransport(() =>
      ++calls === 1 ? gmailError(429, 'Too many requests') : json({ id: 'sent' })
    )
    const { value } = (await settle(
      transport.request({ operation: 'messages.send', method: 'POST', path: 'messages/send', body: {} })
    )) as { value: unknown }
    expect(value).toEqual({ id: 'sent' })
  })

  test('a penalty longer than the backoff comes straight back with retryAt', async () => {
    const retryAt = new Date(Date.now() + 15 * 60_000)
    const { transport, requests } = createTransport(() =>
      gmailError(403, `User-rate limit exceeded.  Retry after ${retryAt.toISOString()}`, 'userRateLimitExceeded')
    )
    const { error } = (await settle(transport.request({ operation: 'messages.get', path: 'messages/a' }))) as {
      error: unknown
    }
    expect(error).toMatchObject({ code: 'rate_limited', reason: 'userRateLimitExceeded', retryAt })
    expect(requests).toHaveLength(1)
  })

  test('gives up after maxAttempts', async () => {
    const { transport, requests } = createTransport(() => gmailError(503, 'Backend Error'))
    const { error } = (await settle(transport.request({ operation: 'messages.get', path: 'messages/a' }))) as {
      error: unknown
    }
    expect(error).toMatchObject({ code: 'unavailable' })
    expect(requests).toHaveLength(4)
  })

  test('an abort during backoff ends the request without another attempt', async () => {
    const controller = new AbortController()
    const { transport, requests } = createTransport(() => {
      queueMicrotask(() => controller.abort(new DOMException('stop', 'AbortError')))
      return gmailError(503, 'Backend Error')
    })
    const { error } = (await settle(
      transport.request({ operation: 'messages.get', path: 'messages/a', signal: controller.signal })
    )) as { error: unknown }
    expect(error).toMatchObject({ name: 'AbortError' })
    expect(requests).toHaveLength(1)
  })

  test('a network failure is unavailable and retried for reads', async () => {
    let calls = 0
    const { transport } = createTransport(() => {
      if (++calls === 1) {
        throw new TypeError('fetch failed')
      }
      return json({ ok: true })
    })
    const { value } = (await settle(transport.request({ operation: 'messages.get', path: 'messages/a' }))) as {
      value: unknown
    }
    expect(value).toEqual({ ok: true })
  })

  test('a beforeRequest hook can refuse a request before it is sent', async () => {
    const { transport, requests } = createTransport(() => json({}), {
      hooks: {
        beforeRequest: () => {
          throw new Error('budget spent')
        }
      }
    })
    const { error } = (await settle(transport.request({ operation: 'messages.get', path: 'messages/a' }))) as {
      error: unknown
    }
    expect(error).toMatchObject({ message: 'budget spent' })
    expect(requests).toHaveLength(0)
  })
})

describe('error mapping', () => {
  test.each([
    [gmailError(403, 'Insufficient Permission', 'insufficientPermissions'), 'forbidden', 'insufficientPermissions'],
    [gmailError(400, 'Mail service not enabled', 'failedPrecondition'), 'forbidden', 'mail_service_not_enabled'],
    [gmailError(400, 'Invalid page token value.'), 'invalid_request', 'invalid_page_token'],
    [gmailError(400, 'Invalid id value'), 'invalid_request', 'invalid_id'],
    [gmailError(404, 'Requested entity was not found.', 'notFound'), 'not_found', 'notFound'],
    [gmailError(403, 'Quota exceeded for quota metric'), 'rate_limited', null]
  ])('%#: maps to %s', async (response, code, reason) => {
    const { transport } = createTransport(() => response.clone())
    const { error } = (await settle(
      transport.request({ operation: 'messages.send', method: 'POST', path: 'x', idempotent: false })
    )) as { error: unknown }
    expect(error).toMatchObject({ code, reason })
  })

  test('never sends the token to a next-page link on another host', async () => {
    const { transport, requests } = createTransport(() => json({}))
    const { error } = (await settle(
      transport.request({ operation: 'messages.list', url: 'https://evil.example.com/steal' })
    )) as { error: unknown }
    expect(error).toMatchObject({ code: 'invalid_request' })
    expect(requests).toHaveLength(0)
  })
})

describe('concurrency', () => {
  test('keeps at most maxConcurrency requests in flight', async () => {
    vi.useRealTimers()
    let inFlight = 0
    let peak = 0
    const { transport } = createTransport(async () => {
      inFlight++
      peak = Math.max(peak, inFlight)
      await new Promise((resolve) => setTimeout(resolve, 5))
      inFlight--
      return json({})
    })
    await Promise.all(
      Array.from({ length: 12 }, (_, index) =>
        transport.request({ operation: 'messages.get', path: `messages/${index}` })
      )
    )
    expect(peak).toBe(4)
  })
})

describe('tokens', () => {
  test('a static token that Gmail refuses is unauthorized, without a second try', async () => {
    const { transport, requests } = createTransport(() => gmailError(401, 'Invalid Credentials'))
    const { error } = (await settle(transport.request({ operation: 'messages.get', path: 'messages/a' }))) as {
      error: unknown
    }
    expect(error).toMatchObject({ code: 'unauthorized' })
    expect(requests).toHaveLength(1)
  })

  test('refreshes before the first request when there is no access token, and reports the tokens', async () => {
    const onTokens = vi.fn()
    const { transport, requests } = createTransport(
      (request) =>
        request.url.href === GOOGLE_TOKEN_URL
          ? json({ access_token: 'fresh', expires_in: 3600 })
          : json({ auth: request.headers.get('authorization') }),
      { auth: { clientId: 'id', clientSecret: 'secret', refreshToken: 'refresh', onTokens } }
    )
    const { value } = (await settle(transport.request({ operation: 'getProfile', path: 'profile' }))) as {
      value: unknown
    }
    expect(value).toEqual({ auth: 'Bearer fresh' })
    expect((requests[0]!.body as URLSearchParams).get('refresh_token')).toBe('refresh')
    expect(onTokens).toHaveBeenCalledWith({
      accessToken: 'fresh',
      expiresAt: new Date(Date.now() + 3600 * 1000),
      refreshToken: null
    })
  })

  test('parallel requests refused with an expired token share one refresh', async () => {
    let refreshes = 0
    const { transport } = createTransport(
      (request) => {
        if (request.url.href === GOOGLE_TOKEN_URL) {
          refreshes++
          return json({ access_token: 'fresh', expires_in: 3600 })
        }
        return request.headers.get('authorization') === 'Bearer fresh'
          ? json({ ok: true })
          : gmailError(401, 'Invalid Credentials')
      },
      { auth: { clientId: 'id', clientSecret: 'secret', refreshToken: 'refresh', accessToken: 'stale' } }
    )
    const results = await settle(
      Promise.all(
        Array.from({ length: 6 }, (_, index) =>
          transport.request({ operation: 'messages.get', path: `messages/${index}` })
        )
      )
    )
    expect(results).toEqual({ value: Array.from({ length: 6 }, () => ({ ok: true })) })
    expect(refreshes).toBe(1)
  })

  test('a revoked refresh token is unauthorized with reason invalid_grant, and is not retried', async () => {
    let refreshes = 0
    const { transport } = createTransport(
      () => {
        refreshes++
        return json(
          { error: 'invalid_grant', error_description: 'Token has been expired or revoked.' },
          { status: 400 }
        )
      },
      { auth: { clientId: 'id', clientSecret: 'secret', refreshToken: 'refresh' } }
    )
    const { error } = (await settle(transport.request({ operation: 'getProfile', path: 'profile' }))) as {
      error: unknown
    }
    expect(error).toMatchObject({ code: 'unauthorized', reason: 'invalid_grant' })
    expect(refreshes).toBe(1)
  })

  test('a refresh that fails on a Google outage is retried, not read as revoked', async () => {
    let refreshes = 0
    const { transport } = createTransport(
      (request) => {
        if (request.url.href === GOOGLE_TOKEN_URL) {
          return ++refreshes === 1
            ? json({ error: 'internal_failure' }, { status: 503 })
            : json({ access_token: 'fresh', expires_in: 3600 })
        }
        return json({ ok: true })
      },
      { auth: { clientId: 'id', clientSecret: 'secret', refreshToken: 'refresh' } }
    )
    const { value } = (await settle(transport.request({ operation: 'getProfile', path: 'profile' }))) as {
      value: unknown
    }
    expect(value).toEqual({ ok: true })
    expect(refreshes).toBe(2)
  })

  test('your own token store is asked to force a refresh after a 401', async () => {
    const getAccessToken = vi.fn(({ forceRefresh }: { forceRefresh: boolean }) => (forceRefresh ? 'fresh' : 'stale'))
    const { transport } = createTransport(
      (request) =>
        request.headers.get('authorization') === 'Bearer fresh' ? json({ ok: true }) : gmailError(401, 'Invalid'),
      { auth: { getAccessToken } }
    )
    const { value } = (await settle(transport.request({ operation: 'getProfile', path: 'profile' }))) as {
      value: unknown
    }
    expect(value).toEqual({ ok: true })
    expect(getAccessToken.mock.calls).toEqual([[{ forceRefresh: false }], [{ forceRefresh: true }]])
  })

  test('errors from your token store reach the caller unchanged', async () => {
    const storeError = new Error('connection expired in our database')
    const { transport } = createTransport(() => json({}), {
      auth: {
        getAccessToken: () => {
          throw storeError
        }
      }
    })
    const { error } = (await settle(transport.request({ operation: 'getProfile', path: 'profile' }))) as {
      error: unknown
    }
    expect(error).toBe(storeError)
  })
})
