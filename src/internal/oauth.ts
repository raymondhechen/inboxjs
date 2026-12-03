import { InboxError, isInboxError } from '../errors'
import { sleep } from './async'

/** Refresh this long before the stated expiry, so a token never dies mid-request. */
const REFRESH_BEFORE_EXPIRY_MS = 60_000

const REFRESH_MAX_ATTEMPTS = 3
const REFRESH_RETRY_DELAY_MS = 500

export interface RefreshedTokens {
  accessToken: string
  /** When the new access token expires, or null when the provider did not say. */
  expiresAt: Date | null
  /**
   * Set when the provider issued a new refresh token; store it in place of the
   * old one. Microsoft rotates refresh tokens on most refreshes.
   */
  refreshToken: string | null
}

export type InboxAuth =
  /** A token you refresh yourself. A refused token ends in an `unauthorized` error. */
  | { accessToken: string }
  /**
   * Your own token store. Called before requests, and again with
   * `forceRefresh: true` when the provider refuses the token it returned:
   * refresh it then, or return a token someone else already refreshed. Errors
   * it throws reach the caller unchanged.
   */
  | {
      getAccessToken: (context: { forceRefresh: boolean }) => string | Promise<string>
    }
  /** Let the SDK refresh with your OAuth client. Save what `onTokens` hands you. */
  | {
      clientId: string
      /** Required by Google; leave out for a Microsoft public client. */
      clientSecret?: string
      refreshToken: string
      accessToken?: string
      expiresAt?: Date | number | null
      onTokens?: (tokens: RefreshedTokens) => void | Promise<void>
    }

export interface TokenSource {
  getToken(): Promise<string>
  /**
   * A token to retry a refused request with, or null when there is none
   * fresher than the one refused.
   */
  replaceRejected(rejected: string): Promise<string | null>
}

export interface TokenEndpoint {
  url: string
  /** Extra form fields for the refresh request, such as Microsoft's `scope`. */
  extraParams?: Record<string, string>
  /** For error messages: `Google`, `Microsoft`. */
  providerName: string
}

const staticTokens = (accessToken: string): TokenSource => ({
  getToken: async () => accessToken,
  replaceRejected: async () => null
})

const callbackTokens = (
  getAccessToken: Extract<InboxAuth, { getAccessToken: unknown }>['getAccessToken']
): TokenSource => {
  let latest: string | null = null
  // Parallel requests refused with the same token share one forced refresh.
  const forcedRefreshes = new Map<string, Promise<string>>()

  return {
    getToken: async () => {
      latest = await getAccessToken({ forceRefresh: false })
      return latest
    },
    replaceRejected: async (rejected) => {
      if (latest !== null && latest !== rejected) {
        return latest
      }
      let refresh = forcedRefreshes.get(rejected)
      if (!refresh) {
        refresh = Promise.resolve(getAccessToken({ forceRefresh: true })).finally(() => {
          forcedRefreshes.delete(rejected)
        })
        forcedRefreshes.set(rejected, refresh)
      }
      latest = await refresh
      return latest === rejected ? null : latest
    }
  }
}

interface TokenResponse {
  access_token?: string
  expires_in?: number
  refresh_token?: string
  error?: string
  error_description?: string
}

/** Grant errors only a new sign-in fixes. */
const REAUTHENTICATION_ERRORS = new Set(['invalid_grant', 'interaction_required', 'consent_required'])

const refreshError = (providerName: string, status: number, body: TokenResponse | null) => {
  const reason = body?.error ?? null
  const description = body?.error_description ?? `${providerName} answered ${status}`
  if (reason !== null && REAUTHENTICATION_ERRORS.has(reason)) {
    return new InboxError(
      'unauthorized',
      `${providerName} refused the refresh token (${description}). The user has to sign in again.`,
      { status, reason }
    )
  }
  if (status === 429) {
    return new InboxError('rate_limited', `${providerName} refused the token refresh: ${description}`, {
      status,
      reason
    })
  }
  if (status >= 500 || reason === 'temporarily_unavailable') {
    return new InboxError('unavailable', `${providerName} could not refresh the token: ${description}`, {
      status,
      reason
    })
  }
  // invalid_client, unauthorized_client and the like: the app's OAuth setup,
  // not the user's grant.
  return new InboxError('unauthorized', `${providerName} refused the token refresh: ${description}`, {
    status,
    reason
  })
}

const refreshingTokens = (
  {
    clientId,
    clientSecret,
    refreshToken: initialRefreshToken,
    accessToken,
    expiresAt,
    onTokens
  }: Extract<InboxAuth, { refreshToken: string }>,
  { url, extraParams, providerName }: TokenEndpoint,
  fetchImpl: typeof fetch
): TokenSource => {
  let token = accessToken ?? null
  let refreshToken = initialRefreshToken
  let expiresAtMs = expiresAt == null ? null : new Date(expiresAt).getTime()
  let refreshing: Promise<string> | null = null

  const requestToken = async () => {
    let response: Response
    try {
      response = await fetchImpl(url, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          client_id: clientId,
          ...(clientSecret ? { client_secret: clientSecret } : {}),
          refresh_token: refreshToken,
          grant_type: 'refresh_token',
          ...extraParams
        })
      })
    } catch (error) {
      throw new InboxError('unavailable', `Could not reach ${providerName} to refresh the token`, {
        cause: error
      })
    }
    const body = (await response.json().catch(() => null)) as TokenResponse | null
    if (!response.ok || !body?.access_token) {
      throw refreshError(providerName, response.status, body)
    }
    return body as TokenResponse & { access_token: string }
  }

  // One refresh serves every request waiting on it, so no single caller's
  // abort signal may cancel it.
  const refresh = () => {
    refreshing ??= (async () => {
      for (let attempt = 1; ; attempt++) {
        try {
          const body = await requestToken()
          token = body.access_token
          expiresAtMs = body.expires_in ? Date.now() + body.expires_in * 1000 : null
          if (body.refresh_token) {
            refreshToken = body.refresh_token
          }
          await onTokens?.({
            accessToken: token,
            expiresAt: expiresAtMs === null ? null : new Date(expiresAtMs),
            refreshToken: body.refresh_token ?? null
          })
          return token
        } catch (error) {
          // A refresh refused on capacity or a network blip leaves the grant
          // intact: wait and ask again. Never report those as a revoked grant.
          if (attempt >= REFRESH_MAX_ATTEMPTS || !isInboxError(error) || !error.retryable) {
            throw error
          }
          await sleep(REFRESH_RETRY_DELAY_MS * 2 ** (attempt - 1))
        }
      }
    })().finally(() => {
      refreshing = null
    })
    return refreshing
  }

  return {
    getToken: async () => {
      const expiresSoon =
        expiresAtMs !== null && expiresAtMs - Date.now() < REFRESH_BEFORE_EXPIRY_MS
      if (token === null || expiresSoon) {
        return await refresh()
      }
      return token
    },
    replaceRejected: async (rejected) => {
      // Another request already refreshed after this one was sent: use that
      // token instead of refreshing again.
      if (token !== null && token !== rejected) {
        return token
      }
      const fresh = await refresh()
      return fresh === rejected ? null : fresh
    }
  }
}

export const createTokenSource = (
  auth: InboxAuth,
  endpoint: TokenEndpoint,
  fetchImpl: typeof fetch
): TokenSource => {
  if ('refreshToken' in auth && typeof auth.refreshToken === 'string') {
    return refreshingTokens(auth, endpoint, fetchImpl)
  }
  if ('getAccessToken' in auth && typeof auth.getAccessToken === 'function') {
    return callbackTokens(auth.getAccessToken)
  }
  if ('accessToken' in auth && typeof auth.accessToken === 'string' && auth.accessToken) {
    return staticTokens(auth.accessToken)
  }
  throw new InboxError(
    'invalid_request',
    'Pass accessToken, getAccessToken, or clientId with refreshToken'
  )
}
