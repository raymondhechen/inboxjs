import { base64ToBytes, bytesToUtf8 } from '../internal/bytes'

export interface GmailPushNotification {
  emailAddress: string
  /**
   * The mailbox's history id when Gmail sent the notification. Sync from the
   * cursor you stored, not from this: notifications can arrive late, twice or
   * out of order.
   */
  historyId: string
}

/**
 * Reads a Gmail notification from a Pub/Sub push request body
 * (`{ message: { data } }`). Null when the body is not one.
 *
 * This does not check that Google sent the request. Turn on authentication for
 * the push subscription and verify its bearer token before trusting it.
 * @see https://developers.google.com/workspace/gmail/api/guides/push
 */
export const parseGmailPushNotification = (body: unknown): GmailPushNotification | null => {
  const data = (body as { message?: { data?: unknown } } | null)?.message?.data
  if (typeof data !== 'string') {
    return null
  }
  try {
    const payload = JSON.parse(bytesToUtf8(base64ToBytes(data))) as {
      emailAddress?: unknown
      historyId?: unknown
    }
    const { emailAddress, historyId } = payload
    if (
      typeof emailAddress === 'string' &&
      (typeof historyId === 'string' || typeof historyId === 'number')
    ) {
      return { emailAddress, historyId: String(historyId) }
    }
  } catch {
    // Not base64 or not JSON: not a Gmail notification.
  }
  return null
}
