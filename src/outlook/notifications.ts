export interface OutlookNotification {
  subscriptionId: string
  /** `created`, `updated` or `deleted`. */
  changeType: string
  /** The email the notification is about. */
  emailId: string
}

interface GraphNotificationBody {
  value?: {
    subscriptionId?: unknown
    clientState?: unknown
    changeType?: unknown
    resource?: unknown
    resourceData?: { id?: unknown }
  }[]
}

/**
 * Reads the notifications in a Microsoft Graph change-notification request
 * body. Any whose `clientState` is not yours is dropped: anyone can post to
 * your webhook, but only Graph knows the secret you subscribed with.
 *
 * Graph first checks a new webhook with a `validationToken` query parameter
 * instead of a body; answer that with the token as `text/plain` and status 200.
 * @see https://learn.microsoft.com/graph/change-notifications-delivery-webhooks
 */
export const parseOutlookNotifications = (
  body: unknown,
  { clientState }: { clientState: string }
): OutlookNotification[] =>
  ((body as GraphNotificationBody | null)?.value ?? []).flatMap((notification) => {
    if (notification.clientState !== clientState) {
      return []
    }
    const { subscriptionId, changeType, resource, resourceData } = notification
    const emailId =
      typeof resourceData?.id === 'string'
        ? resourceData.id
        : typeof resource === 'string'
          ? (/\/messages\/([^/]+)$/i.exec(resource)?.[1] ?? null)
          : null
    if (typeof subscriptionId !== 'string' || typeof changeType !== 'string' || !emailId) {
      return []
    }
    return [{ subscriptionId, changeType, emailId }]
  })
