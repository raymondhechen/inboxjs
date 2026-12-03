export { InboxError, isInboxError, type InboxErrorCode } from './errors'
export type * from './types'
export type { InboxAuth, RefreshedTokens } from './internal/oauth'
export type { InboxRequest } from './internal/transport'

export { gmail, GmailInbox, GmailApi, type GmailInit } from './gmail/inbox'
export { parseGmailPushNotification, type GmailPushNotification } from './gmail/push'
export type * from './gmail/api'

export { outlook, OutlookInbox, OutlookApi, type OutlookInit } from './outlook/inbox'
export { parseOutlookNotifications, type OutlookNotification } from './outlook/notifications'
export type * from './outlook/api'
