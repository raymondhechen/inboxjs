/**
 * Microsoft Graph's own mail shapes, for `inbox.outlook.request` and anyone
 * who needs a field the parsed `Email` leaves out.
 * @see https://learn.microsoft.com/graph/api/resources/message
 */

export interface GraphEmailAddress {
  name?: string
  address?: string
}

export interface GraphRecipient {
  emailAddress?: GraphEmailAddress
}

export interface GraphItemBody {
  contentType?: 'html' | 'text'
  content?: string
}

export interface GraphAttachment {
  '@odata.type'?: string
  id: string
  name?: string | null
  contentType?: string | null
  size?: number
  isInline?: boolean
  contentId?: string | null
  /** Standard base64, on file attachments fetched one at a time. */
  contentBytes?: string
}

export interface GraphMessage {
  id: string
  conversationId?: string
  internetMessageId?: string | null
  subject?: string | null
  bodyPreview?: string
  body?: GraphItemBody
  from?: GraphRecipient | null
  sender?: GraphRecipient | null
  toRecipients?: GraphRecipient[]
  ccRecipients?: GraphRecipient[]
  bccRecipients?: GraphRecipient[]
  replyTo?: GraphRecipient[]
  receivedDateTime?: string
  sentDateTime?: string | null
  isRead?: boolean
  isDraft?: boolean
  categories?: string[]
  hasAttachments?: boolean
  internetMessageHeaders?: { name: string; value: string }[] | null
  attachments?: GraphAttachment[]
  parentFolderId?: string
  importance?: 'low' | 'normal' | 'high'
  flag?: { flagStatus?: 'notFlagged' | 'complete' | 'flagged' }
}

export interface GraphCollection<T> {
  value: T[]
  '@odata.nextLink'?: string
  '@odata.deltaLink'?: string
}

export interface GraphMailFolder {
  id: string
  displayName: string
  parentFolderId?: string
  childFolderCount?: number
  unreadItemCount?: number
  totalItemCount?: number
}

export interface GraphSubscription {
  id: string
  resource: string
  changeType: string
  notificationUrl: string
  expirationDateTime: string
  clientState?: string | null
}
