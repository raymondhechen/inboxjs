/**
 * The Gmail REST API's own shapes, for `inbox.gmail.request` and anyone who
 * needs a field the parsed `Email` leaves out.
 * @see https://developers.google.com/workspace/gmail/api/reference/rest
 */

export interface GmailMessagePartHeader {
  name: string
  value: string
}

export interface GmailMessagePartBody {
  attachmentId?: string
  size?: number
  /** URL-safe base64 of the part's bytes, when they are inline. */
  data?: string
}

export interface GmailMessagePart {
  partId?: string
  mimeType?: string
  filename?: string
  headers?: GmailMessagePartHeader[]
  body?: GmailMessagePartBody
  parts?: GmailMessagePart[]
}

export interface GmailMessage {
  id: string
  threadId: string
  labelIds?: string[]
  snippet?: string
  historyId?: string
  /** Milliseconds since the epoch, as a string. */
  internalDate?: string
  payload?: GmailMessagePart
  sizeEstimate?: number
  raw?: string
}

export interface GmailThread {
  id: string
  historyId?: string
  messages?: GmailMessage[]
}

export interface GmailDraft {
  id: string
  message?: GmailMessage
}

export interface GmailLabel {
  id: string
  name: string
  type?: 'system' | 'user'
  messagesTotal?: number
  messagesUnread?: number
}

export interface GmailProfile {
  emailAddress: string
  messagesTotal: number
  threadsTotal: number
  historyId: string
}

export interface GmailHistoryRecord {
  id: string
  messagesAdded?: { message: GmailMessage }[]
  messagesDeleted?: { message: GmailMessage }[]
}

export interface GmailHistoryList {
  history?: GmailHistoryRecord[]
  nextPageToken?: string
  historyId?: string
}

export interface GmailMessageList {
  messages?: { id: string; threadId: string }[]
  nextPageToken?: string
  resultSizeEstimate?: number
}

export interface GmailDraftList {
  drafts?: { id: string; message?: { id: string; threadId: string } }[]
  nextPageToken?: string
}

export interface GmailWatchResponse {
  historyId: string
  /** Milliseconds since the epoch, as a string. */
  expiration: string
}
