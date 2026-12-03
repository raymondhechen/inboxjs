import { InboxError } from '../errors'
import type { EmailHeader } from '../types'
import { base64ToBytes, bytesToBase64, decodeCharset, utf8ToBytes } from '../internal/bytes'

/** Case-insensitive: providers and senders spell header names differently. */
export const findHeader = (
  headers: readonly EmailHeader[] | undefined,
  name: string
) => {
  const lowerName = name.toLowerCase()
  return headers?.find((header) => header.name.toLowerCase() === lowerName)
    ?.value
}

const ENCODED_WORD = /=\?([^?\s]+)\?([BbQq])\?([^?\s]*)\?=/g

const decodeQuotedPrintableWord = (text: string) => {
  const bytes: number[] = []
  for (let index = 0; index < text.length; index++) {
    const char = text[index]
    if (char === '_') {
      bytes.push(0x20)
    } else if (char === '=' && /^[0-9A-Fa-f]{2}$/.test(text.slice(index + 1, index + 3))) {
      bytes.push(Number.parseInt(text.slice(index + 1, index + 3), 16))
      index += 2
    } else {
      bytes.push(text.charCodeAt(index) & 0xff)
    }
  }
  return Uint8Array.from(bytes)
}

const decodeWordBytes = (encoding: string, text: string) => {
  try {
    return encoding.toUpperCase() === 'B'
      ? base64ToBytes(text)
      : decodeQuotedPrintableWord(text)
  } catch {
    return null
  }
}

/**
 * Decodes RFC 2047 encoded words (`=?UTF-8?B?...?=`) in a header value.
 *
 * Adjacent words in one charset are joined as bytes before decoding, because a
 * sender may split one multi-byte character across two words. The whitespace
 * between adjacent encoded words is not part of the text (RFC 2047 §6.2).
 * Values without encoded words come back unchanged.
 */
export const decodeEncodedWords = (value: string) => {
  if (!value.includes('=?')) {
    return value
  }

  let result = ''
  let lastIndex = 0
  // Cast, not annotated: assigned inside `flush`, which TypeScript's narrowing cannot see.
  let pending = null as { charset: string; bytes: number[] } | null
  const flush = () => {
    if (pending) {
      result += decodeCharset(Uint8Array.from(pending.bytes), pending.charset)
      pending = null
    }
  }

  for (const match of value.matchAll(ENCODED_WORD)) {
    const [word, rawCharset = '', encoding = '', text = ''] = match
    const between = value.slice(lastIndex, match.index)
    const bytes = decodeWordBytes(encoding, text)
    lastIndex = match.index + word.length

    if (bytes === null) {
      flush()
      result += between + word
      continue
    }

    // A language tag may follow the charset: `UTF-8*en`.
    const charset = rawCharset.split('*')[0]?.toLowerCase() ?? 'utf-8'
    const onlySpaceBetween = pending !== null && /^\s*$/.test(between)
    if (onlySpaceBetween && pending?.charset === charset) {
      pending.bytes.push(...bytes)
      continue
    }
    flush()
    if (!onlySpaceBetween) {
      result += between
    }
    pending = { charset, bytes: [...bytes] }
  }
  flush()
  return result + value.slice(lastIndex)
}

/** The `charset` parameter of a `Content-Type` value, or null. */
export const getCharset = (contentType: string | undefined) =>
  contentType ? (/charset\s*=\s*"?([^";\s]+)"?/i.exec(contentType)?.[1] ?? null) : null

/** The disposition type (`attachment`, `inline`) of a `Content-Disposition` value, or null. */
export const getDispositionType = (disposition: string | undefined) =>
  disposition?.split(';')[0]?.trim().toLowerCase() || null

const PRINTABLE_ASCII = /^[\x20-\x7e]*$/

// An encoded word may be 75 characters long. 45 bytes become 60 base64
// characters, which leaves room for `=?UTF-8?B?` and `?=`.
const ENCODED_WORD_MAX_BYTES = 45

/**
 * Refuses a header value that would start a new header line. A CR or LF in a
 * subject, name or file name lets the caller's input write its own headers,
 * such as an extra `Bcc`.
 */
export const assertSingleLine = (label: string, value: string) => {
  if (/[\r\n]/.test(value)) {
    throw new InboxError(
      'invalid_request',
      `${label} must not contain line breaks`
    )
  }
}

/**
 * A header value safe to send: printable ASCII as is, anything else as
 * UTF-8 encoded words, folded onto continuation lines.
 */
export const encodeHeaderValue = (value: string) => {
  if (PRINTABLE_ASCII.test(value)) {
    return value
  }
  const words: string[] = []
  let chunk: number[] = []
  const closeWord = () => {
    words.push(`=?UTF-8?B?${bytesToBase64(Uint8Array.from(chunk))}?=`)
    chunk = []
  }
  // Split between characters, never inside one, so each word decodes alone.
  for (const char of value) {
    const bytes = utf8ToBytes(char)
    if (chunk.length + bytes.length > ENCODED_WORD_MAX_BYTES) {
      closeWord()
    }
    chunk.push(...bytes)
  }
  if (chunk.length > 0) {
    closeWord()
  }
  return words.join('\r\n ')
}
