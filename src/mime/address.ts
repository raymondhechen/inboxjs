import { InboxError } from '../errors'
import type { EmailAddress, Recipients } from '../types'
import { assertSingleLine, decodeEncodedWords, encodeHeaderValue } from './headers'

/**
 * Splits an address header at its top-level commas and group markers, leaving
 * commas inside quotes (`"Doe, Jane" <j@x.com>`), angle brackets and comments
 * alone. Groups (`Team: a@x.com, b@x.com;`) contribute their members.
 */
const splitAddressList = (value: string) => {
  const segments: string[] = []
  let current = ''
  let inQuotes = false
  let angleDepth = 0
  let commentDepth = 0

  for (let index = 0; index < value.length; index++) {
    const char = value[index] as string
    if (inQuotes) {
      current += char
      if (char === '\\' && index + 1 < value.length) {
        current += value[++index]
      } else if (char === '"') {
        inQuotes = false
      }
      continue
    }
    if (commentDepth > 0) {
      current += char
      if (char === '(') {
        commentDepth++
      } else if (char === ')') {
        commentDepth--
      }
      continue
    }
    switch (char) {
      case '"':
        inQuotes = true
        current += char
        break
      case '(':
        commentDepth++
        current += char
        break
      case '<':
        angleDepth++
        current += char
        break
      case '>':
        angleDepth = Math.max(0, angleDepth - 1)
        current += char
        break
      case ':':
        if (angleDepth === 0) {
          // The text so far was a group's display name, not an address.
          current = ''
        } else {
          current += char
        }
        break
      case ',':
      case ';':
        if (angleDepth === 0) {
          segments.push(current)
          current = ''
        } else {
          current += char
        }
        break
      default:
        current += char
    }
  }
  segments.push(current)
  return segments.map((segment) => segment.trim()).filter(Boolean)
}

const COMMENT = /\(([^()]*)\)/g

const unquote = (value: string) => {
  const trimmed = value.trim()
  if (trimmed.length >= 2 && trimmed.startsWith('"') && trimmed.endsWith('"')) {
    return trimmed.slice(1, -1).replace(/\\(.)/g, '$1')
  }
  return trimmed
}

const parseMailbox = (segment: string): EmailAddress | null => {
  const angleStart = segment.lastIndexOf('<')
  const angleEnd = segment.indexOf('>', angleStart)
  if (angleStart !== -1 && angleEnd !== -1) {
    const email = segment.slice(angleStart + 1, angleEnd).trim()
    const name = decodeEncodedWords(
      unquote(segment.slice(0, angleStart).replace(COMMENT, ''))
    ).trim()
    return email.includes('@') ? { name: name || null, email } : null
  }

  // A bare address, maybe with its name as a comment: `jane@x.com (Jane)`.
  const comment = [...segment.matchAll(COMMENT)][0]?.[1]?.trim()
  const email = segment.replace(COMMENT, '').trim()
  if (!email.includes('@')) {
    return null
  }
  return { name: comment ? decodeEncodedWords(comment) : null, email }
}

/**
 * Parses an address header such as `To` into addresses:
 * `"Doe, Jane" <jane@x.com>, bob@y.com` becomes two entries. Missing or empty
 * headers give an empty list.
 */
export const parseAddressList = (value: string | undefined | null) =>
  value
    ? splitAddressList(value).flatMap((segment) => {
        const mailbox = parseMailbox(segment)
        return mailbox ? [mailbox] : []
      })
    : []

// Deliberately loose: it rejects what would break the header, not every
// address a server might refuse.
const SENDABLE_ADDRESS = /^[^\s<>()",;:@]+@[^\s<>()",;:@]+$/

/** Characters a display name may carry unquoted (RFC 5322 atext and spaces). */
const PLAIN_DISPLAY_NAME = /^[A-Za-z0-9!#$%&'*+\-/=?^_`{|}~ ]+$/

export const formatAddress = ({ name, email }: EmailAddress) => {
  assertSingleLine('An email address', email)
  if (!SENDABLE_ADDRESS.test(email)) {
    throw new InboxError('invalid_request', `"${email}" is not an email address`)
  }
  if (!name) {
    return email
  }
  assertSingleLine('A display name', name)
  if (PLAIN_DISPLAY_NAME.test(name)) {
    return `${name} <${email}>`
  }
  if (/^[\x20-\x7e]*$/.test(name)) {
    return `"${name.replace(/(["\\])/g, '\\$1')}" <${email}>`
  }
  return `${encodeHeaderValue(name)} <${email}>`
}

/** Turns any accepted recipients shape into a list of addresses. */
export const toAddresses = (recipients: Recipients | undefined): EmailAddress[] => {
  if (recipients === undefined) {
    return []
  }
  const items = typeof recipients === 'string' || !Array.isArray(recipients)
    ? [recipients as string | EmailAddress]
    : (recipients as readonly (string | EmailAddress)[])
  return items.flatMap((item) => {
    if (typeof item !== 'string') {
      return [{ name: item.name ?? null, email: item.email.trim() }]
    }
    const parsed = parseAddressList(item)
    if (parsed.length === 0 && item.trim()) {
      throw new InboxError('invalid_request', `"${item}" is not an email address`)
    }
    return parsed
  })
}
