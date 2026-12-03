import { describe, expect, test } from 'vitest'
import { parseGmailMessage } from '../gmail/parse'
import { decodeEntityBody, entityHeader, parseMime, toGmailPart } from '../test/helpers'
import { buildMimeMessage, type MimeMessageInput } from './compose'
import { decodeEncodedWords } from './headers'

const baseInput: MimeMessageInput = {
  from: null,
  to: [{ name: 'Ann', email: 'ann@example.com' }],
  cc: [],
  bcc: [],
  replyTo: [],
  subject: 'Hello',
  text: 'Hi Ann',
  html: null,
  attachments: [],
  inReplyTo: null,
  references: [],
  headers: {}
}

const roundTrip = (input: MimeMessageInput) =>
  parseGmailMessage({ id: 'm1', threadId: 't1', payload: toGmailPart(parseMime(buildMimeMessage(input))) })

describe('buildMimeMessage', () => {
  test('a text email is one base64 text part, with no From for Gmail to fill in', () => {
    const mime = buildMimeMessage(baseInput)
    const entity = parseMime(mime)
    expect(entityHeader(entity, 'To')).toBe('Ann <ann@example.com>')
    expect(entityHeader(entity, 'From')).toBeUndefined()
    expect(entityHeader(entity, 'MIME-Version')).toBe('1.0')
    expect(entityHeader(entity, 'Content-Type')).toBe('text/plain; charset=utf-8')
    expect(new TextDecoder().decode(decodeEntityBody(entity))).toBe('Hi Ann')
    // Every byte is ASCII, so the string length is the byte size Gmail checks.
    expect([...mime].every((char) => char.charCodeAt(0) < 0x80)).toBe(true)
  })

  test('text and HTML become one alternative, and the parser reads the body once', () => {
    const email = roundTrip({ ...baseInput, text: 'Your order shipped.', html: '<p>Your order shipped.</p>' })
    expect(email.text).toBe('Your order shipped.')
    expect(email.html).toBe('<p>Your order shipped.</p>')
  })

  test('an HTML-only email gets a plain-text version with its links', () => {
    const entity = parseMime(
      buildMimeMessage({ ...baseInput, text: null, html: '<p>Reset <a href="https://x.com/r">here</a></p>' })
    )
    expect(entityHeader(entity, 'Content-Type')).toMatch(/^multipart\/alternative/)
    const [plain] = entity.parts
    expect(new TextDecoder().decode(decodeEntityBody(plain!))).toBe('Reset here [https://x.com/r]')
  })

  test('attachments and inline images round-trip with their names and bytes', () => {
    const pdf = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x00, 0xff])
    const email = roundTrip({
      ...baseInput,
      html: '<img src="cid:logo">',
      attachments: [
        { filename: 'résumé.pdf', content: pdf },
        { filename: 'logo.png', content: new Uint8Array([1, 2, 3]), contentId: 'logo' }
      ]
    })
    expect(email.attachments).toEqual([
      expect.objectContaining({ filename: 'logo.png', mimeType: 'image/png', isInline: true, contentId: 'logo' }),
      expect.objectContaining({ filename: 'résumé.pdf', mimeType: 'application/pdf', isInline: false, size: 6 })
    ])
  })

  test('non-ASCII subjects and names are encoded and decode back', () => {
    const subject = 'Réunion 会議 🎉'
    const entity = parseMime(
      buildMimeMessage({ ...baseInput, subject, to: [{ name: 'José', email: 'jose@example.com' }] })
    )
    expect(decodeEncodedWords(entityHeader(entity, 'Subject')!)).toBe(subject)
    expect(entityHeader(entity, 'To')).toBe('=?UTF-8?B?Sm9zw6k=?= <jose@example.com>')
  })

  test('threading headers and Bcc are written', () => {
    const entity = parseMime(
      buildMimeMessage({
        ...baseInput,
        bcc: [{ name: null, email: 'boss@example.com' }],
        inReplyTo: '<b@x>',
        references: ['<a@x>', '<b@x>']
      })
    )
    expect(entityHeader(entity, 'Bcc')).toBe('boss@example.com')
    expect(entityHeader(entity, 'In-Reply-To')).toBe('<b@x>')
    expect(entityHeader(entity, 'References')).toBe('<a@x> <b@x>')
  })

  test('base64 lines stay within 76 characters', () => {
    const mime = buildMimeMessage({
      ...baseInput,
      attachments: [{ filename: 'big.bin', content: new Uint8Array(10_000).fill(7) }]
    })
    for (const line of mime.split('\r\n')) {
      expect(line.length).toBeLessThanOrEqual(998)
    }
    const attachment = parseMime(mime).parts[1]!
    for (const line of attachment.body.split('\r\n')) {
      expect(line.length).toBeLessThanOrEqual(76)
    }
  })

  test('refuses header injection through the subject, custom headers and file names', () => {
    const injected = 'Hi\r\nBcc: spy@example.com'
    expect(() => buildMimeMessage({ ...baseInput, subject: injected })).toThrow(
      expect.objectContaining({ code: 'invalid_request' })
    )
    expect(() => buildMimeMessage({ ...baseInput, headers: { 'X-Note': injected } })).toThrow(
      expect.objectContaining({ code: 'invalid_request' })
    )
    expect(() => buildMimeMessage({ ...baseInput, attachments: [{ filename: injected, content: 'x' }] })).toThrow(
      expect.objectContaining({ code: 'invalid_request' })
    )
  })
})
