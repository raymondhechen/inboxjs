import { describe, expect, test } from 'vitest'
import { bytesToBase64Url } from '../internal/bytes'
import { b64 } from '../test/helpers'
import type { GmailMessage, GmailMessagePart } from './api'
import { parseGmailMessage, parseGmailSummary } from './parse'

const message = (payload: GmailMessagePart, extra: Partial<GmailMessage> = {}): GmailMessage => ({
  id: 'm1',
  threadId: 't1',
  internalDate: '1764000000000',
  labelIds: ['INBOX', 'UNREAD'],
  snippet: 'It&#39;s here &amp; ready',
  payload,
  ...extra
})

const textPart = (mimeType: 'text/plain' | 'text/html', text: string, headers = []): GmailMessagePart => ({
  mimeType,
  filename: '',
  headers,
  body: { size: text.length, data: b64(text) }
})

describe('parseGmailMessage', () => {
  test('reads a plain-and-HTML email once, not twice', () => {
    const email = parseGmailMessage(
      message({
        mimeType: 'multipart/alternative',
        parts: [textPart('text/plain', 'Your order shipped.'), textPart('text/html', '<p>Your order shipped.</p>')]
      })
    )
    expect(email.text).toBe('Your order shipped.')
    expect(email.html).toBe('<p>Your order shipped.</p>')
  })

  test('converts an HTML-only body, keeping links only when asked', () => {
    const payload = textPart('text/html', '<h1>Hi</h1><p>Confirm <a href="https://x.com/c">here</a></p>')
    expect(parseGmailMessage(message(payload)).text).toBe('Hi\n\nConfirm here')
    expect(parseGmailMessage(message(payload), { includeLinkUrls: true }).text).toBe(
      'Hi\n\nConfirm here [https://x.com/c]'
    )
  })

  test("decodes the body in the part's own charset", () => {
    // "café" in ISO-8859-1: é is the single byte E9.
    const latin1 = bytesToBase64Url(new Uint8Array([0x63, 0x61, 0x66, 0xe9]))
    const email = parseGmailMessage(
      message({
        mimeType: 'text/plain',
        headers: [{ name: 'Content-Type', value: 'text/plain; charset="ISO-8859-1"' }],
        body: { size: 4, data: latin1 }
      })
    )
    expect(email.text).toBe('café')
  })

  test('walks nested parts for the body, inline images and attachments', () => {
    const email = parseGmailMessage(
      message({
        mimeType: 'multipart/mixed',
        parts: [
          {
            mimeType: 'multipart/related',
            parts: [
              {
                mimeType: 'multipart/alternative',
                parts: [textPart('text/plain', 'See the chart'), textPart('text/html', '<img src="cid:chart">')]
              },
              {
                partId: '0.1',
                mimeType: 'image/png',
                filename: 'chart.png',
                headers: [
                  { name: 'Content-ID', value: '<chart>' },
                  { name: 'Content-Disposition', value: 'inline; filename="chart.png"' }
                ],
                body: { attachmentId: 'att-chart', size: 2048 }
              }
            ]
          },
          {
            partId: '1',
            mimeType: 'text/plain',
            filename: 'notes.txt',
            headers: [{ name: 'Content-Disposition', value: 'attachment; filename="notes.txt"' }],
            body: { size: 5, data: b64('notes') }
          }
        ]
      })
    )
    expect(email.text).toBe('See the chart')
    expect(email.attachments).toEqual([
      {
        emailId: 'm1',
        id: '0.1',
        filename: 'chart.png',
        mimeType: 'image/png',
        size: 2048,
        contentId: 'chart',
        isInline: true
      },
      {
        emailId: 'm1',
        id: '1',
        filename: 'notes.txt',
        mimeType: 'text/plain',
        size: 5,
        contentId: null,
        isInline: false
      }
    ])
  })
})

describe('parseGmailSummary', () => {
  test('parses addresses, dates, flags and the snippet', () => {
    const summary = parseGmailSummary(
      message({
        mimeType: 'text/plain',
        headers: [
          { name: 'From', value: '"Doe, Jane" <jane@x.com>' },
          { name: 'to', value: 'me@x.com, Bob <bob@x.com>' },
          { name: 'Subject', value: '=?UTF-8?Q?Caf=C3=A9?= plans ' },
          { name: 'Date', value: 'Mon, 24 Nov 2026 10:00:00 +0000' },
          { name: 'Message-ID', value: '<abc@x.com>' }
        ]
      })
    )
    expect(summary).toMatchObject({
      from: { name: 'Doe, Jane', email: 'jane@x.com' },
      to: [
        { name: null, email: 'me@x.com' },
        { name: 'Bob', email: 'bob@x.com' }
      ],
      subject: 'Café plans',
      internetMessageId: '<abc@x.com>',
      receivedAt: new Date(1764000000000),
      sentAt: new Date('2026-11-24T10:00:00Z'),
      snippet: "It's here & ready",
      isUnread: true
    })
  })

  test('falls back to the Date header when Gmail sent no receipt time', () => {
    const summary = parseGmailSummary(
      message(
        { mimeType: 'text/plain', headers: [{ name: 'Date', value: 'Mon, 24 Nov 2026 10:00:00 +0000' }] },
        { internalDate: undefined }
      )
    )
    expect(summary.receivedAt).toEqual(new Date('2026-11-24T10:00:00Z'))
  })
})
