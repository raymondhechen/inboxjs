import { describe, expect, test } from 'vitest'
import { decodeEncodedWords, encodeHeaderValue, getCharset } from './headers'

describe('decodeEncodedWords', () => {
  test('decodes B and Q words and drops the space between adjacent words', () => {
    expect(decodeEncodedWords('=?UTF-8?B?Q2Fmw6k=?= =?UTF-8?Q?_ouvert?=')).toBe('Café ouvert')
  })

  test('joins a character split across two words before decoding', () => {
    // "é" is C3 A9; each byte sits in its own word.
    expect(decodeEncodedWords('=?UTF-8?Q?caf=C3?= =?UTF-8?Q?=A9?=')).toBe('café')
  })

  test('decodes legacy charsets and keeps surrounding text', () => {
    expect(decodeEncodedWords('Re: =?ISO-8859-1?Q?Caf=E9?= today')).toBe('Re: Café today')
  })

  test('leaves plain and malformed values alone', () => {
    expect(decodeEncodedWords('Plain subject')).toBe('Plain subject')
    expect(decodeEncodedWords('=?UTF-8?B?!!!?=')).toBe('=?UTF-8?B?!!!?=')
  })
})

describe('encodeHeaderValue', () => {
  test('passes ASCII through', () => {
    expect(encodeHeaderValue('Lunch on Friday?')).toBe('Lunch on Friday?')
  })

  test('round-trips long non-ASCII text through folded words of at most 75 characters', () => {
    const subject = 'Réunion: 会議の議題と資料について確認お願いします 🎉🎉🎉 and more text here'
    const encoded = encodeHeaderValue(subject)
    for (const word of encoded.split('\r\n ')) {
      expect(word.length).toBeLessThanOrEqual(75)
    }
    expect(decodeEncodedWords(encoded.replace(/\r\n /g, ' '))).toBe(subject)
  })
})

describe('getCharset', () => {
  test('reads quoted and bare charsets', () => {
    expect(getCharset('text/plain; charset="ISO-8859-1"')).toBe('ISO-8859-1')
    expect(getCharset('text/html; charset=utf-8; format=flowed')).toBe('utf-8')
    expect(getCharset('text/plain')).toBeNull()
  })
})
