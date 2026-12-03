import { describe, expect, test } from 'vitest'
import { formatAddress, parseAddressList, toAddresses } from './address'

describe('parseAddressList', () => {
  test('keeps commas inside quoted names', () => {
    expect(parseAddressList('"Doe, Jane" <jane@x.com>, bob@y.com')).toEqual([
      { name: 'Doe, Jane', email: 'jane@x.com' },
      { name: null, email: 'bob@y.com' }
    ])
  })

  test('reads unquoted names, escaped quotes and comment names', () => {
    expect(
      parseAddressList('Ann Lee <ann@x.com>, "Say \\"Hi\\"" <hi@x.com>, carl@x.com (Carl)')
    ).toEqual([
      { name: 'Ann Lee', email: 'ann@x.com' },
      { name: 'Say "Hi"', email: 'hi@x.com' },
      { name: 'Carl', email: 'carl@x.com' }
    ])
  })

  test('expands groups and drops empty ones', () => {
    expect(parseAddressList('Team: a@x.com, B <b@x.com>;, c@x.com')).toEqual([
      { name: null, email: 'a@x.com' },
      { name: 'B', email: 'b@x.com' },
      { name: null, email: 'c@x.com' }
    ])
    expect(parseAddressList('undisclosed-recipients:;')).toEqual([])
  })

  test('decodes encoded-word names', () => {
    expect(parseAddressList('=?UTF-8?B?Sm9zw6k=?= <jose@x.com>')).toEqual([
      { name: 'José', email: 'jose@x.com' }
    ])
  })

  test('gives an empty list for missing headers', () => {
    expect(parseAddressList(undefined)).toEqual([])
    expect(parseAddressList('')).toEqual([])
  })
})

describe('formatAddress', () => {
  test('quotes names with specials and encodes non-ASCII names', () => {
    expect(formatAddress({ name: 'Ann Lee', email: 'ann@x.com' })).toBe('Ann Lee <ann@x.com>')
    expect(formatAddress({ name: 'Doe, Jane', email: 'jane@x.com' })).toBe(
      '"Doe, Jane" <jane@x.com>'
    )
    expect(formatAddress({ name: 'José', email: 'jose@x.com' })).toBe(
      '=?UTF-8?B?Sm9zw6k=?= <jose@x.com>'
    )
  })

  test('refuses addresses and names that would break the header', () => {
    expect(() => formatAddress({ name: null, email: 'not an address' })).toThrow(
      expect.objectContaining({ code: 'invalid_request' })
    )
    expect(() => formatAddress({ name: 'A\r\nBcc: x@y.com', email: 'a@x.com' })).toThrow(
      expect.objectContaining({ code: 'invalid_request' })
    )
  })
})

describe('toAddresses', () => {
  test('accepts strings, objects, lists and header-style strings', () => {
    expect(
      toAddresses(['Ann <ann@x.com>, bob@y.com', { name: null, email: 'c@z.com' }])
    ).toEqual([
      { name: 'Ann', email: 'ann@x.com' },
      { name: null, email: 'bob@y.com' },
      { name: null, email: 'c@z.com' }
    ])
    expect(toAddresses(undefined)).toEqual([])
  })

  test('refuses a string with no address in it', () => {
    expect(() => toAddresses('nobody')).toThrow(expect.objectContaining({ code: 'invalid_request' }))
  })
})
