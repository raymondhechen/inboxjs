import { expect, test } from 'vitest'
import { buildOutlookSearch } from './query'

test('structured options without text become one exact $filter', () => {
  expect(
    buildOutlookSearch({
      unread: true,
      hasAttachment: true,
      after: new Date('2026-11-01T09:30:00.250Z'),
      before: new Date('2026-11-08T00:00:00Z'),
      label: "Kid's school",
      in: 'inbox'
    })
  ).toEqual({
    path: 'me/mailFolders/inbox/messages',
    query: {
      $filter:
        "isRead eq false and hasAttachments eq true and receivedDateTime ge 2026-11-01T09:30:00Z and receivedDateTime lt 2026-11-08T00:00:00Z and categories/any(c:c eq 'Kid''s school')"
    }
  })
})

test('any text term moves every constraint into one KQL $search', () => {
  expect(
    buildOutlookSearch({
      query: 'invoice',
      from: 'Amazon Orders',
      unread: true,
      after: new Date('2026-11-01T09:30:00Z'),
      before: new Date('2026-11-08T00:00:00Z'),
      in: 'important'
    })
  ).toEqual({
    path: 'me/messages',
    query: {
      $search:
        '"invoice AND from:\\"Amazon Orders\\" AND isRead:false AND received>=2026-11-01 AND received<2026-11-08 AND importance:high"'
    }
  })
})

test('a before time after midnight keeps that day in a KQL search', () => {
  expect(buildOutlookSearch({ subject: 'x', before: new Date('2026-11-08T15:00:00Z') }).query).toEqual({
    $search: '"subject:\\"x\\" AND received<=2026-11-08"'
  })
})

test('flagged mail cannot be text-searched', () => {
  expect(() => buildOutlookSearch({ query: 'x', in: 'starred' })).toThrow(
    expect.objectContaining({ code: 'invalid_request' })
  )
  expect(buildOutlookSearch({ in: 'starred' }).query).toEqual({ $filter: "flag/flagStatus eq 'flagged'" })
})

test('an empty search lists all mail', () => {
  expect(buildOutlookSearch({})).toEqual({ path: 'me/messages', query: {} })
})
