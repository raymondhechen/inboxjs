import { expect, test } from 'vitest'
import { buildGmailQuery } from './query'

test('builds one Gmail search from structured options', () => {
  expect(
    buildGmailQuery({
      from: 'Amazon Orders',
      subject: 'your order',
      after: new Date('2026-11-01T00:00:00Z'),
      before: new Date('2026-11-08T12:30:00Z'),
      unread: true,
      hasAttachment: false,
      label: 'Work/Q1 plans',
      in: 'inbox',
      query: 'invoice OR receipt'
    })
  ).toBe(
    'from:"Amazon Orders" subject:"your order" after:1793491200 before:1794141000 is:unread -has:attachment label:work-q1-plans in:inbox (invoice OR receipt)'
  )
})

test('drops quotes so a value cannot close its own phrase', () => {
  expect(buildGmailQuery({ from: 'a" OR in:anywhere "b' })).toBe('from:"a OR in:anywhere b"')
})

test('an empty search is an empty query', () => {
  expect(buildGmailQuery({})).toBe('')
})
