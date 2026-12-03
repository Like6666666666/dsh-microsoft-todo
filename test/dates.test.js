import test from 'node:test'
import assert from 'node:assert/strict'
import {
  addLocalDays,
  formatDateTime,
  fromGraphDateTime,
  humanDateTime,
  isScheduleDue,
  isValidTimeZone,
  localDateKey,
  nextRunAt,
  normalizeTimeZone,
  parseDateTimeInput,
  parseTimeOfDay,
  startOfLocalDay,
  toGraphDateTime,
  zonedToEpoch
} from '../lib/dates.js'

const TZ = 'Asia/Shanghai'

test('normalizeTimeZone 接受 IANA、Windows 名并回退', () => {
  assert.equal(normalizeTimeZone('Asia/Shanghai'), 'Asia/Shanghai')
  assert.equal(normalizeTimeZone('China Standard Time'), 'Asia/Shanghai')
  assert.equal(normalizeTimeZone('Not/AZone', 'UTC'), 'UTC')
  assert.equal(isValidTimeZone('Asia/Shanghai'), true)
  assert.equal(isValidTimeZone('Not/AZone'), false)
})

test('parseDateTimeInput 解析日期、无时区本地时间、带偏移的 ISO', () => {
  const allDay = parseDateTimeInput('2026-12-01', TZ)
  assert.equal(allDay.dateTime, '2026-12-01T00:00:00')
  assert.equal(allDay.allDay, true)

  const local = parseDateTimeInput('2026-12-01 18:30', TZ)
  assert.equal(local.dateTime, '2026-12-01T18:30:00')
  assert.equal(formatDateTime(local.epoch, TZ), '2026-12-01 18:30')

  const iso = parseDateTimeInput('2026-12-01T10:00:00Z', TZ)
  assert.equal(iso.dateTime, '2026-12-01T18:00:00')

  const chinese = parseDateTimeInput('2026年12月1日 09:05', TZ)
  assert.equal(chinese.dateTime, '2026-12-01T09:05:00')

  assert.equal(parseDateTimeInput('', TZ), null)
  assert.equal(parseDateTimeInput('不是日期', TZ), null)
})

test('zonedToEpoch / startOfLocalDay / addLocalDays 在时区内自洽', () => {
  const epoch = zonedToEpoch({ year: 2026, month: 12, day: 1, hour: 18, minute: 0, second: 0 }, TZ)
  assert.equal(formatDateTime(epoch, TZ), '2026-12-01 18:00')
  assert.equal(localDateKey(epoch, TZ), '2026-12-01')
  const start = startOfLocalDay(epoch, TZ)
  assert.equal(formatDateTime(start, TZ), '2026-12-01 00:00')
  assert.equal(formatDateTime(addLocalDays(start, 1, TZ), TZ), '2026-12-02 00:00')
})

test('Graph dateTimeTimeZone 往返（IANA 与 Windows 时区）', () => {
  const epoch = zonedToEpoch({ year: 2026, month: 12, day: 1, hour: 9, minute: 0, second: 0 }, TZ)
  const graph = toGraphDateTime(epoch, TZ)
  assert.equal(graph.dateTime, '2026-12-01T09:00:00')
  assert.equal(graph.timeZone, TZ)

  const back = fromGraphDateTime(graph, TZ)
  assert.equal(formatDateTime(back, TZ), '2026-12-01 09:00')

  const windows = fromGraphDateTime({ dateTime: '2026-12-01T09:00:00', timeZone: 'China Standard Time' }, TZ)
  assert.equal(windows, epoch)

  const utc = fromGraphDateTime({ dateTime: '2026-12-01T01:00:00Z', timeZone: 'UTC' }, TZ)
  assert.equal(utc, epoch)
})

test('humanDateTime 给出今天/明天/周X/年份', () => {
  const now = zonedToEpoch({ year: 2026, month: 12, day: 1, hour: 8, minute: 0, second: 0 }, TZ)
  const today = zonedToEpoch({ year: 2026, month: 12, day: 1, hour: 18, minute: 0, second: 0 }, TZ)
  const tomorrow = zonedToEpoch({ year: 2026, month: 12, day: 2, hour: 18, minute: 0, second: 0 }, TZ)
  const later = zonedToEpoch({ year: 2026, month: 12, day: 5, hour: 0, minute: 0, second: 0 }, TZ)
  const nextYear = zonedToEpoch({ year: 2027, month: 1, day: 2, hour: 0, minute: 0, second: 0 }, TZ)
  assert.equal(humanDateTime(today, TZ, now), '今天 18:00')
  assert.equal(humanDateTime(tomorrow, TZ, now), '明天 18:00')
  assert.equal(humanDateTime(later, TZ, now), '周六')
  assert.equal(humanDateTime(nextYear, TZ, now), '2027年1月2日')
})

test('isScheduleDue 支持每日/每周/固定间隔与去重', () => {
  const now = zonedToEpoch({ year: 2026, month: 12, day: 1, hour: 9, minute: 1, second: 0 }, TZ)
  const daily = { type: 'daily', time: '09:00' }
  assert.deepEqual(isScheduleDue(daily, { now, timeZone: TZ }), { due: true, key: '2026-12-01' })
  assert.deepEqual(isScheduleDue(daily, { now, timeZone: TZ, lastRunKey: '2026-12-01' }), { due: false, key: '2026-12-01' })
  assert.equal(isScheduleDue(daily, { now: now - 2 * 3600000, timeZone: TZ }).due, false)
  // 错过 10 分钟补跑窗口
  assert.equal(isScheduleDue(daily, { now: now + 20 * 60000, timeZone: TZ }).due, false)

  const weekly = { type: 'weekly', time: '09:00', weekdays: [1] }
  // 2026-12-01 是周二
  assert.equal(isScheduleDue(weekly, { now, timeZone: TZ }).due, false)
  const monday = zonedToEpoch({ year: 2026, month: 11, day: 30, hour: 9, minute: 1, second: 0 }, TZ)
  assert.equal(isScheduleDue(weekly, { now: monday, timeZone: TZ }).due, true)

  const interval = { type: 'interval', everyMinutes: 30 }
  assert.equal(isScheduleDue(interval, { now, timeZone: TZ }).due, true)
  assert.equal(isScheduleDue(interval, { now, timeZone: TZ, lastRunAt: now - 10 * 60000 }).due, false)
  assert.equal(isScheduleDue(interval, { now, timeZone: TZ, lastRunAt: now - 31 * 60000 }).due, true)
})

test('nextRunAt 计算下一次每日/每周/间隔时间', () => {
  const now = zonedToEpoch({ year: 2026, month: 12, day: 1, hour: 10, minute: 0, second: 0 }, TZ)
  const next = nextRunAt({ type: 'daily', time: '09:00' }, { now, timeZone: TZ })
  assert.equal(formatDateTime(next, TZ), '2026-12-02 09:00')
  const weekly = nextRunAt({ type: 'weekly', time: '09:00', weekdays: [1] }, { now, timeZone: TZ })
  assert.equal(formatDateTime(weekly, TZ), '2026-12-07 09:00')
  const interval = nextRunAt({ type: 'interval', everyMinutes: 60 }, { now, lastRunAt: now - 10 * 60000, timeZone: TZ })
  assert.equal(interval, now + 50 * 60000)
  assert.equal(nextRunAt({ type: 'daily', time: '25:00' }, { now, timeZone: TZ }), null)
})

test('parseTimeOfDay 校验格式', () => {
  assert.deepEqual(parseTimeOfDay('09:05'), { hour: 9, minute: 5, second: 0 })
  assert.equal(parseTimeOfDay('24:00'), null)
  assert.equal(parseTimeOfDay('9'), null)
})
