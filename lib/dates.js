/**
 * 日期/时区工具：插件里所有“本地时间”都按用户配置的 IANA 时区解释。
 * 不依赖 Temporal（DSH 运行时未默认开启），用 Intl.DateTimeFormat 做时区换算。
 * @module dsh-microsoft-todo/dates
 */

const ISO_DATE = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/
const LOCAL_DATE_TIME =
  /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)$/
const CN_DATE_TIME =
  /^(\d{4})年(\d{1,2})月(\d{1,2})日(?:\s*(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
const TIME_OF_DAY = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/

/** ISO 星期（周一=1 … 周日=7）。 */
export const WEEKDAY_LABELS = ['', '周一', '周二', '周三', '周四', '周五', '周六', '周日']

/** Graph 常见 Windows 时区名到 IANA 的映射（Graph 两种写法都可能回传）。 */
const WINDOWS_ZONES = {
  UTC: 'UTC',
  'China Standard Time': 'Asia/Shanghai',
  'Taipei Standard Time': 'Asia/Taipei',
  'Hong Kong Standard Time': 'Asia/Hong_Kong',
  'Singapore Standard Time': 'Asia/Singapore',
  'Tokyo Standard Time': 'Asia/Tokyo',
  'Korea Standard Time': 'Asia/Seoul',
  'India Standard Time': 'Asia/Kolkata',
  'GMT Standard Time': 'Europe/London',
  'W. Europe Standard Time': 'Europe/Berlin',
  'Central Europe Standard Time': 'Europe/Budapest',
  'Romance Standard Time': 'Europe/Paris',
  'Russian Standard Time': 'Europe/Moscow',
  'Eastern Standard Time': 'America/New_York',
  'Central Standard Time': 'America/Chicago',
  'Mountain Standard Time': 'America/Denver',
  'Pacific Standard Time': 'America/Los_Angeles',
  'AUS Eastern Standard Time': 'Australia/Sydney',
  'New Zealand Standard Time': 'Pacific/Auckland'
}

const formatterCache = new Map()

function formatterFor(timeZone) {
  let fmt = formatterCache.get(timeZone)
  if (fmt === undefined) {
    fmt = new Intl.DateTimeFormat('en-CA', {
      timeZone,
      hourCycle: 'h23',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit'
    })
    formatterCache.set(timeZone, fmt)
  }
  return fmt
}

/** 判断一个字符串是否是当前运行时认识的 IANA 时区。 */
export function isValidTimeZone(timeZone) {
  if (typeof timeZone !== 'string' || timeZone.trim() === '') return false
  try {
    new Intl.DateTimeFormat('en-US', { timeZone }).format(0)
    return true
  } catch {
    return false
  }
}

/** 把 Windows 时区名/空值/非法值统一成 IANA。 */
export function normalizeTimeZone(timeZone, fallback = 'Asia/Shanghai') {
  const value = typeof timeZone === 'string' ? timeZone.trim() : ''
  if (value !== '' && isValidTimeZone(value)) return value
  if (value !== '' && WINDOWS_ZONES[value] !== undefined) return WINDOWS_ZONES[value]
  if (isValidTimeZone(fallback)) return fallback
  return 'UTC'
}

/** 把一个时刻拆成指定时区的本地字段。 */
export function localParts(epoch, timeZone) {
  const date = new Date(epoch)
  if (!Number.isFinite(date.getTime())) throw new Error(`invalid epoch: ${String(epoch)}`)
  const parts = formatterFor(normalizeTimeZone(timeZone)).formatToParts(date)
  const out = {}
  for (const part of parts) {
    if (part.type !== 'literal') out[part.type] = part.value
  }
  const year = Number(out.year)
  const month = Number(out.month)
  const day = Number(out.day)
  const hour = Number(out.hour)
  const minute = Number(out.minute)
  const second = Number(out.second)
  const weekday = ((new Date(Date.UTC(year, month - 1, day)).getUTCDay() + 6) % 7) + 1
  return { year, month, day, hour, minute, second, weekday }
}

/** YYYY-MM-DD（按给定时区）。 */
export function localDateKey(epoch, timeZone) {
  const p = localParts(epoch, timeZone)
  return `${p.year}-${String(p.month).padStart(2, '0')}-${String(p.day).padStart(2, '0')}`
}

/** HH:mm（按给定时区）。 */
export function localTimeKey(epoch, timeZone) {
  const p = localParts(epoch, timeZone)
  return `${String(p.hour).padStart(2, '0')}:${String(p.minute).padStart(2, '0')}`
}

/** 某时区某本地日期 00:00:00 对应的毫秒时间戳。 */
export function startOfLocalDay(epoch, timeZone) {
  const p = localParts(epoch, timeZone)
  return zonedToEpoch({ ...p, hour: 0, minute: 0, second: 0 }, timeZone)
}

/** 某时区某本地日期 23:59:59.999 对应的毫秒时间戳。 */
export function endOfLocalDay(epoch, timeZone) {
  return startOfLocalDay(epoch, timeZone) + 24 * 3600 * 1000 - 1
}

/** 在本地日历上加减天数（跨 DST 时仍落在目标日的同一钟点）。 */
export function addLocalDays(epoch, days, timeZone) {
  const p = localParts(epoch, timeZone)
  const base = new Date(Date.UTC(p.year, p.month - 1, p.day + days, p.hour, p.minute, p.second))
  return zonedToEpoch(
    {
      year: base.getUTCFullYear(),
      month: base.getUTCMonth() + 1,
      day: base.getUTCDate(),
      hour: base.getUTCHours(),
      minute: base.getUTCMinutes(),
      second: base.getUTCSeconds()
    },
    timeZone
  )
}

/**
 * 本地墙钟时间 → UTC 时间戳。
 * 先按 UTC 猜测，再用两次偏移修正；DST 跳过的钟点会顺延，属于可接受行为。
 */
export function zonedToEpoch({ year, month, day, hour = 0, minute = 0, second = 0 }, timeZone) {
  const zone = normalizeTimeZone(timeZone)
  const target = Date.UTC(year, month - 1, day, hour, minute, second)
  const guess1 = target - offsetAt(target, zone)
  const guess2 = target - offsetAt(guess1, zone)
  return guess2
}

function offsetAt(epoch, timeZone) {
  const p = localParts(epoch, timeZone)
  const asUtc = Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second)
  return asUtc - Math.floor(epoch / 1000) * 1000
}

function pad(n) {
  return String(n).padStart(2, '0')
}

/** 解析规则里的 HH:mm 或 HH:mm:ss；非法返回 null。 */
export function parseTimeOfDay(value) {
  if (typeof value !== 'string') return null
  const match = TIME_OF_DAY.exec(value.trim())
  if (match === null) return null
  const hour = Number(match[1])
  const minute = Number(match[2])
  const second = match[3] === undefined ? 0 : Number(match[3])
  if (hour > 23 || minute > 59 || second > 59) return null
  return { hour, minute, second }
}

/**
 * 解析用户/模型给出的日期时间。
 * 支持：Date、毫秒时间戳、ISO 8601（带 Z/偏移）、YYYY-MM-DD、YYYY-MM-DD HH:mm、
 * YYYY年M月D日 [HH:mm]。无时区的输入按配置时区解释。
 * @returns {{epoch:number, timeZone:string, dateTime:string, allDay:boolean}|null}
 */
export function parseDateTimeInput(input, timeZone, { endOfDay = false } = {}) {
  if (input === undefined || input === null || input === '') return null
  const zone = normalizeTimeZone(timeZone)
  let epoch
  let allDay = false

  if (input instanceof Date) {
    epoch = input.getTime()
  } else if (typeof input === 'number') {
    epoch = input < 1e12 ? input * 1000 : input
  } else if (typeof input === 'string') {
    const text = input.trim()
    if (text === '') return null
    let match = ISO_DATE.exec(text)
    if (match !== null) {
      allDay = true
      const p = {
        year: Number(match[1]),
        month: Number(match[2]),
        day: Number(match[3]),
        hour: endOfDay ? 23 : 0,
        minute: endOfDay ? 59 : 0,
        second: endOfDay ? 59 : 0
      }
      epoch = zonedToEpoch(p, zone)
    } else {
      match = LOCAL_DATE_TIME.exec(text)
      if (match !== null) {
        epoch = zonedToEpoch(
          {
            year: Number(match[1]),
            month: Number(match[2]),
            day: Number(match[3]),
            hour: Number(match[4]),
            minute: Number(match[5]),
            second: match[6] === undefined ? 0 : Number(match[6])
          },
          zone
        )
      } else {
        match = CN_DATE_TIME.exec(text)
        if (match !== null) {
          if (match[4] === undefined) allDay = true
          epoch = zonedToEpoch(
            {
              year: Number(match[1]),
              month: Number(match[2]),
              day: Number(match[3]),
              hour: match[4] === undefined ? (endOfDay ? 23 : 0) : Number(match[4]),
              minute: match[5] === undefined ? (endOfDay ? 59 : 0) : Number(match[5]),
              second: match[6] === undefined ? 0 : Number(match[6])
            },
            zone
          )
        } else {
          const parsed = Date.parse(text)
          if (!Number.isFinite(parsed)) return null
          epoch = parsed
        }
      }
    }
  } else {
    return null
  }

  if (!Number.isFinite(epoch)) return null
  const p = localParts(epoch, zone)
  return {
    epoch,
    timeZone: zone,
    dateTime: `${p.year}-${pad(p.month)}-${pad(p.day)}T${pad(p.hour)}:${pad(p.minute)}:${pad(p.second)}`,
    allDay
  }
}

/** 毫秒时间戳 → Graph 的 dateTimeTimeZone 结构（按配置时区解释本地钟点）。 */
export function toGraphDateTime(epoch, timeZone) {
  const zone = normalizeTimeZone(timeZone)
  const p = localParts(epoch, zone)
  return {
    dateTime: `${p.year}-${pad(p.month)}-${pad(p.day)}T${pad(p.hour)}:${pad(p.minute)}:${pad(p.second)}`,
    timeZone: zone
  }
}

/** Graph 的 dateTimeTimeZone → 毫秒时间戳；无法解析返回 null。 */
export function fromGraphDateTime(value, fallbackTimeZone = 'Asia/Shanghai') {
  if (value === undefined || value === null) return null
  if (typeof value === 'string') return parseDateTimeInput(value, fallbackTimeZone)?.epoch ?? null
  if (typeof value !== 'object') return null
  const raw = typeof value.dateTime === 'string' ? value.dateTime : ''
  if (raw === '') return null
  const zone = normalizeTimeZone(value.timeZone ?? fallbackTimeZone, fallbackTimeZone)
  if (/[zZ]$|[+-]\d{2}:\d{2}$/.test(raw)) {
    const parsed = Date.parse(raw)
    return Number.isFinite(parsed) ? parsed : null
  }
  const match = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})/.exec(raw)
  if (match === null) return null
  return zonedToEpoch(
    {
      year: Number(match[1]),
      month: Number(match[2]),
      day: Number(match[3]),
      hour: Number(match[4]),
      minute: Number(match[5]),
      second: Number(match[6])
    },
    zone
  )
}

/** YYYY-MM-DD HH:mm（带时区解释）。 */
export function formatDateTime(epoch, timeZone) {
  const p = localParts(epoch, timeZone)
  return `${p.year}-${pad(p.month)}-${pad(p.day)} ${pad(p.hour)}:${pad(p.minute)}`
}

/** 文件/界面里更自然的时间：今天/明天/周X + 钟点。 */
export function humanDateTime(epoch, timeZone, now = Date.now()) {
  if (epoch === undefined || epoch === null) return ''
  const zone = normalizeTimeZone(timeZone)
  const p = localParts(epoch, zone)
  const today = localParts(now, zone)
  const dayDiff = Math.round(
    (Date.UTC(p.year, p.month - 1, p.day) - Date.UTC(today.year, today.month - 1, today.day)) / 86400000
  )
  const clock = p.hour === 0 && p.minute === 0 ? '' : ` ${pad(p.hour)}:${pad(p.minute)}`
  let day
  if (dayDiff === 0) day = '今天'
  else if (dayDiff === 1) day = '明天'
  else if (dayDiff === 2) day = '后天'
  else if (dayDiff === -1) day = '昨天'
  else if (dayDiff > 2 && dayDiff < 7) day = WEEKDAY_LABELS[p.weekday]
  else if (p.year === today.year) day = `${p.month}月${p.day}日 ${WEEKDAY_LABELS[p.weekday]}`
  else day = `${p.year}年${p.month}月${p.day}日`
  return `${day}${clock}`
}

/** 规则的触发时间描述（给 UI/工具结果用）。 */
export function describeSchedule(schedule, timeZone) {
  if (schedule === undefined || schedule === null) return '手动'
  if (schedule.type === 'daily') return `每天 ${schedule.time ?? '09:00'}`
  if (schedule.type === 'weekly') {
    const days = Array.isArray(schedule.weekdays) && schedule.weekdays.length > 0
      ? schedule.weekdays.map((d) => WEEKDAY_LABELS[d] ?? '?').join('、')
      : '周一'
    return `每${days.replace(/^周/, '周')} ${schedule.time ?? '09:00'}`
  }
  if (schedule.type === 'interval') return `每 ${schedule.everyMinutes ?? 60} 分钟`
  return '手动'
}

/**
 * 判断规则此刻是否应该执行。
 * 返回 {due, key, reason}；key 用于同一次触发去重（daily/weekly 用本地日期）。
 * 每日/每周规则有 catchUpMs 窗口，错过太多则不补跑，避免开机后连环触发。
 */
export function isScheduleDue(schedule, { lastRunAt = null, lastRunKey = null, now = Date.now(), timeZone, catchUpMs = 15 * 60000 } = {}) {
  const zone = normalizeTimeZone(timeZone)
  if (schedule === undefined || schedule === null) return { due: false, key: null }
  if (schedule.type === 'interval') {
    const minutes = Number(schedule.everyMinutes)
    if (!Number.isFinite(minutes) || minutes <= 0) return { due: false, key: null }
    if (lastRunAt === null || lastRunAt === undefined) return { due: true, key: null }
    return { due: now - lastRunAt >= minutes * 60000, key: null }
  }

  const time = parseTimeOfDay(schedule.time)
  if (time === null) return { due: false, key: null }
  const p = localParts(now, zone)
  if (schedule.type === 'weekly') {
    const weekdays = Array.isArray(schedule.weekdays) ? schedule.weekdays : []
    if (!weekdays.includes(p.weekday)) return { due: false, key: null }
  } else if (schedule.type !== 'daily') {
    return { due: false, key: null }
  }

  const target = zonedToEpoch({ ...p, ...time }, zone)
  const key = localDateKey(target, zone)
  if (lastRunKey === key) return { due: false, key }
  if (now < target) return { due: false, key }
  if (now - target > catchUpMs) return { due: false, key }
  return { due: true, key }
}

/** 下一次触发时刻（给自动化卡片显示）。 */
export function nextRunAt(schedule, { lastRunAt = null, now = Date.now(), timeZone } = {}) {
  const zone = normalizeTimeZone(timeZone)
  if (schedule === undefined || schedule === null) return null
  if (schedule.type === 'interval') {
    const minutes = Number(schedule.everyMinutes)
    if (!Number.isFinite(minutes) || minutes <= 0) return null
    return lastRunAt === null || lastRunAt === undefined ? now : lastRunAt + minutes * 60000
  }
  const time = parseTimeOfDay(schedule.time)
  if (time === null) return null
  const p = localParts(now, zone)
  for (let offset = 0; offset <= 8; offset += 1) {
    const probe = new Date(Date.UTC(p.year, p.month - 1, p.day + offset, 12, 0, 0))
    const pp = localParts(probe.getTime(), zone)
    if (schedule.type === 'weekly') {
      const weekdays = Array.isArray(schedule.weekdays) ? schedule.weekdays : []
      if (!weekdays.includes(pp.weekday)) continue
    }
    const target = zonedToEpoch({ ...pp, ...time }, zone)
    if (target > now) return target
  }
  return null
}
