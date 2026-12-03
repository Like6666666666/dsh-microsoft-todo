/**
 * 自动化规则引擎。
 *
 * 规则 = 触发时间（每天/每周/固定间隔） + 动作（摘要、补提醒、逾期顺延、关键词归类、
 * 自动完成、清理已完成、每周回顾）。动作直接调用 TodoService，不经过模型，因此
 * 即使 DSH 没有在对话也能按点执行。
 * @module dsh-microsoft-todo/automations
 */

import { randomBytes } from 'node:crypto'
import {
  describeSchedule,
  isScheduleDue,
  nextRunAt,
  normalizeTimeZone,
  parseTimeOfDay
} from './dates.js'
import { friendlyGraphMessage } from './graph.js'
import { ValidationError } from './service.js'

const ID_PREFIX = 'auto_'
const MAX_RULES = 50
const TICK_MS = 30000

const ACTION_TYPES = new Set([
  'digest',
  'reminder_sweep',
  'reschedule_overdue',
  'auto_categorize',
  'auto_complete',
  'cleanup_completed',
  'weekly_review'
])

function newId() {
  return `${ID_PREFIX}${randomBytes(8).toString('hex')}`
}

function cleanString(value, max = 500) {
  return String(value ?? '').trim().slice(0, max)
}

function intOr(value, fallback, min, max) {
  const n = Number(value)
  if (!Number.isFinite(n)) return fallback
  return Math.min(max, Math.max(min, Math.trunc(n)))
}

function normalizeListIds(value) {
  if (!Array.isArray(value)) return undefined
  const ids = value.map((item) => String(item).trim()).filter(Boolean)
  return ids.length > 0 ? ids.slice(0, 30) : undefined
}

/** 规则的触发时间。 */
export function normalizeSchedule(input) {
  const type = cleanString(input?.type ?? 'daily', 20).toLowerCase()
  if (type === 'daily' || type === 'weekly') {
    const time = cleanString(input?.time ?? '09:00', 8)
    if (parseTimeOfDay(time) === null) throw new ValidationError('时间格式必须是 HH:mm（例如 09:00）')
    if (type === 'daily') return { type, time }
    const weekdays = Array.isArray(input?.weekdays)
      ? [...new Set(input.weekdays.map(Number).filter((day) => Number.isInteger(day) && day >= 1 && day <= 7))].sort((a, b) => a - b)
      : []
    if (weekdays.length === 0) throw new ValidationError('每周规则至少选择一个星期（1=周一 … 7=周日）')
    return { type, time, weekdays }
  }
  if (type === 'interval') {
    const everyMinutes = intOr(input?.everyMinutes, 60, 15, 1440)
    return { type, everyMinutes }
  }
  throw new ValidationError('schedule.type 只能是 daily / weekly / interval')
}

/** 规则的动作参数。 */
export function normalizeAction(input) {
  const type = cleanString(input?.type ?? '', 40).toLowerCase()
  if (!ACTION_TYPES.has(type)) {
    throw new ValidationError(`action.type 只能是 ${[...ACTION_TYPES].join(' / ')}`)
  }
  if (type === 'digest') {
    const period = cleanString(input.period ?? 'today', 10).toLowerCase() === 'week' ? 'week' : 'today'
    return {
      type,
      period,
      saveAsTask: input.saveAsTask === true,
      ...(input.listId === undefined ? {} : { listId: cleanString(input.listId, 500) }),
      ...(input.listName === undefined ? {} : { listName: cleanString(input.listName, 100) })
    }
  }
  if (type === 'reminder_sweep') {
    return {
      type,
      minutesBefore: intOr(input.minutesBefore, 60, 1, 10080),
      windowHours: intOr(input.windowHours, 48, 1, 720),
      ...(normalizeListIds(input.listIds) === undefined ? {} : { listIds: normalizeListIds(input.listIds) })
    }
  }
  if (type === 'reschedule_overdue') {
    const time = cleanString(input.time ?? '09:00', 8)
    if (parseTimeOfDay(time) === null) throw new ValidationError('逾期顺延的 time 必须是 HH:mm')
    return {
      type,
      days: intOr(input.days, 0, 0, 365),
      time,
      ...(input.minutesBefore === undefined ? {} : { minutesBefore: intOr(input.minutesBefore, 30, 1, 10080) }),
      ...(normalizeListIds(input.listIds) === undefined ? {} : { listIds: normalizeListIds(input.listIds) })
    }
  }
  if (type === 'auto_categorize') {
    const matches = Array.isArray(input.matches)
      ? input.matches
          .map((rule) => ({
            match: cleanString(rule?.match, 100),
            ...(rule?.targetListId === undefined ? {} : { targetListId: cleanString(rule.targetListId, 500) }),
            ...(rule?.targetListName === undefined ? {} : { targetListName: cleanString(rule.targetListName, 100) })
          }))
          .filter((rule) => rule.match !== '' && (rule.targetListId !== undefined || rule.targetListName !== undefined))
      : []
    if (matches.length === 0) throw new ValidationError('自动归类至少需要一条 {match, targetListId} 规则')
    return { type, matches: matches.slice(0, 25) }
  }
  if (type === 'auto_complete') {
    const match = cleanString(input.match, 100)
    if (match === '') throw new ValidationError('自动完成必须提供 match 关键词')
    return {
      type,
      match,
      olderThanDays: intOr(input.olderThanDays, 14, 0, 3650),
      ...(normalizeListIds(input.listIds) === undefined ? {} : { listIds: normalizeListIds(input.listIds) })
    }
  }
  if (type === 'cleanup_completed') {
    if (input.confirm !== true) throw new ValidationError('清理已完成任务在创建规则时必须显式 confirm:true')
    return {
      type,
      olderThanDays: intOr(input.olderThanDays, 30, 0, 3650),
      confirm: true
    }
  }
  // weekly_review
  return {
    type,
    ...(input.listId === undefined ? {} : { listId: cleanString(input.listId, 500) }),
    ...(input.listName === undefined ? {} : { listName: cleanString(input.listName, 100) }),
    maxSteps: intOr(input.maxSteps, 12, 1, 30)
  }
}

/** 规则动作的人类可读描述。 */
export function describeAction(action) {
  if (action === undefined || action === null) return '未知动作'
  if (action.type === 'digest') return action.period === 'week' ? '生成本周摘要' : '生成今日摘要'
  if (action.type === 'reminder_sweep') return `给未来 ${action.windowHours} 小时内到期的任务补提前 ${action.minutesBefore} 分钟提醒`
  if (action.type === 'reschedule_overdue') return `把逾期任务顺延到 ${action.days === 0 ? '今天' : `+${action.days} 天`} ${action.time}`
  if (action.type === 'auto_categorize') return `按 ${action.matches.length} 条关键词规则自动归类`
  if (action.type === 'auto_complete') return `自动完成包含「${action.match}」且超过 ${action.olderThanDays} 天的任务`
  if (action.type === 'cleanup_completed') return `清理 ${action.olderThanDays} 天前完成的任务`
  if (action.type === 'weekly_review') return '生成每周回顾任务'
  return action.type
}

/** 规则完整定义（创建/更新共用）。 */
export function normalizeRule(input, existing = null) {
  const name = cleanString(input?.name ?? existing?.name ?? '自动化任务', 120)
  if (name === '') throw new ValidationError('规则名不能为空')
  const schedule = input?.schedule === undefined
    ? existing?.schedule ?? normalizeSchedule({ type: 'daily', time: '09:00' })
    : normalizeSchedule(input.schedule)
  const action = input?.action === undefined
    ? existing?.action ?? normalizeAction({ type: 'digest', period: 'today' })
    : normalizeAction(input.action)
  return {
    id: existing?.id ?? newId(),
    name,
    enabled: input?.enabled === undefined ? (existing?.enabled ?? true) : input.enabled === true,
    schedule,
    action,
    createdAt: existing?.createdAt ?? Date.now(),
    lastRunAt: existing?.lastRunAt ?? null,
    lastRunKey: existing?.lastRunKey ?? null,
    lastStatus: existing?.lastStatus ?? null,
    lastMessage: existing?.lastMessage ?? null,
    runCount: existing?.runCount ?? 0
  }
}

export class AutomationEngine {
  constructor({ service, stateStore, config, logger, notify }) {
    this.service = service
    this.stateStore = stateStore
    this.config = config
    this.logger = logger
    this.notify = notify
    this.timeZone = normalizeTimeZone(config.timeZone)
    this.timer = null
    this.running = new Set()
    this.stopped = false
  }

  list() {
    const now = Date.now()
    return this.stateStore.get().automations.map((rule) => ({
      ...rule,
      scheduleText: describeSchedule(rule.schedule, this.timeZone),
      actionText: describeAction(rule.action),
      nextRunAt: rule.enabled ? nextRunAt(rule.schedule, { lastRunAt: rule.lastRunAt, now, timeZone: this.timeZone }) : null
    }))
  }

  get(id) {
    return this.stateStore.get().automations.find((rule) => rule.id === id)
  }

  create(input) {
    if (this.stateStore.get().automations.length >= MAX_RULES) {
      throw new ValidationError(`自动化规则最多 ${MAX_RULES} 条`)
    }
    const rule = normalizeRule(input)
    this.stateStore.update((state) => {
      state.automations.push(rule)
    })
    return rule
  }

  update(id, input) {
    const existing = this.get(id)
    if (existing === undefined) throw new ValidationError(`找不到自动化规则 ${id}`)
    const next = normalizeRule(input, existing)
    if (input?.schedule !== undefined) {
      next.lastRunKey = null
      next.lastRunAt = existing.lastRunAt
    }
    this.stateStore.update((state) => {
      const index = state.automations.findIndex((rule) => rule.id === id)
      state.automations[index] = next
    })
    return next
  }

  remove(id) {
    const existing = this.get(id)
    if (existing === undefined) throw new ValidationError(`找不到自动化规则 ${id}`)
    this.stateStore.update((state) => {
      state.automations = state.automations.filter((rule) => rule.id !== id)
    })
    return { id, name: existing.name }
  }

  async runNow(id) {
    const rule = this.get(id)
    if (rule === undefined) throw new ValidationError(`找不到自动化规则 ${id}`)
    return this.runRule(rule, { manual: true })
  }

  start() {
    if (this.timer !== null) return
    this.stopped = false
    this.timer = setTimeout(() => void this.tick(), TICK_MS)
    if (typeof this.timer.unref === 'function') this.timer.unref()
  }

  stop() {
    this.stopped = true
    if (this.timer !== null) clearTimeout(this.timer)
    this.timer = null
  }

  scheduleNext() {
    if (this.stopped) return
    if (this.timer !== null) clearTimeout(this.timer)
    this.timer = setTimeout(() => void this.tick(), TICK_MS)
    if (typeof this.timer.unref === 'function') this.timer.unref()
  }

  async tick(now = Date.now()) {
    try {
      for (const rule of [...this.stateStore.get().automations]) {
        if (!rule.enabled || this.running.has(rule.id)) continue
        const due = isScheduleDue(rule.schedule, {
          lastRunAt: rule.lastRunAt,
          lastRunKey: rule.lastRunKey,
          now,
          timeZone: this.timeZone,
          catchUpMs: 10 * 60000
        })
        if (!due.due) continue
        this.running.add(rule.id)
        try {
          await this.runRule(rule, { now, runKey: due.key, manual: false })
        } finally {
          this.running.delete(rule.id)
        }
      }
    } catch (error) {
      if (this.logger?.warn !== undefined) this.logger.warn('automation tick failed:', error)
    } finally {
      this.scheduleNext()
    }
  }

  async runRule(rule, { now = Date.now(), runKey = null, manual = false } = {}) {
    let status = 'ok'
    let message = ''
    try {
      const result = await this.execute(rule.action)
      message = result.message
      if (result.notify !== false && result.message !== '') {
        this.notify?.(rule.name, result.message)
      }
    } catch (error) {
      status = 'error'
      message = friendlyGraphMessage(error)
      if (this.logger?.warn !== undefined) this.logger.warn(`automation「${rule.name}」失败:`, message)
    }
    const finishedAt = Date.now()
    this.stateStore.update((state) => {
      const target = state.automations.find((item) => item.id === rule.id)
      if (target !== undefined) {
        target.lastRunAt = now
        target.lastRunKey = runKey
        target.lastStatus = status
        target.lastMessage = message.slice(0, 2000)
        target.runCount = (target.runCount ?? 0) + 1
      }
      const logEntry = {
        at: finishedAt,
        ruleId: rule.id,
        ruleName: rule.name,
        status,
        message: message.slice(0, 1000),
        manual
      }
      state.logs.push(logEntry)
      if (state.logs.length > 200) state.logs.splice(0, state.logs.length - 200)
    })
    return { id: rule.id, name: rule.name, status, message, ranAt: finishedAt }
  }

  async execute(action) {
    if (action.type === 'digest') {
      const digest = await this.service.digest({ period: action.period })
      if (action.saveAsTask === true) {
        await this.service.saveDigestAsTask(digest, { listId: action.listId, listName: action.listName })
      }
      return { message: digest.text, notify: true }
    }
    if (action.type === 'reminder_sweep') {
      const result = await this.service.sweepReminders({
        minutesBefore: action.minutesBefore,
        windowHours: action.windowHours,
        listIds: action.listIds
      })
      if (result.changed.length === 0) {
        return { message: '', notify: false }
      }
      return {
        message: `已为 ${result.changed.length} 项任务补上提醒（提前 ${action.minutesBefore} 分钟）${
          result.failures.length > 0 ? `，${result.failures.length} 项失败` : ''
        }`,
        notify: true
      }
    }
    if (action.type === 'reschedule_overdue') {
      const result = await this.service.rescheduleOverdue({
        days: action.days,
        time: action.time,
        minutesBefore: action.minutesBefore,
        listIds: action.listIds
      })
      if (result.changed.length === 0) return { message: '', notify: false }
      return {
        message: `已把 ${result.changed.length} 项逾期任务顺延到 ${result.target}`,
        notify: true
      }
    }
    if (action.type === 'auto_categorize') {
      const result = await this.service.autoCategorize({ matches: action.matches })
      if (result.moved.length === 0) return { message: '', notify: false }
      return {
        message: `已自动归类 ${result.moved.length} 项任务：${result.moved.map((item) => `${item.title}→${item.to}`).slice(0, 5).join('，')}`,
        notify: true
      }
    }
    if (action.type === 'auto_complete') {
      const result = await this.service.autoComplete({
        match: action.match,
        olderThanDays: action.olderThanDays,
        listIds: action.listIds
      })
      if (result.completed.length === 0) return { message: '', notify: false }
      return {
        message: `已自动完成 ${result.completed.length} 项包含「${action.match}」的任务`,
        notify: true
      }
    }
    if (action.type === 'cleanup_completed') {
      const result = await this.service.cleanupCompleted({
        olderThanDays: action.olderThanDays,
        dryRun: false,
        confirm: true
      })
      if (result.deleted.length === 0) return { message: '', notify: false }
      return { message: `已清理 ${result.deleted.length} 项已完成任务`, notify: true }
    }
    if (action.type === 'weekly_review') {
      const digest = await this.service.digest({ period: 'week' })
      const steps = []
      for (const group of digest.groups) {
        for (const task of group.tasks) {
          if (steps.length >= action.maxSteps) break
          steps.push(`${task.title}（${group.name}）`)
        }
      }
      const task = await this.service.createTask({
        title: `🗓️ 每周回顾 · ${new Date().toLocaleDateString('zh-CN')}`,
        notes: digest.text,
        listId: action.listId,
        listName: action.listName,
        steps,
        importance: 'normal'
      })
      return {
        message: `已生成每周回顾任务「${task.title}」（${steps.length} 个子步骤）`,
        notify: true
      }
    }
    return { message: '' }
  }
}
