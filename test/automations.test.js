import test from 'node:test'
import assert from 'node:assert/strict'
import {
  AutomationEngine,
  describeAction,
  normalizeAction,
  normalizeRule,
  normalizeSchedule
} from '../lib/automations.js'
import { MemoryStateStore } from './helpers/fakes.js'
import { describeSchedule, zonedToEpoch } from '../lib/dates.js'

const TZ = 'Asia/Shanghai'

function makeService(overrides = {}) {
  const calls = []
  const service = {
    digest: async ({ period }) => {
      calls.push(['digest', period])
      return {
        period,
        text: '摘要文本',
        groups: [{ name: '工作', tasks: [{ id: 'T1', title: '写周报' }] }]
      }
    },
    saveDigestAsTask: async () => {
      calls.push(['saveDigest'])
      return { id: 'D1', title: '摘要任务' }
    },
    sweepReminders: async () => {
      calls.push(['sweep'])
      return { changed: [{ id: 'T1', title: '写周报', listName: '工作', reminder: '今天 17:00' }], failures: [] }
    },
    rescheduleOverdue: async () => {
      calls.push(['reschedule'])
      return { changed: [{ id: 'T1', title: '写周报' }], failures: [], target: '今天 20:00' }
    },
    autoCategorize: async () => {
      calls.push(['categorize'])
      return { moved: [{ title: '报销', to: '工作' }], failures: [] }
    },
    autoComplete: async () => {
      calls.push(['complete'])
      return { completed: [{ id: 'T1' }], failures: [] }
    },
    cleanupCompleted: async () => {
      calls.push(['cleanup'])
      return { deleted: [{ id: 'T1' }], failures: [] }
    },
    createTask: async (input) => {
      calls.push(['createTask', input])
      return { id: 'R1', title: input.title }
    },
    ...overrides
  }
  return { service, calls }
}

function makeEngine({ service = makeService().service, now = zonedToEpoch({ year: 2026, month: 12, day: 1, hour: 9, minute: 1 }, TZ) } = {}) {
  const state = new MemoryStateStore()
  const notes = []
  const engine = new AutomationEngine({
    service,
    stateStore: state,
    config: { timeZone: TZ },
    logger: { warn() {}, info() {} },
    notify: (title, body) => notes.push([title, body])
  })
  return { engine, state, notes, now }
}

test('normalizeSchedule 校验每日/每周/间隔', () => {
  assert.deepEqual(normalizeSchedule({ type: 'daily', time: '09:30' }), { type: 'daily', time: '09:30' })
  assert.deepEqual(normalizeSchedule({ type: 'weekly', time: '09:00', weekdays: [3, 1, 3] }), {
    type: 'weekly',
    time: '09:00',
    weekdays: [1, 3]
  })
  assert.deepEqual(normalizeSchedule({ type: 'interval', everyMinutes: 5 }), { type: 'interval', everyMinutes: 15 })
  assert.throws(() => normalizeSchedule({ type: 'daily', time: '25:00' }), /HH:mm/)
  assert.throws(() => normalizeSchedule({ type: 'weekly', time: '09:00', weekdays: [] }), /星期/)
  assert.throws(() => normalizeSchedule({ type: 'cron' }), /daily/)
})

test('normalizeAction 校验动作参数', () => {
  assert.deepEqual(normalizeAction({ type: 'digest', period: 'week', saveAsTask: true }), {
    type: 'digest',
    period: 'week',
    saveAsTask: true
  })
  assert.equal(normalizeAction({ type: 'reminder_sweep', minutesBefore: 100000 }).minutesBefore, 10080)
  assert.throws(() => normalizeAction({ type: 'auto_complete', match: '  ' }), /关键词/)
  assert.throws(() => normalizeAction({ type: 'cleanup_completed' }), /confirm/)
  assert.throws(() => normalizeAction({ type: 'auto_categorize', matches: [] }), /归类/)
  assert.throws(() => normalizeAction({ type: 'unknown' }), /action.type/)
})

test('normalizeRule / describeSchedule / describeAction 生成可读描述', () => {
  const rule = normalizeRule({
    name: '每日摘要',
    schedule: { type: 'daily', time: '09:00' },
    action: { type: 'digest', period: 'today' }
  })
  assert.match(rule.id, /^auto_[a-f0-9]{16}$/)
  assert.equal(rule.enabled, true)
  assert.equal(describeSchedule(rule.schedule, TZ), '每天 09:00')
  assert.equal(describeAction(rule.action), '生成今日摘要')

  const updated = normalizeRule({ name: '改名' }, rule)
  assert.equal(updated.id, rule.id)
  assert.equal(updated.schedule.time, '09:00')
  assert.equal(updated.action.type, 'digest')
})

test('每日规则只在到点窗口内执行一次', async (t) => {
  const { service } = makeService()
  const { engine, state, notes, now } = makeEngine({ service })
  t.after(() => engine.stop())
  engine.create({ name: '每日摘要', schedule: { type: 'daily', time: '09:00' }, action: { type: 'digest', period: 'today' } })

  await engine.tick(now)
  assert.equal(state.get().logs.length, 1)
  assert.equal(state.get().logs[0].status, 'ok')
  assert.equal(state.get().logs[0].message, '摘要文本')
  assert.equal(state.get().automations[0].lastRunKey, '2026-12-01')
  assert.equal(notes.length, 1)

  await engine.tick(now)
  assert.equal(state.get().logs.length, 1, '同一分钟不应重复执行')

  await engine.tick(now + 86400000)
  assert.equal(state.get().logs.length, 2)
})

test('每周规则只在选中的星期执行', async (t) => {
  const { service } = makeService()
  const { engine, state, now } = makeEngine({ service })
  t.after(() => engine.stop())
  // 2026-12-01 是周二
  engine.create({ name: '周一回顾', schedule: { type: 'weekly', time: '09:00', weekdays: [1] }, action: { type: 'digest' } })
  await engine.tick(now)
  assert.equal(state.get().logs.length, 0)
  await engine.tick(now + 6 * 86400000) // 下周一
  assert.equal(state.get().logs.length, 1)
})

test('间隔规则按 lastRunAt 执行', async (t) => {
  const { service } = makeService()
  const { engine, state, now } = makeEngine({ service })
  t.after(() => engine.stop())
  const rule = engine.create({ name: '每 30 分钟', schedule: { type: 'interval', everyMinutes: 30 }, action: { type: 'reminder_sweep' } })
  await engine.tick(now)
  assert.equal(state.get().logs.length, 1)
  await engine.tick(now + 10 * 60000)
  assert.equal(state.get().logs.length, 1)
  await engine.tick(now + 31 * 60000)
  assert.equal(state.get().logs.length, 2)
  assert.equal(state.get().automations[0].id, rule.id)
})

test('各动作执行并返回可通知的消息', async () => {
  const { service, calls } = makeService()
  const { engine } = makeEngine({ service })
  const cases = [
    [{ type: 'digest', period: 'today' }, /摘要文本/],
    [{ type: 'reminder_sweep', minutesBefore: 60, windowHours: 24 }, /补上提醒/],
    [{ type: 'reschedule_overdue', days: 0, time: '20:00' }, /顺延/],
    [{ type: 'auto_categorize', matches: [{ match: '报销', targetListId: 'L' }] }, /自动归类/],
    [{ type: 'auto_complete', match: '打卡', olderThanDays: 7 }, /自动完成/],
    [{ type: 'cleanup_completed', olderThanDays: 30, confirm: true }, /清理/],
    [{ type: 'weekly_review', maxSteps: 5 }, /每周回顾/]
  ]
  for (const [action, pattern] of cases) {
    const result = await engine.execute(action)
    assert.match(result.message, pattern)
  }
  assert.equal(calls.some((call) => call[0] === 'createTask'), true)
})

test('动作失败时记录 error 并继续', async (t) => {
  const service = makeService({
    digest: async () => {
      throw new Error('boom')
    }
  })
  const { engine, state, now } = makeEngine({ service: service.service })
  t.after(() => engine.stop())
  engine.create({ name: '会失败', schedule: { type: 'daily', time: '09:00' }, action: { type: 'digest' } })
  await engine.tick(now)
  assert.equal(state.get().logs.length, 1)
  assert.equal(state.get().logs[0].status, 'error')
  assert.match(state.get().logs[0].message, /boom/)
  assert.equal(state.get().automations[0].lastStatus, 'error')
})

test('规则最多 50 条且可删除/立即运行', async () => {
  const { service } = makeService()
  const { engine } = makeEngine({ service })
  for (let index = 0; index < 50; index += 1) {
    engine.create({ name: `规则 ${index}`, schedule: { type: 'daily', time: '09:00' }, action: { type: 'digest' } })
  }
  assert.throws(() => engine.create({ name: '第 51 条', schedule: { type: 'daily', time: '09:00' }, action: { type: 'digest' } }), /50/)
  const first = engine.list()[0]
  const result = await engine.runNow(first.id)
  assert.equal(result.status, 'ok')
  const removed = engine.remove(first.id)
  assert.equal(removed.name, first.name)
  assert.equal(engine.list().length, 49)
  assert.throws(() => engine.remove('missing'), /找不到/)
})
