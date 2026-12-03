import test from 'node:test'
import assert from 'node:assert/strict'
import { TodoService, stripHtml } from '../lib/service.js'
import { FakeGraph } from './helpers/fake-graph.js'
import { MemoryStateStore, fakeAuth } from './helpers/fakes.js'
import { formatDateTime, fromGraphDateTime, startOfLocalDay, toGraphDateTime, zonedToEpoch } from '../lib/dates.js'

const TZ = 'Asia/Shanghai'
const NOW = zonedToEpoch({ year: 2026, month: 11, day: 29, hour: 12, minute: 0, second: 0 }, TZ)

function makeService(tasks = []) {
  const graph = new FakeGraph({ tasks })
  const state = new MemoryStateStore()
  const service = new TodoService({
    graph,
    auth: fakeAuth(),
    config: { timeZone: TZ, taskLimit: 400 },
    stateStore: state,
    logger: { warn() {} }
  })
  return { graph, service, state }
}

function graphDue(epoch) {
  return toGraphDateTime(epoch, TZ)
}

const sampleTasks = [
  {
    listId: 'L-default',
    id: 'T-milk',
    title: '买牛奶',
    dueDateTime: graphDue(zonedToEpoch({ year: 2026, month: 11, day: 29, hour: 10 }, TZ)),
    body: { content: '<p>超市 &amp; 便利店</p>', contentType: 'html' }
  },
  {
    listId: 'L-default',
    id: 'T-expense',
    title: '报销',
    importance: 'high',
    dueDateTime: graphDue(zonedToEpoch({ year: 2026, month: 11, day: 27, hour: 18 }, TZ)),
    checklistItems: [{ id: 'C1', displayName: '发票', isChecked: false }]
  },
  {
    listId: 'L-work',
    id: 'T-report',
    title: '写周报',
    dueDateTime: graphDue(zonedToEpoch({ year: 2026, month: 11, day: 29, hour: 18 }, TZ)),
    isReminderOn: true,
    reminderDateTime: graphDue(zonedToEpoch({ year: 2026, month: 11, day: 29, hour: 17 }, TZ))
  }
]

test('stripHtml 把 To Do 备注转成纯文本', () => {
  assert.equal(stripHtml('<p>第一行</p><p>第二行 &amp; 更多</p>'), '第一行\n第二行 & 更多')
  assert.equal(stripHtml('<ul><li>一</li><li>二</li></ul>'), '- 一\n- 二')
  assert.equal(stripHtml(''), '')
})

test('overview 统计清单的未完成/今天/逾期', async () => {
  const { service } = makeService(sampleTasks)
  const overview = await service.overview({ now: NOW })
  assert.equal(overview.totals.lists, 2)
  assert.equal(overview.totals.open, 3)
  assert.equal(overview.totals.today, 2)
  assert.equal(overview.totals.overdue, 1)
  const work = overview.lists.find((list) => list.name === '工作')
  assert.equal(work.counts.today, 1)
  assert.equal(work.counts.overdue, 0)
})

test('queryTasks 支持 today/overdue/upcoming/search/listName', async () => {
  const { service } = makeService(sampleTasks)
  const today = await service.queryTasks({ view: 'today', now: NOW })
  assert.deepEqual(today.tasks.map((task) => task.title).sort(), ['买牛奶', '写周报'].sort())

  const overdue = await service.queryTasks({ view: 'overdue', now: NOW })
  assert.deepEqual(overdue.tasks.map((task) => task.title), ['报销'])

  const upcoming = await service.queryTasks({ view: 'upcoming', now: NOW })
  assert.equal(upcoming.tasks.length, 2)

  const work = await service.queryTasks({ view: 'open', listName: '工作', now: NOW })
  assert.deepEqual(work.tasks.map((task) => task.title), ['写周报'])

  const search = await service.queryTasks({ view: 'open', search: '发票', now: NOW })
  assert.deepEqual(search.tasks.map((task) => task.title), ['报销'])
})

test('createTask 写入截止、提前提醒、子步骤、重复与类别', async () => {
  const { graph, service } = makeService()
  const dueEpoch = Date.now() + 2 * 86400000
  const dueText = formatDateTime(dueEpoch, TZ)
  const task = await service.createTask({
    title: ' 写周报 ',
    listName: '工作',
    due: dueText,
    remindMinutesBefore: 30,
    importance: 'high',
    notes: '本周进展',
    categories: ['周报'],
    steps: ['整理数据', '写总结'],
    repeat: 'weekly',
    repeatWeekdays: [3]
  })
  assert.equal(task.title, '写周报')
  assert.equal(task.listName, '工作')
  assert.equal(task.due.full, dueText)
  assert.equal(task.reminder.full, formatDateTime(dueEpoch - 30 * 60000, TZ))
  assert.equal(task.importance, 'high')
  assert.equal(task.steps.length, 2)
  assert.deepEqual(task.categories, ['周报'])
  assert.equal(task.recurrence.pattern.type, 'weekly')
  assert.deepEqual(task.recurrence.pattern.daysOfWeek, ['wednesday'])
  assert.equal(task.recurrence.range.type, 'noEnd')

  const posted = graph.calls.find((call) => call[0] === 'post' && call[1].endsWith('/tasks'))
  assert.equal(posted[2].isReminderOn, true)
  assert.equal(posted[2].dueDateTime.timeZone, TZ)
})

test('createTask 拒绝空标题与缺少截止的重复任务', async () => {
  const { service } = makeService()
  await assert.rejects(() => service.createTask({ title: '  ' }), /标题/)
  await assert.rejects(() => service.createTask({ title: '重复任务', repeat: 'daily' }), /截止/)
})

test('updateTask 支持改期、清除提醒、完成与恢复', async () => {
  const { service } = makeService(sampleTasks)
  const dueEpoch = Date.now() + 2 * 86400000
  const dueText = formatDateTime(dueEpoch, TZ)
  const updated = await service.updateTask('T-report', {
    title: '写周报（终稿）',
    due: dueText,
    remindMinutesBefore: 60,
    importance: 'high'
  })
  assert.equal(updated.title, '写周报（终稿）')
  assert.equal(updated.due.full, dueText)
  assert.equal(updated.reminder.full, formatDateTime(dueEpoch - 3600000, TZ))
  assert.equal(updated.importance, 'high')

  const cleared = await service.updateTask('T-report', { clearReminder: true, clearDue: true })
  assert.equal(cleared.reminder, null)
  assert.equal(cleared.due, null)

  const completed = await service.updateTask('T-report', { complete: true })
  assert.equal(completed.completed, true)
  const reopened = await service.updateTask('T-report', { complete: false })
  assert.equal(reopened.completed, false)
})

test('updateTask moveToListId 复制任务与子步骤并删除原任务', async () => {
  const { graph, service } = makeService(sampleTasks)
  const moved = await service.updateTask('T-expense', { moveToListId: '工作' })
  assert.equal(moved.listName, '工作')
  assert.equal(moved.title, '报销')
  assert.equal(moved.steps.length, 1)
  assert.equal(moved.steps[0].title, '发票')
  const defaultTasks = graph.tasks.get('L-default')
  assert.equal(defaultTasks.some((task) => task.id === 'T-expense'), false)
})

test('setReminder 按提前分钟设置并用 clear 关闭', async () => {
  const dueEpoch = Date.now() + 86400000
  const { service } = makeService([
    {
      listId: 'L-work',
      id: 'T-future',
      title: '明天的任务',
      dueDateTime: toGraphDateTime(dueEpoch, TZ)
    }
  ])
  const set = await service.setReminder('T-future', undefined, { minutesBefore: 45 })
  assert.equal(set.isReminderOn, true)
  assert.equal(set.reminder.full, formatDateTime(dueEpoch - 45 * 60000, TZ))

  const cleared = await service.setReminder('T-future', undefined, { clear: true })
  assert.equal(cleared.isReminderOn, false)
  assert.equal(cleared.reminder, null)
})

test('sweepReminders 只处理缺提醒/提醒过期的到期任务', async () => {
  const soon = toGraphDateTime(Date.now() + 6 * 3600000, TZ)
  const { graph, service } = makeService([
    { listId: 'L-work', id: 'T-soon', title: '六小时后到期', dueDateTime: soon },
    {
      listId: 'L-work',
      id: 'T-has',
      title: '已有有效提醒',
      dueDateTime: soon,
      isReminderOn: true,
      reminderDateTime: toGraphDateTime(fromGraphDateTime(soon, TZ) - 60 * 60000, TZ)
    }
  ])
  const result = await service.sweepReminders({ minutesBefore: 60, windowHours: 48 })
  assert.equal(result.scanned, 2)
  assert.equal(result.changed.length, 1)
  assert.equal(result.changed[0].title, '六小时后到期')
  assert.equal(graph.tasks.get('L-work').find((task) => task.id === 'T-soon').isReminderOn, true)
})

test('rescheduleOverdue 把逾期任务顺延到目标钟点', async () => {
  const now = Date.now()
  const today = startOfLocalDay(now, TZ)
  const { service } = makeService([
    {
      listId: 'L-work',
      id: 'T-late',
      title: '逾期任务',
      dueDateTime: toGraphDateTime(today - 2 * 86400000, TZ)
    }
  ])
  const result = await service.rescheduleOverdue({ days: 0, time: '20:00' })
  assert.equal(result.changed.length, 1)
  const task = await service.findTask('T-late', '工作')
  assert.equal(task.due.full.slice(11), '20:00')
})

test('digest 输出逾期/今天/完成统计并缓存', async () => {
  const { service, state } = makeService(sampleTasks)
  const digest = await service.digest({ period: 'today', now: NOW })
  assert.match(digest.text, /今日摘要/)
  assert.equal(digest.stats.overdue, 1)
  assert.equal(digest.stats.today, 2)
  assert.equal(state.get().latestDigest.text, digest.text)
  assert.equal(digest.groups.length >= 1, true)
})

test('batch 支持 dryRun 与批量完成', async () => {
  const { service } = makeService(sampleTasks)
  const preview = await service.batch({
    filter: { view: 'open', listName: '工作' },
    op: 'complete',
    dryRun: true
  })
  assert.equal(preview.dryRun, true)
  assert.equal(preview.total, 1)
  assert.equal(preview.tasks[0].title, '写周报')

  const result = await service.batch({ filter: { view: 'open', listName: '工作' }, op: 'complete' })
  assert.equal(result.changed.length, 1)
  const completed = await service.queryTasks({ view: 'completed', now: NOW })
  assert.equal(completed.tasks.some((task) => task.title === '写周报'), true)
})

test('autoCategorize 按关键词预览并移动任务', async () => {
  const { service } = makeService(sampleTasks)
  const dry = await service.autoCategorize({
    matches: [{ match: '报销', targetListName: '工作' }],
    dryRun: true
  })
  assert.equal(dry.planned.length, 1)
  assert.equal(dry.planned[0].to, '工作')

  const moved = await service.autoCategorize({ matches: [{ match: '报销', targetListName: '工作' }] })
  assert.equal(moved.moved.length, 1)
  const work = await service.queryTasks({ view: 'open', listName: '工作', now: NOW })
  assert.equal(work.tasks.some((task) => task.title === '报销'), true)
})

test('cleanupCompleted 默认只预览，confirm 后才删除', async () => {
  const old = new Date(Date.now() - 90 * 86400000).toISOString()
  const { service } = makeService([
    {
      listId: 'L-work',
      id: 'T-old',
      title: '很早完成的任务',
      status: 'completed',
      completedDateTime: old
    }
  ])
  const preview = await service.cleanupCompleted({ olderThanDays: 30 })
  assert.equal(preview.dryRun, true)
  assert.equal(preview.planned.length, 1)

  const deleted = await service.cleanupCompleted({ olderThanDays: 30, dryRun: false, confirm: true })
  assert.equal(deleted.deleted.length, 1)
})
