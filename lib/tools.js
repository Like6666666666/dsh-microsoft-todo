/**
 * 注册给模型使用的 12 个工具。
 * 工具名统一以 todo_ 开头；返回对象统一带 `text`（给模型/卡片阅读）与结构化字段。
 * @module dsh-microsoft-todo/tools
 */

import { defineTool } from '@deepseek-ai/dsh-tools'
import { AuthRequiredError } from './auth.js'
import { friendlyGraphMessage, GraphError } from './graph.js'
import { NotFoundError, ValidationError } from './service.js'

const OUTPUT = {
  schema: { type: 'object', additionalProperties: true },
  render: (_args, value) => [
    {
      type: 'text',
      text: typeof value?.text === 'string' ? value.text : JSON.stringify(value, null, 2)
    }
  ]
}

function ok(text, data = {}) {
  return { ok: true, text, ...data }
}

function fail(code, text, extra = {}) {
  return { ok: false, code, text, ...extra }
}

function taskLine(task, index) {
  const bits = []
  if (task.due) bits.push(task.overdue ? `逾期 ${task.due.text}` : task.due.text)
  if (task.isReminderOn && task.reminder) bits.push(`提醒 ${task.reminder.text}`)
  if (task.importance === 'high') bits.push('重要')
  if (task.recurrence) bits.push('重复')
  if (task.steps.length > 0) bits.push(`子步骤 ${task.steps.filter((step) => step.checked).length}/${task.steps.length}`)
  const status = task.completed ? '✓ ' : ''
  return `${index === undefined ? '' : `${index}. `}${status}${task.title} — ${task.listName}${bits.length > 0 ? ` · ${bits.join(' · ')}` : ''}\n   id: ${task.id}`
}

function taskText(task) {
  const lines = [`${task.completed ? '✓ ' : ''}${task.title}`, `清单：${task.listName}（${task.listId}）`]
  if (task.due) lines.push(`截止：${task.due.full}（${task.due.text}）`)
  if (task.reminder) lines.push(`提醒：${task.reminder.full}${task.isReminderOn ? '' : '（提醒已关闭）'}`)
  if (task.importance !== 'normal') lines.push(`重要性：${task.importance === 'high' ? '高' : '低'}`)
  if (task.categories.length > 0) lines.push(`类别标签：${task.categories.join('、')}`)
  if (task.recurrence) lines.push(`重复：${describeRecurrence(task.recurrence)}`)
  if (task.steps.length > 0) {
    lines.push('子步骤：')
    for (const step of task.steps) lines.push(`  ${step.checked ? '☑' : '☐'} ${step.title}`)
  }
  if (task.notes !== '') lines.push(`备注：${task.notes.length > 600 ? `${task.notes.slice(0, 600)}…` : task.notes}`)
  lines.push(`id: ${task.id}`)
  return lines.join('\n')
}

function describeRecurrence(recurrence) {
  const pattern = recurrence?.pattern
  if (pattern === undefined || pattern === null) return '自定义'
  const map = { daily: '每天', weekly: '每周', absoluteMonthly: '每月', relativeMonthly: '每月', absoluteYearly: '每年', relativeYearly: '每年' }
  const type = map[pattern.type] ?? pattern.type
  const interval = Number(pattern.interval ?? 1)
  return interval > 1 ? `每 ${interval} ${type.replace(/^每/, '')}` : type
}

function listLine(list) {
  const c = list.counts ?? { open: 0, today: 0, overdue: 0, completed: 0, total: 0 }
  return `- ${list.name}（${list.id}）· 未完成 ${c.open} · 今天 ${c.today} · 逾期 ${c.overdue}`
}

function errorResult(error) {
  if (error instanceof AuthRequiredError) {
    const pending = error.status?.pending
    return fail(
      'auth_required',
      [
        '需要先登录 Microsoft 账号。',
        pending
          ? `已有待完成的登录代码：${pending.userCode}，打开 ${pending.verificationUri} 输入即可。`
          : '调用 todo_sign_in 获取设备码，或打开控制台在手机上完成登录。',
        '登录完成后再次调用 todo_status 确认。'
      ].join('\n'),
      { auth: error.status ?? null }
    )
  }
  if (error instanceof ValidationError) return fail(error.code, error.message)
  if (error instanceof NotFoundError) return fail(error.code, error.message)
  if (error instanceof GraphError) {
    return fail(error.code || 'graph_error', friendlyGraphMessage(error), {
      graphStatus: error.status,
      requestId: error.requestId || undefined
    })
  }
  return fail('error', error instanceof Error ? error.message : String(error))
}

async function guard(fn) {
  try {
    return await fn()
  } catch (error) {
    return errorResult(error)
  }
}

/**
 * @param {object} deps
 * @param {import('./service.js').TodoService} deps.service
 * @param {import('./auth.js').AuthManager} deps.auth
 * @param {import('./automations.js').AutomationEngine} deps.automations
 * @param {object} deps.stateStore
 * @param {object} deps.config
 * @param {Function} deps.getConsole - 返回 ConsoleServer.info()
 * @param {Function} deps.openExternal - 打开本机浏览器
 */
export function createTodoTools({ service, auth, automations, stateStore, config, getConsole, openExternal }) {
  const timeZone = service.timeZoneName

  const tools = []

  tools.push(defineTool({
    name: 'todo_status',
    description:
      'Inspect the Microsoft To Do connection: sign-in state, account, lists (清单/分类) with counts, automation rules, the latest daily digest, and the phone/PC console URL. Call this first when the user asks about their To Do, or when another todo_* tool reports auth_required.',
    parameters: {},
    output: OUTPUT,
    presentCall: () => ({ card: 'generic', title: '查看 Microsoft To Do 状态', kind: 'other' }),
    execute: () => guard(async () => {
      const status = auth.status()
      const lines = []
      lines.push(status.signedIn ? `已连接 Microsoft 账号：${status.account?.displayName || status.account?.userPrincipalName || status.account?.mail || '(未知)'}` : '尚未登录 Microsoft 账号。')
      if (status.pending) lines.push(`待完成的登录代码：${status.pending.userCode}（打开 ${status.pending.verificationUri}）`)
      if (status.lastError) lines.push(`最近错误：${status.lastError}`)
      lines.push(`时区：${timeZone}；client id：${status.clientId}（${status.clientSource === 'builtin' ? '内置公共客户端' : status.clientSource === 'config' ? '配置固定' : '自定义'}）`)
      const console = getConsole()
      if (console.running) {
        const url = console.urls?.lan?.[0] ?? console.urls?.loopback
        lines.push(`控制台：${url}`)
      } else {
        lines.push(`控制台未启动${console.error ? `：${console.error}` : ''}`)
      }
      const rules = automations.list()
      lines.push(`自动化规则：${rules.length} 条${rules.length > 0 ? `（${rules.filter((rule) => rule.enabled).length} 条启用）` : ''}`)
      let totals = null
      let lists = []
      if (status.signedIn) {
        try {
          const overview = await service.overview()
          totals = overview.totals
          lists = overview.lists
          lines.push(`清单 ${totals.lists} 个 · 未完成 ${totals.open} · 今天 ${totals.today} · 逾期 ${totals.overdue}`)
          for (const list of lists) lines.push(listLine(list))
        } catch (error) {
          lines.push(`读取清单失败：${friendlyGraphMessage(error)}`)
        }
      }
      const latest = stateStore.get().latestDigest
      if (latest !== null) {
        lines.push('', '最近一次摘要：')
        lines.push(latest.text)
      }
      return ok(lines.join('\n'), {
        auth: status,
        console,
        automations: rules.map((rule) => ({ id: rule.id, name: rule.name, enabled: rule.enabled, schedule: rule.scheduleText, action: rule.actionText })),
        totals,
        lists,
        latestDigest: latest
      })
    })
  }))

  tools.push(defineTool({
    name: 'todo_sign_in',
    description:
      'Start or check Microsoft device-code sign-in for Microsoft To Do. action=start returns a short user code and a Microsoft URL; ask the user to open it and enter the code. The plugin polls in the background, so call action=status afterwards. action=sign_out clears the stored tokens.',
    parameters: {
      action: {
        type: 'string',
        required: true,
        enum: ['start', 'status', 'sign_out'],
        description: 'start = 获取设备码；status = 查询是否已登录；sign_out = 退出登录'
      }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: args.action === 'sign_out' ? '退出 Microsoft 账号' : '登录 Microsoft To Do', kind: 'other' }),
    execute: (args) => guard(async () => {
      if (args.action === 'sign_out') {
        const status = await auth.signOut()
        return ok('已退出 Microsoft 账号，本机令牌已删除。', { auth: status })
      }
      if (args.action === 'status') {
        const status = auth.status()
        const text = status.signedIn
          ? `已登录：${status.account?.displayName || status.account?.userPrincipalName || 'Microsoft 账户'}`
          : status.pending
            ? `还在等待登录：代码 ${status.pending.userCode}，打开 ${status.pending.verificationUri}。`
            : `尚未登录${status.lastError ? `：${status.lastError}` : '。'}`
        return ok(text, { auth: status })
      }
      const result = await auth.startDeviceCode()
      if (result.alreadySignedIn === true) {
        const status = result.status
        return ok(`已经登录：${status.account?.displayName || status.account?.userPrincipalName || 'Microsoft 账户'}`, { auth: status })
      }
      const console = getConsole()
      const phone = console.running ? console.urls?.lan?.[0] : null
      const lines = [
        '请完成 Microsoft 设备码登录：',
        `1. 打开 ${result.verificationUri}`,
        `2. 输入代码：${result.userCode}`,
        `代码约 ${Math.round((result.expiresIn ?? 900) / 60)} 分钟内有效。登录后对我说“检查登录状态”。`
      ]
      if (phone) lines.push(`也可以用手机打开控制台登录：${phone}`)
      return ok(lines.join('\n'), { auth: auth.status(), signIn: result, console })
    })
  }))

  tools.push(defineTool({
    name: 'todo_lists',
    description:
      'List, create, rename, or delete Microsoft To Do lists. In To Do, a list is the main category container (清单/分类). action=list returns every list with open/today/overdue counts. Deletion removes all tasks inside and requires confirm=true.',
    parameters: {
      action: {
        type: 'string',
        required: true,
        enum: ['list', 'create', 'rename', 'delete'],
        description: 'list = 查看全部清单；create/rename/delete = 管理清单'
      },
      listId: { type: 'string', description: '清单 id 或名称（rename/delete 时必填）' },
      name: { type: 'string', description: '清单名（create/rename 时必填）' },
      confirm: { type: 'boolean', description: '删除清单时必须为 true' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: '管理清单', kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      if (args.action === 'create') {
        const list = await service.createList(args.name)
        return ok(`已创建清单「${list.name}」（${list.id}）。`, { list })
      }
      if (args.action === 'rename') {
        const list = await service.renameList(args.listId, args.name)
        return ok(`清单已改名为「${list.name}」。`, { list })
      }
      if (args.action === 'delete') {
        if (args.confirm !== true) return fail('confirm_required', '删除清单会连同其中所有任务一起删除。确认后请传 confirm=true。')
        const removed = await service.deleteList(args.listId)
        return ok(`已删除清单「${removed.name}」。`, { removed })
      }
      const overview = await service.overview()
      const text = [
        `共 ${overview.totals.lists} 个清单：`,
        ...overview.lists.map(listLine),
        '',
        `未完成 ${overview.totals.open} · 今天 ${overview.totals.today} · 逾期 ${overview.totals.overdue}`
      ].join('\n')
      return ok(text, overview)
    })
  }))

  tools.push(defineTool({
    name: 'todo_tasks',
    description:
      'Query Microsoft To Do tasks. view options: open (default, all incomplete), today, overdue, upcoming (next 7 days), completed, no_date, all. Optionally scope to one list and/or search title, notes, categories, or list name. Each result includes the task id for follow-up tools.',
    parameters: {
      view: {
        type: 'string',
        enum: ['open', 'today', 'overdue', 'upcoming', 'completed', 'no_date', 'all'],
        description: '筛选视图，默认 open'
      },
      listId: { type: 'string', description: '清单 id 或名称（可选）' },
      listName: { type: 'string', description: '清单名称（可选，中文更方便）' },
      search: { type: 'string', description: '关键词（标题/备注/标签/清单名）' },
      limit: { type: 'integer', description: '最多返回多少条，默认 60，最大 200' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: '查询待办', kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      const result = await service.queryTasks({
        view: args.view ?? 'open',
        listId: args.listId,
        listName: args.listName,
        search: args.search,
        limit: args.limit ?? 60
      })
      const lines = [
        `视图：${args.view ?? 'open'} · 共 ${result.total} 项${result.truncated ? `（显示前 ${result.tasks.length} 项）` : ''}`,
        ...result.tasks.map((task, index) => taskLine(task, index + 1))
      ]
      if (result.tasks.length === 0) lines.push('没有匹配的任务。')
      return ok(lines.join('\n'), { tasks: result.tasks, total: result.total, truncated: result.truncated })
    })
  }))

  tools.push(defineTool({
    name: 'todo_create_task',
    description:
      'Create a Microsoft To Do task with optional due date, reminder, importance, notes, categories, checklist steps, and recurrence. Dates accept ISO 8601 (with or without offset), "YYYY-MM-DD" for an all-day due date, or "YYYY-MM-DD HH:mm". The plugin time zone is used for zone-less input. A To Do reminder is a real server-side reminder; remindMinutesBefore is a shortcut computed from due.',
    parameters: {
      title: { type: 'string', required: true, description: '任务标题' },
      listId: { type: 'string', description: '清单 id 或名称；省略则使用默认清单' },
      listName: { type: 'string', description: '清单名称（与 listId 二选一）' },
      notes: { type: 'string', description: '备注/描述' },
      due: { type: 'string', description: '截止时间，例如 2026-12-01 或 2026-12-01T18:00:00+08:00' },
      reminder: { type: 'string', description: '提醒时间（绝对时间）' },
      remindMinutesBefore: { type: 'integer', description: '提前多少分钟提醒（需要 due）' },
      importance: { type: 'string', enum: ['low', 'normal', 'high'], description: '重要性' },
      categories: {
        type: 'array',
        description: 'Outlook 类别标签',
        items: { type: 'string' }
      },
      steps: {
        type: 'array',
        description: '子步骤（checklist items）',
        items: { type: 'string' }
      },
      repeat: { type: 'string', enum: ['none', 'daily', 'weekly', 'monthly', 'yearly'], description: '重复方式（需要 due）' },
      repeatInterval: { type: 'integer', description: '每 N 个周期重复，默认 1' },
      repeatWeekdays: {
        type: 'array',
        description: 'weekly 重复的星期：1=周一 … 7=周日',
        items: { type: 'integer' }
      },
      repeatEndDate: { type: 'string', description: '重复结束日期 YYYY-MM-DD；省略=永不结束' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: `新建任务：${args.title}`, kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      const task = await service.createTask(args)
      return ok(`已创建任务：\n${taskText(task)}`, { task })
    })
  }))

  tools.push(defineTool({
    name: 'todo_update_task',
    description:
      'Update one Microsoft To Do task: rename, reschedule, change reminder, set/clear due date, change importance, notes, categories, recurrence, complete/reopen, or move it to another list. Use listId/listName only to locate the task when its list is known. Moving copies the task, checklist steps, and fields to the destination list and deletes the original (the task id changes).',
    parameters: {
      taskId: { type: 'string', required: true, description: '任务 id（todo_tasks 结果里有）' },
      listId: { type: 'string', description: '任务所在清单 id/名称（可选，用于加速定位）' },
      listName: { type: 'string', description: '任务所在清单名（可选）' },
      title: { type: 'string', description: '新标题' },
      notes: { type: 'string', description: '新备注' },
      due: { type: 'string', description: '新截止时间' },
      clearDue: { type: 'boolean', description: '清除截止时间' },
      reminder: { type: 'string', description: '新提醒时间（绝对时间）' },
      remindMinutesBefore: { type: 'integer', description: '按新截止时间提前 N 分钟提醒' },
      clearReminder: { type: 'boolean', description: '关闭提醒' },
      importance: { type: 'string', enum: ['low', 'normal', 'high'] },
      categories: {
        type: 'array',
        description: '替换类别标签数组',
        items: { type: 'string' }
      },
      complete: { type: 'boolean', description: 'true=完成，false=恢复未完成' },
      moveToListId: { type: 'string', description: '移动到该清单（id 或名称）' },
      addSteps: {
        type: 'array',
        description: '追加子步骤',
        items: { type: 'string' }
      },
      repeat: { type: 'string', enum: ['none', 'daily', 'weekly', 'monthly', 'yearly'], description: '设置重复；none=清除重复' },
      repeatInterval: { type: 'integer' },
      repeatWeekdays: {
        type: 'array',
        items: { type: 'integer' }
      },
      repeatEndDate: { type: 'string' },
      clearRecurrence: { type: 'boolean', description: '清除重复' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: '更新任务', kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      const task = await service.updateTask(args.taskId, args)
      return ok(`任务已更新：\n${taskText(task)}`, { task })
    })
  }))

  tools.push(defineTool({
    name: 'todo_delete_task',
    description: 'Delete one Microsoft To Do task permanently.',
    parameters: {
      taskId: { type: 'string', required: true, description: '任务 id' },
      listId: { type: 'string', description: '任务所在清单 id/名称（可选）' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: '删除任务', kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      const removed = await service.deleteTask(args.taskId, args.listId)
      return ok(`已删除任务「${removed.title}」。`, { removed })
    })
  }))

  tools.push(defineTool({
    name: 'todo_remind',
    description:
      'Manage Microsoft To Do reminders. action=set sets/updates one task reminder (absolute reminder or minutesBefore relative to due); action=clear turns a reminder off; action=sweep finds incomplete tasks due within windowHours that lack a valid reminder and adds one minutesBefore the due time. sweep is the fastest way to make sure nothing is forgotten.',
    parameters: {
      action: {
        type: 'string',
        required: true,
        enum: ['set', 'clear', 'sweep'],
        description: 'set / clear / sweep'
      },
      taskId: { type: 'string', description: '任务 id（set/clear 必填）' },
      listId: { type: 'string', description: '任务所在清单（可选）' },
      reminder: { type: 'string', description: '绝对提醒时间（set 可选）' },
      minutesBefore: { type: 'integer', description: '提前 N 分钟（set 默认 60；sweep 默认 60）' },
      windowHours: { type: 'integer', description: 'sweep 扫描未来多少小时，默认 48' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: args.action === 'sweep' ? '批量补提醒' : '设置提醒', kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      if (args.action === 'sweep') {
        const result = await service.sweepReminders({
          minutesBefore: args.minutesBefore ?? 60,
          windowHours: args.windowHours ?? 48
        })
        const lines = [
          `扫描 ${result.scanned} 项，补提醒 ${result.changed.length} 项${result.failures.length > 0 ? `，失败 ${result.failures.length} 项` : ''}。`
        ]
        for (const item of result.changed.slice(0, 20)) {
          lines.push(`- ${item.title}（${item.listName}）→ ${item.reminder}`)
        }
        for (const failure of result.failures.slice(0, 5)) lines.push(`- 失败：${failure.title}：${failure.error}`)
        return ok(lines.join('\n'), result)
      }
      if (args.action === 'clear') {
        const task = await service.setReminder(args.taskId, args.listId, { clear: true })
        return ok(`已关闭「${task.title}」的提醒。`, { task })
      }
      if (typeof args.taskId !== 'string' || args.taskId === '') {
        return fail('invalid_input', 'action=set 必须提供 taskId；如果只想批量补提醒，请用 action=sweep。')
      }
      const task = await service.setReminder(args.taskId, args.listId, {
        reminder: args.reminder,
        minutesBefore: args.minutesBefore ?? 60
      })
      return ok(`已设置提醒：${taskText(task)}`, { task })
    })
  }))

  tools.push(defineTool({
    name: 'todo_digest',
    description:
      'Generate a Chinese daily or weekly digest of the user’s Microsoft To Do tasks (overdue, due today, next 7 days, completed today, grouped by list). Optionally save the digest as a To Do task. The digest is also cached for the browser console.',
    parameters: {
      period: { type: 'string', enum: ['today', 'week'], description: 'today（默认）或 week' },
      saveAsTask: { type: 'boolean', description: '是否把摘要保存成一条 To Do 任务' },
      listId: { type: 'string', description: '保存到哪个清单（可选）' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: args.period === 'week' ? '本周摘要' : '今日摘要', kind: 'other' }),
    execute: (args) => guard(async () => {
      const digest = await service.digest({ period: args.period ?? 'today' })
      let saved = null
      if (args.saveAsTask === true) {
        saved = await service.saveDigestAsTask(digest, { listId: args.listId })
      }
      return ok(digest.text, { digest, saved })
    })
  }))

  tools.push(defineTool({
    name: 'todo_batch',
    description:
      'Bulk-manipulate tasks matched by a filter: complete, reschedule (set a new due date/time), move to another list, add reminders, or delete. Use dryRun=true first to preview. Delete requires confirm=true. Filter supports view (open/today/overdue/upcoming/completed/no_date/all), listId/listName, search, and limit.',
    parameters: {
      op: { type: 'string', required: true, enum: ['complete', 'reschedule', 'move', 'remind', 'delete'] },
      filter: {
        type: 'object',
        additionalProperties: true,
        description: '筛选条件：{view, listId, listName, search, limit}',
        properties: {
          view: { type: 'string' },
          listId: { type: 'string' },
          listName: { type: 'string' },
          search: { type: 'string' },
          limit: { type: 'integer' }
        }
      },
      params: {
        type: 'object',
        additionalProperties: true,
        description: '操作参数：reschedule={days,time,minutesBefore}；move={targetListId|targetListName}；remind={minutesBefore|reminder}；可加 taskIds 限定任务',
        properties: {
          days: { type: 'integer' },
          time: { type: 'string' },
          minutesBefore: { type: 'integer' },
          reminder: { type: 'string' },
          targetListId: { type: 'string' },
          targetListName: { type: 'string' },
          taskIds: { type: 'array', items: { type: 'string' } }
        }
      },
      dryRun: { type: 'boolean', description: '只预览，不修改' },
      confirm: { type: 'boolean', description: '删除时必须为 true' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: `批量${args.op === 'delete' ? '删除' : args.op === 'complete' ? '完成' : '处理'}任务`, kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      const result = await service.batch({
        filter: args.filter ?? {},
        op: args.op,
        params: args.params ?? {},
        dryRun: args.dryRun === true,
        confirm: args.confirm === true
      })
      if (result.dryRun === true) {
        return ok(
          `预览：${result.total} 项任务将被处理。\n${result.tasks.map((task) => `- ${task.title}（${task.list}${task.due ? ` · ${task.due}` : ''}）`).join('\n') || '（无匹配）'}`,
          result
        )
      }
      const changed = result.changed ?? result.moved ?? []
      const failures = result.failures ?? []
      return ok(
        `批量操作完成：成功 ${changed.length} 项${failures.length > 0 ? `，失败 ${failures.length} 项` : ''}。${
          changed.length > 0 ? `\n${changed.slice(0, 20).map((item) => `- ${item.title}${item.to ? ` → ${item.to}` : ''}${item.due ? ` · ${item.due}` : ''}`).join('\n')}` : ''
        }`,
        result
      )
    })
  }))

  tools.push(defineTool({
    name: 'todo_automations',
    description:
      'Manage server-side automation rules for Microsoft To Do. Rules run at a wall-clock time or interval without the model: daily/weekly digest, reminder sweep, overdue rescheduling, keyword auto-categorization, weekly review task, auto-complete, or cleanup of completed tasks. action=list/create/update/delete/run. For create/update supply scheduleType (daily/weekly/interval) plus time/weekdays/everyMinutes, actionType, and actionConfig for the chosen action.',
    parameters: {
      action: { type: 'string', required: true, enum: ['list', 'create', 'update', 'delete', 'run'] },
      id: { type: 'string', description: '规则 id（update/delete/run 必填）' },
      name: { type: 'string', description: '规则名' },
      enabled: { type: 'boolean', description: '是否启用' },
      scheduleType: { type: 'string', enum: ['daily', 'weekly', 'interval'], description: '触发方式' },
      time: { type: 'string', description: 'daily/weekly 的 HH:mm' },
      weekdays: { type: 'array', items: { type: 'integer' }, description: 'weekly 的星期 1-7' },
      everyMinutes: { type: 'integer', description: 'interval 的分钟数（15-1440）' },
      actionType: {
        type: 'string',
        enum: ['digest', 'reminder_sweep', 'reschedule_overdue', 'auto_categorize', 'weekly_review', 'auto_complete', 'cleanup_completed'],
        description: '动作类型'
      },
      actionConfig: {
        type: 'object',
        additionalProperties: true,
        description: '动作参数。digest={period,today|week,saveAsTask,listId}；reminder_sweep={minutesBefore,windowHours}；reschedule_overdue={days,time,minutesBefore}；auto_categorize={matches:[{match,targetListId}]}；weekly_review={listId,maxSteps}；auto_complete={match,olderThanDays}；cleanup_completed={olderThanDays,confirm:true}'
      }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: '自动化规则', kind: 'other', rawInput: args }),
    execute: (args) => guard(async () => {
      if (args.action === 'list') {
        const rules = automations.list()
        const text = rules.length === 0
          ? '还没有自动化规则。'
          : rules.map((rule) => `- ${rule.name}：${rule.scheduleText} → ${rule.actionText}${rule.enabled ? '' : '（已停用）'}${rule.nextRunAt ? ` · 下次 ${new Date(rule.nextRunAt).toLocaleString('zh-CN')}` : ''}`).join('\n')
        return ok(text, { rules })
      }
      if (args.action === 'delete') {
        const removed = automations.remove(args.id)
        return ok(`已删除自动化「${removed.name}」。`, { removed })
      }
      if (args.action === 'run') {
        const result = await automations.runNow(args.id)
        return ok(`已运行「${result.name}」：${result.message || '完成'}`, { result })
      }
      const input = {}
      if (args.name !== undefined) input.name = args.name
      if (args.enabled !== undefined) input.enabled = args.enabled
      if (args.scheduleType !== undefined) {
        input.schedule = { type: args.scheduleType }
        if (args.time !== undefined) input.schedule.time = args.time
        if (args.weekdays !== undefined) input.schedule.weekdays = args.weekdays
        if (args.everyMinutes !== undefined) input.schedule.everyMinutes = args.everyMinutes
      }
      if (args.actionType !== undefined) {
        input.action = { type: args.actionType, ...(args.actionConfig ?? {}) }
      }
      if (args.action === 'update') {
        const rule = automations.update(args.id, input)
        return ok(`已更新自动化「${rule.name}」。`, { rule: automations.list().find((item) => item.id === rule.id) })
      }
      const rule = automations.create(input)
      const view = automations.list().find((item) => item.id === rule.id)
      return ok(`已创建自动化「${rule.name}」：${view?.scheduleText} → ${view?.actionText}`, { rule: view })
    })
  }))

  tools.push(defineTool({
    name: 'todo_open',
    description:
      'Open Microsoft To Do or the plugin’s browser console on the user’s computer, and return the LAN URL (with QR-friendly access token) for their phone. target=console opens this plugin’s management console; target=todo opens the desktop To Do app (ms-to-do://) or the To Do web app when useApp/app is false. device=pc opens locally; device=phone only returns the phone URL; auto opens locally and also returns the phone URL.',
    parameters: {
      target: { type: 'string', enum: ['console', 'todo'], description: '打开控制台或 Microsoft To Do' },
      device: { type: 'string', enum: ['auto', 'pc', 'phone'], description: 'auto（默认）=电脑打开并返回手机链接；pc=只电脑；phone=只返回手机链接' },
      open: { type: 'boolean', description: '是否在电脑上真的打开，默认 true' },
      useApp: { type: 'boolean', description: 'target=todo 时优先打开桌面/手机 To Do 应用（ms-to-do://），默认 true；false 则打开网页版' }
    },
    output: OUTPUT,
    presentCall: (args) => ({ card: 'generic', title: `打开${args.target === 'todo' ? ' Microsoft To Do' : '待办控制台'}`, kind: 'other' }),
    execute: (args) => guard(async () => {
      const target = args.target ?? 'console'
      const device = args.device ?? 'auto'
      const shouldOpen = args.open !== false && device !== 'phone'
      const console = getConsole()
      if (target === 'todo') {
        const web = 'https://to-do.office.com/tasks/'
        const app = 'ms-to-do://'
        const wantApp = args.useApp !== false
        const destination = wantApp ? app : web
        let opened = false
        let openError = null
        let fellBackToWeb = false
        if (shouldOpen) {
          try {
            await openExternal(destination)
            opened = true
          } catch (error) {
            openError = error instanceof Error ? error.message : String(error)
            // 应用没装时退回网页版
            if (wantApp) {
              try {
                await openExternal(web)
                opened = true
                fellBackToWeb = true
                openError = null
              } catch (fallbackError) {
                openError = fallbackError instanceof Error ? fallbackError.message : String(fallbackError)
              }
            }
          }
        }
        const lines = []
        if (wantApp) {
          lines.push(`To Do 应用：${app}`)
          lines.push(`To Do 网页：${web}`)
          if (opened && !fellBackToWeb) lines.push('已在电脑上打开 Microsoft To Do 应用。')
          if (fellBackToWeb) lines.push('没找到桌面应用，已在浏览器打开网页版。')
        } else {
          lines.push(`To Do 网页：${web}`)
          if (opened) lines.push('已在电脑浏览器打开网页版。')
        }
        if (openError) lines.push(`自动打开失败：${openError}`)
        if (device !== 'phone') lines.push('此插件与你电脑上的 To Do 共用同一份微软数据，改动会自动同步。')
        return ok(lines.join('\n'), { web, app, opened, fellBackToWeb, openError })
      }
      if (console.running !== true) {
        return fail('console_unavailable', `控制台未启动${console.error ? `：${console.error}` : ''}。请检查端口是否被占用。`, { console })
      }
      const phoneUrl = console.urls?.lan?.[0] ?? console.urls?.loopback
      const pcUrl = console.urls?.loopback
      let opened = false
      let openError = null
      if (shouldOpen) {
        try {
          await openExternal(pcUrl)
          opened = true
        } catch (error) {
          openError = error instanceof Error ? error.message : String(error)
        }
      }
      const lines = []
      if (device !== 'phone') {
        lines.push(`电脑控制台：${pcUrl}`)
        if (opened) lines.push('已在电脑浏览器打开。')
        if (openError) lines.push(`自动打开失败：${openError}，请手动复制上面的链接。`)
      }
      if (device !== 'pc') {
        lines.push(`手机控制台：${phoneUrl}`)
        lines.push('用手机相机扫描控制台里的二维码即可（链接包含访问令牌，请勿分享给他人）。')
      }
      return ok(lines.join('\n'), { pcUrl, phoneUrl, console, opened, openError })
    })
  }))

  return tools
}
