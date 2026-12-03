/**
 * Microsoft To Do 领域服务：清单（分类）、任务、提醒、摘要、批量操作。
 * 所有 Graph 细节收在这里，工具层只拿到结构化结果。
 * @module dsh-microsoft-todo/service
 */

import {
  addLocalDays,
  formatDateTime,
  fromGraphDateTime,
  humanDateTime,
  localDateKey,
  localParts,
  normalizeTimeZone,
  parseDateTimeInput,
  parseTimeOfDay,
  startOfLocalDay,
  toGraphDateTime,
  zonedToEpoch
} from './dates.js'
import { AuthRequiredError } from './auth.js'
import { GraphError } from './graph.js'

const TASK_SELECT = [
  'id',
  'title',
  'status',
  'importance',
  'dueDateTime',
  'reminderDateTime',
  'isReminderOn',
  'completedDateTime',
  'createdDateTime',
  'lastModifiedDateTime',
  'categories',
  'recurrence',
  'body'
].join(',')

const LIST_SELECT = 'id,displayName,wellknownListName,isOwner,isShared'
const CACHE_TTL_MS = 15000
const MAX_PAGES = 6
const MAX_TASKS = 600
const DEFAULT_TASK_LIMIT = 60
const IMPORTANCE = new Set(['low', 'normal', 'high'])
const STATUS = new Set(['notStarted', 'inProgress', 'completed', 'waitingOnOthers', 'deferred'])
const WEEKDAY_NAMES = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday']

export class NotFoundError extends Error {
  constructor(message) {
    super(message)
    this.name = 'NotFoundError'
    this.code = 'not_found'
  }
}

export class ValidationError extends Error {
  constructor(message) {
    super(message)
    this.name = 'ValidationError'
    this.code = 'invalid_input'
  }
}

function decodeEntities(text) {
  return text
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
}

/** 把 To Do 的 HTML 备注转成适合模型/终端阅读的纯文本。 */
export function stripHtml(html) {
  if (typeof html !== 'string' || html === '') return ''
  return decodeEntities(
    html
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/(p|div|li|h[1-6])>/gi, '\n')
      .replace(/<li[^>]*>/gi, '- ')
      .replace(/<[^>]+>/g, '')
  )
    .replace(/\r\n?/g, '\n')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}

function clampInt(value, min, max, fallback) {
  const n = Number(value)
  if (!Number.isFinite(n)) return fallback
  return Math.min(max, Math.max(min, Math.trunc(n)))
}

async function mapLimit(items, limit, fn) {
  const results = new Array(items.length)
  let index = 0
  async function worker() {
    for (;;) {
      const current = index
      index += 1
      if (current >= items.length) return
      results[current] = await fn(items[current], current)
    }
  }
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, worker))
  return results
}

function weekdayName(isoWeekday) {
  const map = { 1: 'monday', 2: 'tuesday', 3: 'wednesday', 4: 'thursday', 5: 'friday', 6: 'saturday', 7: 'sunday' }
  return map[isoWeekday]
}

export class TodoService {
  constructor({ graph, auth, config, stateStore, logger }) {
    this.graph = graph
    this.auth = auth
    this.config = config
    this.stateStore = stateStore
    this.logger = logger
    this.timeZone = normalizeTimeZone(config.timeZone)
    this.taskLimit = clampInt(config.taskLimit, 50, 1000, 400)
    this.cache = {
      lists: { at: 0, value: null },
      tasks: new Map()
    }
  }

  get timeZoneName() {
    return this.timeZone
  }

  assertConnected() {
    if (!this.auth.signedIn) {
      throw new AuthRequiredError('还没有登录 Microsoft 账号，请先完成设备码登录。', this.auth.status())
    }
  }

  invalidate(listId) {
    this.cache.lists.at = 0
    if (listId === undefined) this.cache.tasks.clear()
    else this.cache.tasks.delete(listId)
  }

  /** 所有清单（To Do 里的一级分类）。 */
  async listLists({ force = false } = {}) {
    this.assertConnected()
    if (!force && this.cache.lists.value !== null && Date.now() - this.cache.lists.at < CACHE_TTL_MS) {
      return this.cache.lists.value
    }
    const body = await this.graph.get('/me/todo/lists', {
      query: { $top: 100, $select: LIST_SELECT }
    })
    const lists = Array.isArray(body?.value)
      ? body.value.map((raw) => ({
          id: String(raw.id),
          name: String(raw.displayName ?? '(未命名清单)'),
          wellknown: typeof raw.wellknownListName === 'string' ? raw.wellknownListName : 'none',
          isOwner: raw.isOwner !== false,
          isShared: raw.isShared === true
        }))
      : []
    lists.sort((a, b) => {
      if (a.wellknown === 'defaultList' && b.wellknown !== 'defaultList') return -1
      if (b.wellknown === 'defaultList' && a.wellknown !== 'defaultList') return 1
      return 0
    })
    this.cache.lists = { at: Date.now(), value: lists }
    return lists
  }

  async resolveList(ref, { force = false } = {}) {
    const lists = await this.listLists({ force })
    if (lists.length === 0) throw new NotFoundError('账号里还没有任何清单。')
    if (ref === undefined || ref === null || String(ref).trim() === '') {
      const fallback = lists.find((list) => list.wellknown === 'defaultList') ?? lists[0]
      return fallback
    }
    const text = String(ref).trim()
    const byId = lists.find((list) => list.id === text)
    if (byId !== undefined) return byId
    const lower = text.toLowerCase()
    const byName = lists.find((list) => list.name.trim().toLowerCase() === lower)
    if (byName !== undefined) return byName
    const partial = lists.filter((list) => list.name.toLowerCase().includes(lower))
    if (partial.length === 1) return partial[0]
    throw new NotFoundError(
      `找不到清单「${text}」。现有清单：${lists.map((list) => list.name).join('、')}`
    )
  }

  async fetchTasksRaw(list, { force = false } = {}) {
    this.assertConnected()
    const cached = this.cache.tasks.get(list.id)
    if (!force && cached !== undefined && Date.now() - cached.at < CACHE_TTL_MS) return cached.tasks
    const tasks = []
    let path = `/me/todo/lists/${encodeURIComponent(list.id)}/tasks`
    let query = { $top: 100, $select: TASK_SELECT, $expand: 'checklistItems' }
    let usedExpand = true
    let pages = 0
    while (path !== '' && pages < MAX_PAGES && tasks.length < MAX_TASKS) {
      pages += 1
      let body
      try {
        body = await this.graph.get(path, { query })
      } catch (error) {
        // 某些租户不支持 $expand=checklistItems：降级为不带子步骤，别让整个列表读取失败。
        if (usedExpand && error instanceof GraphError && error.status === 400) {
          usedExpand = false
          path = `/me/todo/lists/${encodeURIComponent(list.id)}/tasks`
          query = { $top: 100, $select: TASK_SELECT }
          pages -= 1
          continue
        }
        throw error
      }
      for (const item of Array.isArray(body?.value) ? body.value : []) {
        tasks.push(this.normalizeTask(item, list))
        if (tasks.length >= MAX_TASKS) break
      }
      const next = typeof body?.['@odata.nextLink'] === 'string' ? body['@odata.nextLink'] : ''
      path = next
      query = undefined
      if (next === '') break
    }
    this.cache.tasks.set(list.id, { at: Date.now(), tasks })
    return tasks
  }

  /** Graph task → 稳定的视图对象。 */
  normalizeTask(raw, list) {
    const dueEpoch = fromGraphDateTime(raw.dueDateTime, this.timeZone)
    const reminderEpoch = fromGraphDateTime(raw.reminderDateTime, this.timeZone)
    const completedEpoch = fromGraphDateTime(raw.completedDateTime, this.timeZone)
    const createdEpoch = fromGraphDateTime(raw.createdDateTime, this.timeZone)
    const updatedEpoch = fromGraphDateTime(raw.lastModifiedDateTime, this.timeZone)
    const stepsRaw = Array.isArray(raw.checklistItems)
      ? raw.checklistItems
      : Array.isArray(raw.checklistItems?.value)
        ? raw.checklistItems.value
        : []
    return {
      id: String(raw.id),
      listId: list.id,
      listName: list.name,
      title: String(raw.title ?? '(无标题)'),
      status: String(raw.status ?? 'notStarted'),
      completed: raw.status === 'completed',
      importance: String(raw.importance ?? 'normal'),
      isReminderOn: raw.isReminderOn === true,
      due: dueEpoch === null
        ? null
        : {
            epoch: dueEpoch,
            text: humanDateTime(dueEpoch, this.timeZone),
            full: formatDateTime(dueEpoch, this.timeZone),
            graph: raw.dueDateTime
          },
      reminder: reminderEpoch === null
        ? null
        : {
            epoch: reminderEpoch,
            text: humanDateTime(reminderEpoch, this.timeZone),
            full: formatDateTime(reminderEpoch, this.timeZone),
            graph: raw.reminderDateTime
          },
      completedAt: completedEpoch === null ? null : formatDateTime(completedEpoch, this.timeZone),
      createdAt: createdEpoch === null ? null : formatDateTime(createdEpoch, this.timeZone),
      updatedAt: updatedEpoch === null ? null : formatDateTime(updatedEpoch, this.timeZone),
      categories: Array.isArray(raw.categories) ? raw.categories.map(String) : [],
      recurrence: raw.recurrence ?? null,
      overdue: raw.status !== 'completed' && dueEpoch !== null && localDateKey(dueEpoch, this.timeZone) < localDateKey(Date.now(), this.timeZone),
      dueToday: raw.status !== 'completed' && dueEpoch !== null && localDateKey(dueEpoch, this.timeZone) === localDateKey(Date.now(), this.timeZone),
      notes: stripHtml(raw.body?.content ?? '').slice(0, 8000),
      steps: stepsRaw.map((step) => ({
        id: String(step.id ?? ''),
        title: String(step.displayName ?? ''),
        checked: step.isChecked === true
      }))
    }
  }

  async ensureFreshTask(taskId) {
    const lists = await this.listLists()
    for (const list of lists) {
      const tasks = await this.fetchTasksRaw(list, { force: true })
      const found = tasks.find((task) => task.id === taskId)
      if (found !== undefined) return found
    }
    throw new NotFoundError(`找不到任务 ${taskId}（可能已删除）。`)
  }

  async findTask(taskId, listRef) {
    if (typeof taskId !== 'string' || taskId.trim() === '') throw new ValidationError('必须提供 taskId')
    if (listRef !== undefined && listRef !== null && String(listRef).trim() !== '') {
      const list = await this.resolveList(listRef)
      const tasks = await this.fetchTasksRaw(list)
      const found = tasks.find((task) => task.id === taskId)
      if (found !== undefined) return found
      // 缓存可能过期；强制刷新一次再找。
      const fresh = await this.fetchTasksRaw(list, { force: true })
      const retried = fresh.find((task) => task.id === taskId)
      if (retried !== undefined) return retried
      throw new NotFoundError(`清单「${list.name}」里找不到任务 ${taskId}。`)
    }
    const lists = await this.listLists()
    for (const list of lists) {
      const tasks = await this.fetchTasksRaw(list)
      const found = tasks.find((task) => task.id === taskId)
      if (found !== undefined) return found
    }
    for (const list of lists) {
      const tasks = await this.fetchTasksRaw(list, { force: true })
      const found = tasks.find((task) => task.id === taskId)
      if (found !== undefined) return found
    }
    throw new NotFoundError(`在所有清单里都找不到任务 ${taskId}（可能已删除）。`)
  }

  /** 全部未完成任务（跨清单），供摘要/自动化使用。 */
  async allTasks({ includeCompleted = true, force = false } = {}) {
    const lists = await this.listLists({ force })
    const perList = await mapLimit(lists, 4, async (list) => {
      try {
        return await this.fetchTasksRaw(list, { force })
      } catch (error) {
        if (error instanceof AuthRequiredError || (error instanceof GraphError && error.status === 401)) throw error
        if (this.logger?.warn !== undefined) {
          this.logger.warn(`读取清单「${list.name}」失败:`, error instanceof Error ? error.message : error)
        }
        return []
      }
    })
    const tasks = perList.flat()
    return includeCompleted ? tasks : tasks.filter((task) => !task.completed)
  }

  /**
   * 查询任务。
   * @param {object} input
   */
  async queryTasks({ view = 'open', listId, listName, search, limit = DEFAULT_TASK_LIMIT, now = Date.now() } = {}) {
    const lists = await this.listLists()
    let scopedLists = lists
    if (listId !== undefined || listName !== undefined) {
      const list = await this.resolveList(listId ?? listName)
      scopedLists = [list]
    }
    const perList = await mapLimit(scopedLists, 4, (list) => this.fetchTasksRaw(list))
    let tasks = perList.flat()
    const todayKey = localDateKey(now, this.timeZone)
    const todayStart = startOfLocalDay(now, this.timeZone)
    const weekEnd = addLocalDays(todayStart, 7, this.timeZone)
    const normalizedView = String(view ?? 'open').toLowerCase()

    if (normalizedView === 'today') {
      tasks = tasks.filter((task) => !task.completed && task.due !== null && localDateKey(task.due.epoch, this.timeZone) === todayKey)
    } else if (normalizedView === 'overdue') {
      tasks = tasks.filter((task) => !task.completed && task.due !== null && task.due.epoch < todayStart)
    } else if (normalizedView === 'upcoming') {
      tasks = tasks.filter((task) => !task.completed && task.due !== null && task.due.epoch >= todayStart && task.due.epoch < weekEnd)
    } else if (normalizedView === 'completed') {
      tasks = tasks.filter((task) => task.completed)
    } else if (normalizedView === 'no_date') {
      tasks = tasks.filter((task) => !task.completed && task.due === null)
    } else if (normalizedView === 'all') {
      // keep everything
    } else {
      tasks = tasks.filter((task) => !task.completed)
    }

    if (typeof search === 'string' && search.trim() !== '') {
      const needle = search.trim().toLowerCase()
      tasks = tasks.filter((task) =>
        task.title.toLowerCase().includes(needle) ||
        task.notes.toLowerCase().includes(needle) ||
        task.steps.some((step) => step.title.toLowerCase().includes(needle)) ||
        task.categories.some((category) => category.toLowerCase().includes(needle)) ||
        task.listName.toLowerCase().includes(needle)
      )
    }

    tasks.sort((a, b) => {
      if (a.completed !== b.completed) return a.completed ? 1 : -1
      if (a.due === null && b.due !== null) return 1
      if (a.due !== null && b.due === null) return -1
      if (a.due !== null && b.due !== null && a.due.epoch !== b.due.epoch) return a.due.epoch - b.due.epoch
      if (a.completedAt !== null && b.completedAt !== null) return String(b.completedAt).localeCompare(String(a.completedAt))
      return String(b.updatedAt ?? '').localeCompare(String(a.updatedAt ?? ''))
    })

    const total = tasks.length
    const max = clampInt(limit, 1, 200, DEFAULT_TASK_LIMIT)
    return { tasks: tasks.slice(0, max), total, truncated: total > max, lists: scopedLists }
  }

  /** 清单 + 统计，用于控制台首页。 */
  async overview({ now = Date.now() } = {}) {
    const lists = await this.listLists()
    const todayStart = startOfLocalDay(now, this.timeZone)
    const todayKey = localDateKey(now, this.timeZone)
    const rows = await mapLimit(lists, 4, async (list) => {
      let tasks = []
      try {
        tasks = await this.fetchTasksRaw(list)
      } catch (error) {
        if (this.logger?.warn !== undefined) {
          this.logger.warn(`读取清单「${list.name}」失败:`, error instanceof Error ? error.message : error)
        }
      }
      const incomplete = tasks.filter((task) => !task.completed)
      return {
        ...list,
        counts: {
          total: tasks.length,
          open: incomplete.length,
          today: incomplete.filter((task) => task.due !== null && localDateKey(task.due.epoch, this.timeZone) === todayKey).length,
          overdue: incomplete.filter((task) => task.due !== null && task.due.epoch < todayStart).length,
          completed: tasks.filter((task) => task.completed).length
        }
      }
    })
    const totals = rows.reduce(
      (acc, row) => {
        acc.lists += 1
        acc.open += row.counts.open
        acc.today += row.counts.today
        acc.overdue += row.counts.overdue
        acc.completed += row.counts.completed
        return acc
      },
      { lists: 0, open: 0, today: 0, overdue: 0, completed: 0 }
    )
    return { lists: rows, totals }
  }

  // ---------------------------------------------------------------------------
  // 清单写操作
  // ---------------------------------------------------------------------------

  async createList(name) {
    const displayName = String(name ?? '').trim()
    if (displayName === '') throw new ValidationError('清单名不能为空')
    if (displayName.length > 100) throw new ValidationError('清单名最长 100 个字符')
    const body = await this.graph.post('/me/todo/lists', { displayName })
    this.invalidate()
    return {
      id: String(body.id),
      name: String(body.displayName ?? displayName),
      wellknown: String(body.wellknownListName ?? 'none'),
      isOwner: body.isOwner !== false,
      isShared: body.isShared === true
    }
  }

  async renameList(listRef, name) {
    const list = await this.resolveList(listRef)
    const displayName = String(name ?? '').trim()
    if (displayName === '') throw new ValidationError('新清单名不能为空')
    const body = await this.graph.patch(`/me/todo/lists/${encodeURIComponent(list.id)}`, { displayName })
    this.invalidate()
    return { id: list.id, name: String(body?.displayName ?? displayName) }
  }

  async deleteList(listRef) {
    const list = await this.resolveList(listRef)
    await this.graph.delete(`/me/todo/lists/${encodeURIComponent(list.id)}`)
    this.invalidate()
    return { id: list.id, name: list.name }
  }

  // ---------------------------------------------------------------------------
  // 任务写操作
  // ---------------------------------------------------------------------------

  buildRecurrence(input, dueEpoch) {
    const repeat = typeof input.repeat === 'string' ? input.repeat.toLowerCase() : ''
    if (repeat === '' || repeat === 'none' || repeat === 'never') return undefined
    if (dueEpoch === null || dueEpoch === undefined) {
      throw new ValidationError('设置重复任务时必须同时给出截止日期（due）。')
    }
    const interval = clampInt(input.repeatInterval, 1, 365, 1)
    const p = localParts(dueEpoch, this.timeZone)
    const pattern = { interval }
    if (repeat === 'daily') pattern.type = 'daily'
    else if (repeat === 'weekly') {
      pattern.type = 'weekly'
      const days = Array.isArray(input.repeatWeekdays) && input.repeatWeekdays.length > 0
        ? input.repeatWeekdays.map((day) => weekdayName(Number(day))).filter(Boolean)
        : [WEEKDAY_NAMES[p.weekday % 7]]
      pattern.daysOfWeek = days
      pattern.firstDayOfWeek = 'monday'
    } else if (repeat === 'monthly') {
      pattern.type = 'absoluteMonthly'
      pattern.dayOfMonth = p.day
    } else if (repeat === 'yearly') {
      pattern.type = 'absoluteYearly'
      pattern.dayOfMonth = p.day
      pattern.month = p.month
    } else {
      throw new ValidationError(`不支持的重复类型：${repeat}（可用 daily / weekly / monthly / yearly）`)
    }
    const endDate = typeof input.repeatEndDate === 'string' ? input.repeatEndDate.trim() : ''
    const range = endDate === '' ? { type: 'noEnd' } : { type: 'endDate', endDate }
    return { pattern, range }
  }

  normalizeImportance(value) {
    if (value === undefined || value === null || value === '') return undefined
    const text = String(value).toLowerCase()
    if (!IMPORTANCE.has(text)) throw new ValidationError('importance 只能是 low / normal / high')
    return text
  }

  normalizeCategories(value) {
    if (value === undefined || value === null) return undefined
    if (!Array.isArray(value)) throw new ValidationError('categories 必须是字符串数组')
    return [...new Set(value.map((item) => String(item).trim()).filter(Boolean))].slice(0, 25)
  }

  async createTask(input) {
    const title = String(input.title ?? '').trim()
    if (title === '') throw new ValidationError('任务标题不能为空')
    if (title.length > 255) throw new ValidationError('任务标题最长 255 个字符')
    const list = await this.resolveList(input.listId ?? input.listName)
    const due = parseDateTimeInput(input.due, this.timeZone)
    const reminderInput = parseDateTimeInput(input.reminder, this.timeZone)
    let reminderEpoch = reminderInput?.epoch ?? null
    const minutesBefore = Number(input.remindMinutesBefore)
    if (reminderEpoch === null && due !== null && Number.isFinite(minutesBefore) && minutesBefore > 0) {
      reminderEpoch = due.epoch - Math.min(525600, Math.trunc(minutesBefore)) * 60000
    }
    if (reminderEpoch !== null && reminderEpoch <= Date.now()) {
      reminderEpoch = Date.now() + 60000
    }
    const recurrence = this.buildRecurrence(input, due?.epoch ?? null)
    const payload = {
      title,
      ...(typeof input.notes === 'string' && input.notes.trim() !== ''
        ? { body: { content: input.notes, contentType: 'text' } }
        : {}),
      ...(due === null ? {} : { dueDateTime: toGraphDateTime(due.epoch, this.timeZone) }),
      ...(reminderEpoch === null
        ? {}
        : { isReminderOn: true, reminderDateTime: toGraphDateTime(reminderEpoch, this.timeZone) }),
      ...(this.normalizeImportance(input.importance) === undefined
        ? {}
        : { importance: this.normalizeImportance(input.importance) }),
      ...(this.normalizeCategories(input.categories) === undefined
        ? {}
        : { categories: this.normalizeCategories(input.categories) }),
      ...(recurrence === undefined ? {} : { recurrence })
    }
    const created = await this.graph.post(`/me/todo/lists/${encodeURIComponent(list.id)}/tasks`, payload)
    const steps = Array.isArray(input.steps) ? input.steps.map((step) => String(step).trim()).filter(Boolean) : []
    if (steps.length > 0 && typeof created?.id === 'string') {
      await this.addSteps(list.id, created.id, steps)
    }
    this.invalidate(list.id)
    return this.findTask(created.id, list.id)
  }

  async addSteps(listId, taskId, steps) {
    for (const step of steps.slice(0, 30)) {
      await this.graph.post(
        `/me/todo/lists/${encodeURIComponent(listId)}/tasks/${encodeURIComponent(taskId)}/checklistItems`,
        { displayName: step }
      )
    }
  }

  async moveTask(task, destinationList) {
    const payload = {
      title: task.title,
      ...(task.notes === '' ? {} : { body: { content: task.notes, contentType: 'text' } }),
      ...(task.due === null ? {} : { dueDateTime: task.due.graph }),
      ...(task.reminder === null ? {} : { reminderDateTime: task.reminder.graph, isReminderOn: task.isReminderOn }),
      ...(task.importance === 'normal' ? {} : { importance: task.importance }),
      ...(task.categories.length === 0 ? {} : { categories: task.categories }),
      ...(task.recurrence === null ? {} : { recurrence: task.recurrence })
    }
    const created = await this.graph.post(
      `/me/todo/lists/${encodeURIComponent(destinationList.id)}/tasks`,
      payload
    )
    if (task.steps.length > 0 && typeof created?.id === 'string') {
      await this.addSteps(
        destinationList.id,
        created.id,
        task.steps.map((step) => step.title)
      )
    }
    if (task.completed && typeof created?.id === 'string') {
      await this.graph.patch(
        `/me/todo/lists/${encodeURIComponent(destinationList.id)}/tasks/${encodeURIComponent(created.id)}`,
        { status: 'completed' }
      )
    }
    await this.graph.delete(`/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`)
    this.invalidate()
    return this.findTask(created.id, destinationList.id)
  }

  async updateTask(taskId, input = {}) {
    const task = await this.findTask(taskId, input.listId ?? input.listName)
    if (input.moveToListId !== undefined || input.moveToListName !== undefined) {
      const destination = await this.resolveList(input.moveToListId ?? input.moveToListName)
      if (destination.id !== task.listId) {
        const moved = await this.moveTask(task, destination)
        const rest = { ...input }
        delete rest.moveToListId
        delete rest.moveToListName
        delete rest.listId
        delete rest.listName
        if (Object.keys(rest).some((key) => rest[key] !== undefined)) {
          return this.updateTask(moved.id, { ...rest, listId: destination.id })
        }
        return moved
      }
    }

    const payload = {}
    if (input.title !== undefined) {
      const title = String(input.title).trim()
      if (title === '') throw new ValidationError('任务标题不能为空')
      payload.title = title
    }
    if (input.notes !== undefined) payload.body = { content: String(input.notes), contentType: 'text' }
    if (input.importance !== undefined) payload.importance = this.normalizeImportance(input.importance)
    if (input.categories !== undefined) payload.categories = this.normalizeCategories(input.categories)

    let dueEpoch = task.due?.epoch ?? null
    if (input.clearDue === true) {
      payload.dueDateTime = null
      dueEpoch = null
    } else if (input.due !== undefined) {
      const due = parseDateTimeInput(input.due, this.timeZone)
      if (due === null) throw new ValidationError('无法解析截止日期（due）')
      payload.dueDateTime = toGraphDateTime(due.epoch, this.timeZone)
      dueEpoch = due.epoch
    }

    if (input.clearReminder === true) {
      payload.isReminderOn = false
      payload.reminderDateTime = null
    } else if (input.remindMinutesBefore !== undefined) {
      const minutes = Number(input.remindMinutesBefore)
      if (!Number.isFinite(minutes) || minutes <= 0) throw new ValidationError('remindMinutesBefore 必须是正数分钟')
      if (dueEpoch === null) throw new ValidationError('设置提前提醒需要任务有截止日期（due）')
      payload.isReminderOn = true
      payload.reminderDateTime = toGraphDateTime(Math.max(Date.now() + 60000, dueEpoch - minutes * 60000), this.timeZone)
    } else if (input.reminder !== undefined) {
      const reminder = parseDateTimeInput(input.reminder, this.timeZone)
      if (reminder === null) throw new ValidationError('无法解析提醒时间（reminder）')
      payload.isReminderOn = true
      payload.reminderDateTime = toGraphDateTime(Math.max(Date.now() + 60000, reminder.epoch), this.timeZone)
    }

    if (input.recurrence === null || input.clearRecurrence === true) {
      payload.recurrence = null
    } else {
      const recurrence = this.buildRecurrence(input, dueEpoch)
      if (recurrence !== undefined) payload.recurrence = recurrence
    }

    if (input.status !== undefined) {
      const status = String(input.status)
      if (!STATUS.has(status)) throw new ValidationError(`status 只能是 ${[...STATUS].join(' / ')}`)
      payload.status = status
    }
    if (input.complete === true) payload.status = 'completed'
    if (input.complete === false) payload.status = 'notStarted'

    if (Object.keys(payload).length > 0) {
      await this.graph.patch(
        `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
        payload
      )
      this.invalidate(task.listId)
    }
    if (Array.isArray(input.addSteps) && input.addSteps.length > 0) {
      await this.addSteps(task.listId, task.id, input.addSteps.map(String).filter(Boolean))
      this.invalidate(task.listId)
    }
    return this.findTask(task.id, task.listId)
  }

  async deleteTask(taskId, listRef) {
    const task = await this.findTask(taskId, listRef)
    await this.graph.delete(`/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`)
    this.invalidate(task.listId)
    return { id: task.id, title: task.title, listId: task.listId, listName: task.listName }
  }

  async setReminder(taskId, listRef, { reminder, minutesBefore, clear = false } = {}) {
    const task = await this.findTask(taskId, listRef)
    if (clear) {
      await this.graph.patch(
        `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
        { isReminderOn: false, reminderDateTime: null }
      )
      this.invalidate(task.listId)
      return { ...(await this.findTask(task.id, task.listId)), changed: true }
    }
    let epoch = parseDateTimeInput(reminder, this.timeZone)?.epoch ?? null
    if (epoch === null && minutesBefore !== undefined) {
      if (task.due === null) throw new ValidationError('任务没有截止日期，无法按“提前 N 分钟”设置提醒。')
      epoch = task.due.epoch - clampInt(minutesBefore, 1, 525600, 60) * 60000
    }
    if (epoch === null) throw new ValidationError('请提供 reminder 时间或 minutesBefore')
    const clamped = epoch <= Date.now() ? Date.now() + 60000 : epoch
    await this.graph.patch(
      `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
      { isReminderOn: true, reminderDateTime: toGraphDateTime(clamped, this.timeZone) }
    )
    this.invalidate(task.listId)
    return { ...(await this.findTask(task.id, task.listId)), changed: true, clamped: clamped !== epoch }
  }

  /** 给“有截止日期但没有有效提醒”的任务批量补提醒。 */
  async sweepReminders({ minutesBefore = 60, windowHours = 48, listIds } = {}) {
    const now = Date.now()
    const windowEnd = now + clampInt(windowHours, 1, 24 * 30, 48) * 3600000
    const minutes = clampInt(minutesBefore, 1, 525600, 60)
    let tasks = await this.allTasks({ includeCompleted: false, force: true })
    if (Array.isArray(listIds) && listIds.length > 0) {
      const ids = new Set(listIds.map(String))
      tasks = tasks.filter((task) => ids.has(task.listId) || ids.has(task.listName))
    }
    const candidates = tasks.filter((task) => task.due !== null && task.due.epoch <= windowEnd)
    const changes = []
    const failures = []
    for (const task of candidates) {
      const target = Math.max(now + 60000, task.due.epoch - minutes * 60000)
      const hasValid = task.isReminderOn && task.reminder !== null && task.reminder.epoch > now &&
        Math.abs(task.reminder.epoch - target) < 5 * 60000
      if (hasValid) continue
      try {
        await this.graph.patch(
          `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
          { isReminderOn: true, reminderDateTime: toGraphDateTime(target, this.timeZone) }
        )
        changes.push({
          id: task.id,
          title: task.title,
          listId: task.listId,
          listName: task.listName,
          due: task.due.full,
          reminder: formatDateTime(target, this.timeZone)
        })
      } catch (error) {
        failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
      }
    }
    if (changes.length > 0) this.invalidate()
    return { scanned: candidates.length, changed: changes, failures }
  }

  /** 逾期任务顺延：把截止日期改到目标日的指定钟点。 */
  async rescheduleOverdue({ days = 0, time = '09:00', minutesBefore, listIds } = {}) {
    const now = Date.now()
    const todayStart = startOfLocalDay(now, this.timeZone)
    const clock = parseTimeOfDay(time) ?? { hour: 9, minute: 0, second: 0 }
    const today = localParts(now, this.timeZone)
    const targetDay = addLocalDays(todayStart, clampInt(days, 0, 365, 0), this.timeZone)
    const targetParts = localParts(targetDay, this.timeZone)
    const targetEpoch = zonedToEpoch({ ...targetParts, ...clock }, this.timeZone)
    let tasks = await this.allTasks({ includeCompleted: false, force: true })
    if (Array.isArray(listIds) && listIds.length > 0) {
      const ids = new Set(listIds.map(String))
      tasks = tasks.filter((task) => ids.has(task.listId) || ids.has(task.listName))
    }
    const overdue = tasks.filter((task) => task.due !== null && task.due.epoch < todayStart)
    const changes = []
    const failures = []
    for (const task of overdue) {
      const payload = { dueDateTime: toGraphDateTime(targetEpoch, this.timeZone) }
      if (minutesBefore !== undefined) {
        payload.isReminderOn = true
        payload.reminderDateTime = toGraphDateTime(
          Math.max(now + 60000, targetEpoch - clampInt(minutesBefore, 1, 525600, 30) * 60000),
          this.timeZone
        )
      }
      try {
        await this.graph.patch(
          `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
          payload
        )
        changes.push({
          id: task.id,
          title: task.title,
          listId: task.listId,
          listName: task.listName,
          from: task.due.full,
          to: formatDateTime(targetEpoch, this.timeZone)
        })
      } catch (error) {
        failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
      }
    }
    if (changes.length > 0) this.invalidate()
    return { scanned: overdue.length, changed: changes, failures, target: formatDateTime(targetEpoch, this.timeZone) }
  }

  /** 关键词自动归类：把匹配任务移动到目标清单。 */
  async autoCategorize({ matches = [], listIds, dryRun = false } = {}) {
    const rules = matches
      .map((rule) => ({
        match: String(rule.match ?? '').trim().toLowerCase(),
        targetListId: rule.targetListId ?? rule.targetListName
      }))
      .filter((rule) => rule.match !== '' && rule.targetListId !== undefined)
    if (rules.length === 0) throw new ValidationError('至少提供一条 {match, targetListId} 归类规则')
    const destinations = new Map()
    for (const rule of rules) {
      if (!destinations.has(String(rule.targetListId))) {
        destinations.set(String(rule.targetListId), await this.resolveList(rule.targetListId))
      }
    }
    let tasks = await this.allTasks({ includeCompleted: false, force: true })
    if (Array.isArray(listIds) && listIds.length > 0) {
      const ids = new Set(listIds.map(String))
      tasks = tasks.filter((task) => ids.has(task.listId) || ids.has(task.listName))
    }
    const planned = []
    for (const task of tasks) {
      const text = `${task.title}\n${task.notes}`.toLowerCase()
      const rule = rules.find((candidate) => text.includes(candidate.match))
      if (rule === undefined) continue
      const destination = destinations.get(String(rule.targetListId))
      if (destination.id === task.listId) continue
      planned.push({ task, destination })
    }
    if (dryRun) {
      return {
        dryRun: true,
        planned: planned.map(({ task, destination }) => ({
          id: task.id,
          title: task.title,
          from: task.listName,
          to: destination.name
        }))
      }
    }
    const moved = []
    const failures = []
    for (const { task, destination } of planned.slice(0, 100)) {
      try {
        const next = await this.moveTask(task, destination)
        moved.push({ id: next.id, title: next.title, from: task.listName, to: destination.name })
      } catch (error) {
        failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
      }
    }
    this.invalidate()
    return { planned: planned.length, moved, failures }
  }

  /** 自动完成：标题/备注匹配关键词且创建超过 N 天的未完成任务。 */
  async autoComplete({ match = '', olderThanDays = 14, listIds, dryRun = false } = {}) {
    const needle = String(match).trim().toLowerCase()
    if (needle === '') throw new ValidationError('自动完成必须提供 match 关键词')
    const cutoff = Date.now() - clampInt(olderThanDays, 0, 3650, 14) * 86400000
    let tasks = await this.allTasks({ includeCompleted: false, force: true })
    if (Array.isArray(listIds) && listIds.length > 0) {
      const ids = new Set(listIds.map(String))
      tasks = tasks.filter((task) => ids.has(task.listId) || ids.has(task.listName))
    }
    const planned = tasks.filter((task) => {
      const text = `${task.title}\n${task.notes}`.toLowerCase()
      if (!text.includes(needle)) return false
      const created = fromGraphDateTime(task.createdAt === null ? null : task.createdAt.replace(' ', 'T'), this.timeZone)
      return created === null || created <= cutoff
    })
    if (dryRun) return { dryRun: true, planned: planned.map((task) => ({ id: task.id, title: task.title, list: task.listName })) }
    const completed = []
    const failures = []
    for (const task of planned.slice(0, 100)) {
      try {
        await this.graph.patch(
          `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
          { status: 'completed' }
        )
        completed.push({ id: task.id, title: task.title })
      } catch (error) {
        failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
      }
    }
    this.invalidate()
    return { planned: planned.length, completed, failures }
  }

  /** 清理已完成任务（默认只预览）。 */
  async cleanupCompleted({ olderThanDays = 30, listIds, dryRun = true, confirm = false } = {}) {
    const cutoff = Date.now() - clampInt(olderThanDays, 0, 3650, 30) * 86400000
    let tasks = await this.allTasks({ includeCompleted: true, force: true })
    if (Array.isArray(listIds) && listIds.length > 0) {
      const ids = new Set(listIds.map(String))
      tasks = tasks.filter((task) => ids.has(task.listId) || ids.has(task.listName))
    }
    const planned = tasks.filter((task) => {
      if (!task.completed) return false
      const completedAt = task.completedAt === null
        ? null
        : parseDateTimeInput(task.completedAt, this.timeZone)?.epoch ?? null
      return completedAt === null || completedAt <= cutoff
    })
    if (dryRun || confirm !== true) {
      return { dryRun: true, planned: planned.map((task) => ({ id: task.id, title: task.title, list: task.listName })) }
    }
    const deleted = []
    const failures = []
    for (const task of planned.slice(0, 100)) {
      try {
        await this.graph.delete(
          `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`
        )
        deleted.push({ id: task.id, title: task.title })
      } catch (error) {
        failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
      }
    }
    this.invalidate()
    return { deleted, failures }
  }

  /** 批量操作：先按视图/清单/关键词筛，再统一执行。 */
  async batch({ filter = {}, op, params = {}, dryRun = false, confirm = false } = {}) {
    const action = String(op ?? '').toLowerCase()
    const allowed = new Set(['complete', 'delete', 'reschedule', 'move', 'remind'])
    if (!allowed.has(action)) throw new ValidationError(`不支持的批量操作：${op}`)
    if (action === 'delete' && confirm !== true) {
      throw new ValidationError('批量删除需要 confirm:true（先 dryRun 预览更稳妥）')
    }
    const query = await this.queryTasks({
      view: filter.view ?? 'open',
      listId: filter.listId,
      listName: filter.listName,
      search: filter.search,
      limit: clampInt(filter.limit, 1, 200, 200)
    })
    let tasks = query.tasks.filter((task) => (action === 'delete' ? true : !task.completed))
    if (Array.isArray(params.taskIds) && params.taskIds.length > 0) {
      const ids = new Set(params.taskIds.map(String))
      tasks = tasks.filter((task) => ids.has(task.id))
    }
    if (dryRun) {
      return {
        dryRun: true,
        op: action,
        total: tasks.length,
        tasks: tasks.map((task) => ({ id: task.id, title: task.title, list: task.listName, due: task.due?.text ?? null }))
      }
    }
    if (action === 'reschedule') {
      const days = clampInt(params.days, 0, 365, 0)
      const time = params.time ?? '09:00'
      const clock = parseTimeOfDay(time) ?? { hour: 9, minute: 0, second: 0 }
      const todayStart = startOfLocalDay(Date.now(), this.timeZone)
      const targetParts = localParts(addLocalDays(todayStart, days, this.timeZone), this.timeZone)
      const targetEpoch = zonedToEpoch({ ...targetParts, ...clock }, this.timeZone)
      const changed = []
      const failures = []
      for (const task of tasks) {
        try {
          const payload = { dueDateTime: toGraphDateTime(targetEpoch, this.timeZone) }
          if (params.minutesBefore !== undefined) {
            payload.isReminderOn = true
            payload.reminderDateTime = toGraphDateTime(
              Math.max(Date.now() + 60000, targetEpoch - clampInt(params.minutesBefore, 1, 525600, 30) * 60000),
              this.timeZone
            )
          }
          await this.graph.patch(
            `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
            payload
          )
          changed.push({ id: task.id, title: task.title, due: formatDateTime(targetEpoch, this.timeZone) })
        } catch (error) {
          failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
        }
      }
      this.invalidate()
      return { op: action, changed, failures }
    }
    if (action === 'move') {
      const destination = await this.resolveList(params.targetListId ?? params.targetListName)
      const moved = []
      const failures = []
      for (const task of tasks) {
        if (task.listId === destination.id) continue
        try {
          const next = await this.moveTask(task, destination)
          moved.push({ id: next.id, title: next.title, to: destination.name })
        } catch (error) {
          failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
        }
      }
      this.invalidate()
      return { op: action, moved, failures }
    }
    if (action === 'remind') {
      const changes = []
      const failures = []
      for (const task of tasks) {
        try {
          const next = await this.setReminder(task.id, task.listId, {
            minutesBefore: params.minutesBefore ?? 60,
            reminder: params.reminder
          })
          changes.push({ id: task.id, title: task.title, reminder: next.reminder?.text ?? null })
        } catch (error) {
          failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
        }
      }
      return { op: action, changed: changes, failures }
    }
    const results = []
    const failures = []
    for (const task of tasks) {
      try {
        if (action === 'complete') {
          await this.graph.patch(
            `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`,
            { status: 'completed' }
          )
          results.push({ id: task.id, title: task.title })
        } else if (action === 'delete') {
          await this.graph.delete(
            `/me/todo/lists/${encodeURIComponent(task.listId)}/tasks/${encodeURIComponent(task.id)}`
          )
          results.push({ id: task.id, title: task.title })
        }
      } catch (error) {
        failures.push({ id: task.id, title: task.title, error: error instanceof Error ? error.message : String(error) })
      }
    }
    this.invalidate()
    return { op: action, changed: results, failures }
  }

  /** 今日/本周摘要。 */
  async digest({ period = 'today', now = Date.now() } = {}) {
    const tasks = await this.allTasks({ includeCompleted: true, force: true })
    const todayStart = startOfLocalDay(now, this.timeZone)
    const todayKey = localDateKey(now, this.timeZone)
    const weekEnd = addLocalDays(todayStart, 7, this.timeZone)
    const incomplete = tasks.filter((task) => !task.completed)
    const overdue = incomplete.filter((task) => task.due !== null && task.due.epoch < todayStart)
    const today = incomplete.filter((task) => task.due !== null && localDateKey(task.due.epoch, this.timeZone) === todayKey)
    const upcoming = incomplete.filter(
      (task) => task.due !== null && task.due.epoch >= todayStart && task.due.epoch < weekEnd
    )
    const completedToday = tasks.filter(
      (task) => task.completed && task.completedAt !== null && task.completedAt.startsWith(todayKey)
    )
    const noDate = incomplete.filter((task) => task.due === null)
    const focus = period === 'week' ? [...overdue, ...upcoming] : [...overdue, ...today]
    const unique = new Map()
    for (const task of focus) unique.set(task.id, task)
    const listNames = [...new Set([...unique.values()].map((task) => task.listName))]
    const groups = listNames.map((name) => ({
      name,
      tasks: [...unique.values()].filter((task) => task.listName === name)
    }))
    const p = localParts(now, this.timeZone)
    const title = period === 'week'
      ? `本周摘要 · ${p.month}月${p.day}日`
      : `今日摘要 · ${p.month}月${p.day}日`
    const lines = [title]
    lines.push(`逾期 ${overdue.length} · 今天 ${today.length} · 未来7天 ${upcoming.length} · 今日完成 ${completedToday.length}`)
    if (overdue.length > 0) {
      lines.push('')
      lines.push('⚠️ 逾期（优先处理）')
      for (const task of overdue.slice(0, 8)) {
        lines.push(`- ${task.title} — ${task.listName} · ${task.due.text}`)
      }
    }
    for (const group of groups) {
      const items = group.tasks.filter((task) => !overdue.includes(task)).slice(0, 8)
      if (items.length === 0) continue
      lines.push('')
      lines.push(`【${group.name}】`)
      for (const task of items) {
        const bits = [task.due?.text].filter(Boolean)
        if (task.isReminderOn && task.reminder !== null) bits.push(`提醒 ${task.reminder.text}`)
        if (task.importance === 'high') bits.unshift('⭐')
        lines.push(`- ${task.title}${bits.length > 0 ? ` — ${bits.join(' · ')}` : ''}`)
      }
    }
    if (unique.size === 0) {
      lines.push('', '今天没有到期任务，享受一下空闲，或者从清单里挑一件想做的事。')
    } else if (unique.size > 8 * Math.max(1, groups.length)) {
      lines.push('', `（还有 ${unique.size - 8 * groups.length} 项未展示，使用 todo_tasks 查看全部）`)
    }
    if (period === 'week' && noDate.length > 0) {
      lines.push('', `另有 ${noDate.length} 项任务没有截止日期。`)
    }
    const text = lines.join('\n')
    const data = {
      generatedAt: now,
      period,
      text,
      stats: {
        overdue: overdue.length,
        today: today.length,
        upcoming: upcoming.length,
        completedToday: completedToday.length,
        open: incomplete.length,
        noDate: noDate.length
      },
      groups: groups.map((group) => ({
        name: group.name,
        tasks: group.tasks.map((task) => ({
          id: task.id,
          title: task.title,
          due: task.due?.text ?? null,
          reminder: task.reminder?.text ?? null,
          importance: task.importance
        }))
      }))
    }
    this.stateStore.update((state) => {
      state.latestDigest = data
    })
    return data
  }

  /** 把摘要保存成 To Do 里的一条任务（可选）。 */
  async saveDigestAsTask(digest, { listId, listName } = {}) {
    return this.createTask({
      title: digest.period === 'week' ? '📋 本周摘要' : '📋 今日摘要',
      notes: digest.text,
      listId,
      listName
    })
  }
}
