/**
 * 测试用的假 Microsoft Graph：内存里的清单/任务/子步骤，语义尽量贴近 Graph To Do v1.0。
 */

let seq = 0

function nextId(prefix) {
  seq += 1
  return `${prefix}${seq}`
}

function clone(value) {
  return value === undefined ? undefined : JSON.parse(JSON.stringify(value))
}

export class FakeGraph {
  constructor({ lists, tasks } = {}) {
    this.lists = (lists ?? [
      { id: 'L-default', displayName: '默认清单', wellknownListName: 'defaultList' },
      { id: 'L-work', displayName: '工作', wellknownListName: 'none' }
    ]).map((list) => ({ isOwner: true, isShared: false, ...list }))
    this.tasks = new Map()
    for (const list of this.lists) this.tasks.set(list.id, [])
    for (const task of tasks ?? []) {
      this.tasks.get(task.listId).push(this.normalizeTask(task))
    }
    this.calls = []
  }

  normalizeTask(task) {
    return {
      id: task.id ?? nextId('T'),
      title: task.title ?? '未命名任务',
      status: task.status ?? 'notStarted',
      importance: task.importance ?? 'normal',
      dueDateTime: task.dueDateTime ?? null,
      reminderDateTime: task.reminderDateTime ?? null,
      isReminderOn: task.isReminderOn ?? false,
      completedDateTime: task.completedDateTime ?? null,
      createdDateTime: task.createdDateTime ?? new Date().toISOString(),
      lastModifiedDateTime: new Date().toISOString(),
      categories: task.categories ?? [],
      recurrence: task.recurrence ?? null,
      body: task.body ?? { content: '', contentType: 'text' },
      checklistItems: task.checklistItems ?? []
    }
  }

  listById(id) {
    const list = this.lists.find((item) => item.id === id)
    if (list === undefined) {
      const error = new Error('list not found')
      error.status = 404
      throw error
    }
    return list
  }

  taskById(listId, taskId) {
    const tasks = this.tasks.get(listId) ?? []
    const task = tasks.find((item) => item.id === taskId)
    if (task === undefined) {
      const error = new Error('task not found')
      error.status = 404
      throw error
    }
    return task
  }

  parseTaskPath(path) {
    const match = /^\/me\/todo\/lists\/([^/]+)\/tasks(?:\/([^/]+))?(?:\/(checklistItems))?$/.exec(path)
    if (match === null) return null
    return {
      listId: decodeURIComponent(match[1]),
      taskId: match[2] === undefined ? null : decodeURIComponent(match[2]),
      sub: match[3] ?? null
    }
  }

  async get(path) {
    this.calls.push(['get', path])
    if (path === '/me/todo/lists') return { value: clone(this.lists) }
    const parsed = this.parseTaskPath(path)
    if (parsed !== null && parsed.taskId === null) {
      return { value: clone(this.tasks.get(parsed.listId) ?? []) }
    }
    throw new Error(`fake graph: unsupported GET ${path}`)
  }

  async post(path, body = {}) {
    this.calls.push(['post', path, clone(body)])
    if (path === '/me/todo/lists') {
      const list = { id: nextId('L'), displayName: body.displayName, wellknownListName: 'none', isOwner: true, isShared: false }
      this.lists.push(list)
      this.tasks.set(list.id, [])
      return clone(list)
    }
    const parsed = this.parseTaskPath(path)
    if (parsed === null) throw new Error(`fake graph: unsupported POST ${path}`)
    if (parsed.taskId === null) {
      this.listById(parsed.listId)
      const task = this.normalizeTask({ ...body, listId: parsed.listId })
      this.tasks.get(parsed.listId).push(task)
      return clone(task)
    }
    const task = this.taskById(parsed.listId, parsed.taskId)
    if (parsed.sub === 'checklistItems') {
      const item = { id: nextId('C'), displayName: body.displayName ?? '', isChecked: false }
      task.checklistItems.push(item)
      return clone(item)
    }
    throw new Error(`fake graph: unsupported POST ${path}`)
  }

  async patch(path, body = {}) {
    this.calls.push(['patch', path, clone(body)])
    const parsed = this.parseTaskPath(path)
    if (parsed !== null && parsed.taskId !== null) {
      const task = this.taskById(parsed.listId, parsed.taskId)
      Object.assign(task, clone(body))
      task.lastModifiedDateTime = new Date().toISOString()
      return clone(task)
    }
    const listMatch = /^\/me\/todo\/lists\/([^/]+)$/.exec(path)
    if (listMatch !== null) {
      const list = this.listById(decodeURIComponent(listMatch[1]))
      Object.assign(list, clone(body))
      return clone(list)
    }
    throw new Error(`fake graph: unsupported PATCH ${path}`)
  }

  async delete(path) {
    this.calls.push(['delete', path])
    const parsed = this.parseTaskPath(path)
    if (parsed !== null && parsed.taskId !== null) {
      this.tasks.set(parsed.listId, (this.tasks.get(parsed.listId) ?? []).filter((item) => item.id !== parsed.taskId))
      return null
    }
    const listMatch = /^\/me\/todo\/lists\/([^/]+)$/.exec(path)
    if (listMatch !== null) {
      const id = decodeURIComponent(listMatch[1])
      this.listById(id)
      this.lists = this.lists.filter((item) => item.id !== id)
      this.tasks.delete(id)
      return null
    }
    throw new Error(`fake graph: unsupported DELETE ${path}`)
  }
}
