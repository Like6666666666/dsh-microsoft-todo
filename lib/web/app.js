/* 微软待办控制台 —— 无构建、无外部依赖的移动优先单页应用。 */

const state = {
  boot: null,
  tab: 'tasks',
  view: 'today',
  listId: '',
  tasks: [],
  total: 0,
  rules: [],
  logs: [],
  pollTimer: null,
  refreshTimer: null,
  pendingTask: null
}

const $ = (selector, root = document) => root.querySelector(selector)
const $$ = (selector, root = document) => [...root.querySelectorAll(selector)]

function esc(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;')
}

function pad(n) { return String(n).padStart(2, '0') }

function toLocalInput(epoch) {
  if (epoch === null || epoch === undefined) return ''
  const d = new Date(epoch)
  if (Number.isNaN(d.getTime())) return ''
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`
}

function fromLocalInput(value) {
  if (typeof value !== 'string' || value.trim() === '') return null
  const date = new Date(value)
  return Number.isNaN(date.getTime()) ? null : date.toISOString()
}

function fmtShort(epoch) {
  if (epoch === null || epoch === undefined) return ''
  return new Date(epoch).toLocaleString('zh-CN', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' })
}

function fmtLong(epoch) {
  if (epoch === null || epoch === undefined) return ''
  return new Date(epoch).toLocaleString('zh-CN', { year: 'numeric', month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' })
}

let toastTimer = null
function toast(message, isError = false) {
  const node = $('#toast')
  node.textContent = message
  node.classList.toggle('error', isError)
  node.hidden = false
  clearTimeout(toastTimer)
  toastTimer = setTimeout(() => { node.hidden = true }, 3200)
}

async function api(path, { method = 'GET', body } = {}) {
  const headers = { 'x-mt-console': '1' }
  if (body !== undefined) headers['content-type'] = 'application/json'
  const response = await fetch(path, {
    method,
    headers,
    body: body === undefined ? undefined : JSON.stringify(body),
    credentials: 'same-origin'
  })
  let data = {}
  try { data = await response.json() } catch { data = {} }
  if (!response.ok || data.ok === false) {
    const error = new Error(data.message || `请求失败（HTTP ${response.status}）`)
    error.status = response.status
    error.payload = data
    throw error
  }
  return data
}

function setLoading(on) {
  $('#loading').hidden = !on
  if (on) {
    $('#signin').hidden = true
    $('#app').hidden = true
    $('#bottom-nav').hidden = true
  }
}

// ---------------------------------------------------------------------------
// 启动
// ---------------------------------------------------------------------------

async function boot() {
  setLoading(true)
  try {
    const data = await api('/api/bootstrap')
    state.boot = data
    state.rules = data.automations ?? []
    renderShell()
    if (typeof data.error === 'string' && data.error !== '') toast(data.error, true)
    if (data.signedIn) {
      renderSignin(data.auth)
      renderStats()
      renderListFilter()
      renderLists()
      renderRules()
      renderSettings()
      await loadTasks({ silent: true })
    } else {
      renderSignin(data.auth)
    }
  } catch (error) {
    setLoading(false)
    if (error.status === 401) {
      document.body.innerHTML = `<main class="app"><section class="panel"><h2>访问链接失效</h2><p class="muted">请回到 DSH 里重新获取控制台链接（访问令牌可能已被重置）。</p></section></main>`
      return
    }
    toast(error.message, true)
    $('#loading').hidden = true
    $('#signin').hidden = false
    $('#signin-error').hidden = false
    $('#signin-error').textContent = error.message
  }
}

function renderShell() {
  const data = state.boot
  if (data === null) return
  const signedIn = data.signedIn === true
  setLoading(false)
  $('#signin').hidden = signedIn
  $('#app').hidden = !signedIn
  $('#bottom-nav').hidden = !signedIn
  $('#signout-btn').hidden = !signedIn
  const account = data.auth?.account
  $('#conn-label').textContent = signedIn
    ? `已连接${account?.displayName ? ` · ${account.displayName}` : ''}`
    : '未登录 Microsoft 账号'
  if (signedIn) renderTabs()
}

function renderTabs() {
  $$('.tab').forEach((node) => node.classList.toggle('active', node.dataset.tab === state.tab))
  $$('.nav-btn').forEach((node) => node.classList.toggle('active', node.dataset.tab === state.tab))
  $$('.tab-panel').forEach((node) => { node.hidden = node.dataset.panel !== state.tab })
}

function switchTab(tab) {
  state.tab = tab
  renderTabs()
  if (tab === 'tasks') void loadTasks()
  if (tab === 'lists') { renderLists(); renderStats() }
  if (tab === 'automations') { renderRules(); void loadRules() }
  if (tab === 'settings') renderSettings()
}

// ---------------------------------------------------------------------------
// 登录
// ---------------------------------------------------------------------------

function renderSignin(auth) {
  const pending = auth?.pending
  $('#signin-error').hidden = auth?.lastError === null || auth?.lastError === undefined
  if (auth?.lastError) $('#signin-error').textContent = auth.lastError
  if (pending) {
    $('#device-code').hidden = false
    $('#user-code').textContent = pending.userCode
    $('#verify-link').href = pending.verificationUriComplete || pending.verificationUri || 'https://login.microsoft.com/device'
    $('#device-status').textContent = pending.lastError || '等待你在微软页面完成登录…'
  } else {
    $('#device-code').hidden = true
  }
  $('#signin-btn').textContent = pending ? '重新获取登录代码' : '使用 Microsoft 账号登录'
  if (pending) startAuthPolling()
}

function stopAuthPolling() {
  if (state.pollTimer !== null) clearInterval(state.pollTimer)
  state.pollTimer = null
}

function startAuthPolling() {
  if (state.pollTimer !== null) return
  state.pollTimer = setInterval(async () => {
    try {
      const data = await api('/api/auth/status')
      if (data.auth?.signedIn === true) {
        stopAuthPolling()
        toast('登录成功')
        await boot()
        return
      }
      renderSignin(data.auth)
    } catch {
      /* keep polling */
    }
  }, 2500)
}

async function startSignIn() {
  const button = $('#signin-btn')
  button.disabled = true
  button.textContent = '正在获取代码…'
  try {
    const data = await api('/api/auth/start', { method: 'POST', body: {} })
    renderSignin(data.auth.status)
    if (data.auth.alreadySignedIn === true) {
      await boot()
      return
    }
    startAuthPolling()
  } catch (error) {
    $('#signin-error').hidden = false
    $('#signin-error').textContent = error.message
  } finally {
    button.disabled = false
    button.textContent = $('#device-code').hidden ? '使用 Microsoft 账号登录' : '重新获取登录代码'
  }
}

// ---------------------------------------------------------------------------
// 首页统计
// ---------------------------------------------------------------------------

function renderStats() {
  const totals = state.boot?.totals ?? { open: 0, today: 0, overdue: 0, lists: 0 }
  $('#stats').innerHTML = [
    `<div class="stat"><div class="n">${totals.open}</div><div class="l">未完成</div></div>`,
    `<div class="stat today"><div class="n">${totals.today}</div><div class="l">今天到期</div></div>`,
    `<div class="stat ${totals.overdue > 0 ? 'alert' : ''}"><div class="n">${totals.overdue}</div><div class="l">逾期</div></div>`,
    `<div class="stat"><div class="n">${totals.lists}</div><div class="l">清单</div></div>`
  ].join('')
}

// ---------------------------------------------------------------------------
// 任务
// ---------------------------------------------------------------------------

function renderListFilter() {
  const lists = state.boot?.lists ?? []
  const parts = [`<button data-list-id="" class="${state.listId === '' ? 'active' : ''}">全部清单</button>`]
  for (const list of lists) {
    parts.push(`<button data-list-id="${esc(list.id)}" class="${state.listId === list.id ? 'active' : ''}">${esc(list.name)}</button>`)
  }
  $('#list-filter').innerHTML = parts.join('')
}

async function loadTasks({ silent = false } = {}) {
  if (state.boot?.signedIn !== true) return
  if (!silent) $('#task-list').innerHTML = '<div class="panel" style="display:flex;justify-content:center"><div class="spinner"></div></div>'
  const params = new URLSearchParams({ view: state.view, limit: '100' })
  if (state.listId !== '') params.set('listId', state.listId)
  try {
    const data = await api(`/api/tasks?${params.toString()}`)
    state.tasks = data.tasks ?? []
    state.total = data.total ?? state.tasks.length
    renderTaskList()
  } catch (error) {
    $('#task-list').innerHTML = `<div class="error">${esc(error.message)}</div>`
  }
}

function taskCard(task) {
  const classes = ['task']
  if (task.completed) classes.push('done')
  if (task.overdue) classes.push('overdue')
  const meta = []
  meta.push(`<span class="pill">${esc(task.listName)}</span>`)
  if (task.due) {
    meta.push(`<span class="pill ${task.overdue ? 'late' : 'due'}">${task.overdue ? '逾期 · ' : ''}${esc(task.due.text)}</span>`)
  }
  if (task.isReminderOn && task.reminder) {
    meta.push(`<span class="pill remind">⏰ ${esc(task.reminder.text)}</span>`)
  }
  if (task.recurrence) meta.push('<span class="pill">🔁 重复</span>')
  if (task.importance === 'high') meta.push('<span class="pill star">★ 重要</span>')
  if (task.steps.length > 0) {
    const done = task.steps.filter((step) => step.checked).length
    meta.push(`<span class="pill">☑ ${done}/${task.steps.length}</span>`)
  }
  return `<article class="${classes.join(' ')}" data-task-id="${esc(task.id)}" data-list-id="${esc(task.listId)}">
    <button class="check ${task.completed ? 'on' : ''}" data-complete="${esc(task.id)}" aria-label="${task.completed ? '标记未完成' : '完成'}">${task.completed ? '✓' : ''}</button>
    <div class="task-body">
      <div class="task-title">${esc(task.title)}</div>
      <div class="task-meta">${meta.join('')}</div>
    </div>
  </article>`
}

function renderTaskList() {
  const list = $('#task-list')
  list.innerHTML = state.tasks.map(taskCard).join('')
  $('#task-empty').hidden = state.tasks.length > 0
  $('#task-empty').textContent = state.total > state.tasks.length
    ? `只显示了前 ${state.tasks.length} 项（共 ${state.total} 项），可以在 DSH 里继续筛选。`
    : '这里空的，很好。'
}

async function quickAdd(title) {
  const trimmed = title.trim()
  if (trimmed === '') return
  try {
    await api('/api/tasks', {
      method: 'POST',
      body: { title: trimmed, ...(state.listId === '' ? {} : { listId: state.listId }) }
    })
    $('#quick-title').value = ''
    toast('已添加任务')
    await Promise.all([loadTasks({ silent: true }), refreshCounts()])
  } catch (error) {
    toast(error.message, true)
  }
}

async function toggleTask(taskId, completed) {
  try {
    await api(`/api/tasks/${encodeURIComponent(taskId)}/complete`, { method: 'POST', body: { complete: !completed } })
    toast(completed ? '已恢复为未完成' : '已完成')
    await Promise.all([loadTasks({ silent: true }), refreshCounts()])
  } catch (error) {
    toast(error.message, true)
  }
}

function openTaskModal(task) {
  state.pendingTask = task
  const lists = state.boot?.lists ?? []
  const known = lists.some((list) => list.id === task.listId)
  const options = (known ? lists : [{ id: task.listId, name: task.listName }, ...lists]).map((list) =>
    `<option value="${esc(list.id)}" ${list.id === task.listId ? 'selected' : ''}>${esc(list.name)}</option>`
  ).join('')
  const steps = task.steps.length > 0
    ? `<div class="hint">现有子步骤：${task.steps.map((step) => `${step.checked ? '☑' : '☐'} ${esc(step.title)}`).join(' · ')}</div>`
    : ''
  const body = `<form id="task-form">
    <label class="field"><span>标题</span><input name="title" required maxlength="255" value="${esc(task.title)}"></label>
    <div class="form-row">
      <label class="field"><span>清单</span><select name="listId">${options}</select></label>
      <label class="field"><span>重要性</span><select name="importance">
        <option value="low" ${task.importance === 'low' ? 'selected' : ''}>低</option>
        <option value="normal" ${task.importance === 'normal' ? 'selected' : ''}>普通</option>
        <option value="high" ${task.importance === 'high' ? 'selected' : ''}>高</option>
      </select></label>
    </div>
    <div class="form-row">
      <label class="field"><span>截止时间（留空=无）</span><input type="datetime-local" name="due" value="${toLocalInput(task.due?.epoch)}"></label>
      <label class="field"><span>提醒时间（留空=清除）</span><input type="datetime-local" name="reminder" value="${toLocalInput(task.reminder?.epoch)}"></label>
    </div>
    <label class="field"><span>提前提醒（分钟，填了会按截止时间自动算）</span><input type="number" name="minutesBefore" min="1" max="525600" placeholder="例如 60"></label>
    <label class="field"><span>备注</span><textarea name="notes">${esc(task.notes)}</textarea></label>
    ${steps}
    <label class="field"><span>新增子步骤（每行一个）</span><textarea name="steps" placeholder="第一步&#10;第二步"></textarea></label>
    <div class="modal-actions">
      <button type="button" class="ghost danger-text" id="task-delete-btn">删除任务</button>
      <button type="submit" class="primary">保存</button>
    </div>
  </form>`
  openModal('编辑任务', body)
  $('#task-delete-btn').addEventListener('click', async () => {
    if (!window.confirm(`删除任务「${task.title}」？`)) return
    try {
      await api(`/api/tasks/${encodeURIComponent(task.id)}`, { method: 'DELETE' })
      closeModal()
      toast('已删除')
      await Promise.all([loadTasks({ silent: true }), refreshCounts()])
    } catch (error) {
      toast(error.message, true)
    }
  })
  $('#task-form').addEventListener('submit', async (event) => {
    event.preventDefault()
    const form = event.currentTarget
    const data = new FormData(form)
    const patch = {
      title: String(data.get('title') ?? '').trim(),
      importance: String(data.get('importance') ?? 'normal'),
      notes: String(data.get('notes') ?? '')
    }
    const due = fromLocalInput(String(data.get('due') ?? ''))
    if (due === null) patch.clearDue = true
    else patch.due = due
    const minutesBefore = Number(data.get('minutesBefore'))
    if (String(data.get('minutesBefore') ?? '').trim() !== '' && Number.isFinite(minutesBefore) && minutesBefore > 0) {
      patch.remindMinutesBefore = minutesBefore
    } else {
      const reminder = fromLocalInput(String(data.get('reminder') ?? ''))
      if (reminder === null) patch.clearReminder = true
      else patch.reminder = reminder
    }
    const stepsText = String(data.get('steps') ?? '').trim()
    if (stepsText !== '') patch.addSteps = stepsText.split(/\r?\n/).map((line) => line.trim()).filter(Boolean)
    const targetList = String(data.get('listId') ?? '')
    if (targetList !== task.listId) patch.moveToListId = targetList
    try {
      await api(`/api/tasks/${encodeURIComponent(task.id)}`, { method: 'PATCH', body: patch })
      closeModal()
      toast('已保存')
      await Promise.all([loadTasks({ silent: true }), refreshCounts()])
    } catch (error) {
      toast(error.message, true)
    }
  })
}

// ---------------------------------------------------------------------------
// 清单
// ---------------------------------------------------------------------------

function renderLists() {
  const lists = state.boot?.lists ?? []
  $('#list-cards').innerHTML = lists.map((list) => `<div class="list-card" data-list-id="${esc(list.id)}">
    <span class="list-dot"></span>
    <div class="list-main">
      <div class="list-name">${esc(list.name)}</div>
      <div class="list-counts">
        <span>${list.counts.open} 未完成</span>
        ${list.counts.today > 0 ? `<span>· ${list.counts.today} 今天</span>` : ''}
        ${list.counts.overdue > 0 ? `<span style="color:var(--danger)">· ${list.counts.overdue} 逾期</span>` : ''}
      </div>
    </div>
    <div class="list-actions">
      <button class="mini" data-rename>改名</button>
      <button class="mini danger" data-delete>删除</button>
    </div>
  </div>`).join('')
}

async function createList(name) {
  const trimmed = name.trim()
  if (trimmed === '') return
  try {
    await api('/api/lists', { method: 'POST', body: { name: trimmed } })
    $('#list-name').value = ''
    toast('已创建清单')
    await refreshCounts()
  } catch (error) {
    toast(error.message, true)
  }
}

async function renameList(list) {
  const name = window.prompt('新的清单名：', list.name)
  if (name === null || name.trim() === '' || name.trim() === list.name) return
  try {
    await api(`/api/lists/${encodeURIComponent(list.id)}`, { method: 'PATCH', body: { name: name.trim() } })
    toast('已改名')
    await refreshCounts()
  } catch (error) {
    toast(error.message, true)
  }
}

async function deleteList(list) {
  if (!window.confirm(`删除清单「${list.name}」？其中的任务也会被删除。`)) return
  try {
    await api(`/api/lists/${encodeURIComponent(list.id)}`, { method: 'DELETE' })
    toast('已删除清单')
    if (state.listId === list.id) state.listId = ''
    await Promise.all([refreshCounts(), loadTasks({ silent: true })])
  } catch (error) {
    toast(error.message, true)
  }
}

async function refreshCounts() {
  try {
    const data = await api('/api/lists')
    if (state.boot !== null) {
      state.boot.lists = data.lists
      state.boot.totals = data.totals
    }
    renderStats()
    renderListFilter()
    renderLists()
  } catch (error) {
    toast(error.message, true)
  }
}

// ---------------------------------------------------------------------------
// 自动化
// ---------------------------------------------------------------------------

async function loadRules() {
  try {
    const data = await api('/api/automations')
    state.rules = data.rules ?? []
    state.logs = data.logs ?? []
    renderRules()
  } catch (error) {
    toast(error.message, true)
  }
}

function ruleCard(rule) {
  const statusClass = rule.lastStatus === 'ok' ? 'ok' : rule.lastStatus === 'error' ? 'error' : ''
  const last = rule.lastMessage
    ? `${rule.lastStatus === 'error' ? '失败：' : ''}${rule.lastMessage.length > 90 ? `${rule.lastMessage.slice(0, 90)}…` : rule.lastMessage}`
    : '尚未运行'
  return `<article class="rule-card" data-rule-id="${esc(rule.id)}">
    <div class="rule-top">
      <div style="flex:1;min-width:0">
        <div class="rule-title">${esc(rule.name)}</div>
        <div class="rule-line">${esc(rule.scheduleText)} · ${esc(rule.actionText)}</div>
        <div class="rule-foot">
          <span class="status-dot ${statusClass}"></span>
          <span class="status-text">${esc(last)}</span>
          ${rule.enabled && rule.nextRunAt ? `<span class="status-text">· 下次 ${esc(fmtShort(rule.nextRunAt))}</span>` : ''}
        </div>
      </div>
      <label class="switch" title="启用/停用"><input type="checkbox" data-toggle ${rule.enabled ? 'checked' : ''}></label>
    </div>
    <div class="rule-foot">
      <button class="mini" data-run>立即运行</button>
      <button class="mini" data-edit>编辑</button>
      <button class="mini danger" data-delete>删除</button>
    </div>
  </article>`
}

function renderRules() {
  $('#rule-cards').innerHTML = state.rules.map(ruleCard).join('')
  $('#rule-empty').hidden = state.rules.length > 0
  $('#rule-logs').innerHTML = state.logs.length === 0
    ? ''
    : `<div class="hint">最近运行</div>${state.logs.slice(0, 8).map((log) =>
        `<div class="log-line">${esc(fmtShort(log.at))} · ${esc(log.ruleName)} · ${log.status === 'error' ? '失败' : '成功'}${log.message ? ` · ${esc(String(log.message).replace(/\n/g, ' '))}` : ''}</div>`
      ).join('')}`
}

function listOptions(selected, includeEmpty = false) {
  const lists = state.boot?.lists ?? []
  const parts = includeEmpty ? ['<option value="">（默认清单）</option>'] : []
  for (const list of lists) {
    parts.push(`<option value="${esc(list.id)}" ${list.id === selected ? 'selected' : ''}>${esc(list.name)}</option>`)
  }
  return parts.join('')
}

function actionFields(type, action = {}) {
  if (type === 'digest') {
    return `<div class="form-row">
        <label class="field"><span>周期</span><select name="a_period">
          <option value="today" ${action.period !== 'week' ? 'selected' : ''}>今日摘要</option>
          <option value="week" ${action.period === 'week' ? 'selected' : ''}>本周摘要</option>
        </select></label>
        <label class="field"><span>保存成 To Do 任务</span><select name="a_save">
          <option value="0" ${action.saveAsTask !== true ? 'selected' : ''}>不保存，只通知</option>
          <option value="1" ${action.saveAsTask === true ? 'selected' : ''}>保存到清单</option>
        </select></label>
      </div>
      <label class="field"><span>保存清单</span><select name="a_list">${listOptions(action.listId, true)}</select></label>`
  }
  if (type === 'reminder_sweep') {
    return `<div class="form-row">
        <label class="field"><span>提前多少分钟提醒</span><input type="number" name="a_minutes" min="1" max="10080" value="${action.minutesBefore ?? 60}"></label>
        <label class="field"><span>扫描未来多少小时</span><input type="number" name="a_window" min="1" max="720" value="${action.windowHours ?? 48}"></label>
      </div>
      <p class="hint">只处理“有截止时间、但提醒缺失/已过期”的任务，不会覆盖已经设好的提醒。</p>`
  }
  if (type === 'reschedule_overdue') {
    return `<div class="form-row">
        <label class="field"><span>顺延到几天后</span><input type="number" name="a_days" min="0" max="365" value="${action.days ?? 0}"></label>
        <label class="field"><span>钟点</span><input type="time" name="a_time" value="${action.time ?? '09:00'}"></label>
      </div>
      <label class="field"><span>同时把提醒设为提前多少分钟（留空不改）</span><input type="number" name="a_minutes" min="1" max="10080" value="${action.minutesBefore ?? ''}"></label>`
  }
  if (type === 'auto_categorize') {
    const text = Array.isArray(action.matches)
      ? action.matches.map((item) => {
          const target = item.targetListName ?? (state.boot?.lists ?? []).find((list) => list.id === item.targetListId)?.name ?? item.targetListId ?? ''
          return `${item.match}=${target}`
        }).join('\n')
      : ''
    return `<label class="field"><span>归类规则：每行「关键词=清单名」</span><textarea name="a_matches" placeholder="报销=工作&#10;健身=生活">${esc(text)}</textarea></label>
      <p class="hint">未完成任务只要标题或备注包含关键词，就会移动到目标清单。</p>`
  }
  if (type === 'weekly_review') {
    return `<label class="field"><span>回顾任务放进哪个清单</span><select name="a_list">${listOptions(action.listId, true)}</select></label>
      <label class="field"><span>最多列多少个子步骤</span><input type="number" name="a_steps" min="1" max="30" value="${action.maxSteps ?? 12}"></label>`
  }
  if (type === 'auto_complete') {
    return `<label class="field"><span>匹配关键词</span><input name="a_match" value="${esc(action.match ?? '')}" placeholder="例如：打卡"></label>
      <label class="field"><span>创建超过多少天</span><input type="number" name="a_days" min="0" max="3650" value="${action.olderThanDays ?? 14}"></label>
      <p class="hint">谨慎使用：命中的未完成任务会被直接标记完成。</p>`
  }
  return `<label class="field"><span>清理多少天前完成的任务</span><input type="number" name="a_days" min="0" max="3650" value="${action.olderThanDays ?? 30}"></label>
    <label class="switch"><input type="checkbox" name="a_confirm" ${action.confirm === true ? 'checked' : ''}><span>我确认删除这些已完成任务</span></label>`
}

function openRuleModal(rule = null) {
  const schedule = rule?.schedule ?? { type: 'daily', time: '09:00' }
  const action = rule?.action ?? { type: 'digest', period: 'today' }
  const weekdays = Array.isArray(schedule.weekdays) ? schedule.weekdays : [1]
  const body = `<form id="rule-form">
    <label class="field"><span>规则名</span><input name="name" required maxlength="120" value="${esc(rule?.name ?? '')}" placeholder="例如：每天 9 点今日摘要"></label>
    <label class="field"><span>触发方式</span><select name="scheduleType">
      <option value="daily" ${schedule.type === 'daily' ? 'selected' : ''}>每天</option>
      <option value="weekly" ${schedule.type === 'weekly' ? 'selected' : ''}>每周</option>
      <option value="interval" ${schedule.type === 'interval' ? 'selected' : ''}>固定间隔</option>
    </select></label>
    <div id="schedule-time-row" class="form-row">
      <label class="field"><span>时间</span><input type="time" name="time" value="${esc(schedule.time ?? '09:00')}"></label>
      <div class="field" id="weekday-row"><span>星期</span><div class="checkline">
        ${[['1', '一'], ['2', '二'], ['3', '三'], ['4', '四'], ['5', '五'], ['6', '六'], ['7', '日']].map(([value, label]) =>
          `<label><input type="checkbox" name="weekdays" value="${value}" ${weekdays.includes(Number(value)) ? 'checked' : ''}>周${label}</label>`
        ).join('')}
      </div></div>
    </div>
    <label class="field" id="interval-row"><span>每多少分钟</span><input type="number" name="everyMinutes" min="15" max="1440" value="${schedule.everyMinutes ?? 60}"></label>
    <label class="field"><span>动作</span><select name="actionType">
      <option value="digest" ${action.type === 'digest' ? 'selected' : ''}>生成摘要</option>
      <option value="reminder_sweep" ${action.type === 'reminder_sweep' ? 'selected' : ''}>给到期任务补提醒</option>
      <option value="reschedule_overdue" ${action.type === 'reschedule_overdue' ? 'selected' : ''}>逾期任务顺延</option>
      <option value="auto_categorize" ${action.type === 'auto_categorize' ? 'selected' : ''}>按关键词自动归类</option>
      <option value="weekly_review" ${action.type === 'weekly_review' ? 'selected' : ''}>生成每周回顾任务</option>
      <option value="auto_complete" ${action.type === 'auto_complete' ? 'selected' : ''}>自动完成匹配任务</option>
      <option value="cleanup_completed" ${action.type === 'cleanup_completed' ? 'selected' : ''}>清理已完成任务</option>
    </select></label>
    <div id="action-fields">${actionFields(action.type, action)}</div>
    <div class="modal-actions">
      <button type="button" class="ghost" data-close>取消</button>
      <button type="submit" class="primary">${rule === null ? '创建' : '保存'}</button>
    </div>
  </form>`
  openModal(rule === null ? '新建自动化' : '编辑自动化', body)

  const form = $('#rule-form')
  const scheduleType = form.elements.scheduleType
  const actionType = form.elements.actionType
  const updateVisibility = () => {
    const type = scheduleType.value
    $('#schedule-time-row').hidden = type === 'interval'
    $('#interval-row').hidden = type !== 'interval'
    $('#weekday-row').hidden = type !== 'weekly'
  }
  updateVisibility()
  scheduleType.addEventListener('change', updateVisibility)
  actionType.addEventListener('change', () => {
    $('#action-fields').innerHTML = actionFields(actionType.value, {})
  })

  form.addEventListener('submit', async (event) => {
    event.preventDefault()
    const data = new FormData(form)
    const type = String(data.get('scheduleType'))
    let schedule
    if (type === 'interval') {
      schedule = { type, everyMinutes: Number(data.get('everyMinutes')) }
    } else {
      schedule = { type, time: String(data.get('time') ?? '09:00') }
      if (type === 'weekly') {
        schedule.weekdays = data.getAll('weekdays').map(Number).filter((day) => day >= 1 && day <= 7)
        if (schedule.weekdays.length === 0) { toast('每周规则至少选一天', true); return }
      }
    }
    const actionKind = String(data.get('actionType'))
    let action
    if (actionKind === 'digest') {
      action = {
        type: actionKind,
        period: String(data.get('a_period') ?? 'today'),
        saveAsTask: String(data.get('a_save')) === '1'
      }
      const listId = String(data.get('a_list') ?? '')
      if (action.saveAsTask && listId !== '') action.listId = listId
    } else if (actionKind === 'reminder_sweep') {
      action = { type: actionKind, minutesBefore: Number(data.get('a_minutes')), windowHours: Number(data.get('a_window')) }
    } else if (actionKind === 'reschedule_overdue') {
      action = { type: actionKind, days: Number(data.get('a_days')), time: String(data.get('a_time') ?? '09:00') }
      const minutes = String(data.get('a_minutes') ?? '').trim()
      if (minutes !== '') action.minutesBefore = Number(minutes)
    } else if (actionKind === 'auto_categorize') {
      const lines = String(data.get('a_matches') ?? '').split(/\r?\n/).map((line) => line.trim()).filter(Boolean)
      const matches = []
      for (const line of lines) {
        const index = line.indexOf('=')
        if (index <= 0) continue
        const keyword = line.slice(0, index).trim()
        const target = line.slice(index + 1).trim()
        if (keyword === '' || target === '') continue
        const list = (state.boot?.lists ?? []).find((item) => item.name === target || item.id === target)
        if (list === undefined) { toast(`找不到清单「${target}」`, true); return }
        matches.push({ match: keyword, targetListId: list.id })
      }
      if (matches.length === 0) { toast('至少写一条「关键词=清单名」', true); return }
      action = { type: actionKind, matches }
    } else if (actionKind === 'weekly_review') {
      action = { type: actionKind, maxSteps: Number(data.get('a_steps')) }
      const listId = String(data.get('a_list') ?? '')
      if (listId !== '') action.listId = listId
    } else if (actionKind === 'auto_complete') {
      action = { type: actionKind, match: String(data.get('a_match') ?? '').trim(), olderThanDays: Number(data.get('a_days')) }
      if (action.match === '') { toast('请填写匹配关键词', true); return }
    } else {
      if (data.get('a_confirm') !== 'on') { toast('请先勾选确认删除', true); return }
      action = { type: actionKind, olderThanDays: Number(data.get('a_days')), confirm: true }
    }
    const payload = { name: String(data.get('name') ?? '').trim(), schedule, action, enabled: rule?.enabled ?? true }
    if (payload.name === '') { toast('请填写规则名', true); return }
    try {
      if (rule === null) {
        await api('/api/automations', { method: 'POST', body: payload })
      } else {
        await api(`/api/automations/${encodeURIComponent(rule.id)}`, { method: 'PATCH', body: payload })
      }
      closeModal()
      toast(rule === null ? '已创建自动化' : '已保存')
      await loadRules()
    } catch (error) {
      toast(error.message, true)
    }
  })
}

// ---------------------------------------------------------------------------
// 设置
// ---------------------------------------------------------------------------

function renderSettings() {
  const auth = state.boot?.auth ?? {}
  const account = auth.account
  $('#account-box').innerHTML = account
    ? `<div class="account-name">${esc(account.displayName || 'Microsoft 账户')}</div>
       <div class="account-mail">${esc(account.mail || account.userPrincipalName || '')}</div>
       <p class="hint">${auth.canRefresh ? '令牌会自动续期。' : '当前没有可续期的令牌，过期后需要重新登录。'}${
         auth.accessExpiresAt ? ` 访问令牌到期：${esc(fmtLong(auth.accessExpiresAt))}` : ''
       }</p>`
    : '<p class="muted">尚未登录</p>'

  const urls = state.boot?.console?.urls
  const lanUrl = urls?.lan?.[0] ?? urls?.loopback ?? ''
  $('#console-url').value = lanUrl
  $('#qr-img').src = `/api/qr?v=${Date.now()}`
  $('#client-id').value = auth.clientSource === 'builtin' ? '' : (auth.clientId ?? '')
  $('#client-id').disabled = auth.clientSource === 'config'
  $('#client-source').textContent = auth.clientSource === 'builtin'
    ? '当前使用内置公共客户端（Microsoft Graph CLI）。推荐换成你自己的 Azure 应用，详见 README。'
    : auth.clientSource === 'config'
      ? 'client id 来自插件配置（cordis.patch.yml），控制台不可覆盖。'
      : '当前使用控制台里保存的自定义 client id。'
  $('#notifications-toggle').checked = state.boot?.settings?.notifications !== false
  const port = state.boot?.console?.port
  $('#about').textContent = `v${state.boot?.version ?? '0.1.0'} · 时区 ${state.boot?.settings?.timeZone ?? ''}${
    port ? ` · 控制台端口 ${port}` : ' · 控制台未启动'
  }${state.boot?.console?.error ? ` · 启动错误：${state.boot.console.error}` : ''}`
}

async function saveSettings() {
  const clientId = $('#client-id').value.trim()
  const notifications = $('#notifications-toggle').checked
  try {
    await api('/api/settings', { method: 'POST', body: { clientId, notifications } })
    toast('设置已保存')
    await boot()
  } catch (error) {
    toast(error.message, true)
  }
}

async function rotateToken() {
  if (!window.confirm('重置后旧链接和二维码会立即失效，需要重新扫码。继续？')) return
  try {
    const data = await api('/api/console/rotate', { method: 'POST', body: {} })
    const url = data.urls?.lan?.[0] ?? data.urls?.loopback ?? ''
    $('#console-url').value = url
    $('#qr-img').src = `/api/qr?v=${Date.now()}`
    toast('访问令牌已重置')
  } catch (error) {
    toast(error.message, true)
  }
}

async function copyText(text) {
  if (text === '') return
  try {
    await navigator.clipboard.writeText(text)
    toast('已复制')
  } catch {
    window.prompt('复制下面的内容：', text)
  }
}

// ---------------------------------------------------------------------------
// 弹窗与事件
// ---------------------------------------------------------------------------

function openModal(title, body) {
  $('#modal-title').textContent = title
  $('#modal-body').innerHTML = body
  $('#modal').hidden = false
  document.body.style.overflow = 'hidden'
  setTimeout(() => { $('#modal-body input, #modal-body select, #modal-body textarea')?.focus() }, 30)
}

function closeModal() {
  $('#modal').hidden = true
  $('#modal-body').innerHTML = ''
  document.body.style.overflow = ''
}

function bindEvents() {
  $('#signin-btn').addEventListener('click', startSignIn)
  $('#refresh-btn').addEventListener('click', () => { void boot() })
  $('#signout-btn').addEventListener('click', async () => {
    if (!window.confirm('退出 Microsoft 账号？本机保存的令牌会被删除。')) return
    try {
      await api('/api/auth/signout', { method: 'POST', body: {} })
      toast('已退出登录')
      await boot()
    } catch (error) {
      toast(error.message, true)
    }
  })
  $('#copy-code-btn').addEventListener('click', () => copyText($('#user-code').textContent))

  $$('.tab').forEach((node) => node.addEventListener('click', () => switchTab(node.dataset.tab)))
  $$('.nav-btn').forEach((node) => node.addEventListener('click', () => switchTab(node.dataset.tab)))

  $('#quick-add').addEventListener('submit', (event) => {
    event.preventDefault()
    void quickAdd($('#quick-title').value)
  })
  $('#filters').addEventListener('click', (event) => {
    const button = event.target.closest('button[data-view]')
    if (button === null) return
    state.view = button.dataset.view
    $$('#filters .chip').forEach((chip) => chip.classList.toggle('active', chip === button))
    void loadTasks()
  })
  $('#list-filter').addEventListener('click', (event) => {
    const button = event.target.closest('button[data-list-id]')
    if (button === null) return
    state.listId = button.dataset.listId
    renderListFilter()
    void loadTasks()
  })
  $('#task-list').addEventListener('click', (event) => {
    const check = event.target.closest('[data-complete]')
    if (check !== null) {
      event.stopPropagation()
      const task = state.tasks.find((item) => item.id === check.dataset.complete)
      if (task) void toggleTask(task.id, task.completed)
      return
    }
    const card = event.target.closest('[data-task-id]')
    if (card === null) return
    const task = state.tasks.find((item) => item.id === card.dataset.taskId)
    if (task) openTaskModal(task)
  })

  $('#list-add').addEventListener('submit', (event) => {
    event.preventDefault()
    void createList($('#list-name').value)
  })
  $('#list-cards').addEventListener('click', (event) => {
    const card = event.target.closest('[data-list-id]')
    if (card === null) return
    const list = (state.boot?.lists ?? []).find((item) => item.id === card.dataset.listId)
    if (list === undefined) return
    if (event.target.closest('[data-rename]') !== null) void renameList(list)
    else if (event.target.closest('[data-delete]') !== null) void deleteList(list)
  })

  $('#new-rule-btn').addEventListener('click', () => openRuleModal(null))
  $('#rule-cards').addEventListener('click', async (event) => {
    const card = event.target.closest('[data-rule-id]')
    if (card === null) return
    const rule = state.rules.find((item) => item.id === card.dataset.ruleId)
    if (rule === undefined) return
    if (event.target.closest('[data-run]') !== null) {
      try {
        const data = await api(`/api/automations/${encodeURIComponent(rule.id)}/run`, { method: 'POST', body: {} })
        toast(data.result?.message || '已运行')
        await loadRules()
        await refreshCounts()
      } catch (error) {
        toast(error.message, true)
      }
    } else if (event.target.closest('[data-edit]') !== null) {
      openRuleModal(rule)
    } else if (event.target.closest('[data-delete]') !== null) {
      if (!window.confirm(`删除自动化「${rule.name}」？`)) return
      try {
        await api(`/api/automations/${encodeURIComponent(rule.id)}`, { method: 'DELETE' })
        toast('已删除')
        await loadRules()
      } catch (error) {
        toast(error.message, true)
      }
    }
  })
  $('#rule-cards').addEventListener('change', async (event) => {
    const input = event.target.closest('input[data-toggle]')
    if (input === null) return
    const card = input.closest('[data-rule-id]')
    const rule = state.rules.find((item) => item.id === card?.dataset.ruleId)
    if (rule === undefined) return
    try {
      await api(`/api/automations/${encodeURIComponent(rule.id)}`, { method: 'PATCH', body: { enabled: input.checked } })
      await loadRules()
    } catch (error) {
      input.checked = !input.checked
      toast(error.message, true)
    }
  })

  $('#save-settings-btn').addEventListener('click', saveSettings)
  $('#rotate-btn').addEventListener('click', rotateToken)
  $('#copy-url-btn').addEventListener('click', () => copyText($('#console-url').value))

  $('#modal').addEventListener('click', (event) => {
    if (event.target.closest('[data-close]') !== null) closeModal()
  })
  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && $('#modal').hidden === false) closeModal()
  })
}

function startAutoRefresh() {
  if (state.refreshTimer !== null) clearInterval(state.refreshTimer)
  state.refreshTimer = setInterval(() => {
    if (document.visibilityState !== 'visible') return
    if (state.boot?.signedIn !== true || state.tab !== 'tasks') return
    void loadTasks({ silent: true })
  }, 60000)
}

bindEvents()
void boot()
startAutoRefresh()
