import test from 'node:test'
import assert from 'node:assert/strict'
import { ConsoleServer } from '../lib/console.js'
import { MemoryStateStore, fakeAuth } from './helpers/fakes.js'

const TOKEN = 'a'.repeat(48)

function makeConsole({ auth = fakeAuth(), service, automations } = {}) {
  const state = new MemoryStateStore()
  const calls = []
  const fakeService = {
    overview: async () => {
      calls.push(['overview'])
      return {
        lists: [{ id: 'L1', name: '工作', counts: { open: 1, today: 1, overdue: 0, completed: 0, total: 1 } }],
        totals: { lists: 1, open: 1, today: 1, overdue: 0, completed: 0 }
      }
    },
    queryTasks: async (input) => {
      calls.push(['queryTasks', input])
      return { tasks: [{ id: 'T1', title: '写周报', listName: '工作', steps: [], categories: [], notes: '', completed: false }], total: 1, truncated: false }
    },
    createTask: async (input) => {
      calls.push(['createTask', input])
      return { id: 'T1', title: input.title, listId: 'L1', listName: '工作', steps: [], categories: [], notes: '', completed: false }
    },
    updateTask: async (id, input) => {
      calls.push(['updateTask', id, input])
      return { id, title: '更新后的任务' }
    },
    deleteTask: async (id) => {
      calls.push(['deleteTask', id])
      return { id, title: '写周报' }
    },
    createList: async (name) => {
      calls.push(['createList', name])
      return { id: 'L2', name }
    },
    renameList: async (id, name) => {
      calls.push(['renameList', id, name])
      return { id, name }
    },
    deleteList: async (id) => {
      calls.push(['deleteList', id])
      return { id, name: '工作' }
    },
    digest: async ({ period }) => {
      calls.push(['digest', period])
      return { period, text: '摘要', generatedAt: Date.now() }
    },
    ...service
  }
  const rules = []
  const fakeAutomations = {
    list: () => rules,
    create: (input) => {
      const rule = { id: 'a1', ...input }
      rules.push(rule)
      return rule
    },
    update: (id, input) => {
      const rule = rules.find((item) => item.id === id) ?? { id }
      Object.assign(rule, input)
      return rule
    },
    remove: (id) => {
      const index = rules.findIndex((rule) => rule.id === id)
      const [rule] = rules.splice(index, 1)
      return rule ?? { id }
    },
    runNow: async (id) => ({ id, name: '规则', status: 'ok', message: '已运行' }),
    ...automations
  }
  const server = new ConsoleServer({
    host: '127.0.0.1',
    port: 0,
    stateStore: state,
    auth,
    service: fakeService,
    automations: fakeAutomations,
    config: { timeZone: 'Asia/Shanghai', openBrowser: true },
    logger: { info() {}, warn() {} },
    version: '0.1.0'
  })
  return { server, state, calls }
}

async function start(t) {
  const context = makeConsole()
  const info = await context.server.start()
  t.after(() => context.server.stop())
  assert.equal(info.running, true)
  assert.ok(info.port > 0)
  return { ...context, base: `http://127.0.0.1:${info.port}` }
}

async function cookieFor(base) {
  const response = await fetch(`${base}/t/${TOKEN}/`, { redirect: 'manual' })
  assert.equal(response.status, 302)
  const cookie = response.headers.get('set-cookie')
  assert.match(cookie, /HttpOnly/)
  assert.match(cookie, /SameSite=Strict/)
  return cookie.split(';')[0]
}

test('未带令牌的页面与 API 返回 401，健康检查公开', async (t) => {
  const { base } = await start(t)
  const health = await fetch(`${base}/health`)
  assert.equal(health.status, 200)
  assert.equal((await health.json()).name, 'dsh-microsoft-todo')

  const page = await fetch(`${base}/`)
  assert.equal(page.status, 401)
  assert.match(await page.text(), /访问令牌/)

  const api = await fetch(`${base}/api/bootstrap`)
  assert.equal(api.status, 401)
  assert.equal((await api.json()).code, 'unauthorized')
})

test('令牌换 Cookie 后可加载页面、bootstrap 与任务', async (t) => {
  const { base } = await start(t)
  const cookie = await cookieFor(base)

  const page = await fetch(`${base}/`, { headers: { cookie } })
  assert.equal(page.status, 200)
  assert.match(await page.text(), /微软待办/)

  const bootstrap = await fetch(`${base}/api/bootstrap`, { headers: { cookie } })
  const data = await bootstrap.json()
  assert.equal(bootstrap.status, 200)
  assert.equal(data.signedIn, true)
  assert.equal(data.auth.account.displayName, '测试用户')
  assert.equal(data.totals.open, 1)
  assert.match(data.console.urls.loopback, /\/t\/[a-f0-9]{48}\//)

  const tasks = await fetch(`${base}/api/tasks?view=today&limit=10`, { headers: { cookie } })
  const tasksData = await tasks.json()
  assert.equal(tasks.status, 200)
  assert.equal(tasksData.tasks[0].title, '写周报')
})

test('写操作要求 JSON 与 x-mt-console，CSRF 缺失时拒绝', async (t) => {
  const { base } = await start(t)
  const cookie = await cookieFor(base)

  const noHeader = await fetch(`${base}/api/tasks`, {
    method: 'POST',
    headers: { cookie, 'content-type': 'application/json' },
    body: JSON.stringify({ title: '新任务' })
  })
  assert.equal(noHeader.status, 403)
  assert.equal((await noHeader.json()).code, 'csrf')

  const wrongType = await fetch(`${base}/api/tasks`, {
    method: 'POST',
    headers: { cookie, 'content-type': 'text/plain', 'x-mt-console': '1' },
    body: 'title=x'
  })
  assert.equal(wrongType.status, 400)

  const ok = await fetch(`${base}/api/tasks`, {
    method: 'POST',
    headers: { cookie, 'content-type': 'application/json', 'x-mt-console': '1' },
    body: JSON.stringify({ title: '新任务' })
  })
  assert.equal(ok.status, 200)
  assert.equal((await ok.json()).task.title, '新任务')
})

test('任务完成/移动/删除、清单与摘要接口转发到服务', async (t) => {
  const { base, calls } = await start(t)
  const cookie = await cookieFor(base)
  const headers = { cookie, 'content-type': 'application/json', 'x-mt-console': '1' }

  let response = await fetch(`${base}/api/tasks/T1/complete`, { method: 'POST', headers, body: '{}' })
  assert.equal(response.status, 200)
  assert.deepEqual(calls.find((call) => call[0] === 'updateTask').slice(1), ['T1', { complete: true }])

  response = await fetch(`${base}/api/tasks/T1/complete`, { method: 'POST', headers, body: JSON.stringify({ complete: false }) })
  assert.equal(response.status, 200)
  assert.deepEqual(calls.filter((call) => call[0] === 'updateTask')[1][2], { complete: false })

  response = await fetch(`${base}/api/tasks/T1/move`, { method: 'POST', headers, body: JSON.stringify({ listId: 'L1' }) })
  assert.equal(response.status, 200)

  response = await fetch(`${base}/api/tasks/T1`, { method: 'DELETE', headers: { cookie, 'x-mt-console': '1' } })
  assert.equal(response.status, 200)

  response = await fetch(`${base}/api/lists`, {
    method: 'POST',
    headers,
    body: JSON.stringify({ name: '生活' })
  })
  assert.equal(response.status, 200)
  assert.equal((await response.json()).list.name, '生活')

  response = await fetch(`${base}/api/lists/L2`, {
    method: 'PATCH',
    headers,
    body: JSON.stringify({ name: '生活 2' })
  })
  assert.equal(response.status, 200)
  response = await fetch(`${base}/api/lists/L2`, { method: 'DELETE', headers: { cookie, 'x-mt-console': '1' } })
  assert.equal(response.status, 200)

  response = await fetch(`${base}/api/digest?period=week`, { method: 'POST', headers, body: '{}' })
  assert.equal(response.status, 200)
  assert.equal((await response.json()).digest.period, 'week')
})

test('自动化接口可创建、运行、更新与删除', async (t) => {
  const { base } = await start(t)
  const cookie = await cookieFor(base)
  const headers = { cookie, 'content-type': 'application/json', 'x-mt-console': '1' }

  let response = await fetch(`${base}/api/automations`, {
    method: 'POST',
    headers,
    body: JSON.stringify({ name: '每日摘要', schedule: { type: 'daily', time: '09:00' }, action: { type: 'digest' } })
  })
  const created = await response.json()
  assert.equal(response.status, 200)
  assert.equal(created.rule.name, '每日摘要')

  response = await fetch(`${base}/api/automations/a1/run`, { method: 'POST', headers, body: '{}' })
  assert.equal((await response.json()).result.message, '已运行')

  response = await fetch(`${base}/api/automations/a1`, { method: 'PATCH', headers, body: JSON.stringify({ enabled: false }) })
  assert.equal((await response.json()).rule.enabled, false)

  response = await fetch(`${base}/api/automations/a1`, { method: 'DELETE', headers: { cookie, 'x-mt-console': '1' } })
  assert.equal(response.status, 200)
})

test('登录接口返回设备码，QR 返回 SVG，重置令牌后旧 Cookie 失效', async (t) => {
  const { base } = await start(t)
  const cookie = await cookieFor(base)
  const headers = { cookie, 'content-type': 'application/json', 'x-mt-console': '1' }

  const startResponse = await fetch(`${base}/api/auth/start`, { method: 'POST', headers, body: '{}' })
  assert.equal(startResponse.status, 200)

  const qr = await fetch(`${base}/api/qr`, { headers: { cookie } })
  assert.equal(qr.status, 200)
  assert.match(qr.headers.get('content-type'), /image\/svg\+xml/)

  const rotated = await fetch(`${base}/api/console/rotate`, { method: 'POST', headers, body: '{}' })
  const rotatedData = await rotated.json()
  assert.equal(rotated.status, 200)
  assert.match(rotatedData.token, /^[a-f0-9]{48}$/)
  const newCookie = rotated.headers.get('set-cookie').split(';')[0]
  assert.notEqual(newCookie, cookie)

  const oldCookieCheck = await fetch(`${base}/api/bootstrap`, { headers: { cookie } })
  assert.equal(oldCookieCheck.status, 401)
  const newCookieCheck = await fetch(`${base}/api/bootstrap`, { headers: { cookie: newCookie } })
  assert.equal(newCookieCheck.status, 200)
})

test('未知 API 返回 404 JSON', async (t) => {
  const { base } = await start(t)
  const cookie = await cookieFor(base)
  const response = await fetch(`${base}/api/does-not-exist`, { headers: { cookie } })
  assert.equal(response.status, 404)
  assert.equal((await response.json()).code, 'not_found')
})
