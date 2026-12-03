/**
 * 手机/电脑浏览器控制台：一个只监听本机或局域网的小型 HTTP 服务。
 *
 * 安全模型：
 *  - 默认只允许带访问令牌的请求；令牌是启动时随机生成的 48 位十六进制；
 *  - 首次访问 /t/<token>/ 后写入 HttpOnly + SameSite=Strict 的 Cookie；
 *  - 所有写操作要求 Content-Type: application/json 且带 x-mt-console 请求头（CSRF 防护）；
 *  - 不把 Microsoft 令牌暴露给浏览器，所有 Graph 调用都在宿主进程完成。
 * @module dsh-microsoft-todo/console
 */

import { createServer } from 'node:http'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { timingSafeEqual } from 'node:crypto'
import { AuthRequiredError } from './auth.js'
import { friendlyGraphMessage, GraphError } from './graph.js'
import { NotFoundError, ValidationError } from './service.js'
import { consoleUrls } from './net.js'
import { qrSvg } from './qr.js'

const WEB_ROOT = new URL('./web/', import.meta.url)
const MAX_BODY_BYTES = 1024 * 1024
const COOKIE_NAME = 'mt_console'

function readAsset(name) {
  return readFileSync(fileURLToPath(new URL(name, WEB_ROOT)))
}

function safeEqual(a, b) {
  const left = Buffer.from(String(a))
  const right = Buffer.from(String(b))
  if (left.length !== right.length) return false
  return timingSafeEqual(left, right)
}

function parseCookies(header) {
  const out = {}
  if (typeof header !== 'string' || header === '') return out
  for (const part of header.split(';')) {
    const index = part.indexOf('=')
    if (index <= 0) continue
    out[part.slice(0, index).trim()] = decodeURIComponent(part.slice(index + 1).trim())
  }
  return out
}

function setCookie(res, token) {
  res.setHeader('set-cookie', `${COOKIE_NAME}=${token}; Path=/; HttpOnly; SameSite=Strict; Max-Age=28800`)
}

function sendJson(res, status, body) {
  const data = JSON.stringify(body)
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'cache-control': 'no-store',
    'content-length': Buffer.byteLength(data)
  })
  res.end(data)
}

function sendHtml(res, status, html) {
  res.writeHead(status, {
    'content-type': 'text/html; charset=utf-8',
    'cache-control': 'no-store',
    'content-length': Buffer.byteLength(html)
  })
  res.end(html)
}

function sendText(res, status, text, headers = {}) {
  res.writeHead(status, { 'content-type': 'text/plain; charset=utf-8', 'cache-control': 'no-store', ...headers })
  res.end(text)
}

function securityHeaders() {
  return {
    'content-security-policy': "default-src 'self'; img-src 'self' data:; style-src 'self' 'unsafe-inline'; script-src 'self'; connect-src 'self'; base-uri 'none'; form-action 'self'; frame-ancestors 'none'",
    'x-content-type-options': 'nosniff',
    'referrer-policy': 'no-referrer',
    'x-frame-options': 'DENY'
  }
}

async function readJsonBody(req) {
  const type = String(req.headers['content-type'] ?? '')
  if (!type.includes('application/json')) {
    throw new ValidationError('请求必须是 application/json')
  }
  let size = 0
  const chunks = []
  for await (const chunk of req) {
    size += chunk.length
    if (size > MAX_BODY_BYTES) throw new ValidationError('请求体过大')
    chunks.push(chunk)
  }
  const text = Buffer.concat(chunks).toString('utf8').trim()
  if (text === '') return {}
  try {
    const value = JSON.parse(text)
    if (value === null || typeof value !== 'object' || Array.isArray(value)) {
      throw new ValidationError('请求体必须是 JSON 对象')
    }
    return value
  } catch (error) {
    if (error instanceof ValidationError) throw error
    throw new ValidationError('请求体不是合法 JSON')
  }
}

function errorResponse(error) {
  if (error instanceof AuthRequiredError) {
    return {
      status: 401,
      body: {
        ok: false,
        code: 'auth_required',
        message: error.message,
        auth: error.status ?? null
      }
    }
  }
  if (error instanceof ValidationError) {
    return { status: 400, body: { ok: false, code: 'invalid_input', message: error.message } }
  }
  if (error instanceof NotFoundError) {
    return { status: 404, body: { ok: false, code: 'not_found', message: error.message } }
  }
  if (error instanceof GraphError) {
    return {
      status: 502,
      body: {
        ok: false,
        code: error.code || 'graph_error',
        message: friendlyGraphMessage(error),
        graphStatus: error.status,
        requestId: error.requestId || undefined
      }
    }
  }
  return {
    status: 500,
    body: { ok: false, code: 'internal_error', message: error instanceof Error ? error.message : String(error) }
  }
}

export class ConsoleServer {
  constructor({ host, port, stateStore, auth, service, automations, config, logger, version }) {
    this.requestedHost = host
    this.requestedPort = port
    this.stateStore = stateStore
    this.auth = auth
    this.service = service
    this.automations = automations
    this.config = config
    this.logger = logger
    this.version = version
    this.server = null
    this.port = null
    this.startError = null
    this.startPromise = null
    this.indexHtml = null
    this.css = null
    this.js = null
    this.icon = null
  }

  loadAssets() {
    this.indexHtml ??= readAsset('index.html')
    this.css ??= readAsset('app.css')
    this.js ??= readAsset('app.js')
    try {
      this.icon ??= readFileSync(new URL('../icon.svg', import.meta.url))
    } catch {
      this.icon = Buffer.from('')
    }
  }

  token() {
    return this.stateStore.get().console.token
  }

  urls() {
    if (this.port === null) return null
    return consoleUrls(this.port, this.token())
  }

  info() {
    return {
      running: this.server !== null,
      port: this.port,
      host: this.requestedHost,
      urls: this.urls(),
      error: this.startError
    }
  }

  async start() {
    if (this.startPromise !== null) return this.startPromise
    this.startPromise = this.startInternal()
    return this.startPromise
  }

  async startInternal() {
    this.loadAssets()
    const base = Number(this.requestedPort)
    const attempts = base === 0 ? [0] : Array.from({ length: 10 }, (_, index) => base + index)
    let lastError = null
    for (const port of attempts) {
      const server = createServer((req, res) => {
        void this.handle(req, res)
      })
      try {
        await new Promise((resolve, reject) => {
          const onError = (error) => {
            server.off('listening', onListening)
            reject(error)
          }
          const onListening = () => {
            server.off('error', onError)
            resolve()
          }
          server.once('error', onError)
          server.once('listening', onListening)
          server.listen(port, this.requestedHost)
        })
        server.on('error', (error) => {
          if (this.logger?.warn !== undefined) this.logger.warn('console server error:', error)
        })
        this.server = server
        this.port = server.address().port
        this.startError = null
        if (this.logger?.info !== undefined) {
          this.logger.info(`Microsoft To Do console listening on http://${this.requestedHost}:${this.port}`)
        }
        return this.info()
      } catch (error) {
        lastError = error
        try {
          server.close()
        } catch {
          /* ignore */
        }
        if (error?.code !== 'EADDRINUSE') break
      }
    }
    this.startError = lastError instanceof Error ? lastError.message : String(lastError)
    if (this.logger?.warn !== undefined) {
      this.logger.warn('console server failed to start:', this.startError)
    }
    return this.info()
  }

  async stop() {
    const server = this.server
    this.server = null
    this.port = null
    if (server === null) return
    await new Promise((resolve) => {
      try {
        server.closeAllConnections?.()
        server.close(() => resolve())
      } catch {
        resolve()
      }
    })
  }

  isAuthorized(req) {
    const expected = this.token()
    const url = new URL(req.url ?? '/', 'http://localhost')
    const queryToken = url.searchParams.get('t')
    const cookies = parseCookies(req.headers.cookie)
    const authorization = String(req.headers.authorization ?? '')
    const bearer = authorization.toLowerCase().startsWith('bearer ') ? authorization.slice(7).trim() : ''
    for (const candidate of [queryToken, cookies[COOKIE_NAME], bearer]) {
      if (typeof candidate === 'string' && candidate !== '' && safeEqual(candidate, expected)) return true
    }
    return false
  }

  async handle(req, res) {
    const headers = securityHeaders()
    for (const [key, value] of Object.entries(headers)) res.setHeader(key, value)
    const url = new URL(req.url ?? '/', 'http://localhost')
    const path = url.pathname

    try {
      if (path === '/health') {
        sendJson(res, 200, { ok: true, name: 'dsh-microsoft-todo', version: this.version })
        return
      }

      // 首次扫码：URL 里的令牌换成 HttpOnly Cookie，再跳到干净的根路径。
      if (path.startsWith('/t/')) {
        const token = path.slice(3).replace(/\/+$/, '')
        if (!safeEqual(token, this.token())) {
          sendHtml(res, 401, this.unauthorizedPage())
          return
        }
        setCookie(res, this.token())
        res.writeHead(302, { location: '/', 'cache-control': 'no-store' })
        res.end()
        return
      }

      if (path === '/' || path === '/index.html') {
        if (!this.isAuthorized(req)) {
          sendHtml(res, 401, this.unauthorizedPage())
          return
        }
        res.writeHead(200, {
          'content-type': 'text/html; charset=utf-8',
          'cache-control': 'no-store',
          'content-length': this.indexHtml.length
        })
        res.end(this.indexHtml)
        return
      }

      if (path === '/app.css' || path === '/app.js' || path === '/icon.svg') {
        if (!this.isAuthorized(req)) {
          sendText(res, 401, 'unauthorized')
          return
        }
        const body = path === '/app.css' ? this.css : path === '/app.js' ? this.js : this.icon
        const type = path === '/app.css'
          ? 'text/css; charset=utf-8'
          : path === '/app.js'
            ? 'text/javascript; charset=utf-8'
            : 'image/svg+xml'
        res.writeHead(200, { 'content-type': type, 'cache-control': 'no-cache', 'content-length': body.length })
        res.end(body)
        return
      }

      if (!this.isAuthorized(req)) {
        sendJson(res, 401, { ok: false, code: 'unauthorized', message: '请从 DSH 里打开控制台链接（带访问令牌）。' })
        return
      }

      if (!path.startsWith('/api/')) {
        sendJson(res, 404, { ok: false, code: 'not_found' })
        return
      }

      if (req.method !== 'GET' && req.method !== 'HEAD') {
        if (String(req.headers['x-mt-console'] ?? '') !== '1') {
          sendJson(res, 403, { ok: false, code: 'csrf', message: '缺少 x-mt-console 请求头' })
          return
        }
      }

      await this.handleApi(req, res, path, url)
    } catch (error) {
      const { status, body } = errorResponse(error)
      if (this.logger?.warn !== undefined && status >= 500) {
        this.logger.warn('console request failed:', error)
      }
      if (!res.headersSent && !res.destroyed) sendJson(res, status, body)
    }
  }

  async handleApi(req, res, path, url) {
    const method = req.method ?? 'GET'

    if (path === '/api/bootstrap' && method === 'GET') {
      sendJson(res, 200, await this.bootstrap())
      return
    }
    if (path === '/api/auth/status' && method === 'GET') {
      sendJson(res, 200, { ok: true, auth: this.auth.status(), console: this.info() })
      return
    }
    if (path === '/api/auth/start' && method === 'POST') {
      await readJsonBody(req)
      const result = await this.auth.startDeviceCode()
      sendJson(res, 200, { ok: true, auth: result })
      return
    }
    if (path === '/api/auth/signout' && method === 'POST') {
      await readJsonBody(req)
      const status = await this.auth.signOut()
      sendJson(res, 200, { ok: true, auth: status })
      return
    }
    if (path === '/api/lists' && method === 'GET') {
      const overview = await this.service.overview()
      sendJson(res, 200, { ok: true, ...overview })
      return
    }
    if (path === '/api/tasks' && method === 'GET') {
      const view = url.searchParams.get('view') ?? 'open'
      const listId = url.searchParams.get('listId') ?? undefined
      const search = url.searchParams.get('search') ?? undefined
      const limit = url.searchParams.get('limit') ?? undefined
      const result = await this.service.queryTasks({ view, listId, search, limit })
      sendJson(res, 200, { ok: true, ...result })
      return
    }
    if (path === '/api/tasks' && method === 'POST') {
      const body = await readJsonBody(req)
      const task = await this.service.createTask(body)
      sendJson(res, 200, { ok: true, task })
      return
    }

    const taskMatch = /^\/api\/tasks\/([^/]+)(?:\/(complete|move))?$/.exec(path)
    if (taskMatch !== null) {
      const taskId = decodeURIComponent(taskMatch[1])
      const action = taskMatch[2] ?? ''
      if (action === 'complete' && method === 'POST') {
        const body = await readJsonBody(req)
        const task = await this.service.updateTask(taskId, { complete: body.complete !== false })
        sendJson(res, 200, { ok: true, task })
        return
      }
      if (action === 'move' && method === 'POST') {
        const body = await readJsonBody(req)
        const task = await this.service.updateTask(taskId, {
          moveToListId: body.listId,
          moveToListName: body.listName
        })
        sendJson(res, 200, { ok: true, task })
        return
      }
      if (action === '' && (method === 'PATCH' || method === 'POST')) {
        const body = await readJsonBody(req)
        const task = await this.service.updateTask(taskId, body)
        sendJson(res, 200, { ok: true, task })
        return
      }
      if (action === '' && method === 'DELETE') {
        const deleted = await this.service.deleteTask(taskId)
        sendJson(res, 200, { ok: true, deleted })
        return
      }
    }

    if (path === '/api/lists' && method === 'POST') {
      const body = await readJsonBody(req)
      const list = await this.service.createList(body.name)
      sendJson(res, 200, { ok: true, list })
      return
    }
    const listMatch = /^\/api\/lists\/([^/]+)$/.exec(path)
    if (listMatch !== null) {
      const listId = decodeURIComponent(listMatch[1])
      if (method === 'PATCH' || method === 'POST') {
        const body = await readJsonBody(req)
        const list = await this.service.renameList(listId, body.name)
        sendJson(res, 200, { ok: true, list })
        return
      }
      if (method === 'DELETE') {
        const removed = await this.service.deleteList(listId)
        sendJson(res, 200, { ok: true, removed })
        return
      }
    }

    if (path === '/api/automations' && method === 'GET') {
      sendJson(res, 200, { ok: true, rules: this.automations.list(), logs: this.stateStore.get().logs.slice(-30).reverse() })
      return
    }
    if (path === '/api/automations' && method === 'POST') {
      const body = await readJsonBody(req)
      const rule = this.automations.create(body)
      sendJson(res, 200, { ok: true, rule: this.automations.list().find((item) => item.id === rule.id) })
      return
    }
    const autoMatch = /^\/api\/automations\/([^/]+)(?:\/(run))?$/.exec(path)
    if (autoMatch !== null) {
      const id = decodeURIComponent(autoMatch[1])
      if (autoMatch[2] === 'run' && method === 'POST') {
        await readJsonBody(req)
        const result = await this.automations.runNow(id)
        sendJson(res, 200, { ok: true, result, rules: this.automations.list() })
        return
      }
      if (autoMatch[2] === undefined && (method === 'PATCH' || method === 'POST')) {
        const body = await readJsonBody(req)
        const rule = this.automations.update(id, body)
        sendJson(res, 200, { ok: true, rule: this.automations.list().find((item) => item.id === rule.id) })
        return
      }
      if (autoMatch[2] === undefined && method === 'DELETE') {
        const removed = this.automations.remove(id)
        sendJson(res, 200, { ok: true, removed })
        return
      }
    }

    if (path === '/api/digest' && (method === 'GET' || method === 'POST')) {
      if (method === 'POST') await readJsonBody(req)
      const period = url.searchParams.get('period') ?? 'today'
      const digest = await this.service.digest({ period })
      sendJson(res, 200, { ok: true, digest })
      return
    }
    if (path === '/api/qr' && method === 'GET') {
      const urls = this.urls()
      const target = urls?.lan[0] ?? urls?.loopback ?? ''
      const svg = qrSvg(target, { size: 260 })
      res.writeHead(200, { 'content-type': 'image/svg+xml; charset=utf-8', 'cache-control': 'no-store' })
      res.end(svg)
      return
    }
    if (path === '/api/settings' && method === 'GET') {
      sendJson(res, 200, {
        ok: true,
        timeZone: this.config.timeZone,
        clientId: this.auth.status().clientId,
        clientSource: this.auth.status().clientSource,
        notifications: this.stateStore.get().settings.notifications,
        openBrowser: this.config.openBrowser,
        console: this.info()
      })
      return
    }
    if (path === '/api/settings' && method === 'POST') {
      const body = await readJsonBody(req)
      if (body.clientId !== undefined) await this.auth.setClientId(String(body.clientId))
      if (body.notifications !== undefined) {
        this.stateStore.update((state) => {
          state.settings.notifications = body.notifications === true
        })
      }
      sendJson(res, 200, { ok: true, auth: this.auth.status() })
      return
    }
    if (path === '/api/console/rotate' && method === 'POST') {
      await readJsonBody(req)
      const token = this.stateStore.rotateConsoleToken()
      setCookie(res, token)
      const urls = this.urls()
      sendJson(res, 200, { ok: true, token, urls })
      return
    }

    sendJson(res, 404, { ok: false, code: 'not_found', message: `未知接口 ${method} ${path}` })
  }

  async bootstrap() {
    const auth = this.auth.status()
    const rules = this.automations.list()
    const settings = this.stateStore.get().settings
    const base = {
      ok: true,
      version: this.version,
      auth,
      signedIn: auth.signedIn,
      console: this.info(),
      automations: rules,
      latestDigest: this.stateStore.get().latestDigest,
      settings: {
        timeZone: this.config.timeZone,
        notifications: settings.notifications,
        openBrowser: this.config.openBrowser
      },
      links: {
        todoWeb: 'https://to-do.office.com/tasks/',
        todoApp: 'ms-to-do://'
      }
    }
    if (!auth.signedIn) {
      return { ...base, lists: [], totals: { lists: 0, open: 0, today: 0, overdue: 0, completed: 0 } }
    }
    try {
      const overview = await this.service.overview()
      return { ...base, ...overview }
    } catch (error) {
      return {
        ...base,
        lists: [],
        totals: { lists: 0, open: 0, today: 0, overdue: 0, completed: 0 },
        error: friendlyGraphMessage(error)
      }
    }
  }

  unauthorizedPage() {
    return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>需要访问令牌</title>
<style>body{margin:0;min-height:100vh;display:grid;place-items:center;background:#0b1220;color:#e5e7eb;font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;padding:24px}div{max-width:420px;line-height:1.7}h1{font-size:20px;margin:0 0 12px}p{color:#94a3b8;margin:0 0 8px}code{background:#1e293b;padding:2px 6px;border-radius:6px;color:#bfdbfe}</style></head>
<body><div><h1>需要访问令牌</h1><p>这个控制台只接受带访问令牌的链接。</p><p>请在 DSH 里让助手调用 <code>todo_open</code>，或直接使用工具返回的控制台链接（含 <code>/t/…</code>）。</p></div></body></html>`
  }
}
