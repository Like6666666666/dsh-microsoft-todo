/**
 * 极简 Microsoft Graph 客户端：JSON 请求、鉴权重试、429 退避、错误归一化。
 * 只依赖全局 fetch，方便在 DSH 宿主里运行，也方便测试时注入假的 fetch。
 * @module dsh-microsoft-todo/graph
 */

const DEFAULT_BASE = 'https://graph.microsoft.com/v1.0'
const DEFAULT_TIMEOUT_MS = 30000

export class GraphError extends Error {
  constructor(message, { status = 0, code = '', requestId = '', body = null, retryAfter = null } = {}) {
    super(message)
    this.name = 'GraphError'
    this.status = status
    this.code = code
    this.requestId = requestId
    this.body = body
    this.retryAfter = retryAfter
  }
}

/** 把 Microsoft 常见错误翻译成给用户看的中文提示。 */
export function friendlyGraphMessage(error) {
  if (!(error instanceof GraphError)) return error instanceof Error ? error.message : String(error)
  if (error.code === 'MailboxNotEnabledForRESTAPI') {
    return '该 Microsoft 账户的邮箱尚未启用 To Do REST API（MailboxNotEnabledForRESTAPI）。这是微软侧限制，请换一个已开通 To Do 的账户或稍后重试。'
  }
  if (error.status === 401) return 'Microsoft 登录已失效，请重新登录。'
  if (error.status === 403) return '没有权限执行该操作。若使用共享清单，请确认账户有访问权限；工作/学校账户可能需要管理员同意。'
  if (error.status === 429) return 'Microsoft Graph 请求太频繁，请稍后再试。'
  if (error.status === 404) return '找不到对应的清单或任务（可能已被删除）。'
  if (error.status >= 500) return `Microsoft Graph 暂时不可用（HTTP ${error.status}），请稍后重试。`
  return error.message
}

function parseJson(text) {
  if (text.trim() === '') return null
  try {
    return JSON.parse(text)
  } catch {
    return { raw: text.slice(0, 2000) }
  }
}

function sleep(ms, signal) {
  return new Promise((resolve, reject) => {
    if (signal?.aborted === true) {
      reject(new Error('aborted'))
      return
    }
    const timer = setTimeout(resolve, ms)
    const onAbort = () => {
      clearTimeout(timer)
      reject(new Error('aborted'))
    }
    signal?.addEventListener('abort', onAbort, { once: true })
  })
}

export class GraphClient {
  constructor({ auth, fetchImpl = globalThis.fetch, baseUrl = DEFAULT_BASE, timeoutMs = DEFAULT_TIMEOUT_MS, logger }) {
    this.auth = auth
    this.fetchImpl = fetchImpl
    this.baseUrl = baseUrl.replace(/\/+$/, '')
    this.timeoutMs = timeoutMs
    this.logger = logger
  }

  url(path, query) {
    let url
    if (/^https?:\/\//i.test(path)) url = path
    else url = `${this.baseUrl}${path.startsWith('/') ? '' : '/'}${path}`
    if (query !== undefined && query !== null) {
      const params = new URLSearchParams()
      for (const [key, value] of Object.entries(query)) {
        if (value === undefined || value === null) continue
        params.set(key, String(value))
      }
      const qs = params.toString()
      if (qs !== '') url += `${url.includes('?') ? '&' : '?'}${qs}`
    }
    return url
  }

  /**
   * 执行一次 Graph 请求。
   * @param {string} path - `/me/todo/lists` 或完整 nextLink
   * @param {object} [options]
   * @returns {Promise<any>}
   */
  async request(path, { method = 'GET', body, query, signal, maxAttempts = 3 } = {}) {
    let forceRefresh = false
    let attempt = 0
    let lastError = null
    while (attempt < maxAttempts) {
      attempt += 1
      let token
      try {
        token = await this.auth.accessToken({ forceRefresh })
      } catch (error) {
        throw error
      }
      forceRefresh = false
      const timeout = AbortSignal.timeout(this.timeoutMs)
      const combined = signal === undefined ? timeout : AbortSignal.any([signal, timeout])
      let response
      try {
        response = await this.fetchImpl(this.url(path, query), {
          method,
          headers: {
            authorization: `Bearer ${token}`,
            accept: 'application/json',
            ...(body === undefined ? {} : { 'content-type': 'application/json' })
          },
          body: body === undefined ? undefined : JSON.stringify(body),
          signal: combined
        })
      } catch (error) {
        if (signal?.aborted === true) throw new Error('操作已取消')
        lastError = new GraphError(`无法连接 Microsoft Graph：${error instanceof Error ? error.message : String(error)}`)
        if (attempt < 2) {
          await sleep(500, signal).catch(() => {})
          continue
        }
        throw lastError
      }

      const text = await response.text()
      const payload = parseJson(text)
      if (response.ok) return payload

      const requestId = response.headers?.get?.('request-id') ?? payload?.error?.innerError?.['request-id'] ?? ''
      const code = payload?.error?.code ?? payload?.code ?? ''
      const message = payload?.error?.message ?? payload?.message ?? `Microsoft Graph 请求失败（HTTP ${response.status}）`
      const retryAfterHeader = response.headers?.get?.('retry-after')
      const retryAfter = retryAfterHeader === null || retryAfterHeader === undefined ? null : Number(retryAfterHeader)
      const graphError = new GraphError(message, {
        status: response.status,
        code,
        requestId,
        body: payload,
        retryAfter: Number.isFinite(retryAfter) ? retryAfter : null
      })

      if (response.status === 401 && attempt < maxAttempts) {
        forceRefresh = true
        continue
      }
      if (response.status === 429 && attempt < maxAttempts) {
        const waitMs = Math.min(15000, Math.max(1000, (graphError.retryAfter ?? 2) * 1000))
        if (this.logger?.warn !== undefined) this.logger.warn(`Graph 429, retrying in ${waitMs}ms`)
        await sleep(waitMs, signal).catch(() => {})
        continue
      }
      if (response.status >= 500 && attempt < maxAttempts) {
        await sleep(700 * attempt, signal).catch(() => {})
        lastError = graphError
        continue
      }
      throw graphError
    }
    throw lastError ?? new GraphError('Microsoft Graph 请求失败')
  }

  get(path, options = {}) {
    return this.request(path, { ...options, method: 'GET' })
  }

  post(path, body, options = {}) {
    return this.request(path, { ...options, method: 'POST', body })
  }

  patch(path, body, options = {}) {
    return this.request(path, { ...options, method: 'PATCH', body })
  }

  delete(path, options = {}) {
    return this.request(path, { ...options, method: 'DELETE' })
  }
}
