/**
 * Microsoft Graph 设备码（device code）登录 + 令牌刷新。
 *
 * 设计：
 *  - 只需要一个公共客户端（public client），不保存 client secret；
 *  - refresh token / access token 存在 DSH 的 credentials 记录里（`dsh-microsoft-todo/graph`）；
 *  - 设备码轮询由插件的定时器驱动，随时可在工具或控制台查询进度；
 *  - 对上层只暴露 accessToken()/status()/signOut()，任何令牌值都不进模型上下文。
 * @module dsh-microsoft-todo/auth
 */

import { normalizeTimeZone } from './dates.js'

/** 内置公共客户端：Microsoft Graph Command Line Tools。可在配置/控制台替换成自己的 Azure 应用。 */
export const BUILTIN_CLIENT_ID = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
export const TOKEN_RECORD_KEY = 'dsh-microsoft-todo/graph'
const LOGIN_BASE = 'https://login.microsoftonline.com'
const GRAPH_BASE = 'https://graph.microsoft.com/v1.0'
const REFRESH_SKEW_MS = 5 * 60000
const HTTP_TIMEOUT_MS = 30000

/** 认证缺失/失效，工具层会把它翻译成“请先登录”。 */
export class AuthRequiredError extends Error {
  constructor(message, status) {
    super(message)
    this.name = 'AuthRequiredError'
    this.code = 'auth_required'
    this.status = status
  }
}

function sanitizeTenant(tenant) {
  const text = typeof tenant === 'string' ? tenant.trim() : ''
  return /^[A-Za-z0-9.-]+$/.test(text) ? text : 'common'
}

function sanitizeClientId(clientId) {
  const text = typeof clientId === 'string' ? clientId.trim() : ''
  return /^[0-9a-fA-F-]{36}$/.test(text) ? text : ''
}

function normalizeScopes(scopes) {
  const list = String(scopes ?? '')
    .split(/\s+/)
    .map((s) => s.trim())
    .filter(Boolean)
  for (const required of ['offline_access', 'Tasks.ReadWrite']) {
    if (!list.includes(required)) list.push(required)
  }
  return [...new Set(list)].join(' ')
}

async function readResponseJson(response) {
  const text = await response.text()
  if (text.trim() === '') return {}
  try {
    return JSON.parse(text)
  } catch {
    return { error: 'invalid_response', error_description: text.slice(0, 500) }
  }
}

function describeOAuthError(body, fallback) {
  const code = typeof body.error === 'string' ? body.error : ''
  const description = typeof body.error_description === 'string' ? body.error_description : ''
  if (code === 'authorization_declined') return '登录被拒绝（authorization_declined）'
  if (code === 'expired_token') return '设备码已过期，请重新发起登录'
  if (code === 'invalid_grant') return '登录已失效，请重新登录'
  if (code === 'unauthorized_client' || code === 'invalid_client') {
    return `Microsoft 拒绝了该应用（${code}）。请检查 Azure 应用注册/账户类型，或在控制台换成自己的 client id。`
  }
  if (code !== '') return `${code}${description !== '' ? `：${description}` : ''}`
  return fallback
}

export class AuthManager {
  /**
   * @param {object} options
   * @param {object} options.config - 插件配置
   * @param {object} options.stateStore - StateStore
   * @param {object} [options.credentials] - ctx.credentials
   * @param {Function} [options.fetchImpl]
   * @param {object} [options.logger]
   */
  constructor({ config, stateStore, credentials, fetchImpl = globalThis.fetch, logger }) {
    this.config = config
    this.stateStore = stateStore
    this.credentials = credentials
    this.fetchImpl = fetchImpl
    this.logger = logger
    this.tenant = sanitizeTenant(config.tenant)
    this.scopes = normalizeScopes(config.scopes)
    this.timeZone = normalizeTimeZone(config.timeZone)
    this.pending = null
    this.record = null
    this.memoryRecord = null
    this.lastError = null
    this.loaded = false
    this.polling = false
  }

  /** 当前生效的 client id：配置 > 控制台覆盖 > 内置公共客户端。 */
  clientIdInfo() {
    const configured = sanitizeClientId(this.config.clientId)
    if (configured !== '') return { clientId: configured, source: 'config' }
    const custom = sanitizeClientId(this.stateStore.get().settings.clientId)
    if (custom !== '') return { clientId: custom, source: 'custom' }
    return { clientId: BUILTIN_CLIENT_ID, source: 'builtin' }
  }

  async init() {
    try {
      this.record = await this.readRecord()
      if (this.record !== null) {
        this.stateStore.update((state) => {
          state.account = this.record.account ?? state.account ?? null
        })
      }
    } catch (error) {
      this.lastError = error instanceof Error ? error.message : String(error)
      if (this.logger?.warn !== undefined) this.logger.warn('failed to read stored Microsoft To Do credential:', error)
    }
    this.loaded = true
    return this.status()
  }

  get signedIn() {
    const record = this.record
    return record !== null && typeof record === 'object' &&
      (typeof record.refreshToken === 'string' || (typeof record.accessToken === 'string' && record.expiresAt > Date.now()))
  }

  /** 模型/控制台可见的状态，绝不含令牌值。 */
  status() {
    const info = this.clientIdInfo()
    const record = this.record
    return {
      signedIn: this.signedIn,
      canRefresh: typeof record?.refreshToken === 'string' && record.refreshToken !== '',
      account: record?.account ?? this.stateStore.get().account ?? null,
      clientId: info.clientId,
      clientSource: info.source,
      accessExpiresAt: record?.expiresAt ?? null,
      tenant: this.tenant,
      scopes: this.scopes,
      pending: this.pending === null ? null : {
        userCode: this.pending.userCode,
        verificationUri: this.pending.verificationUri,
        verificationUriComplete: this.pending.verificationUriComplete ?? null,
        message: this.pending.message ?? null,
        expiresAt: this.pending.expiresAt,
        interval: this.pending.interval,
        lastError: this.pending.lastError ?? null
      },
      lastError: this.lastError
    }
  }

  statusForError() {
    return this.status()
  }

  async readRecord() {
    if (this.credentials !== undefined && this.credentials !== null) {
      const record = await this.credentials.readRecord(TOKEN_RECORD_KEY)
      return record?.payload ?? null
    }
    return this.memoryRecord
  }

  async writeRecord(payload) {
    if (this.credentials !== undefined && this.credentials !== null) {
      await this.credentials.modifyRecord(TOKEN_RECORD_KEY, async () => ({ kind: 'grant', payload }))
    } else {
      this.memoryRecord = payload
    }
    this.record = payload
  }

  async deleteRecord() {
    if (this.credentials !== undefined && this.credentials !== null) {
      await this.credentials.deleteRecord(TOKEN_RECORD_KEY)
    } else {
      this.memoryRecord = null
    }
    this.record = null
  }

  tokenUrl() {
    return `${LOGIN_BASE}/${this.tenant}/oauth2/v2.0/token`
  }

  deviceCodeUrl() {
    return `${LOGIN_BASE}/${this.tenant}/oauth2/v2.0/devicecode`
  }

  async postForm(url, params) {
    const response = await this.fetchImpl(url, {
      method: 'POST',
      headers: { 'content-type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams(params).toString(),
      signal: AbortSignal.timeout(HTTP_TIMEOUT_MS)
    })
    const body = await readResponseJson(response)
    if (!response.ok) {
      const error = new Error(describeOAuthError(body, `Microsoft 登录请求失败（HTTP ${response.status}）`))
      error.oauth = body
      error.statusCode = response.status
      throw error
    }
    return body
  }

  /** 发起设备码登录，返回给用户展示的 code/链接。 */
  async startDeviceCode() {
    this.lastError = null
    if (this.signedIn) return { alreadySignedIn: true, status: this.status() }
    const { clientId } = this.clientIdInfo()
    let body
    try {
      body = await this.postForm(this.deviceCodeUrl(), {
        client_id: clientId,
        scope: this.scopes
      })
    } catch (error) {
      this.lastError = error instanceof Error ? error.message : String(error)
      throw error
    }
    const expiresIn = Number(body.expires_in)
    const interval = Math.max(3, Number(body.interval) || 5)
    const now = Date.now()
    this.pending = {
      deviceCode: String(body.device_code),
      userCode: String(body.user_code),
      verificationUri: String(body.verification_uri),
      verificationUriComplete: body.verification_uri_complete ?? null,
      message: typeof body.message === 'string' ? body.message : null,
      expiresAt: now + (Number.isFinite(expiresIn) ? expiresIn * 1000 : 900000),
      interval,
      nextPollAt: now + interval * 1000,
      clientId,
      startedAt: now,
      lastError: null
    }
    return {
      alreadySignedIn: false,
      userCode: this.pending.userCode,
      verificationUri: this.pending.verificationUri,
      verificationUriComplete: this.pending.verificationUriComplete,
      message: this.pending.message,
      expiresIn: Math.max(0, Math.round((this.pending.expiresAt - now) / 1000)),
      interval,
      status: this.status()
    }
  }

  /** 定时器调用：推进设备码轮询；无 pending 时立即返回。 */
  async tick() {
    if (this.polling || this.pending === null) return
    const pending = this.pending
    if (Date.now() >= pending.expiresAt) {
      pending.lastError = '设备码已过期，请重新发起登录'
      this.lastError = pending.lastError
      this.pending = null
      return
    }
    if (Date.now() < pending.nextPollAt) return
    this.polling = true
    try {
      const { clientId } = this.clientIdInfo()
      const response = await this.fetchImpl(this.tokenUrl(), {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
          client_id: clientId,
          device_code: pending.deviceCode
        }).toString(),
        signal: AbortSignal.timeout(HTTP_TIMEOUT_MS)
      })
      const body = await readResponseJson(response)
      if (!response.ok) {
        if (body.error === 'authorization_pending') {
          pending.nextPollAt = Date.now() + pending.interval * 1000
          return
        }
        if (body.error === 'slow_down') {
          pending.interval += 5
          pending.nextPollAt = Date.now() + pending.interval * 1000
          return
        }
        pending.lastError = describeOAuthError(body, '登录轮询失败')
        this.lastError = pending.lastError
        this.pending = null
        return
      }
      await this.acceptTokenResponse(body)
      this.pending = null
      this.lastError = null
      if (this.logger?.info !== undefined) this.logger.info('Microsoft To Do account signed in')
    } catch (error) {
      pending.nextPollAt = Date.now() + pending.interval * 1000
      pending.lastError = error instanceof Error ? error.message : String(error)
      this.lastError = pending.lastError
    } finally {
      this.polling = false
    }
  }

  async acceptTokenResponse(body) {
    const now = Date.now()
    const expiresIn = Number(body.expires_in)
    const { clientId } = this.clientIdInfo()
    const account = await this.fetchMe(body.access_token).catch(() => null)
    const record = {
      accessToken: typeof body.access_token === 'string' ? body.access_token : '',
      refreshToken: typeof body.refresh_token === 'string' ? body.refresh_token : (this.record?.refreshToken ?? ''),
      expiresAt: now + (Number.isFinite(expiresIn) ? expiresIn * 1000 : 3600000),
      scope: typeof body.scope === 'string' ? body.scope : this.scopes,
      tokenType: typeof body.token_type === 'string' ? body.token_type : 'Bearer',
      clientId,
      tenant: this.tenant,
      account: account ?? this.record?.account ?? null,
      signedInAt: now
    }
    await this.writeRecord(record)
    this.stateStore.update((state) => {
      state.account = record.account
    })
  }

  async fetchMe(accessToken) {
    const response = await this.fetchImpl(`${GRAPH_BASE}/me?$select=id,displayName,userPrincipalName,mail`, {
      headers: { authorization: `Bearer ${accessToken}` },
      signal: AbortSignal.timeout(15000)
    })
    if (!response.ok) return null
    const body = await readResponseJson(response)
    if (typeof body.id !== 'string') return null
    return {
      id: body.id,
      displayName: typeof body.displayName === 'string' ? body.displayName : '',
      userPrincipalName: typeof body.userPrincipalName === 'string' ? body.userPrincipalName : '',
      mail: typeof body.mail === 'string' ? body.mail : ''
    }
  }

  /** 取得可用 access token；过期则用 refresh token 换新。 */
  async accessToken({ forceRefresh = false } = {}) {
    if (this.record === null) {
      this.record = await this.readRecord()
    }
    const record = this.record
    if (!forceRefresh && record !== null && typeof record.accessToken === 'string' &&
      record.accessToken !== '' && Number(record.expiresAt) - REFRESH_SKEW_MS > Date.now()) {
      return record.accessToken
    }
    if (record === null || typeof record.refreshToken !== 'string' || record.refreshToken === '') {
      throw new AuthRequiredError('还没有登录 Microsoft 账号，请先完成设备码登录。', this.status())
    }
    const { clientId } = this.clientIdInfo()
    let body
    try {
      body = await this.postForm(this.tokenUrl(), {
        grant_type: 'refresh_token',
        client_id: clientId,
        refresh_token: record.refreshToken,
        scope: this.scopes
      })
    } catch (error) {
      const code = error?.oauth?.error
      if (code === 'invalid_grant' || code === 'interaction_required' || code === 'consent_required') {
        await this.deleteRecord().catch(() => {})
        this.stateStore.update((state) => {
          state.account = null
        })
        throw new AuthRequiredError('登录已失效，请重新登录 Microsoft 账号。', this.status())
      }
      throw error
    }
    await this.acceptTokenResponse({ ...body, refresh_token: body.refresh_token ?? record.refreshToken })
    return this.record.accessToken
  }

  async signOut() {
    this.pending = null
    this.lastError = null
    await this.deleteRecord()
    this.stateStore.update((state) => {
      state.account = null
    })
    return this.status()
  }

  /** 控制台设置自定义 Azure 应用 client id（空字符串 = 回到内置客户端）。 */
  async setClientId(value) {
    const trimmed = String(value ?? '').trim()
    const next = sanitizeClientId(trimmed)
    const fixed = sanitizeClientId(this.config.clientId)
    if (fixed !== '') throw new Error('client id 已在插件配置中固定，请修改 cordis.patch.yml 后再试')
    if (trimmed !== '' && next === '') throw new Error('client id 必须是 36 位 UUID 格式')
    const previous = sanitizeClientId(this.stateStore.get().settings.clientId)
    this.stateStore.update((state) => {
      state.settings.clientId = next
    })
    if (previous !== next) {
      await this.deleteRecord().catch(() => {})
      this.stateStore.update((state) => {
        state.account = null
      })
    }
    return this.clientIdInfo()
  }
}
