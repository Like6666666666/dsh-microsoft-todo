/**
 * 插件持久状态：控制台令牌、登录账户摘要、自动化规则、运行日志、最近摘要。
 * 令牌本身存在 DSH credentials 记录里；这里只放非机密状态。
 * @module dsh-microsoft-todo/state
 */

import { chmodSync, existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs'
import { dirname } from 'node:path'
import { randomBytes } from 'node:crypto'

const VERSION = 1
const MAX_LOGS = 200

/** 生成控制台访问令牌（48 位十六进制，足够抵抗局域网爆破）。 */
export function newConsoleToken() {
  return randomBytes(24).toString('hex')
}

/** 状态默认值。 */
export function defaultState() {
  return {
    version: VERSION,
    createdAt: Date.now(),
    console: {
      token: newConsoleToken(),
      rotatedAt: Date.now()
    },
    settings: {
      /** 控制台里覆盖的自定义 Azure 应用 client id；空表示使用内置公共客户端。 */
      clientId: '',
      /** 是否由控制台显示桌面通知（仅本机）。 */
      notifications: true
    },
    account: null,
    automations: [],
    logs: [],
    latestDigest: null
  }
}

function asObject(value) {
  return value !== null && typeof value === 'object' && !Array.isArray(value) ? value : {}
}

function normalize(raw) {
  const base = defaultState()
  if (raw === null || typeof raw !== 'object' || Array.isArray(raw)) return base
  const state = {
    ...base,
    ...raw,
    console: { ...base.console, ...asObject(raw.console) },
    settings: { ...base.settings, ...asObject(raw.settings) },
    automations: Array.isArray(raw.automations) ? raw.automations : [],
    logs: Array.isArray(raw.logs) ? raw.logs.slice(-MAX_LOGS) : [],
    latestDigest: asObject(raw.latestDigest).generatedAt === undefined ? null : raw.latestDigest
  }
  if (typeof state.console.token !== 'string' || !/^[a-f0-9]{32,128}$/.test(state.console.token)) {
    state.console.token = newConsoleToken()
  }
  if (typeof state.settings.clientId !== 'string') state.settings.clientId = ''
  if (typeof state.settings.notifications !== 'boolean') state.settings.notifications = true
  return state
}

/** 轻量 JSON 状态存储：同步读写 + 原子替换，够小且不阻塞事件循环。 */
export class StateStore {
  constructor(file) {
    this.file = file
    this.state = defaultState()
    this.loaded = false
  }

  load() {
    try {
      if (existsSync(this.file)) {
        const text = readFileSync(this.file, 'utf8')
        this.state = normalize(JSON.parse(text))
      } else {
        this.state = defaultState()
      }
    } catch (error) {
      // 损坏的状态不应让插件起不来：保留一份 .corrupt 备份，从默认值重新开始。
      try {
        if (existsSync(this.file)) renameSync(this.file, `${this.file}.corrupt-${Date.now()}`)
      } catch {
        /* best effort */
      }
      console.warn('[dsh-microsoft-todo] state file unreadable, starting fresh:', error instanceof Error ? error.message : error)
      this.state = defaultState()
    }
    this.loaded = true
    this.save()
    return this.state
  }

  get() {
    return this.state
  }

  save() {
    try {
      mkdirSync(dirname(this.file), { recursive: true })
      const tmp = `${this.file}.tmp-${process.pid}`
      writeFileSync(tmp, `${JSON.stringify(this.state, null, 2)}\n`, { mode: 0o600 })
      renameSync(tmp, this.file)
      try {
        chmodSync(this.file, 0o600)
      } catch {
        /* Windows / exotic FS */
      }
    } catch (error) {
      console.warn('[dsh-microsoft-todo] failed to persist state:', error instanceof Error ? error.message : error)
    }
  }

  /** 修改状态并立即落盘；回调抛错时不保存。 */
  update(mutate) {
    const result = mutate(this.state)
    this.save()
    return result
  }

  addLog(entry) {
    this.state.logs.push({ at: Date.now(), ...entry })
    if (this.state.logs.length > MAX_LOGS) this.state.logs.splice(0, this.state.logs.length - MAX_LOGS)
    this.save()
  }

  rotateConsoleToken() {
    this.state.console.token = newConsoleToken()
    this.state.console.rotatedAt = Date.now()
    this.save()
    return this.state.console.token
  }
}
