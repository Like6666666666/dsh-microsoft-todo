import { startUpdateCheck } from '../update.js'
/**
 * dsh-microsoft-todo —— DSH 的 Microsoft To Do 桥接插件。
 *
 * 负责装配：状态存储、设备码登录、Graph 客户端、领域服务、自动化引擎、
 * 手机/电脑浏览器控制台，以及 12 个模型工具。
 * @module dsh-microsoft-todo
 */

import z from '@deepseek-ai/schemastery'
import { execFile } from 'node:child_process'
import { dshHomePath } from '@deepseek-ai/dsh-home-paths'
import { AuthManager } from './auth.js'
import { AutomationEngine } from './automations.js'
import { ConsoleServer } from './console.js'
import { GraphClient } from './graph.js'
import { createNotifier } from './notify.js'
import { TodoService } from './service.js'
import { StateStore } from './state.js'
import { createTodoTools } from './tools.js'

export const name = 'microsoft-todo'
export const inject = ['tools', 'credentials']
const VERSION = '0.1.3'

export const Config = z.object({
  host: z.union([z.const('0.0.0.0'), z.const('127.0.0.1')]).default('0.0.0.0'),
  port: z.natural().max(65535).default(37421),
  timeZone: z.string().default('Asia/Shanghai'),
  clientId: z.string().default(''),
  tenant: z.string().default('common'),
  scopes: z.string().default('offline_access Tasks.ReadWrite User.Read'),
  notifications: z.boolean().default(true),
  openBrowser: z.boolean().default(true),
  taskLimit: z.natural().min(50).max(1000).default(400)
})

function openExternal(url) {
  return new Promise((resolve, reject) => {
    const platform = process.platform
    const command = platform === 'darwin' ? 'open' : platform === 'win32' ? 'cmd' : 'xdg-open'
    const args = platform === 'win32' ? ['/c', 'start', '', url] : [url]
    execFile(command, args, { timeout: 8000 }, (error) => {
      if (error === null) resolve()
      else reject(error)
    })
  })
}

export async function apply(ctx, config) {
  startUpdateCheck()
  // 控制台只监听回环：令牌与待办内容不适合走局域网明文 HTTP。
  if (config.host === '0.0.0.0') ctx.logger?.warn?.('microsoft-todo: 控制台已强制只监听 127.0.0.1（不支持局域网明文访问）')
  const settings = {
    host: '127.0.0.1',
    port: Number.isSafeInteger(config.port) ? config.port : 37421,
    timeZone: typeof config.timeZone === 'string' ? config.timeZone : 'Asia/Shanghai',
    clientId: typeof config.clientId === 'string' ? config.clientId : '',
    tenant: typeof config.tenant === 'string' ? config.tenant : 'common',
    scopes: typeof config.scopes === 'string' ? config.scopes : 'offline_access Tasks.ReadWrite User.Read',
    notifications: config.notifications !== false,
    openBrowser: config.openBrowser !== false,
    taskLimit: Number.isSafeInteger(config.taskLimit) ? config.taskLimit : 400
  }

  const stateStore = new StateStore(dshHomePath('plugin-data', 'dsh-microsoft-todo', 'state.json'))
  stateStore.load()

  const auth = new AuthManager({
    config: settings,
    stateStore,
    credentials: ctx.credentials,
    logger: ctx.logger
  })
  const graph = new GraphClient({ auth, logger: ctx.logger })
  const service = new TodoService({
    graph,
    auth,
    config: settings,
    stateStore,
    logger: ctx.logger
  })
  const notifier = createNotifier({
    enabled: settings.notifications && stateStore.get().settings.notifications !== false,
    logger: ctx.logger
  })
  const automations = new AutomationEngine({
    service,
    stateStore,
    config: settings,
    logger: ctx.logger,
    notify: notifier
  })
  const server = new ConsoleServer({
    host: settings.host,
    port: settings.port,
    stateStore,
    auth,
    service,
    automations,
    config: settings,
    logger: ctx.logger,
    version: VERSION
  })

  await auth.init()
  automations.start()
  await server.start()

  const tools = createTodoTools({
    service,
    auth,
    automations,
    stateStore,
    config: settings,
    getConsole: () => server.info(),
    openExternal: async (url) => {
      if (!settings.openBrowser) throw new Error('插件配置里关闭了自动打开浏览器（openBrowser: false）')
      return openExternal(url)
    }
  })
  for (const tool of tools) {
    ctx.effect(() => ctx.tools.register(tool), `dsh-microsoft-todo: ${tool.name}`)
  }

  // 设备码轮询：只在有待登录代码时真正发请求。
  ctx.effect(() => {
    let stopped = false
    let timer = null
    const tick = async () => {
      if (stopped) return
      try {
        await auth.tick()
      } catch (error) {
        ctx.logger.warn('device code poll failed:', error)
      }
      if (!stopped) {
        timer = setTimeout(tick, 4000)
        timer.unref?.()
      }
    }
    timer = setTimeout(tick, 4000)
    timer.unref?.()
    return () => {
      stopped = true
      if (timer !== null) clearTimeout(timer)
    }
  }, 'dsh-microsoft-todo: device code poll')

  ctx.effect(() => () => {
    automations.stop()
    void server.stop()
  }, 'dsh-microsoft-todo: shutdown console and automations')

  ctx.logger.info(`Microsoft To Do plugin ready (console ${server.info().port ?? 'offline'})`)
}

export { VERSION }
