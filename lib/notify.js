/**
 * 本机系统通知（可选）。To Do 自己的提醒由微软推送，这里的通知只用于自动化结果。
 * @module dsh-microsoft-todo/notify
 */

import { execFile } from 'node:child_process'

function escapeAppleScript(text) {
  return String(text).replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\r?\n/g, '\\n').slice(0, 400)
}

/** 创建通知函数；失败只记日志，不影响自动化结果。 */
export function createNotifier({ enabled = true, logger } = {}) {
  return (title, body) => {
    if (!enabled) return
    const safeTitle = String(title ?? '微软待办').slice(0, 120)
    const safeBody = String(body ?? '').slice(0, 500)
    try {
      if (process.platform === 'darwin') {
        const script = `display notification "${escapeAppleScript(safeBody)}" with title "微软待办" subtitle "${escapeAppleScript(safeTitle)}"`
        execFile('osascript', ['-e', script], { timeout: 5000 }, (error) => {
          if (error !== null && logger?.warn !== undefined) logger.warn('notification failed:', error.message)
        })
      } else if (process.platform === 'linux') {
        execFile('notify-send', ['-a', 'DSH 微软待办', safeTitle, safeBody], { timeout: 5000 }, () => {})
      }
    } catch (error) {
      if (logger?.warn !== undefined) logger.warn('notification failed:', error)
    }
  }
}
