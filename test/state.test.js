import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdtempSync, readFileSync, writeFileSync, existsSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { StateStore, newConsoleToken } from '../lib/state.js'

function tempFile(name = 'state.json') {
  const dir = mkdtempSync(join(tmpdir(), 'dsh-microsoft-todo-test-'))
  return join(dir, name)
}

test('StateStore 初始化默认值并生成访问令牌', () => {
  const file = tempFile()
  const store = new StateStore(file)
  store.load()
  const state = store.get()
  assert.equal(state.version, 1)
  assert.match(state.console.token, /^[a-f0-9]{48}$/)
  assert.equal(state.settings.notifications, true)
  assert.deepEqual(state.automations, [])
  assert.equal(existsSync(file), true)
})

test('StateStore 持久化并重新加载', () => {
  const file = tempFile()
  const first = new StateStore(file)
  first.load()
  const token = first.get().console.token
  first.update((state) => {
    state.automations.push({ id: 'a1', name: '测试' })
    state.settings.notifications = false
  })
  const second = new StateStore(file)
  second.load()
  assert.equal(second.get().console.token, token)
  assert.equal(second.get().automations[0].name, '测试')
  assert.equal(second.get().settings.notifications, false)
})

test('StateStore 遇到损坏文件时备份并从默认值恢复', () => {
  const file = tempFile()
  writeFileSync(file, '{ not json', 'utf8')
  const store = new StateStore(file)
  store.load()
  assert.match(store.get().console.token, /^[a-f0-9]{48}$/)
  const backups = readdirSync(join(file, '..')).filter((name) => name.includes('.corrupt-'))
  assert.equal(backups.length, 1)
})

test('rotateConsoleToken 换新令牌并落盘', () => {
  const file = tempFile()
  const store = new StateStore(file)
  store.load()
  const before = store.get().console.token
  const after = store.rotateConsoleToken()
  assert.notEqual(before, after)
  assert.equal(after, store.get().console.token)
  const onDisk = JSON.parse(readFileSync(file, 'utf8'))
  assert.equal(onDisk.console.token, after)
})

test('newConsoleToken 每次不同且长度稳定', () => {
  const a = newConsoleToken()
  const b = newConsoleToken()
  assert.notEqual(a, b)
  assert.match(a, /^[a-f0-9]{48}$/)
})
