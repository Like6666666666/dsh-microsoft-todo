import test from 'node:test'
import assert from 'node:assert/strict'
import { AuthManager, BUILTIN_CLIENT_ID } from '../lib/auth.js'

class FakeCredentials {
  constructor(payload = null) {
    this.payload = payload
    this.writes = 0
    this.deletes = 0
  }

  async readRecord() {
    return this.payload === null ? null : { kind: 'grant', payload: this.payload }
  }

  async modifyRecord(key, mutate) {
    this.writes += 1
    const current = this.payload === null ? undefined : { kind: 'grant', payload: this.payload }
    const next = await mutate(current)
    this.payload = next?.payload ?? null
  }

  async deleteRecord() {
    this.deletes += 1
    this.payload = null
  }
}

class FakeState {
  constructor() {
    this.state = { settings: { clientId: '' }, account: null }
  }

  get() {
    return this.state
  }

  update(mutate) {
    return mutate(this.state)
  }
}

function makeAuth({ fetchImpl, credentials = new FakeCredentials(), config = {}, stateStore = new FakeState() } = {}) {
  return new AuthManager({
    config: {
      tenant: 'common',
      scopes: 'offline_access Tasks.ReadWrite User.Read',
      clientId: '',
      timeZone: 'Asia/Shanghai',
      ...config
    },
    stateStore,
    credentials,
    fetchImpl,
    logger: { info() {}, warn() {} }
  })
}

function tokenFetch({ pendingTimes = 1, refreshed = { access_token: 'at2', refresh_token: 'rt2', expires_in: 3600 } } = {}) {
  let tokenCalls = 0
  return async (url, init) => {
    const body = new URLSearchParams(String(init?.body ?? ''))
    if (url.includes('/devicecode')) {
      return new Response(JSON.stringify({
        device_code: 'device-code',
        user_code: 'UC-123',
        verification_uri: 'https://login.microsoft.com/device',
        expires_in: 900,
        interval: 1,
        message: 'go'
      }), { status: 200 })
    }
    if (url.includes('/token')) {
      tokenCalls += 1
      if (body.get('grant_type') === 'urn:ietf:params:oauth:grant-type:device_code') {
        if (tokenCalls <= pendingTimes) {
          return new Response(JSON.stringify({ error: 'authorization_pending' }), { status: 400 })
        }
        return new Response(JSON.stringify({
          access_token: 'access-1',
          refresh_token: 'refresh-1',
          expires_in: 3600,
          token_type: 'Bearer',
          scope: 'Tasks.ReadWrite'
        }), { status: 200 })
      }
      return new Response(JSON.stringify(refreshed), { status: 200 })
    }
    if (url.includes('/me')) {
      return new Response(JSON.stringify({
        id: 'user-1',
        displayName: '测试用户',
        userPrincipalName: 'test@example.com',
        mail: 'test@example.com'
      }), { status: 200 })
    }
    return new Response('unexpected', { status: 500 })
  }
}

test('设备码流程：start → pending → 成功后写入凭据并暴露账户摘要', async () => {
  const credentials = new FakeCredentials()
  const auth = makeAuth({ fetchImpl: tokenFetch(), credentials })

  const started = await auth.startDeviceCode()
  assert.equal(started.userCode, 'UC-123')
  assert.equal(started.verificationUri, 'https://login.microsoft.com/device')
  assert.equal(auth.status().signedIn, false)

  auth.pending.nextPollAt = 0
  await auth.tick()
  assert.equal(auth.status().signedIn, false)
  assert.equal(auth.status().pending.lastError, null)

  auth.pending.nextPollAt = 0
  await auth.tick()
  assert.equal(auth.status().signedIn, true)
  assert.equal(auth.status().account.displayName, '测试用户')
  assert.equal(credentials.payload.accessToken, 'access-1')
  assert.equal(credentials.payload.refreshToken, 'refresh-1')
  // 状态里绝不出现令牌值
  assert.equal(JSON.stringify(auth.status()).includes('access-1'), false)
  assert.equal(JSON.stringify(auth.status()).includes('refresh-1'), false)
})

test('accessToken 过期后用 refresh token 换新并保存轮换后的 refresh token', async () => {
  const credentials = new FakeCredentials()
  const auth = makeAuth({ fetchImpl: tokenFetch(), credentials })
  await auth.startDeviceCode()
  auth.pending.nextPollAt = 0
  await auth.tick()
  auth.pending.nextPollAt = 0
  await auth.tick()

  auth.record.expiresAt = Date.now() - 1000
  const token = await auth.accessToken()
  assert.equal(token, 'at2')
  assert.equal(credentials.payload.refreshToken, 'rt2')
  assert.equal(auth.status().signedIn, true)
})

test('signOut 删除凭据并清空账户', async () => {
  const credentials = new FakeCredentials()
  const auth = makeAuth({ fetchImpl: tokenFetch(), credentials })
  await auth.startDeviceCode()
  auth.pending.nextPollAt = 0
  await auth.tick()
  auth.pending.nextPollAt = 0
  await auth.tick()
  assert.equal(auth.status().signedIn, true)

  const status = await auth.signOut()
  assert.equal(status.signedIn, false)
  assert.equal(credentials.payload, null)
  assert.equal(auth.status().account, null)
})

test('client id 优先级：配置 > 控制台自定义 > 内置公共客户端', async () => {
  const builtin = makeAuth({ fetchImpl: tokenFetch() })
  assert.deepEqual(builtin.clientIdInfo(), { clientId: BUILTIN_CLIENT_ID, source: 'builtin' })

  const custom = makeAuth({ fetchImpl: tokenFetch() })
  await custom.setClientId('11111111-1111-1111-1111-111111111111')
  assert.deepEqual(custom.clientIdInfo(), { clientId: '11111111-1111-1111-1111-111111111111', source: 'custom' })

  const fixed = makeAuth({
    fetchImpl: tokenFetch(),
    config: { clientId: '22222222-2222-2222-2222-222222222222' }
  })
  assert.deepEqual(fixed.clientIdInfo(), { clientId: '22222222-2222-2222-2222-222222222222', source: 'config' })
  await assert.rejects(() => fixed.setClientId('33333333-3333-3333-3333-333333333333'), /固定/)
})

test('setClientId 校验 UUID，并在改变时清除旧令牌', async () => {
  const credentials = new FakeCredentials({ accessToken: 'a', refreshToken: 'r', expiresAt: Date.now() + 100000, clientId: BUILTIN_CLIENT_ID })
  const auth = makeAuth({ fetchImpl: tokenFetch(), credentials })
  await auth.init()
  await assert.rejects(() => auth.setClientId('not-a-uuid'), /UUID/)
  await auth.setClientId('44444444-4444-4444-4444-444444444444')
  assert.equal(credentials.payload, null)
  assert.equal(credentials.deletes, 1)
})

test('未登录时 accessToken 抛出 auth_required', async () => {
  const auth = makeAuth({ fetchImpl: tokenFetch() })
  await assert.rejects(() => auth.accessToken(), (error) => error.code === 'auth_required')
})
