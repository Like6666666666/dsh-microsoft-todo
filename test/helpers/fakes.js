/**
 * 测试用的最小状态存储与认证桩。
 */

export class MemoryStateStore {
  constructor(state = {}) {
    this.state = {
      version: 1,
      console: { token: 'a'.repeat(48), rotatedAt: 0 },
      settings: { clientId: '', notifications: true },
      account: null,
      automations: [],
      logs: [],
      latestDigest: null,
      ...state
    }
    this.saved = 0
  }

  get() {
    return this.state
  }

  save() {
    this.saved += 1
  }

  update(mutate) {
    const result = mutate(this.state)
    this.save()
    return result
  }

  addLog(entry) {
    this.state.logs.push(entry)
  }

  rotateConsoleToken() {
    this.state.console.token = 'b'.repeat(48)
    return this.state.console.token
  }
}

export function fakeAuth({ signedIn = true, account = { displayName: '测试用户', userPrincipalName: 'test@example.com' } } = {}) {
  return {
    signedIn,
    status: () => ({
      signedIn,
      account,
      clientId: '14d82eec-204b-4c2f-b7e8-296a70dab67e',
      clientSource: 'builtin',
      canRefresh: true,
      accessExpiresAt: Date.now() + 3600000,
      tenant: 'common',
      scopes: 'offline_access Tasks.ReadWrite User.Read',
      pending: null,
      lastError: null
    }),
    async accessToken() {
      return 'fake-token'
    },
    async startDeviceCode() {
      return {
        alreadySignedIn: signedIn,
        userCode: 'UC-123',
        verificationUri: 'https://login.microsoft.com/device',
        expiresIn: 900,
        status: fakeAuth({ signedIn, account }).status()
      }
    },
    async signOut() {
      return fakeAuth({ signedIn: false, account: null }).status()
    },
    async setClientId(value) {
      return { clientId: value, source: value === '' ? 'builtin' : 'custom' }
    }
  }
}
