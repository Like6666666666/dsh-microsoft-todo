/**
 * 局域网地址发现：手机控制台需要电脑在局域网中的 IPv4 地址。
 * @module dsh-microsoft-todo/net
 */

import { networkInterfaces } from 'node:os'

function isPrivateIPv4(address) {
  if (/^10\./.test(address)) return true
  if (/^192\.168\./.test(address)) return true
  if (/^172\.(1[6-9]|2\d|3[01])\./.test(address)) return true
  return false
}

/** 所有可用的局域网 IPv4（排除回环、链路本地、虚拟 docker/utun 之外的非私网地址）。 */
export function lanAddresses() {
  const result = []
  const interfaces = networkInterfaces()
  for (const [name, entries] of Object.entries(interfaces)) {
    for (const entry of entries ?? []) {
      if (entry.family !== 'IPv4' || entry.internal) continue
      if (entry.address.startsWith('169.254.')) continue
      result.push({ name, address: entry.address, private: isPrivateIPv4(entry.address) })
    }
  }
  result.sort((a, b) => {
    if (a.private !== b.private) return a.private ? -1 : 1
    if (a.name.startsWith('en') !== b.name.startsWith('en')) return a.name.startsWith('en') ? -1 : 1
    return a.name.localeCompare(b.name)
  })
  return result
}

export function preferredLanAddress() {
  const list = lanAddresses()
  return list.find((entry) => entry.private)?.address ?? list[0]?.address ?? '127.0.0.1'
}

/** 生成控制台链接：回环 + 局域网（带访问令牌）。 */
export function consoleUrls(port, token) {
  const path = `/t/${token}/`
  const loopback = `http://127.0.0.1:${port}${path}`
  const addresses = lanAddresses()
  const lan = addresses
    .filter((entry) => entry.private)
    .map((entry) => `http://${entry.address}:${port}${path}`)
  return {
    loopback,
    lan: lan.length > 0 ? lan : [`http://${preferredLanAddress()}:${port}${path}`],
    addresses
  }
}
