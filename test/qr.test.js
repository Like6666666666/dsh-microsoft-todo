import test from 'node:test'
import assert from 'node:assert/strict'
import { qrMatrix, qrSvg, qrDataUrl } from '../lib/qr.js'

test('qrMatrix 返回带定位图案的方阵', () => {
  const rows = qrMatrix('http://192.168.1.8:37421/t/abc/', { ecc: 'M' })
  const count = rows.length
  assert.ok(count >= 21)
  assert.equal(count % 4, 1)
  for (const row of rows) assert.equal(row.length, count)

  // 三个角上的 7x7 定位图案：外框黑、内圈白、中心 3x3 黑
  const finder = (ox, oy) => {
    for (let y = 0; y < 7; y += 1) {
      for (let x = 0; x < 7; x += 1) {
        const dark = rows[oy + y][ox + x]
        const border = x === 0 || x === 6 || y === 0 || y === 6
        const inner = x >= 2 && x <= 4 && y >= 2 && y <= 4
        assert.equal(dark, border || inner)
      }
    }
  }
  finder(0, 0)
  finder(count - 7, 0)
  finder(0, count - 7)
})

test('qrSvg 生成自包含 SVG，qrDataUrl 可作 img src', () => {
  const svg = qrSvg('hello', { size: 120, margin: 4 })
  assert.match(svg, /^<svg xmlns="http:\/\/www\.w3\.org\/2000\/svg"/)
  assert.match(svg, /viewBox="0 0 29 29"/) // 21 模块 + 4*2 静区
  assert.match(svg, /fill="#0b1220"/)

  const url = qrDataUrl('hello')
  assert.match(url, /^data:image\/svg\+xml;base64,/)
  const decoded = Buffer.from(url.split(',')[1], 'base64').toString('utf8')
  assert.match(decoded, /^<svg/)
})

test('不同内容产生不同矩阵', () => {
  const a = qrMatrix('https://example.com/a').map((row) => row.join('')).join('|')
  const b = qrMatrix('https://example.com/b').map((row) => row.join('')).join('|')
  assert.notEqual(a, b)
})
