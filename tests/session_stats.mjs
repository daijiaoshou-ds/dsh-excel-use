// 会话日志：多帧 zstd，按 magic 切帧逐帧解再拼。
// 目标：① 每个工具调了哪些、几次、回多少字节/几张图 ② token 账单
import { readFileSync } from 'node:fs'
import { zstdDecompressSync } from 'node:zlib'

const MAGIC = Buffer.from([0x28, 0xb5, 0x2f, 0xfd])
const buf = readFileSync(process.argv[2])

const offsets = []
let at = buf.indexOf(MAGIC, 0)
while (at !== -1) { offsets.push(at); at = buf.indexOf(MAGIC, at + 4) }
const parts = []
for (let i = 0; i < offsets.length; i++) {
  const end = i + 1 < offsets.length ? offsets[i + 1] : buf.length
  try { parts.push(zstdDecompressSync(buf.subarray(offsets[i], end))) } catch { /* skip */ }
}
const lines = Buffer.concat(parts).toString('utf8').split('\n').filter(Boolean)
const recs = []
for (const ln of lines) { try { recs.push(JSON.parse(ln)) } catch { /* skip */ } }

const calls = recs.filter((r) => r.type === 'tool/call')
const results = recs.filter((r) => r.type === 'tool/result')

const stat = new Map()
const bump = (name, k, v) => {
  const s = stat.get(name) ?? { calls: 0, text: 0, images: 0, err: 0 }
  s[k] += v
  stat.set(name, s)
}
for (const c of calls) bump(c.data?.name ?? '?', 'calls', 1)
for (const r of results) {
  const name = calls.find((c) => c.data?.callId === r.data?.message?.toolCallId)?.data?.name ?? '?'
  const content = r.data?.message?.content ?? []
  let text = 0, images = 0
  for (const b of content) {
    if (b.type === 'text') text += (b.text ?? '').length
    if (b.type === 'image') images++
  }
  bump(name, 'text', text)
  bump(name, 'images', images)
  if (r.data?.message?.isError) bump(name, 'err', 1)
}

console.log('--- 工具调用 ---')
console.log('  次数  返回字符  图片  报错  工具')
let tc = 0, tt = 0, ti = 0
for (const [n, s] of [...stat].sort((a, b) => b[1].calls - a[1].calls)) {
  tc += s.calls; tt += s.text; ti += s.images
  console.log(String(s.calls).padStart(5), String(s.text).padStart(10), String(s.images).padStart(6), String(s.err).padStart(5), ' ', n)
}
console.log(`合计 ${tc} 次，返回 ${tt.toLocaleString()} 字符，${ti} 张图`)

let inU = 0, cr = 0, cw = 0, out = 0, peak = 0, peakAt = 0, n = 0
for (const r of recs) {
  const u = r.usage ?? r.data?.usage
  if (r.type !== 'assistant/message' || !u) continue
  n++
  inU += u.inputTokens ?? 0; cr += u.cacheReadTokens ?? 0
  cw += u.cacheWriteTokens ?? 0; out += u.outputTokens ?? 0
  if ((u.totalTokens ?? 0) > peak) { peak = u.totalTokens; peakAt = n }
}
console.log('\n--- token 账单 ---')
console.log('模型请求次数        ', n)
console.log('输入·未命中缓存     ', inU.toLocaleString())
console.log('输入·命中缓存       ', cr.toLocaleString())
console.log('输入合计            ', (inU + cr).toLocaleString())
console.log('输出                ', out.toLocaleString())
console.log('输入+输出           ', (inU + cr + out).toLocaleString())
console.log('峰值上下文          ', peak.toLocaleString(), `（第 ${peakAt} 次请求）`)
console.log('缓存命中率          ', ((cr / (inU + cr)) * 100).toFixed(1) + '%')

const seq = calls.map((c) => c.data?.name ?? '?')
console.log('\n--- 调用序列（前 60）---')
console.log(seq.slice(0, 60).join(' '))

// ---- 每步调用几个工具：步数膨胀到底是不是"一步一调"造成的 ----
const perStep = new Map()
for (const c of calls) {
  const k = `${c.data?.turn ?? '?'}/${c.data?.step ?? '?'}`
  perStep.set(k, (perStep.get(k) ?? 0) + 1)
}
const hist = new Map()
for (const n of perStep.values()) hist.set(n, (hist.get(n) ?? 0) + 1)
const solo = hist.get(1) ?? 0
console.log('\n--- 每步调用几个工具 ---')
for (const [n, c] of [...hist].sort((a, b) => a[0] - b[0])) {
  console.log(`  ${String(n).padStart(2)} 个调用的步：${String(c).padStart(4)} 步`)
}
console.log(`  一步一调占比：${((solo / perStep.size) * 100).toFixed(1)}%  （${solo}/${perStep.size} 步有工具调用）`)
console.log(`  步均调用：${(calls.length / perStep.size).toFixed(2)}`)
