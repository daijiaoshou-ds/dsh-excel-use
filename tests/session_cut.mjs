// 会话账本：**切到「交付」那一刻**再算 token。
//
// 为什么不能直接看会话总和：交付之后用户还会追问，追问的 token 会记进同一个
// session，于是「A 比 B 省多少」会随闲聊多少而漂。约定是量到第一次 present。
//
// 跑法：node tests/session_cut.mjs <session.v4.jsonl.zstd> [...]
import { readFileSync } from 'node:fs'
import { zstdDecompressSync } from 'node:zlib'

const MAGIC = Buffer.from([0x28, 0xb5, 0x2f, 0xfd])

function load(file) {
  const buf = readFileSync(file)
  const offsets = []
  let at = buf.indexOf(MAGIC, 0)
  while (at !== -1) { offsets.push(at); at = buf.indexOf(MAGIC, at + 4) }
  const parts = []
  for (let i = 0; i < offsets.length; i++) {
    const end = i + 1 < offsets.length ? offsets[i + 1] : buf.length
    try { parts.push(zstdDecompressSync(buf.subarray(offsets[i], end))) } catch { /* skip */ }
  }
  const recs = []
  for (const ln of Buffer.concat(parts).toString('utf8').split('\n')) {
    if (!ln) continue
    try { recs.push(JSON.parse(ln)) } catch { /* skip */ }
  }
  return recs
}

function tally(recs, upto) {
  let req = 0, inU = 0, cr = 0, out = 0, peak = 0, calls = 0
  for (let i = 0; i < upto; i++) {
    const r = recs[i]
    if (r.type === 'tool/call') calls++
    const u = r.usage ?? r.data?.usage
    if (r.type !== 'assistant/message' || !u) continue
    req++
    inU += u.inputTokens ?? 0
    cr += u.cacheReadTokens ?? 0
    out += u.outputTokens ?? 0
    if ((u.totalTokens ?? 0) > peak) peak = u.totalTokens
  }
  return { req, calls, tok: inU + cr + out, peak }
}

const fmt = (n) => n.toLocaleString('en-US')

for (const file of process.argv.slice(2)) {
  const recs = load(file)
  const presentAt = recs.findIndex((r) => r.type === 'tool/call' && r.data?.name === 'present')
  const cut = presentAt === -1 ? recs.length : presentAt + 1
  const a = tally(recs, cut)
  const b = tally(recs, recs.length)
  const name = file.split(/[\\/]/).slice(-2, -1)[0].slice(0, 36)
  console.log(`\n### ${name}`)
  console.log(`  交付前：请求 ${a.req}  调用 ${a.calls}  token ${fmt(a.tok)}  峰值 ${fmt(a.peak)}`)
  console.log(`  全会话：请求 ${b.req}  调用 ${b.calls}  token ${fmt(b.tok)}  峰值 ${fmt(b.peak)}`)
  console.log(`  交付后追加：请求 ${b.req - a.req}  token ${fmt(b.tok - a.tok)}${presentAt === -1 ? '  （没有 present，按全会话算）' : ''}`)
}
