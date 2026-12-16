/**
 * reset-seed.mjs —— 把 WPS 里的种子表恢复到出厂状态
 *
 * 为什么必须有它：跑题库时 Agent 会动手。实测 A4 直接建了一张「总表」，
 * B2 把 汇总!B3:C5 覆盖掉还改了 B6。不复位就接着跑，第二题跑的是第一题的残局，
 * 结论全不可信 —— 而这类污染肉眼很难发现（数字看着都挺合理）。
 *
 * 做法：tests/seed.json 是 openpyxl 从 xlsx 导出的真值（日期已转序列号），
 * 这里通过本地服务把它灌回去：
 *   1. 删掉不在白名单里的表（它新建的）
 *   2. 每张表先解除合并 → 写值 → 按清单重新合并 → 还原数字格式
 *   3. 抽查几个关键格，对不上就报错退出
 *
 * 用法：node tests/reset-seed.mjs [--quiet]
 */
import { readFileSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'
const HERE = dirname(fileURLToPath(import.meta.url))
const QUIET = process.argv.includes('--quiet')
const log = (...a) => { if (!QUIET) console.log(...a) }

const colOf = (n) => {
    let s = ''
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26) }
    return s
}

const seed = JSON.parse(readFileSync(resolve(HERE, 'seed.json'), 'utf8'))
const WANT = seed.order
const BOOK = seed.book

async function raw(path, body) {
    const res = await fetch(BASE + path, {
        method: body === undefined ? 'GET' : 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: body === undefined ? undefined : JSON.stringify(body)
    })
    const json = await res.json().catch(() => ({ error: '响应不是 JSON' }))
    if (json.error) throw new Error(json.error)
    return json.result
}

/* ---------------- 1. 删掉多出来的表 ---------------- */
const now = await raw('/api/sheets')
const extra = (now.sheets || []).filter((n) => !WANT.includes(n))
for (const n of extra) {
    log(`  删表 ${n}`)
    await raw('/api/sheet', { action: 'delete', name: n, confirm: true })
}
/* 缺表就补回来（它可能把某张表删了） */
const after = await raw('/api/sheets')
const missing = WANT.filter((n) => !(after.sheets || []).includes(n))
for (const n of missing) {
    log(`  补表 ${n}`)
    await raw('/api/sheet', { action: 'add', name: n })
}

/* ---------------- 2. 逐表回灌 ---------------- */
for (const name of WANT) {
    const spec = seed.sheets[name]
    const rows = spec.values.length
    const cols = Math.max(...spec.values.map((r) => r.length))
    const full = `A1:${colOf(cols)}${rows}`

    /* 先解除合并：有合并区时写中间格会被静默丢弃 */
    if (spec.merges.length) await raw('/api/merge', { address: `${name}!${full}`, on: false })

    /* 一次写整块。空串写 null，避免把 "" 当成要清空的指令 */
    const values = spec.values.map((r) => {
        const out = []
        for (let i = 0; i < cols; i++) out.push(r[i] === undefined ? null : r[i])
        return out
    })
    await raw('/api/write', { address: `${name}!${full}`, value: values })

    for (const m of spec.merges) {
        await raw('/api/merge', { address: `${name}!${m}`, on: true })
    }
    for (const f of spec.formats) {
        await raw('/api/format', { address: `${name}!${f.range}`, format: { numberFormat: f.numberFormat } })
    }
    log(`  ${name}  ${rows}×${cols}  合并 ${spec.merges.length}  格式 ${spec.formats.length}`)
}

/* ---------------- 3. 抽查 ---------------- */
const checks = [
    ['汇总!B6', 87],
    ['汇总!D3', 6],
    ['计科26!F19', '2.68'],
    ['成绩明细!E29', '缺考'],
    ['课表!B3', '上午'],
    ['参数!B3', 0.06]
]
let bad = 0
for (const [addr, want] of checks) {
    const r = await raw('/api/read', { address: addr })
    const got = r.values?.[0]?.[0]
    const same = String(got) === String(want)
    if (!same) bad++
    log(`  ${same ? '✓' : '✗'} ${addr} = ${JSON.stringify(got)}${same ? '' : `（应为 ${JSON.stringify(want)}）`}`)
}
if (bad) {
    console.error(`复位后仍有 ${bad} 处不对`)
    process.exit(1)
}
log('复位完成')
