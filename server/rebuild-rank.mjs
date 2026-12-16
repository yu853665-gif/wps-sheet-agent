/**
 * rebuild-rank.mjs —— 按列重建「排名表」
 *
 * 为什么需要它：
 * 用 LARGE + INDEX + MATCH 在表里「动态算排名」有两个硬伤 ——
 *   ① MATCH 遇到重复值只返回第一个匹配行，并列的名次会互相抢位置，
 *      一部分行被重复取、一部分行被丢掉；
 *   ② 一旦对这种表做排序，公式里的 k 序就乱了，行与名次互相错位。
 * 正确做法是：读出真值 → 在内存里排 → 写回静态值 → 名次列用序列填。
 *
 * 这个脚本把整套动作固定下来，跑一次即可得到「可直接交付」的排名表：
 *   读源表 → 按专业筛选 → 多键稳定排序 → 写值（覆盖旧公式）→ 填名次 → 回读校验
 *
 * 用法：
 *   node server/rebuild-rank.mjs --source Sheet1 --target 软工排名 --major 软工 --key GPA
 *   node server/rebuild-rank.mjs --dry-run          # 只统计不写表
 */

const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'

function arg(name, fallback) {
    const i = process.argv.indexOf(name)
    if (i >= 0 && process.argv[i + 1] && !process.argv[i + 1].startsWith('--')) return process.argv[i + 1]
    return fallback
}
const has = (name) => process.argv.includes(name)

const SOURCE = arg('--source', 'Sheet1')
const TARGET = arg('--target', '软工排名')
const MAJOR = arg('--major', '软工')
const MAJOR_COL = arg('--major-col', '专业')   // 「软工」是这一列里的**值**，不是列名
const KEY = arg('--key', 'GPA')
const TIE = arg('--tie', '序号')       // 并列时的次级排序键
const RANK_HEADER = arg('--rank-header', `${KEY}名次`)
const DRY = has('--dry-run')

async function api(path, body) {
    const res = await fetch(BASE + path, {
        method: body === undefined || body === null ? 'GET' : 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: body === undefined || body === null ? undefined : JSON.stringify(body)
    })
    const json = await res.json().catch(() => ({ error: '响应不是 JSON' }))
    if (json.error) throw new Error(json.error)
    return json.result
}

const asNum = (v) => {
    if (typeof v === 'number') return Number.isFinite(v) ? v : null
    if (typeof v === 'string') {
        const t = v.trim()
        if (!t) return null
        const n = Number(t)
        return Number.isFinite(n) ? n : null
    }
    return null
}
const isBlank = (v) => v === null || v === undefined || v === ''

async function main() {
    // 1. 源表范围与表头
    const ext = await api('/api/extent', { address: `${SOURCE}!A1` })
    const lastRow = ext.lastRow
    const cols = ext.lastColumn
    if (!lastRow || lastRow < 2) throw new Error(`源表「${SOURCE}」没有数据行`)

    const head = await api('/api/read', { address: `${SOURCE}!A1:${colName(cols)}1`, maxRows: 1 })
    const headers = (head.values[0] || []).map((h) => String(h ?? '').trim())
    const idxOf = (name) => {
        const i = headers.findIndex((h) => h === name)
        if (i < 0) throw new Error(`源表没有名为「${name}」的列。现有列：${headers.join('、')}`)
        return i
    }
    const keyIdx = idxOf(KEY)
    const tieIdx = TIE ? idxOf(TIE) : -1

    console.log(`源表：${SOURCE}（${lastRow - 1} 行 × ${cols} 列）`)
    console.log(`表头：${headers.join(' | ')}`)

    // 2. 读全表
    const t0 = Date.now()
    const full = await api('/api/read', { address: `${SOURCE}!A2:${colName(cols)}${lastRow}`, maxRows: lastRow })
    console.log(`读取 ${full.rows} 行，耗时 ${Date.now() - t0}ms`)

    // 3. 筛选（在指定列里按值精确匹配；给不出就不过滤）
    const majorIdx = MAJOR ? idxOf(MAJOR_COL) : -1
    const picked = []
    for (let i = 0; i < full.rows; i++) {
        const row = full.values[i] || []
        if (majorIdx >= 0 && String(row[majorIdx] ?? '').trim() !== MAJOR) continue
        picked.push(row)
    }
    console.log(`筛选 ${MAJOR_COL}="${MAJOR}" 后：${picked.length} 行`)

    // 4. 稳定多键排序：主键降序，并列按次键升序
    const withIdx = picked.map((row, i) => ({ row, i }))
    withIdx.sort((a, b) => {
        const ka = asNum(a.row[keyIdx])
        const kb = asNum(b.row[keyIdx])
        if (ka !== null && kb !== null) {
            if (ka !== kb) return kb - ka          // 主键降序
        } else {
            const d = String(a.row[keyIdx] ?? '').localeCompare(String(b.row[keyIdx] ?? ''), 'zh-Hans-CN')
            if (d) return d
        }
        if (tieIdx >= 0) {
            const ta = asNum(a.row[tieIdx])
            const tb = asNum(b.row[tieIdx])
            if (ta !== null && tb !== null && ta !== tb) return ta - tb
            if (ta === null && tb !== null) return 1
            if (ta !== null && tb === null) return -1
            const ds = String(a.row[tieIdx] ?? '').localeCompare(String(b.row[tieIdx] ?? ''), 'zh-Hans-CN')
            if (ds) return ds
        }
        return a.i - b.i                               // 兜底：保持原序（稳定）
    })
    const sorted = withIdx.map((x) => x.row)

    // 并列情况统计
    let tied = 0
    for (let i = 1; i < sorted.length; i++) {
        if (String(sorted[i][keyIdx]) === String(sorted[i - 1][keyIdx])) tied++
    }
    console.log(`排序完成：${KEY} 降序，并列 ${tied} 处（并列按「${TIE}」升序）`)

    const top = sorted.slice(0, 5).map((r) => `${r[headers.indexOf(TIE)] ?? ''}/${r[keyIdx]}`)
    console.log(`前 5 名（${TIE}/${KEY}）：${top.join('  ')}`)

    if (DRY) {
        console.log('--dry-run：未写入任何内容')
        return
    }

    // 5. 目标表不存在就建一个（用户重开文件后原表可能已经没了）
    const sheets = await api('/api/sheets', null)
    if (!sheets.sheets.includes(TARGET)) {
        try {
            await api('/api/sheet', { action: 'add', name: TARGET })
            console.log(`目标表「${TARGET}」不存在，已新建`)
        } catch (e) {
            console.log(`新建目标表失败（继续写）：${e?.message || e}`)
        }
    }

    const targetCols = cols + 1
    const rankCol = colName(cols + 1)
    const dataAddr = `${TARGET}!A2:${rankCol}${sorted.length + 1}`

    const t1 = Date.now()
    const w = await api('/api/write', { address: dataAddr, value: sorted })
    console.log(`写入 ${w.affected} 格（${sorted.length} 行 × ${cols} 列），耗时 ${Date.now() - t1}ms`)

    const fs = await api('/api/fill-series', { address: `${TARGET}!${rankCol}2:${rankCol}${sorted.length + 1}`, start: 1 })
    console.log(`名次列 ${rankCol} 已填充 ${fs.cells} 格（1..${fs.last}）`)

    // 6. 表头（含名次列）
    await api('/api/write', {
        address: `${TARGET}!${rankCol}1`,
        value: RANK_HEADER
    })

    // 7. 回读校验
    const back = await api('/api/read', { address: `${TARGET}!A2:${rankCol}${sorted.length + 1}`, maxRows: sorted.length + 1 })
    const rows = back.values
    let mono = true
    for (let i = 1; i < rows.length; i++) {
        const a = asNum(rows[i - 1][keyIdx])
        const b = asNum(rows[i][keyIdx])
        if (a !== null && b !== null && b > a) { mono = false; break }
    }
    const rankOk = rows.every((r, i) => Number(r[cols]) === i + 1)

    console.log('')
    console.log('=== 校验 ===')
    console.log(`行数        : ${rows.length}`)
    console.log(`${KEY} 单调递减 : ${mono ? '是' : '否 ← 有问题'}`)
    console.log(`名次列连续  : ${rankOk ? '是' : '否 ← 有问题'}`)
    console.log(`首行        : ${JSON.stringify(rows[0])}`)
    console.log(`末行        : ${JSON.stringify(rows[rows.length - 1])}`)
    if (!mono || !rankOk) process.exitCode = 1
}

function colName(n) {
    let v = Number(n)
    let s = ''
    while (v > 0) {
        const m = (v - 1) % 26
        s = String.fromCharCode(65 + m) + s
        v = Math.floor((v - 1) / 26)
    }
    return s || 'A'
}

main().catch((e) => {
    console.error('[rebuild-rank] 失败：', e?.message || e)
    process.exit(1)
})
