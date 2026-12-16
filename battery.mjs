/**
 * battery.mjs —— 真实任务跑批
 *
 * 一次跑多条「像用户会说的话」的需求，逐条记录：工具调用次数、失败的工具、
 * 最终答复首行。用来发现「单看接口都对、但连起来做不成事」的问题 ——
 * 上一轮的 batch 误杀和逐段重读整列，都是这么暴露出来的。
 *
 * 所有操作都落在一张临时副本 __练手__ 上，不碰真实数据，跑完删除。
 *
 * 用法：
 *   node battery.mjs              # 跑默认任务集
 *   node battery.mjs --only 2     # 只跑第 2 条
 */

import { spawnSync } from 'node:child_process'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const __dirname = dirname(fileURLToPath(import.meta.url))
const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'
const SHEET = '__练手__'
const SRC = 'Sheet1'

const TASKS = [
    {
        name: '格式化：数字格式 + 条件格式 + 边框',
        prompt: `把 ${SHEET} 的 GPA 列设成两位小数，GPA 低于 2.5 的整行标成浅红底色，表头加粗并加细边框`
    },
    {
        name: '清洗：文本替换',
        prompt: `把 ${SHEET} 的去向列里所有的「有限公司」替换成「公司」，告诉我改了多少处`
    },
    {
        name: '统计：按年份和学院交叉计数',
        prompt: `在 ${SHEET} 里按毕业年份（行）和学院（列）统计人数，做一张交叉表写到这些数据右边空着的地方`
    },
    {
        name: '结构：按 GPA 降序排 + 冻结首行 + 自适应列宽',
        prompt: `把 ${SHEET} 按 GPA 从高到低排序，冻结首行，列宽自适应`
    },
    {
        name: '去重：按序号列去重',
        prompt: `${SHEET} 里如果有重复的序号，帮我按序号去重，保留第一次出现的那行`
    }
]

async function api(path, body, method = 'POST') {
    const res = await fetch(BASE + path, {
        method,
        headers: { 'Content-Type': 'application/json' },
        body: method === 'GET' ? undefined : JSON.stringify(body || {})
    })
    const json = await res.json().catch(() => ({ error: '响应不是 JSON' }))
    if (json.error) throw new Error(json.error)
    return json.result
}

const only = (() => {
    const i = process.argv.indexOf('--only')
    return i >= 0 ? Number(process.argv[i + 1]) : 0
})()

async function main() {
    // 准备：把源表复制成临时副本，避免动真实数据
    await api('/api/sheet', { action: 'delete', name: SHEET }).catch(() => {})
    const src = await api('/api/profile', { address: SRC })
    const rows = src.totalRows
    const cols = src.cols
    await api('/api/copy', {
        from: `${SRC}!A1:${colLetter(cols)}${rows}`,
        to: `${SHEET}!A1`,
        createSheet: true,
        onlyValues: true
    })
    console.log(`准备完成：${SHEET} = ${SRC}!A1:${colLetter(cols)}${rows}（${rows} 行 × ${cols} 列）\n`)

    const results = []
    for (let i = 0; i < TASKS.length; i++) {
        if (only && only !== i + 1) continue
        const t = TASKS[i]
        console.log(`\n${'='.repeat(60)}\n[${i + 1}/${TASKS.length}] ${t.name}\n${t.prompt}\n${'='.repeat(60)}`)

        const r = spawnSync(process.execPath, [join(__dirname, 'harness.mjs'), t.prompt], {
            encoding: 'utf8',
            timeout: 300000,
            maxBuffer: 32 * 1024 * 1024
        })
        const out = (r.stdout || '') + (r.stderr || '')

        const calls = (out.match(/^▸ 工具 /gm) || []).length
        const fails = (out.match(/^  ✗ /gm) || []).length
        const reply = (out.split('── 结果 ──')[1] || '').split('\n').filter((l) => l.trim() && !l.startsWith('耗时') && !l.startsWith('  '))[0] || '(无答复)'
        const elapsed = (out.match(/耗时 (\d+)ms/) || [])[1] || '?'

        results.push({ name: t.name, calls, fails, elapsed, reply })
        console.log(`\n→ 工具 ${calls} 次，失败 ${fails} 次，${elapsed}ms`)
        if (fails) {
            const lines = out.split('\n').filter((l) => /^  ✗ /.test(l)).slice(0, 3)
            lines.forEach((l) => console.log(`  ${l.trim()}`))
        }
    }

    console.log(`\n${'='.repeat(60)}\n汇总\n${'='.repeat(60)}`)
    for (const r of results) {
        console.log(`${r.fails ? '✗' : '✓'} ${r.name}｜工具 ${r.calls} 次｜失败 ${r.fails} 次｜${r.elapsed}ms`)
        console.log(`   答复：${String(r.reply).slice(0, 90)}`)
    }

    // 清理：网络抖动时重试一次，别把"fetch failed"当成真失败
    try {
        await api('/api/sheet', { action: 'delete', name: SHEET })
    } catch (e) {
        console.log(`清理首次失败（${e.message}），重试一次 ...`)
        try { await api('/api/sheet', { action: 'delete', name: SHEET }) }
        catch (e2) { console.log(`清理失败：${e2.message}`) }
    }
    console.log('\n已清理临时表。')
}

function colLetter(n) {
    let v = Number(n)
    let s = ''
    while (v > 0) {
        const m = (v - 1) % 26
        s = String.fromCharCode(65 + m) + s
        v = Math.floor((v - 1) / 26)
    }
    return s
}

main().catch((e) => {
    console.error('[battery] 中断：', e?.message || e)
    process.exit(1)
})
