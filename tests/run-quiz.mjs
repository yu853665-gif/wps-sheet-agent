/**
 * run-quiz.mjs —— 自己跑题库，不需要用户复制粘贴
 *
 * 面板里的 Agent 跑在 WPS 内嵌 webview 里，以前只能靠用户把回答贴出来。
 * harness.mjs 已经把「同一份 agent.js / tools.js / 提示词」搬到 Node 里，
 * 表格操作层走 REST 接真实 WPS —— 于是这套题可以由脚本自己问、自己存档。
 *
 * 用法：
 *   node tests/run-quiz.mjs --group A          # 跑 A 组
 *   node tests/run-quiz.mjs --only A2,A3,B1    # 跑指定几题
 *   node tests/run-quiz.mjs --group A,B --rounds 10
 *
 * 产出：tests/runs/<时间>-<组>.md（每题一节，含原话、耗时、调用序列、回答全文）
 *
 * 注意：会真的操作当前打开的 WPS 文稿。A/B/D/F 组只读或只改少量格；
 * C/E 组会覆盖数据，跑之前请确认种子表是干净的（或先另存副本）。
 */
import { spawn, spawnSync } from 'node:child_process'
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const HERE = dirname(fileURLToPath(import.meta.url))
const ROOT = resolve(HERE, '..')

function arg(name, fallback) {
    const i = process.argv.indexOf(name)
    return i >= 0 && process.argv[i + 1] ? process.argv[i + 1] : fallback
}

const ROUNDS = arg('--rounds', '10')
const ONLY = arg('--only', '')
const GROUP = arg('--group', '')
const QUIET = process.argv.includes('--quiet')

/* ---------------- 题目清单 ---------------- */
const all = readFileSync(resolve(HERE, '题库-原话25条.txt'), 'utf8')
    .split(/\r?\n/)
    .map((line) => {
        const m = line.match(/^([A-F]\d)\s+(.+)$/)
        return m ? { id: m[1], text: m[2].trim() } : null
    })
    .filter(Boolean)

let picked = all
if (ONLY) {
    const want = new Set(ONLY.split(/[,，\s]+/).filter(Boolean).map((s) => s.toUpperCase()))
    picked = all.filter((q) => want.has(q.id))
} else if (GROUP) {
    const want = new Set(GROUP.split(/[,，\s]+/).filter(Boolean).map((s) => s.toUpperCase()))
    picked = all.filter((q) => want.has(q.id[0]))
}
if (!picked.length) {
    console.error('没有选中任何题。用 --group A 或 --only A2,B1')
    process.exit(2)
}

/* ---------------- 跑一题 ---------------- */
function runOne(q) {
    return new Promise((resolveOne) => {
        const t0 = Date.now()
        const child = spawn(process.execPath, ['harness.mjs', '--rounds', ROUNDS, q.text], {
            cwd: ROOT,
            env: process.env,
            windowsHide: true
        })
        let out = ''
        let err = ''
        child.stdout.on('data', (d) => { out += d.toString() })
        child.stderr.on('data', (d) => { err += d.toString() })
        /* 单题硬超时：真机一题常在 1~3 分钟，6 分钟还没收尾就当卡死 */
        const killer = setTimeout(() => { try { child.kill() } catch { /* 已退出 */ } }, 6 * 60 * 1000)
        child.on('close', (code) => {
            clearTimeout(killer)
            resolveOne({ code, out, err, ms: Date.now() - t0 })
        })
    })
}

/* ---------------- 从输出里拆出结论与调用 ---------------- */
function parse(stdout) {
    /* 调用清单在「结果」**之后**：「── 结果 ── / 正文 / 耗时 Nms，工具调用 M 次 / ✓ tool(...)」 */
    const MARK = '── 结果 ──'
    const i = stdout.indexOf(MARK)
    const tail = i >= 0 ? stdout.slice(i + MARK.length) : stdout
    const cut = tail.search(/耗时\s*\d+ms，工具调用/)
    const answer = (cut >= 0 ? tail.slice(0, cut) : tail).trim()
    const calls = [...tail.matchAll(/^\s{2}([✓✗])\s+([a-z_]+)\(/gm)].map((m) => `${m[1]} ${m[2]}`)
    const slow = (tag) => (tag.match(/耗时\s*(\d+)ms，工具调用\s*(\d+)\s*次/) || [])
    const hit = slow(tail)
    return {
        answer,
        calls,
        failed: calls.filter((c) => c.startsWith('✗')).length,
        ms: hit[1] ? Number(hit[1]) : null,
        nCalls: hit[2] ? Number(hit[2]) : calls.length
    }
}

/* ---------------- 主流程 ---------------- */
const stamp = new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-')
const outDir = resolve(HERE, 'runs')
mkdirSync(outDir, { recursive: true })
const mdPath = resolve(outDir, `${stamp}-${ONLY || GROUP || 'all'}.md`)

const results = []
writeFileSync(mdPath, `# 题库自动跑 · ${new Date().toLocaleString('zh-CN')}\n\n`, 'utf8')

const NO_RESET = process.argv.includes('--no-reset')

for (const [i, q] of picked.entries()) {
    if (!QUIET) console.log(`\n[${i + 1}/${picked.length}] ${q.id}  ${q.text}`)
    /*
     * 每题先复位。
     *
     * 不复位的后果是实打实踩过的：A4 建了张「总表」、B2 覆盖了 汇总!B3:C5，
     * 下一题跑的就是上一题的残局 —— 而且看不出来，数字都挺合理。
     */
    if (!NO_RESET) {
        const r = spawnSync(process.execPath, ['tests/reset-seed.mjs', '--quiet'], { cwd: ROOT, encoding: 'utf8' })
        if (r.status !== 0) {
            console.log(`     ⚠ 复位失败，跳过复位继续：${(r.stderr || r.stdout || '').slice(0, 200)}`)
        }
    }
    const r = await runOne(q)
    const p = parse(r.out)
    const rec = { ...q, ...p, wall: r.ms, crashed: r.code !== 0 }
    results.push(rec)

    if (!QUIET) {
        console.log(`     ${(r.ms / 1000).toFixed(1)}s · ${p.nCalls} 次调用 · 失败 ${p.failed}` +
            (r.code !== 0 ? ` · 进程退出码 ${r.code}` : ''))
        /* 第一段正文当摘要，够判断这题有没有跑偏 */
        const brief = (p.answer || '').replace(/\s+/g, ' ').slice(0, 160)
        console.log(`     → ${brief}`)
    }

    mkdirSync(resolve(outDir, 'raw'), { recursive: true })
    writeFileSync(resolve(outDir, 'raw', `${q.id}.log`), (r.out || '') + (r.err ? `\n---stderr---\n${r.err}` : ''), 'utf8')

    writeFileSync(mdPath, [
        `\n## ${q.id}　${q.text}`,
        `- 耗时 ${(r.ms / 1000).toFixed(1)}s · 工具调用 ${p.nCalls} 次 · 失败 ${p.failed}` +
            (r.code !== 0 ? ` · **进程退出码 ${r.code}**` : ''),
        '',
        '### 回答',
        '',
        p.answer || '（空）',
        '',
        '### 调用序列',
        '',
        p.calls.length ? p.calls.join('  ') : '（无）',
        '',
        `原始输出：runs/raw/${q.id}.log`
    ].join('\n'), { flag: 'a', encoding: 'utf8' })
}

writeFileSync(resolve(outDir, `${stamp}-${ONLY || GROUP || 'all'}.json`),
    JSON.stringify(results.map(({ id, text, ms, nCalls, failed, wall, crashed }) =>
        ({ id, text, ms, nCalls, failed, wall, crashed })), null, 2), 'utf8')

console.log(`\n汇总：${results.length} 题，平均 ${(results.reduce((s, r) => s + r.wall, 0) / results.length / 1000).toFixed(1)}s`)
console.log(`明细：${mdPath}`)
