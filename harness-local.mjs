/**
 * harness-local.mjs —— 不依赖 WPS 的真模型实测
 *
 * 与 harness.mjs 的区别：表格层用内存替身（server/fakewps.js），不需要打开 WPS。
 * 换来的是可重复的实验条件：同一份「工作簿」、同一批数据、同一组任务，
 * 改完 harness 再跑一遍就能对比轮次与耗时。
 *
 * 测的是 agent 层：工具选择、参数构造、错误恢复、上下文压缩、多轮收尾。
 * 测不到的：真机 JSAPI 的怪癖（Text 读取、UsedRange 行为、跨进程耗时）——
 * 那些仍需 real.mjs 在真 WPS 上验。
 *
 * 用法：
 *   node harness-local.mjs "按学院统计平均 GPA，写到新表"
 *   node harness-local.mjs --rounds 16 --seed small "读出说明表的内容"
 *   node harness-local.mjs --json "…"        # 只输出结构化统计，便于比较
 */

import { makeWpsApp } from './server/fakewps.js'
import { SheetAgent } from './src/core/agent.js'

const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'

const arg = (name, fallback) => {
    const i = process.argv.indexOf(name)
    return i >= 0 && process.argv[i + 1] ? process.argv[i + 1] : fallback
}
const flag = (name) => process.argv.includes(name)

/* 只有这些选项带值；其余（--json 等）是开关，不能把后面的任务当成它的值吞掉 */
const VALUE_FLAGS = new Set(['--rounds', '--seed'])
const PROMPT = process.argv.slice(2)
    .filter((a, i, arr) => !a.startsWith('--') && !(i > 0 && VALUE_FLAGS.has(arr[i - 1])))
    .join(' ')
    .trim()

if (!PROMPT) {
    console.error('用法：node harness-local.mjs "任务描述"')
    process.exit(2)
}

/* ------------------------------------------------------------------ *
 * 造一份「像真的」工作簿
 * ------------------------------------------------------------------ */

const wps = makeWpsApp({ sheetNames: ['学生信息', '课程成绩', '说明'], evaluate: true })
globalThis.window = wps.window

const sheets = wps.window.Application.ActiveWorkbook.Sheets
const size = arg('--seed', 'normal')

/** 学生信息：学号 / 姓名 / 学院 / 专业 / GPA / 学分 / 状态 / 备注 */
function seedStudents() {
    const colleges = ['计算机', '机械', '化工', '经管', '外语']
    const majors = ['人工智能', '软件工程', '过程装备', '化学工程', '会计学', '英语']
    const states = ['在读', '在读', '在读', '休学']
    const rows = [['学号', '姓名', '学院', '专业', 'GPA', '学分', '状态', '备注']]
    const n = size === 'small' ? 60 : 1200
    for (let i = 1; i <= n; i++) {
        rows.push([
            `2026${String(i).padStart(4, '0')}`,
            `学生${i}`,
            colleges[i % colleges.length],
            majors[i % majors.length],
            Math.round((2.4 + ((i * 37) % 160) / 100) * 100) / 100,
            20 + (i % 40),
            states[i % states.length],
            i % 17 === 0 ? '需要关注' : ''
        ])
    }
    sheets.Item('学生信息').Range(`A1:H${rows.length}`).Value2 = rows
    return rows.length - 1
}

/** 课程成绩：学号 / 课程 / 成绩 / 学期 */
function seedScores() {
    const courses = ['高等数学A', '大学物理', '程序设计', '线性代数', '数据结构']
    const rows = [['学号', '课程', '成绩', '学期']]
    const n = size === 'small' ? 80 : 3000
    for (let i = 1; i <= n; i++) {
        rows.push([
            `2026${String((i % (size === 'small' ? 60 : 1200)) + 1).padStart(4, '0')}`,
            courses[i % courses.length],
            55 + ((i * 13) % 46),
            i % 2 ? '2026-2027-1' : '2026-2027-2'
        ])
    }
    sheets.Item('课程成绩').Range(`A1:D${rows.length}`).Value2 = rows
    return rows.length - 1
}

function seedNotes() {
    const rows = [
        ['事项', '说明'],
        ['数据来源', '教务系统导出，2026-09-01'],
        ['统计口径', 'GPA 为必修课加权平均，休学学生不计入'],
        ['更新频率', '每学期末更新一次']
    ]
    sheets.Item('说明').Range(`A1:B${rows.length}`).Value2 = rows
}

const students = seedStudents()
const scores = seedScores()
seedNotes()

/* ------------------------------------------------------------------ *
 * 跑 Agent
 * ------------------------------------------------------------------ */

const cfgRes = await fetch(`${BASE}/config`).then((r) => r.json())
const llm = cfgRes.result.llm
if (!llm || !llm.apiKey) {
    console.error('拿不到模型配置（服务端 /config 无 apiKey）')
    process.exit(2)
}

const agentCfg = {
    baseUrl: llm.baseUrl,
    apiKey: llm.apiKey,
    model: llm.model,
    maxTokens: flag('--no-boost') ? 4096 : (Number(llm.maxTokens) || 8192),
    // 与面板默认一致：推理模型不跑额外规划，直接执行
    planFirst: false
}

const calls = []
const failures = []
const notices = []
let thinkChars = 0
let curTool = null
const t0 = Date.now()

const onEvent = (ev) => {
    if (ev.type === 'thinking') { thinkChars += String(ev.delta || '').length; return }
    if (ev.type === 'notice') { notices.push(String(ev.text || '').slice(0, 160)); return }
    if (ev.type === 'tool_start') {
        curTool = { name: ev.name, args: ev.args || {}, at: Date.now(), round: ev.round }
        return
    }
    if (ev.type === 'tool_end' && curTool) {
        const r = ev.result || {}
        const rec = {
            round: curTool.round,
            name: curTool.name,
            args: curTool.args,
            ms: Date.now() - curTool.at,
            ok: !r.error,
            error: r.error ? String(r.error).slice(0, 300) : '',
            result: r
        }
        calls.push(rec)
        if (!rec.ok) failures.push(rec)
        curTool = null
        if (!flag('--json')) {
            const brief = briefArgs(rec.name, rec.args)
            const mark = rec.ok ? '✓' : '✗'
            console.log(`  ${mark} ${rec.name} ${brief}  ${rec.ms}ms` +
                (rec.ok ? '' : `\n      ${rec.error.split('\n')[0]}`))
        }
    }
}

/** 参数摘要：只打「往哪写、写什么」，不把整块数据倒出来 */
function briefArgs(name, args) {
    const a = args || {}
    const bits = []
    if (a.address) bits.push(String(a.address))
    if (a.target) bits.push(`→${a.target}`)
    if (a.formula) bits.push(String(a.formula).slice(0, 40))
    if (a.template) bits.push(String(a.template).slice(0, 40))
    if (a.what) bits.push(`找:${String(a.what).slice(0, 20)}`)
    if (a.action) bits.push(`action=${a.action}`)
    if (Array.isArray(a.operations)) bits.push(`${a.operations.length} 步`)
    if (Array.isArray(a.value)) bits.push(`${a.value.length} 行`)
    if (a.columns) bits.push(`cols=${JSON.stringify(a.columns).slice(0, 40)}`)
    if (a.keys) bits.push(`keys=${JSON.stringify(a.keys).slice(0, 40)}`)
    if (a.groupBy) bits.push(`分组:${a.groupBy}`)
    if (Array.isArray(a.aggs)) {
        bits.push(`[${a.aggs.map((g) => `${g.fn || '?'}(${g.column || g.col || '?'})`).join(',')}]`)
    }
    if (a.sortBy) bits.push(`排序:${a.sortBy}${a.sortDir ? '/' + a.sortDir : ''}`)
    return bits.join(' ')
}

const agent = new SheetAgent({
    sheetApi: (await import('./src/core/sheet.js')).default,
    config: agentCfg,
    maxRounds: Number(arg('--rounds', 16)),
    onEvent
})

if (!flag('--json')) {
    console.log(`\n任务：${PROMPT}`)
    console.log(`数据：学生信息 ${students} 行、课程成绩 ${scores} 行、说明 4 行；模型 ${llm.model}\n`)
}

let out = null
let fatal = ''
try {
    out = await agent.send(PROMPT)
} catch (e) {
    fatal = String(e?.message || e)
}

const dur = Date.now() - t0
const summary = {
    prompt: PROMPT,
    model: llm.model,
    rounds: Number(arg('--rounds', 16)),
    durationMs: dur,
    toolCalls: calls.length,
    failures: failures.length,
    thinkChars,
    notices,
    replyChars: out ? String(out.reply || '').length : 0,
    reply: out ? String(out.reply || '').slice(0, 1200) : '',
    fatal,
    usage: out ? out.usage : null,
    calls: calls.map((c) => ({
        round: c.round, name: c.name, ms: c.ms, ok: c.ok,
        error: c.error, args: briefArgs(c.name, c.args),
        addr: c.args && (c.args.address || c.args.target) || '',
        // 结果的形状与摘要：判断「模型到底拿到了什么」靠它，不能只看成功与否
        resultKeys: Object.keys(c.result || {}).slice(0, 14),
        resultBrief: JSON.stringify(c.result || {}).slice(0, 400)
    }))
}

if (flag('--json')) {
    console.log(JSON.stringify(summary, null, 2))
} else {
    console.log(`\n── 结果 ──`)
    if (fatal) console.log(`  ✗ 异常退出：${fatal.split('\n')[0]}`)
    console.log(`  工具调用 ${calls.length} 次（失败 ${failures.length}），${(dur / 1000).toFixed(1)}s，思考 ${thinkChars} 字`)
    if (out && out.usage) {
        console.log(`  上下文 ${out.usage.total}/${out.usage.limit}`)
    }
    if (notices.length) console.log(`  提示：${notices.join('；')}`)
    console.log(`\n  回答：\n${String(summary.reply || '').split('\n').map((l) => '  ' + l).join('\n')}`)
    if (failures.length) {
        console.log(`\n── 失败明细 ──`)
        for (const f of failures) console.log(`  第${f.round}轮 ${f.name}：${f.error.split('\n')[0]}`)
    }
}
