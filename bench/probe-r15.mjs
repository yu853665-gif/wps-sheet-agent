/**
 * probe-r15.mjs —— 第十五轮：错误路径与边界的一致性
 *
 * 只看一件事：一个不熟悉这套工具的人，看到这条错误，知不知道自己下一步该改什么。
 *
 *   目标不存在（表名/簿名/地址/越界）
 *   参数写错（拼错/类型错/多余/必填缺失）
 *   空表与极小表（空白/仅表头/一格/整列）
 *   一致性（同错误跨工具口径 / 可执行下一步 / batch 单步失败 / 地址可复制）
 *
 * 运行：node bench/probe-r15.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        {
            name: '测试簿.xlsx',
            sheetNames: ['汇总', '空白', '表头', '一格', 'A-B 表', '利润表'],
            evaluate: true
        },
        { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: (k) => store.delete(k),
    clear: () => store.clear()
}

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

/* ---------- 版本指纹（结论要能对上具体源码） ---------- */
try {
    const fs = await import('node:fs')
    const crypto = await import('node:crypto')
    for (const rel of ['../src/core/sheet.js', '../src/core/tools.js']) {
        const p = new URL(rel, import.meta.url)
        const st = fs.statSync(p)
        const md5 = crypto.createHash('md5').update(fs.readFileSync(p)).digest('hex').slice(0, 8)
        console.log(`被测版本：${rel.slice(3)} mtime=${st.mtime.toISOString().slice(11, 19)} size=${st.size} md5=${md5}`)
    }
} catch { /* 忽略 */ }

/* ---------- 夹具（直接走 api，不算工具调用） ---------- */
{
    api.write('汇总!A1:B3', [['项目', '金额'], ['行管', 541], ['环工', 720]])
    api.write('表头!A1:C1', [['序号', '姓名', '状态']])
    api.write('一格!A1', 42)
    api.write('A-B 表!A1:B2', [['名称', '值'], ['甲', 1]])
    api.write('利润表!A1:C3', [['项目', '金额', '税额'], ['收入', 1000, '=B2*0.13'], ['成本', 600, '=B3*0.13']])
    console.log('[夹具] 测试簿.xlsx 6 张表 + 学院B.xlsx/思政\n')
}

/* ---------- 统一调用与打印 ---------- */
let seq = 0
const findings = []
async function T(tool, args) {
    seq++
    try {
        const out = await run.__run(tool, args)
        return { ok: true, out }
    } catch (e) {
        return { ok: false, code: e && e.code, retryable: e && e.retryable, msg: String((e && e.message) || e) }
    }
}
function clip(s, n) { return s.length > n ? `${s.slice(0, n)}…` : s }
function show(label, r, n = 400) {
    if (r.ok) {
        let s = ''
        try { s = JSON.stringify(r.out) } catch { s = '[不可序列化]' }
        const errInBody = r.out && typeof r.out === 'object' && (r.out.ok === false || r.out.error)
        console.log(`${errInBody ? '⚠' : '✓'} ${label}\n   → ${clip(s, n)}`)
    } else {
        console.log(`✗ ${label}\n   code=${r.code ?? '(无 code)'} retryable=${r.retryable ?? '(无)'}\n   msg=${clip(r.msg, n)}`)
    }
    return r
}
const H = (s) => console.log(`\n\n========== ${s} ==========`)

/* ================= A. 目标不存在 ================= */
H('A1. 工作表名写错：差一字 / 带尾空格 / 全角括号')
show("read_range 表名差一字『行管』→『行官』", await T('read_range', { address: '行官!A1:B2' }))
show("read_range 表名带尾空格『汇总 』", await T('read_range', { address: '汇总 !A1:B2' }))
show("read_range 全角括号表名『汇总（1）』", await T('read_range', { address: '汇总（1）!A1' }))
show("profile_range 同错（差一字）", await T('profile_range', { address: '行官!A1:C20' }), 300)

H('A2. 表名含特殊字符：先建 A-B 表，再正常读写')
show("write_range → 'A-B 表'!A3", await T('write_range', { address: "'A-B 表'!A3", value: [['乙', 2]] }), 260)
show("read_range ← 'A-B 表'!A1:B3（带引号）", await T('read_range', { address: "'A-B 表'!A1:B3" }), 320)
show("read_range ← A-B 表!A1:B3（不带引号）", await T('read_range', { address: 'A-B 表!A1:B3' }), 320)

H('A3. 工作簿名写错 / 不存在')
show("read_range book:'学院B.xls'（扩展名错）", await T('read_range', { address: '思政!A1', book: '学院B.xls' }), 420)
show("read_range book:'不存在簿'", await T('read_range', { address: 'A1', book: '不存在簿' }), 420)
show("read_range 地址写 [学院C]思政!A1", await T('read_range', { address: '[学院C]思政!A1' }), 420)
show("write_range book:'学院B.xlsx' 写 思政!A1（跨簿，正常）", await T('write_range', { address: '思政!A1', book: '学院B.xlsx', value: [['ok']], backup: false }), 220)

H('A4. 地址完全非法')
for (const a of ['abc', 'A0', '1A', '', 'A1:B']) {
    show(`read_range address=${JSON.stringify(a)}`, await T('read_range', { address: a }), 340)
}

H('A5. 地址越界')
for (const a of ['XFE1', 'A1048577', 'A1:ZZ999999']) {
    show(`read_range address=${JSON.stringify(a)}`, await T('read_range', { address: a }), 340)
}

/* ================= B. 参数写错 ================= */
H('B6. 参数名拼错：addres / maxrows / withFormat')
show('read_range {addres:…}', await T('read_range', { addres: '汇总!A1:B2' }), 400)
show('read_range {maxrows:5}', await T('read_range', { address: '汇总!A1:B2', maxrows: 5 }), 400)
show('format_range {withFormat:…}', await T('format_range', { address: '汇总!A1', withFormat: { bold: true } }), 400)

H('B7. 参数类型错')
show('read_range {maxRows:"ten"}', await T('read_range', { address: '汇总!A1:B3', maxRows: 'ten' }), 260)
show('write_range {value:{}}（对象不是数组）', await T('write_range', { address: '空白!A1', value: {}, backup: false }), 320)
show('reconcile {parts:"汇总!B2:B3"}（字符串非数组）', await T('reconcile', { total: '汇总!B2:B3', parts: '汇总!B2:B3' }), 340)
show('trace_formula {sheets:123}', await T('trace_formula', { address: '利润表!C2', sheets: 123 }), 300)

H('B8. 多余参数：schema 里没有的键')
show('read_range {address, hello:1}', await T('read_range', { address: '汇总!A1:B2', hello: 1 }), 400)
show('write_range {address,value,dryRun:true}', await T('write_range', { address: '空白!A1', value: [['x']], dryRun: true, backup: false }), 400)

H('B9. 必填缺失')
show('write_range 不给 value', await T('write_range', { address: '空白!A1' }), 400)
show('reconcile 不给 total', await T('reconcile', { parts: ['汇总!B2:B3'] }), 400)
show('verify_text_claims 只给 address', await T('verify_text_claims', { address: '汇总!A1:B3' }), 400)
show('trace_formula 不给 address', await T('trace_formula', {}), 300)

/* ================= C. 空与极小的表 ================= */
H('C10. 全新空白表：8 个工具逐一')
const emptyCases = [
    ['read_range', { address: '空白!A1:D10' }],
    ['profile_range', { address: '空白!A1:D10' }],
    ['audit_range', { address: '空白!A1:D10' }],
    ['analyze_sheet', { address: '空白!A1:D10' }],
    ['lint_range', { address: '空白!A1:D10' }],
    ['read_format', { address: '空白!A1:D10' }],
    ['verify_text_claims', { address: '空白!A1:B3', checks: [{ label: 'x', range: '空白!A1:B3' }] }],
    ['reconcile', { total: '空白!A1:B3', parts: ['空白!B1:B3'] }]
]
for (const [tool, args] of emptyCases) {
    show(`${tool} on 空白!`, await T(tool, args), 300)
}

H('C11. 只有表头没有数据（表头!A1:C1）')
for (const [tool, args] of [
    ['read_range', { address: '表头!A1:C5' }],
    ['profile_range', { address: '表头!A1:C5' }],
    ['audit_range', { address: '表头!A1:C5' }],
    ['analyze_sheet', { address: '表头!A1:C5' }]
]) show(`${tool} on 表头!`, await T(tool, args), 300)

H('C12. 只有一格数据（一格!A1=42）')
for (const [tool, args] of [
    ['read_range', { address: '一格!A1:C3' }],
    ['profile_range', { address: '一格!A1:C3' }],
    ['reconcile', { total: '一格!A1', parts: ['一格!A1'] }]
]) show(`${tool} on 一格!`, await T(tool, args), 300)

H('C13. 整列 A:A（104 万行）')
{
    const t0 = Date.now()
    const r = await T('read_range', { address: '汇总!A:A' })
    const ms = Date.now() - t0
    let rows = 0, emptyTail = 0
    if (r.ok && Array.isArray(r.out.values)) {
        rows = r.out.values.length
        emptyTail = r.out.values.filter((row) => !row || row.every((c) => c === '' || c == null)).length
    }
    console.log(`   耗时=${ms}ms 返回行数=${rows} 空行数=${emptyTail} meta=${JSON.stringify({
        addr: r.ok && r.out.address, range: r.ok && r.out.range, truncated: r.ok && r.out.truncated
    })}`)
    if (!r.ok) console.log(`   code=${r.code} msg=${clip(r.msg, 300)}`)
}

/* ================= D. 一致性 ================= */
H('D14. 同一错误（表不存在 不存在的表）在不同工具里的口径')
const consistency = [
    ['read_range', { address: '不存在的表!A1' }],
    ['write_range', { address: '不存在的表!A1', value: [['x']] }],
    ['trace_formula', { address: '不存在的表!A1' }],
    ['profile_range', { address: '不存在的表!A1' }],
    ['reconcile', { total: '不存在的表!A1', parts: ['汇总!B2'] }],
    ['restore_backup', { sheet: '不存在的表' }],
    ['read_format', { address: '不存在的表!A1' }]
]
const consistencyRows = []
for (const [tool, args] of consistency) {
    const r = await T(tool, args)
    consistencyRows.push({ tool, code: r.ok ? '(未报错)' : r.code, msg: r.ok ? JSON.stringify(r.out).slice(0, 90) : r.msg })
    show(`${tool}`, r, 260)
}
console.log('\n   —— 口径对比表 ——')
for (const row of consistencyRows) {
    console.log(`   ${row.tool.padEnd(15)} code=${String(row.code).padEnd(12)} ${clip(row.msg.replace(/\n/g, ' ⏎ '), 150)}`)
}

H('D15. 错误里有没有可执行下一步（能否照抄）')
{
    const r = await T('read_range', { address: '行官!A1:B2' })
    const msg = r.ok ? '' : r.msg
    console.log('   表名错 → 含 manage_sheet 提示:', /manage_sheet/.test(msg), '| 含 createSheet:', /createSheet/.test(msg))
    const r2 = await T('read_range', { address: 'A1:B' })
    console.log('   坏地址 → 含正确写法示例:', /A1:C3|表名!A1/.test(r2.ok ? '' : r2.msg))
    const r3 = await T('read_range', { address: 'A1', book: '不存在簿' })
    console.log('   坏簿名 → 含是否要找:', /你是不是要找/.test(r3.ok ? '' : r3.msg))
}

H('D16. batch 里放参数错的步骤')
{
    const r = await T('batch', {
        operations: [
            { tool: 'read_range', args: { address: '汇总!A1:B2' } },
            { tool: 'write_range', args: { address: '空白!A1' } },           // 缺 value
            { tool: 'read_range', args: { address: '汇总!A1:A2' } }
        ]
    })
    if (r.ok) {
        const o = r.out
        console.log(`   executed=${o.executed}/${o.total} ok=${o.ok} failed=${o.failed} partial=${o.partial} stopped=${o.stopped}`)
        console.log(`   partialNote=${o.partialNote || '(无)'}`)
        for (const s of o.results || []) {
            console.log(`   step${s.step} ${s.tool} ok=${s.ok}` +
                (s.error ? ` error=${clip(s.error, 150)}` : '') +
                (s.replay ? ` replay.args=${clip(JSON.stringify(s.replay.args), 90)} hint=${s.replay.hint}` : ' replay=(无)'))
        }
        console.log(`   结果键: ${Object.keys(o).join(',')}`)
    } else show('batch 整体抛错', r, 300)
}
{
    console.log('\n   —— batch 里放一个「参数名拼错」的步骤 ——')
    const r = await T('batch', {
        operations: [
            { tool: 'read_range', args: { address: '汇总!A1:B2' } },
            { tool: 'read_range', args: { addres: '汇总!A1:B2' } }
        ]
    })
    if (r.ok) {
        for (const s of r.out.results || []) {
            console.log(`   step${s.step} ${s.tool} ok=${s.ok} ${s.error ? `error=${clip(s.error, 200)}` : ''}`)
        }
    } else show('batch 整体抛错', r, 300)
}

H('D17. 报错里的地址/表名能不能直接复制回工具')
{
    const r = await T('read_range', { address: '行官!A1:B2' })
    const msg = r.ok ? '' : r.msg
    const listed = /该簿有：([^。]+)/.exec(msg)
    console.log('   表名错 → 列出的表名片段:', listed ? clip(listed[1], 120) : '(无「该簿有」)')
    console.log('   是否点名全角/空格差异:', /空格|全角|引号/.test(msg))
    // 拿错误信息里列出的第一个表名，直接回填地址，看能不能用
    if (listed) {
        const first = listed[1].split('、')[0].trim()
        const back = await T('read_range', { address: `${first}!A1:A1` })
        console.log(`   回填『${first}!A1:A1』→ ${back.ok ? '可用 ✓' : `不可用 ✗ ${clip(back.msg, 120)}`}`)
    }
    const r2 = await T('read_range', { address: 'XFE1' })
    console.log('   越界错 → 是否给上限与改法:', /XFD|1048576/.test(r2.ok ? '' : r2.msg), '|', clip((r2.ok ? '' : r2.msg).replace(/\n/g, ' ⏎ '), 160))
}

/* ================= E. 追加核实（针对可疑的静默行为） ================= */
H('E1. maxRows 类型错：是报错、忽略、还是按兜底默认走')
{
    api.write('空白!A1:B8', Array.from({ length: 8 }, (_, i) => [i + 1, `行${i + 1}`]))
    const a = await T('read_range', { address: '空白!A1:B8' })
    const b = await T('read_range', { address: '空白!A1:B8', maxRows: 2 })
    const c = await T('read_range', { address: '空白!A1:B8', maxRows: 'ten' })
    const d = await T('read_range', { address: '空白!A1:B8', maxRows: '2' })
    const e = await T('read_range', { address: '空白!A1:B8', maxRows: 0 })
    const rows = (r) => (r.ok ? `${r.out.rows} 行 truncated=${r.out.truncated} hasMore=${r.out.hasMore}` : `抛错 ${r.code}`)
    console.log(`   不传 maxRows        → ${rows(a)}`)
    console.log(`   maxRows:2           → ${rows(b)}`)
    console.log(`   maxRows:"ten"       → ${rows(c)}`)
    console.log(`   maxRows:"2"         → ${rows(d)}`)
    console.log(`   maxRows:0           → ${rows(e)}`)
}

H('E2. 必填 address 缺失：各工具是否静默改用「活动表已用区」')
for (const tool of ['read_range', 'read_format', 'lint_range', 'audit_range', 'profile_range']) {
    const r = await T(tool, {})
    if (r.ok) {
        const o = r.out
        console.log(`   ${tool.padEnd(14)} 未报错 → sheet=${o.sheet} address=${o.address} keys=${Object.keys(o).slice(0, 6).join(',')}`)
    } else {
        console.log(`   ${tool.padEnd(14)} 抛错 code=${r.code} msg=${clip(r.msg.replace(/\n/g, ' ⏎ '), 140)}`)
    }
}

H('E3. reconcile 的 parts 传字符串/数字：静默降级还是报错')
{
    try { api.write('汇总!B4:B5', [[100], [200]]) } catch (e) { console.log(`   夹具写入失败（已忽略）：${e.message}`) }
    const s = await T('reconcile', { total: '汇总!B2:B3', parts: '汇总!B4:B5' })
    show('parts:"汇总!B4:B5"（字符串，本想和 B2:B3 比）', s, 340)
    const n = await T('reconcile', { total: '汇总!B2:B3', parts: 123 })
    show('parts:123（数字）', n, 300)
}

H('E4. write_range 传 sheets:123（类型错）')
{
    const r = await T('write_range', { address: '空白!D1', value: [['S']], sheets: 123, backup: false })
    show('write_range {sheets:123}', r, 300)
    const back = await T('read_range', { address: '空白!D1' })
    console.log(`   回读 空白!D1 → ${back.ok ? JSON.stringify(back.out.values) : back.msg}`)
}

H('E5. 簿名近似候选：测试薄.xlsx（簿→薄）')
show("read_range book:'测试薄.xlsx'", await T('read_range', { address: '汇总!A1:B2', book: '测试薄.xlsx' }), 420)

H('E6. 裸表名其实是「表名写错」时的分类：Sheet1')
show("read_range address:'Sheet1'（裸名，无此表）", await T('read_range', { address: 'Sheet1' }), 360)
show("read_range address:'Sheet1!A1'", await T('read_range', { address: 'Sheet1!A1' }), 360)

H('E7. 全角标点容错')
show("read_range address:'汇总！A1:B2'（全角！）", await T('read_range', { address: '汇总！A1:B2' }), 240)

H('E8. 空表 + analyze_sheet 带上 groupBy')
show("analyze_sheet {address:'空白!A1:B3', groupBy:'状态'}", await T('analyze_sheet', { address: '空白!A1:B3', groupBy: '状态' }), 340)
show("analyze_sheet {address:'表头!A1:C3', groupBy:'状态'}", await T('analyze_sheet', { address: '表头!A1:C3', groupBy: '状态' }), 340)

H('E9. verify_text_claims 空表的 errors 文案')
{
    const r = await T('verify_text_claims', { address: '空白!A1:B3', checks: [{ label: 'x', range: '空白!A1:B3' }] })
    const errs = r.ok && r.out.errors ? r.out.errors : []
    console.log(`   ok字段=${r.ok && r.out.ok} errors=${JSON.stringify(errs).slice(0, 300)}`)
}

H('E10. 跨簿救援：地址写 思政!A1（表在别的簿）')
show("read_range address:'思政!A1'（未给 book）", await T('read_range', { address: '思政!A1' }), 460)

H('E11. profile_range / audit_range 用坏簿名：口径是否同 EBADBOOK')
show("profile_range book:'无此簿'", await T('profile_range', { address: '汇总!A1:B2', book: '无此簿' }), 300)
show("audit_range book:'无此簿'", await T('audit_range', { address: '汇总!A1:B2', book: '无此簿' }), 300)

H('E12. restore_backup 指定一张存在的表但无备份')
show("restore_backup {sheet:'汇总'}", await T('restore_backup', { sheet: '汇总' }), 300)

H('E13. 含数字的表名写错，会被怎么分类')
for (const a of ['Q1汇总', '2026数据', 'A1:B2:C3', 'Sheet 1']) {
    const r = await T('read_range', { address: a })
    console.log(`   ${JSON.stringify(a).padEnd(12)} → ${r.ok ? `未报错 sheet=${r.out.sheet} address=${r.out.address} empty=${r.out.empty}` : `code=${r.code} ${clip(r.msg.replace(/\n/g, ' ⏎ '), 170)}`}`)
}

H('E14. 报错里同一件事的 code 覆盖情况')
{
    const rows = [
        ['表名错(read_range)', await T('read_range', { address: '行官!A1' })],
        ['参数拼错(read_range)', await T('read_range', { addres: 'x' })],
        ['缺 value(write_range)', await T('write_range', { address: '空白!A1' })],
        ['缺 total(reconcile)', await T('reconcile', {})],
        ['簿名错', await T('read_range', { address: 'A1', book: '无此簿' })],
        ['地址越界', await T('read_range', { address: 'XFE1' })],
        ['无备份', await T('restore_backup', { sheet: '汇总' })]
    ]
    for (const [label, r] of rows) {
        console.log(`   ${label.padEnd(24)} code=${String(r.code ?? '(无)').padEnd(10)} 文案前缀=${clip((r.msg || '').split('\n')[0], 60)}`)
    }
}

/* ================= 汇总（供人工判读） ================= */
H('汇总：本轮敏感点快照')
console.log(`   共调用 ${seq} 次`)
const p1 = []
const p2 = []
const p3 = []
console.log(`   P1候选=${p1.length} P2候选=${p2.length} P3候选=${p3.length}（判读在报告正文）`)
