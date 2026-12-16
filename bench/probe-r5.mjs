/**
 * probe-r5.mjs —— 「多本工作簿汇总成一张总表」端到端流水账
 *
 * 只测一件事：一个真实的人（模型）把这条链走完，要几轮工具调用、卡在哪。
 *   摸底 → 定口径 → 各表写块(J1) → 跨簿堆汇 → 体检空值 → 修一格 → 重算核对
 *   → 清空 localStorage 重 import blocks.js → list_blocks 找回 → 收尾
 *
 * 规则：只改 bench/probe-r5.mjs；以 run.__run('工具名',参数) 的姿势调用；
 *       每步都用 api.read 真回读核对，不信返回值。
 *
 * 运行：node bench/probe-r5.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

/* ---------------- 环境 ---------------- */
const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管', '环工', '环科'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['思政', '法学'], evaluate: true },
        { name: '学院C.xlsx', sheetNames: ['英语', '数学'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: (k) => store.delete(k),
    clear: () => store.clear()
}

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

/* ---------------- 计数与记录 ---------------- */
let CALLS = 0
let FAILS = 0
const steps = []
let cur = null

const short = (v, n = 900) => {
    let s
    try { s = JSON.stringify(v) } catch { s = String(v) }
    if (s === undefined) s = String(v)
    return s.length > n ? s.slice(0, n) + `…(${s.length})` : s
}
const sec = (t) => console.log(`\n\n========== ${t} ==========`)
const rec = (tag, data) => console.log(`\n### ${tag}\n` + short(data, 1100))

/** 唯一入口：所有被测工具的调用都从这里过，CALLS/FAILS 才准 */
const call = async (name, args) => {
    CALLS++
    try { return { ok: true, r: await run.__run(name, args) } }
    catch (e) {
        FAILS++
        return { ok: false, err: String((e && e.message) || e).slice(0, 500), code: e && e.code }
    }
}

/** api.read 是「真回读」通道，不计工具轮次 */
const rb = (address, opt) => {
    try { return api.read(address, opt).values }
    catch (e) { return 'ERR:' + String((e && e.message) || e).slice(0, 160) }
}

const begin = (id, title) => { cur = { id, title, c0: CALLS, f0: FAILS, ev: [], notes: [] } }
const ev = (tag, data) => { cur.ev.push(tag); rec(tag, data) }
const note = (s) => { cur.notes.push(s); console.log(`   · ${s}`) }
const end = () => {
    cur.calls = CALLS - cur.c0
    cur.fails = FAILS - cur.f0
    steps.push(cur)
    console.log(`\n[STEP ${cur.id}] 调用=${cur.calls} 失败=${cur.fails} —— ${cur.title}`)
}

/* ============================================================
 * 0. 种子：7 张业务表 × 120 行（按去向分 4 组各 30 行，方便块模板用 SUM 定值）
 * ============================================================ */
const BOOKS = {
    '学院A.xlsx': ['行管', '环工', '环科'],
    '学院B.xlsx': ['思政', '法学'],
    '学院C.xlsx': ['英语', '数学']
}
const QA = ['机关', '企业', '升学', '待定']
const ROWS = 20
const PER = ROWS / 4                                  // 每组 5 行
const BLANK_CELL = '[学院B.xlsx]法学!C9'   // data index 8 → 行 9，落在「企业」组内

for (const [book, sheets] of Object.entries(BOOKS)) {
    for (const s of sheets) {
        const rows = [['序号', '姓名', '状态', '人数', '去向']]
        for (let i = 1; i <= ROWS; i++) {
            const g = Math.floor((i - 1) / PER)          // 0..3
            const status = (i % 2 === 0) ? '走' : '在'
            const people = 1 + ((i * 7 + g * 3) % 5)     // 1..5
            let st = status
            if (book === '学院B.xlsx' && s === '法学' && i === 8) st = ''   // 故意留空
            rows.push([i, `${s[0]}${String(i).padStart(3, '0')}`, st, people, QA[g]])
        }
        // 种子不算「工具写块」，关掉登记，避免污染 list_blocks
        api.write(`[${book}]${s}!A1`, rows, { noBlockRecord: true })
    }
}

/** 真值：每张表人数合计 + 总合计（直接读 D 列，不靠任何工具返回值） */
const truth = {}
let truthTotal = 0
for (const [book, sheets] of Object.entries(BOOKS)) {
    for (const s of sheets) {
        const v = rb(`[${book}]${s}!A1:E21`)
        let t = 0
        for (let i = 1; i < v.length; i++) { const n = Number(v[i][3]); if (Number.isFinite(n)) t += n }
        truth[`${book}!${s}`] = t
        truthTotal += t
    }
}
console.log('种子真值：', truth, '总人数=', truthTotal)
console.log('空白单元格：', BLANK_CELL, '当前值=', JSON.stringify(rb(BLANK_CELL)))

/* ============================================================
 * 1) 摸底：不传 book，能否一次知道「几本簿、各有什么表」
 * ============================================================ */
sec('1) 摸底 list_sheets() 不传 book')
begin(1, '摸底')
const s1 = await call('list_sheets', {})
if (s1.ok) {
    const info = s1.r
    ev('list_sheets() 返回（节选）', {
        open: info.open, bookCount: info.bookCount, active: info.name,
        books: (info.books || []).map((b) => ({ name: b.name, active: b.active, sheets: b.sheets }))
    })
    note(`一次拿到 bookCount=${info.bookCount}，books 里每本都带 sheets：${(info.books || []).map((b) => b.name + '[' + b.sheets.join(',') + ']').join(' ')}`)
} else { ev('list_sheets 失败', s1.err) }
end()

/* ============================================================
 * 2) 定口径：按「去向」统计「人数」，列 去向,人数,占比（占比走块模板公式）
 * ============================================================ */
sec('2) 定口径 spec define（block 内含 占比 公式）')
begin(2, '定口径')
const SPEC = '[总表.xlsx]去向结构'
const s2 = await call('spec', {
    action: 'define', name: SPEC,
    spec: {
        groupBy: '去向',
        aggs: [{ column: '人数', fn: 'sum', as: '人数' }],
        columns: ['去向', '人数'],
        unit: '人',
        block: [
            ['去向', '人数', '占比'],
            ['机关', '=SUM({sheet}!$D$2:$D$6)', '=K2/(K2+K3+K4+K5)'],
            ['企业', '=SUM({sheet}!$D$7:$D$11)', '=K3/(K2+K3+K4+K5)'],
            ['升学', '=SUM({sheet}!$D$12:$D$16)', '=K4/(K2+K3+K4+K5)'],
            ['待定', '=SUM({sheet}!$D$17:$D$21)', '=K5/(K2+K3+K4+K5)']
        ]
    }
})
ev('spec define 返回（节选）', s2.ok
    ? { ok: s2.r.ok, action: s2.r.action, version: s2.r.version, storedAt: s2.r.storedAt, derived: s2.r.spec && s2.r.spec.derivedColumns }
    : s2.err)
ev('回读 总表!_口径（确认落盘）', rb('[总表.xlsx]_口径!A1:L2'))
end()

/* ============================================================
 * 3) 各簿各表写块：一次调用覆盖 8 张表（跨 3 本簿）
 * ============================================================ */
sec('3) 广播写块 J1（7 张业务表跨 3 本簿，1 次调用）')
begin(3, '各表写块')
const TARGETS = [
    '[学院A.xlsx]行管', '[学院A.xlsx]环工', '[学院A.xlsx]环科',
    '[学院B.xlsx]思政', '[学院B.xlsx]法学',
    '[学院C.xlsx]英语', '[学院C.xlsx]数学'
]
const s3 = await call('write_range', { address: 'J1', sheets: TARGETS, spec: SPEC })
ev('write_range 广播 spec 返回（节选）', s3.ok
    ? {
        ok: s3.r.ok, sheets: s3.r.sheets, books: s3.r.books, bookList: s3.r.bookList,
        specApplied: s3.r.specApplied, failed: s3.r.failed,
        perSheet: (s3.r.perSheet || []).map((x) => ({ book: x.book, sheet: x.sheet, address: x.address, formulaErrors: x.formulaErrors, formulaEmpty: x.formulaEmpty, verifyOk: x.verify && x.verify.ok }))
    }
    : s3.err)

/* 真回读：逐表 J1:L5 的值 + 公式 */
const blockCheck = []
for (const t of TARGETS) {
    const vals = rb(`${t}!J1:L5`)
    const frm = rb(`${t}!J1:L5`, { formula: true })
    blockCheck.push({
        at: t,
        head: Array.isArray(vals) ? vals[0] : vals,
        人数: Array.isArray(vals) ? vals.slice(1).map((r) => r[1]) : vals,
        占比: Array.isArray(vals) ? vals.slice(1).map((r) => r[2]) : vals,
        K2公式: Array.isArray(frm) && frm[1] ? frm[1][1] : null,
        L2公式: Array.isArray(frm) && frm[1] ? frm[1][2] : null
    })
}
ev('回读 7 张表 J1:L5（表头/人数/占比/公式）', blockCheck)
end()

/* ============================================================
 * 4) 跨簿汇总：7 张表堆到 总表!汇总!A1，首列能区分簿+表
 * ============================================================ */
sec('4) 跨簿堆叠 analyze_sheet out=[总表.xlsx]汇总!A1')
begin(4, '跨簿汇总')
const s4 = await call('analyze_sheet', {
    sheets: TARGETS,
    groupBy: '去向',
    aggs: [{ column: '人数', fn: 'sum', as: '人数' }],
    address: 'A1:E21',
    out: '[总表.xlsx]汇总!A1'
})
ev('analyze_sheet 堆叠 返回（节选）', s4.ok
    ? {
        ok: s4.r.ok, out: s4.r.out, sheets: s4.r.sheets, done: s4.r.done,
        written: s4.r.written, verifyOk: s4.r.verifyOk, failed: s4.r.failed,
        summary: (s4.r.summary || []).slice(0, 3),
        不到占比: s4.r.spec === undefined ? 'stack 模式未套 block（无占比列）' : 'spec?'
    }
    : s4.err)
ev('回读 总表!汇总!A1:C6', rb('[总表.xlsx]汇总!A1:C6'))
end()

/* ============================================================
 * 5) 体检：找「状态」为空的行（序号、表名、行号）
 * ============================================================ */
sec('5) 体检 audit_range required=["状态"]')
begin(5, '体检空值')
const AUDIT_ADDRS = TARGETS.map((t) => `${t}!A1:E21`)
const s5 = await call('audit_range', { addresses: AUDIT_ADDRS, required: ['状态'] })
ev('audit_range 多表 返回（节选）', s5.ok
    ? {
        ok: s5.r.ok, tables: s5.r.tables, cleanTables: s5.r.cleanTables,
        issues: (s5.r.issues || []).filter((x) => x.kind === 'blankKey').map((x) => ({ book: x.book, sheet: x.sheet, kind: x.kind, cols: x.cols, rows: x.rows })),
        bySheet: (s5.r.bySheet || []).map((x) => ({ book: x.book, sheet: x.sheet, clean: x.clean, issues: (x.issues || []).length }))
    }
    : s5.err)
end()

/* ============================================================
 * 6) 修数据：只改那一格
 * ============================================================ */
sec('6) 修一格 write_range 单格')
begin(6, '修数据')
const s6 = await call('write_range', { address: BLANK_CELL, value: [['待定']] })
ev('write_range 单格 返回（节选）', s6.ok ? { ok: s6.r.ok, address: s6.r.address, affected: s6.r.affected, overwritten: s6.r.overwritten } : s6.err)
ev(`回读 ${BLANK_CELL}`, rb(BLANK_CELL))
end()

/* ============================================================
 * 7) 重算核对：汇总总人数 == 7 张表人数之和（自己算）
 * ============================================================ */
sec('7) 重算 + 核对')
begin(7, '重算核对')
const s7 = await call('recalculate', { full: true })
ev('recalculate 返回（节选）', s7.ok ? { ok: s7.r.ok, recalculated: s7.r.recalculated, elapsed: s7.r.elapsed } : s7.err)
const stackVals = rb('[总表.xlsx]汇总!A1:C40')
let stackTotal = 0
const stackRows = []
if (Array.isArray(stackVals)) {
    for (let i = 1; i < stackVals.length; i++) {
        if (stackVals[i][0] === null || stackVals[i][0] === undefined) continue
        const n = Number(stackVals[i][2])
        if (Number.isFinite(n)) { stackTotal += n; stackRows.push([stackVals[i][0], stackVals[i][1], n]) }
    }
}
ev('核对：汇总逐行 + 合计', { stackRows, stackTotal, 真值truthTotal: truthTotal, 相等: stackTotal === truthTotal })
note(`汇总合计 ${stackTotal} vs 7 张表真值 ${truthTotal} → ${stackTotal === truthTotal ? '一致' : '不一致'}`)
end()

/* ============================================================
 * 8) 会话压缩恢复：清 localStorage + 重新 import blocks.js + list_blocks
 * ============================================================ */
sec('8) 会话压缩：清 localStorage、重 import blocks.js、list_blocks')
begin(8, '会话压缩恢复')
const beforeClear = CALLS
store.clear()
note('window.localStorage.clear() 已执行（本地登记全清）')
const fresh = await import('../src/core/blocks.js?fresh=' + Date.now())
const freshStar = fresh.listBlocks({ book: '*' })
ev('全新 blocks.js 实例 listBlocks("*")（真实持久层还剩几条）', { total: freshStar.total, note: freshStar.note })

const s8a = await call('list_blocks', {})
ev('list_blocks() 不传 book 返回（节选）', s8a.ok
    ? { book: s8a.r.book, total: s8a.r.total, notActiveBook: s8a.r.notActiveBook, note: s8a.r.note, sheets: s8a.r.sheets }
    : s8a.err)

const s8b = await call('list_blocks', { book: '*' })
ev('list_blocks({book:"*"}) 返回（节选）', s8b.ok
    ? {
        allBooks: s8b.r.allBooks, total: s8b.r.total, books: s8b.r.books, durable: s8b.r.durable,
        blocks: (s8b.r.blocks || []).map((x) => `${x.book || ''}!${x.sheet}!${x.address}`)
    }
    : s8b.err)
note('注意：工具侧 blocks.js 的 mem 副本未清，list_blocks 可能仍从内存返回 —— 与全新实例对照看')
end()

/* ============================================================
 * 9) 收尾：list_blocks("*") 总条数 + 总表!汇总 最终内容
 * ============================================================ */
sec('9) 收尾')
begin(9, '收尾')
const s9 = await call('list_blocks', { book: '*', limit: 200 })
ev('list_blocks({book:"*",limit:200}) 返回（节选）', s9.ok
    ? { total: s9.r.total, books: s9.r.books, sheets: s9.r.sheets, authenticated: s9.r.allBooks }
    : s9.err)
const finalStack = rb('[总表.xlsx]汇总!A1:C30')
ev('最终 总表!汇总!A1:C30', finalStack)
ev('最终 每张表 J1:L5（抽样 行管 / 法学）', {
    行管: rb('[学院A.xlsx]行管!J1:L5'),
    法学: rb('[学院B.xlsx]法学!J1:L5')
})
end()

/* ============================================================
 * 汇总
 * ============================================================ */
sec('汇总')
const total = steps.reduce((s, x) => s + x.calls, 0)
const totalFails = steps.reduce((s, x) => s + x.fails, 0)
for (const s of steps) console.log(`  ${String(s.id).padStart(2)}. ${s.title}：调用 ${s.calls}，失败 ${s.fails}`)
console.log(`\n总调用 ${total} 次，失败 ${totalFails} 次，理想 ${steps.length} 次`)
console.log(`（模块内部 api.read 回读不计入；每次工具调用 = 模型一轮）`)
