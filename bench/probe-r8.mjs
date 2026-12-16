/**
 * probe-r8.mjs —— trace_formula / lint_range 可信度实测（真实用户视角）
 *
 * 只读证据、不修 bug。目标：误报与漏报都要抓。
 *
 * 运行：node bench/probe-r8.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '说明', '前驱', '体检'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管', '汇总', '大表'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true },
        { name: '异步.xlsx', sheetNames: ['体检'], evaluate: false }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => store.set(k, String(v))
}

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

const calls = []
async function call(name, tool, args) {
    try {
        const r = await run.__run(tool, args)
        calls.push({ name, tool, ok: true })
        return { ok: true, r }
    } catch (e) {
        const msg = String((e && e.message) || e)
        calls.push({ name, tool, ok: false, err: msg })
        return { ok: false, err: msg }
    }
}
const P = (label, v) => console.log(`\n### ${label}\n` + JSON.stringify(v))

/* ============================================================
 * 种子数据
 * ============================================================ */
const nums = (n, base) => Array.from({ length: n }, (_, i) => [base + i])

// 总表!汇总：A1:A23 数字，D2:D9 数字
await run.__run('write_range', { address: '[总表.xlsx]汇总!A1', value: nums(23, 101) })
await run.__run('write_range', { address: '[总表.xlsx]汇总!D2', value: nums(8, 1) })

// 总表!前驱：9 种前驱写法 + 1 个命名/函数名干扰
await run.__run('write_range', {
    address: '[总表.xlsx]前驱!A1', value: [
        ['=汇总!A3'],            // 1 跨表单格
        ['=SUM(汇总!D2:D9)'],    // 2 跨表区域
        ['=$D$2+E2'],            // 3 同表两格
        ['=IF(A1>0,B1,C1)'],     // 4 三分支
        ['="A1"'],               // 5 字符串字面量
        ['=INDIRECT("A"&B1)'],   // 6 动态
        ['=OFFSET(A1,1,1)'],     // 7 动态
        ['=LOG10(A1)'],          // 8 函数名像列
        ['=Rate1']               // 9 命名区域
    ]
})

// 总表!体检：21 行数据 + 各类公式列
const R = 21
const dVals = Array.from({ length: R }, (_, i) => [0.7 + i * 0.001])        // D：都 >=0.5343
const gVals = Array.from({ length: R }, (_, i) => [0.2 + i * 0.001])        // G：都 <0.3516（死分支）
await run.__run('write_range', { address: '[总表.xlsx]体检!D2', value: dVals })
await run.__run('write_range', { address: '[总表.xlsx]体检!G2', value: gVals })
await run.__run('write_range', {
    address: '[总表.xlsx]体检!N2', value: Array.from({ length: R }, (_, i) =>
        [`=IF(AND(D${i + 2}>=0.5343,G${i + 2}>=0.3516),"双高","")`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!O2', value: Array.from({ length: R }, (_, i) => [`=RANK(D${i + 2},D2:D22)`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!P2', value: Array.from({ length: R }, (_, i) => [`=RANK(D${i + 2},$D$2:$D$22)`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!Q2', value: Array.from({ length: R }, (_, i) => [`=VLOOKUP(D${i + 2},$D$2:$G$22,4,0)`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!R2', value: Array.from({ length: R }, (_, i) => [`=SUMIF(D$2:D$22,">0",G$2:G$22)`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!S2', value: Array.from({ length: R }, (_, i) => [`=COUNTIF(D2:D22,">0")`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!T2', value: Array.from({ length: R }, (_, i) => [`=MATCH(D${i + 2},D$2:D$22,0)`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!U2', value: Array.from({ length: R }, (_, i) => [`=IFERROR(VLOOKUP(D${i + 2},$D$2:$G$22,4,0),0)`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!V2', value: Array.from({ length: R }, (_, i) => [`=IFERROR(VLOOKUP(D${i + 2},$D$2:$G$22,4,0),"")`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!W2', value: Array.from({ length: R }, (_, i) => [`=IFERROR(VLOOKUP(D${i + 2},$D$2:$G$22,4,0),"查无")`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!X2', value: Array.from({ length: R }, (_, i) => [`=IF(D${i + 2}>=0.5343,"高","低")`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!Y2', value: Array.from({ length: R }, (_, i) => [`=IF(D${i + 2}>=0.5,"A","B")`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!Z2', value: Array.from({ length: R }, (_, i) => [`=D${i + 2}*100000`])
})
await run.__run('write_range', {
    address: '[总表.xlsx]体检!AA2', value: Array.from({ length: R }, (_, i) => [`=IF(D${i + 2}>=100000,"大","小")`])
})

// 总表!说明：纯常量区
await run.__run('write_range', {
    address: '[总表.xlsx]说明!A1', value: [
        ['科目', '人数', '备注'], ['甲', 10, 'a'], ['乙', 20, 'b'], ['丙', 30, 'c']
    ]
})

// 学院A!行管：A4:A24 逐行硬对齐 =汇总!A3..A23
await run.__run('write_range', { address: '[学院A.xlsx]行管!A3', value: [['来源']] })
await run.__run('write_range', {
    address: '[学院A.xlsx]行管!A4', value: Array.from({ length: 21 }, (_, i) => [`=汇总!A${i + 3}`])
})
// 学院A!汇总：A3:A23 数字 + 一条引用行管的公式（用于 sheet vs book）
await run.__run('write_range', { address: '[学院A.xlsx]汇总!A3', value: nums(21, 201) })
await run.__run('write_range', { address: '[学院A.xlsx]汇总!E1', value: [['=行管!A5']] })
// 学院A!大表：60×40 常量，A60 放一条引用 汇总!A10 的公式（验证 maxScan 截断）
{
    const big = Array.from({ length: 60 }, () => Array.from({ length: 40 }, () => 0))
    big[59][0] = '=汇总!A10'
    await run.__run('write_range', { address: '[学院A.xlsx]大表!A1', value: big })
}
// 学院B!思政：跨簿引用（区域 & 单格）
await run.__run('write_range', { address: '[学院B.xlsx]思政!B1', value: [['=SUM([学院A.xlsx]汇总!A3:A23)']] })
await run.__run('write_range', { address: '[学院B.xlsx]思政!B2', value: [['=[学院A.xlsx]汇总!A10']] })

// 异步!体检：D/G 也是公式，evaluate:false 时值读回 null（模拟「公式改了值没重算」）
await run.__run('write_range', { address: '[异步.xlsx]体检!D2', value: Array.from({ length: R }, () => ['=0.7']) })
await run.__run('write_range', { address: '[异步.xlsx]体检!G2', value: Array.from({ length: R }, () => ['=0.25']) })
await run.__run('write_range', {
    address: '[异步.xlsx]体检!N2', value: Array.from({ length: R }, (_, i) =>
        [`=IF(AND(D${i + 2}>=0.5343,G${i + 2}>=0.3516),"双高","")`])
})

console.log('===== 种子写入完成 =====')

/* ============================================================
 * 0. 回读核对（公式原文 + 值）
 * ============================================================ */
{
    const f = await run.__run('read_range', { address: '[总表.xlsx]前驱!A1:A10', formula: true })
    P('0.1 前驱公式原文', f.values.map((r) => r[0]))
    const v = await run.__run('read_range', { address: '[总表.xlsx]体检!D2:D4' })
    P('0.2 体检 D2:D4 值', v.values)
    const fa = await run.__run('read_range', { address: '[学院A.xlsx]行管!A4:A6', formula: true })
    P('0.3 行管 A4:A6 公式', fa.values.map((r) => r[0]))
    const fb = await run.__run('read_range', { address: '[学院B.xlsx]思政!B1:B2', formula: true })
    P('0.4 思政 B1:B2 公式', fb.values.map((r) => r[0]))
}

/* ============================================================
 * 1. 前驱
 * ============================================================ */
{
    const { r } = await call('prec 全量', 'trace_formula', { address: '[总表.xlsx]前驱!A1:A10', mode: 'precedents' })
    P('1.1 前驱 A1:A10 → refs', r && {
        formulas: r.formulas, refCount: r.refCount, crossSheetRefs: r.crossSheetRefs,
        refs: (r.refs || []).map((x) => `${x.ref} ⇒ sheet=${x.sheet} addr=${x.address} cross=${x.crossSheet}`),
        cells: (r.cells || []).map((c) => `${c.cell}(${c.refs})`)
    })
}
{
    const { r } = await call('prec 单格', 'trace_formula', { address: '[总表.xlsx]前驱!A1' })
    P('1.2 前驱 A1 (=汇总!A3)', r && { refCount: r.refCount, refs: r.refs })
}
{
    const { r } = await call('prec 字符串', 'trace_formula', { address: '[总表.xlsx]前驱!A5' })
    P('1.3 前驱 A5 (="A1") 字符串是否误报', r && { refCount: r.refCount, refs: r.refs, note: r.note })
}
{
    const { r } = await call('prec INDIRECT', 'trace_formula', { address: '[总表.xlsx]前驱!A6' })
    P('1.4 前驱 A6 (INDIRECT)', r && { refCount: r.refCount, refs: r.refs, note: r.note })
}
{
    const { r } = await call('prec OFFSET', 'trace_formula', { address: '[总表.xlsx]前驱!A7' })
    P('1.5 前驱 A7 (OFFSET)', r && { refCount: r.refCount, refs: r.refs })
}
{
    const { r } = await call('prec LOG10', 'trace_formula', { address: '[总表.xlsx]前驱!A8' })
    P('1.6 前驱 A8 (LOG10→不应把 LOG10 当引用)', r && { refCount: r.refCount, refs: r.refs })
}
{
    const { r } = await call('prec 命名区域', 'trace_formula', { address: '[总表.xlsx]前驱!A9' })
    P('1.7 前驱 A9 (=Rate1 命名区域)', r && { refCount: r.refCount, refs: r.refs, note: r.note })
}
{
    const res = await call('prec book 参数', 'trace_formula', { address: '前驱!A1:A9', book: '总表.xlsx' })
    P('1.8 book 参数 + 带表名', res.ok ? { refCount: res.r.refCount } : res)
}
{
    const res = await call('prec book 裸地址', 'trace_formula', { address: 'A1:A9', book: '总表.xlsx' })
    P('1.9 book 参数 + 裸地址 A1:A9', res.ok ? { refCount: res.r.refCount, sheet: res.r.sheet } : res)
}

/* ============================================================
 * 2. 后继
 * ============================================================ */
{
    const { r } = await call('dep 单格 scope=book', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'book' })
    P('2.1 后继 汇总!A10 (scope=book，默认只扫目标簿)', r && {
        hitCount: r.hitCount, scope: r.scope, booksScanned: r.booksScanned, otherBooksNote: r.otherBooksNote,
        hits: (r.hits || []).map((h) => `${h.book ? '[' + h.book + ']' : ''}${h.sheet}!${h.address} ← ${h.source} via ${h.via}`)
    })
}
{
    const { r } = await call('dep 单格 scope=all', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'all' })
    P('2.1b 后继 汇总!A10 (scope=all，含跨簿)', r && {
        hitCount: r.hitCount, scope: r.scope, booksScanned: r.booksScanned,
        hits: (r.hits || []).map((h) => `${h.book ? '[' + h.book + ']' : ''}${h.sheet}!${h.address} ← ${h.source}`)
    })
}
{
    const { r } = await call('dep 单格 scope=sheet', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'sheet' })
    P('2.2 后继 汇总!A10 (scope=sheet，只扫本表)', r && { hitCount: r.hitCount, scope: r.scope })
}
{
    const { r } = await call('dep 区域目标', 'trace_formula', { address: '[学院A.xlsx]汇总!A3:A23', mode: 'dependents', scope: 'book' })
    P('2.3 后继 区域 A3:A23（反向：公式只引用其中一格）', r && {
        hitCount: r.hitCount,
        hits: (r.hits || []).map((h) => `${h.sheet}!${h.address} ← ${h.source}`)
    })
}
{
    const { r } = await call('dep sheets=行管', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'book', sheets: ['行管'] })
    P('2.4 后继 sheets:["行管"]', r && { hitCount: r.hitCount, scope: r.scope })
}
{
    const { r } = await call('dep sheets 跨簿', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'book', sheets: ['行管', '思政'] })
    P('2.5 后继 sheets:["行管","思政"](思政在另一本，book 口径)', r && { hitCount: r.hitCount, scope: r.scope, otherBooksNote: r.otherBooksNote })
}
{
    const { r } = await call('dep sheets 跨簿 all', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'all', sheets: ['行管', '思政'] })
    P('2.5b 后继 sheets:["行管","思政"](scope=all)', r && { hitCount: r.hitCount, scope: r.scope, booksScanned: r.booksScanned })
}
{
    const { r } = await call('dep maxScan 小', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'book', sheets: ['大表'], maxScan: 100 })
    P('2.6 后继 maxScan:100（依赖在 A60，超出预算）', r && {
        hitCount: r.hitCount, scanned: r.scanned, scanTruncated: r.scanTruncated,
        scanNote: r.scanNote, note: r.note
    })
}
{
    const { r } = await call('dep maxScan 大', 'trace_formula', { address: '[学院A.xlsx]汇总!A10', mode: 'dependents', scope: 'book', sheets: ['大表'], maxScan: 5000 })
    P('2.7 后继 maxScan:5000（应能找到 A60）', r && {
        hitCount: r.hitCount, scanned: r.scanned, scanTruncated: r.scanTruncated,
        hits: (r.hits || []).map((h) => `${h.sheet}!${h.address}`)
    })
}
{
    // 硬对齐：目标应指向「源头」汇总 A3:A23，行管 21 行是它的后继
    const { r } = await call('dep 硬对齐', 'trace_formula', { address: '[学院A.xlsx]汇总!A3:A23', mode: 'dependents', scope: 'book' })
    P('2.8 后继 汇总!A3:A23 fragileAlignment', r && {
        hitCount: r.hitCount,
        fragileAlignment: r.fragileAlignment,
        fragileNote: r.fragileNote
    })
}
{
    // 中间插一个常量
    await run.__run('write_range', { address: '[学院A.xlsx]行管!A14', value: [['常量打断']] })
    const { r } = await call('dep 硬对齐(插入常量)', 'trace_formula', { address: '[学院A.xlsx]汇总!A3:A23', mode: 'dependents', scope: 'book' })
    P('2.9 插入常量后 fragileAlignment（应消失）', r && {
        hitCount: r.hitCount, fragileAlignment: r.fragileAlignment || null
    })
}
{
    await run.__run('write_range', { address: '[学院A.xlsx]行管!A14', value: [['=INDEX(汇总!A13,1)']] })
    const { r } = await call('dep 硬对齐(INDEX)', 'trace_formula', { address: '[学院A.xlsx]汇总!A3:A23', mode: 'dependents', scope: 'book' })
    P('2.10 改成 INDEX 后 fragileAlignment（应消失）', r && {
        hitCount: r.hitCount, fragileAlignment: r.fragileAlignment || null
    })
    // 还原
    await run.__run('write_range', { address: '[学院A.xlsx]行管!A14', value: [['=汇总!A13']] })
}

/* ============================================================
 * 3. lint
 * ============================================================ */
const lintView = (r) => r && {
    address: r.address, formulaCells: r.formulaCells, issueCount: r.issueCount, byKind: r.byKind,
    issues: (r.issues || []).map((it) => ({
        kind: it.kind, severity: it.severity, cells: it.cells, literal: it.literal, condition: it.condition,
        detail: it.detail, samples: it.samples
    })),
    note: r.note
}

for (const [label, addr] of [
    ['3.1 RANK 未锁区间', '[总表.xlsx]体检!O2:O22'],
    ['3.2 RANK 已锁区间', '[总表.xlsx]体检!P2:P22'],
    ['3.3 VLOOKUP 已锁', '[总表.xlsx]体检!Q2:Q22'],
    ['3.4 SUMIF 未锁', '[总表.xlsx]体检!R2:R22'],
    ['3.5 COUNTIF 未锁', '[总表.xlsx]体检!S2:S22'],
    ['3.6 MATCH 未锁', '[总表.xlsx]体检!T2:T22']
]) {
    const { r, ok, err } = await call(label, 'lint_range', { address: addr })
    P(label, ok ? lintView(r) : { err })
}

for (const [label, addr] of [
    ['3.7 IFERROR(...,0)', '[总表.xlsx]体检!U2:U22'],
    ['3.8 IFERROR(...,"")', '[总表.xlsx]体检!V2:V22'],
    ['3.9 IFERROR(...,"查无")', '[总表.xlsx]体检!W2:W22']
]) {
    const { r, ok, err } = await call(label, 'lint_range', { address: addr })
    P(label, ok ? lintView(r) : { err })
}

{
    // 隔离 3.9：判断「查无」被误报，是否因为外层 IFERROR 的 .* 吞掉了内层 VLOOKUP 的 ,0)
    await run.__run('write_range', { address: '[总表.xlsx]说明!E1', value: [['=IFERROR(1/0,"查无")']] })
    await run.__run('write_range', { address: '[总表.xlsx]说明!E2', value: [['=IFERROR(SUM(D1:D2),"查无")']] })
    await run.__run('write_range', { address: '[总表.xlsx]说明!E3', value: [['=IFERROR(MATCH(D1,D1:D3,0),"查无")']] })
    const a = await call('3.9b 无内层,0)', 'lint_range', { address: '[总表.xlsx]说明!E1:E2' })
    const b = await call('3.9c 内层 MATCH,0)', 'lint_range', { address: '[总表.xlsx]说明!E3' })
    P('3.9b IFERROR(...,"查无") 但内层无 ,0)（应不报）', a.ok ? { issueCount: a.r.issueCount, byKind: a.r.byKind } : a)
    P('3.9c IFERROR(MATCH(...,0),"查无") 兜底不是 0（若报=误报）', b.ok ? { issueCount: b.r.issueCount, byKind: b.r.byKind, issues: b.r.issues } : b)
}

for (const [label, addr] of [
    ['3.10 >=0.5343（4 位小数）', '[总表.xlsx]体检!X2:X22'],
    ['3.11 >=0.5（1 位小数）', '[总表.xlsx]体检!Y2:Y22'],
    ['3.12 =D*100000（业务乘数）', '[总表.xlsx]体检!Z2:Z22'],
    ['3.13 >=100000（业务常量）', '[总表.xlsx]体检!AA2:AA22']
]) {
    const { r, ok, err } = await call(label, 'lint_range', { address: addr })
    P(label, ok ? lintView(r) : { err })
}

{
    const { r, ok, err } = await call('3.14 死分支', 'lint_range', { address: '[总表.xlsx]体检!N2:N22' })
    P('3.14 死分支 N2:N22（0 行成立）', ok ? lintView(r) : { err })
}
{
    // 把 G 列改成能成立（0.5），看死分支是否消失
    await run.__run('write_range', { address: '[总表.xlsx]体检!G2', value: Array.from({ length: R }, () => [0.5]) })
    const { r, ok, err } = await call('3.15 死分支(修正后)', 'lint_range', { address: '[总表.xlsx]体检!N2:N22' })
    P('3.15 G 列改为 0.5 后（应不再报死分支）', ok ? lintView(r) : { err })
    // 还原
    await run.__run('write_range', { address: '[总表.xlsx]体检!G2', value: gVals })
}
{
    const { r, ok, err } = await call('3.16 聚合 21 行', 'lint_range', { address: '[总表.xlsx]体检!O2:O22' })
    P('3.16 同一写法 21 行聚合为 1 条', ok ? { issueCount: r.issueCount, issues: (r.issues || []).map((x) => ({ kind: x.kind, cells: x.cells, samples: x.samples })) } : { err })
}
{
    const { r, ok, err } = await call('3.17 纯常量区', 'lint_range', { address: '[总表.xlsx]说明!A1:C4' })
    P('3.17 全常量区域', ok ? { formulaCells: r.formulaCells, issueCount: r.issueCount, note: r.note } : { err })
}
{
    const a = await call('3.18a 一致性', 'lint_range', { address: '[总表.xlsx]体检!N2:AA22' })
    const b = await call('3.18b 一致性', 'lint_range', { address: '[总表.xlsx]体检!N2:AA22' })
    P('3.18 同区域连跑两次是否一致', a.ok && b.ok ? {
        first: { issueCount: a.r.issueCount, byKind: a.r.byKind },
        second: { issueCount: b.r.issueCount, byKind: b.r.byKind },
        sameIssueCount: a.r.issueCount === b.r.issueCount,
        byKind: a.r.byKind
    } : { a: a.ok, b: b.ok, err: a.err || b.err })
}
{
    const { r, ok, err } = await call('3.19 值未重算', 'lint_range', { address: '[异步.xlsx]体检!N2:N22' })
    P('3.19 evaluate:false（公式/值两次读漂移）死分支是否静默缺失', ok ? {
        ...lintView(r), deadBranchSkipped: r.deadBranchSkipped, deadBranchNote: r.deadBranchNote
    } : { err })
}

/* ============================================================
 * 4. 跨簿
 * ============================================================ */
{
    const { r } = await call('prec 跨簿引用', 'trace_formula', { address: '[学院B.xlsx]思政!B1', mode: 'precedents' })
    P('4.1 前驱 跨簿 SUM([学院A.xlsx]汇总!A3:A23)', r && {
        refCount: r.refCount, crossSheetRefs: r.crossSheetRefs, externalRefs: r.externalRefs,
        refs: (r.refs || []).map((x) => ({ ref: x.ref, book: x.book, sheet: x.sheet, address: x.address }))
    })
}
{
    const { r } = await call('prec 跨簿 单格依赖书', 'trace_formula', { address: '[学院B.xlsx]思政!B2', mode: 'precedents' })
    P('4.2 前驱 跨簿 单格 [学院A.xlsx]汇总!A10', r && { refs: r.refs })
}
{
    // 换一本「活动簿」思路：显式 book 指向学院B，看跨簿后继能否命中学院A里的引用
    const { r } = await call('dep 目标在学院B', 'trace_formula', { address: '[学院B.xlsx]思政!B1', mode: 'dependents', scope: 'book' })
    P('4.3 后继 目标在学院B!思政!B1（应无其它公式引用）', r && { hitCount: r.hitCount, scanned: r.scanned })
}

/* ============================================================
 * 汇总
 * ============================================================ */
console.log('\n\n=== 调用清单 ===')
console.log(JSON.stringify(calls.map((c, i) => `${i + 1}. ${c.ok ? 'OK ' : 'ERR'} ${c.tool} ${c.name}${c.ok ? '' : ' :: ' + c.err}`), null, 1))
console.log(`\n总调用 ${calls.length} 次，失败 ${calls.filter((c) => !c.ok).length} 次`)
