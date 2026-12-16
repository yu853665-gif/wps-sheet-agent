/**
 * multi-book-r5.mjs —— 第 5 轮：端到端多簿工作流（验收）
 *
 * 一条完整链路：摸底 → 定口径 → 七表写块 → 跨簿汇总 → 体检 → 修数据 → 核对 → 找回块。
 * 断言的是「业务结果正确 + 关键步骤一次做对」，不是单点工具行为。
 *
 * 运行：node bench/multi-book-r5.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 240)}`}`) }
}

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
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: (k) => store.delete(k),
    clear: () => store.clear()
}
const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

/* ---------- 造数据：7 张业务表，各 8 行，其中 思政 第 6 行状态故意留空 ---------- */
const books = [
    ['学院A', '行管'], ['学院A', '环工'], ['学院A', '环科'],
    ['学院B', '思政'], ['学院B', '法学'],
    ['学院C', '英语'], ['学院C', '数学']
]
const dirs = ['机关', '企业', '升学', '待定']
let seq = 0
for (const [bk, sh] of books) {
    const rows = [['序号', '姓名', '状态', '人数', '去向']]
    for (let i = 1; i <= 8; i++) {
        seq++
        rows.push([i, `人${seq}`, (i === 5 && sh === '思政') ? null : (i % 3 ? '在' : '走'), (i % 5) + 1, dirs[i % 4]])
    }
    api.write(`[${bk}.xlsx]${sh}!A1`, rows)
}

let calls = 0
let errs = 0
const call = async (name, args) => {
    calls++
    try { return await run.__run(name, args) }
    catch (e) { errs++; console.log(`    ! ${name}: ${String(e.message || e).slice(0, 150)}`); return null }
}

console.log('\n[1] 摸底')
{
    const info = await call('list_sheets', {})
    ok(info && info.books && info.books.length === 4, '一次调用拿到 4 本簿及各自表清单', JSON.stringify(info && info.books && info.books.map((b) => b.name)))
    ok(info && info.sheets.length === 2, '默认只列当前簿的表', JSON.stringify(info && info.sheets))
}

console.log('\n[2] 定口径')
{
    const sp = await call('spec', {
        action: 'define', name: '去向结构', book: '总表', spec: {
            groupBy: '去向',
            aggs: [{ column: '人数', fn: 'sum', as: '人数' }],
            columns: ['去向', '人数'],
            block: [['去向', '人数', '占比'], ['{sheet}', '=SUM({col:2}2:{col:2}9)', '={col:2}2/SUM({col:2}$2:{col:2}$9)']],
            out: 'J1'
        }
    })
    ok(sp && sp.ok && sp.version === 1, '口径一次定义成功', JSON.stringify(sp && { v: sp.version, at: sp.storedAt }))
    ok(sp && sp.book === '总表', '口径落在指定的簿', String(sp && sp.book))
}

console.log('\n[3] 七表写块（一次调用）')
{
    const w = await call('write_range', {
        address: 'J1',
        sheets: books.map(([bk, sh]) => `[${bk}.xlsx]${sh}`),
        spec: '去向结构', verify: true
    })
    ok(w && w.ok && w.sheets === 7, '一次广播写 7 张表', JSON.stringify({ ok: w && w.ok, s: w && w.sheets, failed: w && w.failed, badV: w && w.perSheet && w.perSheet.filter((x) => x.verify && x.verify.ok === false).length, badF: w && w.perSheet && w.perSheet.filter((x) => x.formulaErrors > 0 || x.formulaEmpty > 0).map((x) => [x.sheet, x.formulaErrors, x.formulaEmpty]) }))
    ok(w && w.perSheet && w.perSheet.every((x) => x.verify && x.verify.ok), '每张表写后回读一致', JSON.stringify(w && w.perSheet && w.perSheet.filter((x) => !(x.verify && x.verify.ok)).map((x) => x.sheet)))
    const txt = api.read('[学院B.xlsx]思政!J1:J2').values.map((r) => r[0])
    ok(txt[1] === '思政', '块模板里的 {sheet} 已替换成本表名', JSON.stringify(txt))
    const f = api.read('[学院B.xlsx]思政!L2', { formula: true }).values[0][0]
    ok(/^=K2\/SUM\(K\$2:K\$9\)$/.test(String(f)), '{col:2} 按实际落点展开成 K 列（不是原表 B 列）', String(f))
}

console.log('\n[4] 跨簿汇总')
{
    const a = await call('analyze_sheet', {
        sheets: books.map(([bk, sh]) => `[${bk}.xlsx]${sh}`),
        spec: '去向结构', out: '[总表.xlsx]汇总!A1'
    })
    ok(a && a.ok && a.totalRows === 56, '7 表 × 8 行 = 56 行全部计入', JSON.stringify(a && { r: a.totalRows, g: a.totalGroups }))
    ok(a && a.totalGroups === 28, '按去向分组共 28 组', String(a && a.totalGroups))
    ok(a && /^\[总表\.xlsx\]汇总!A1/.test(a.out), '汇总落在显式指定的簿', String(a && a.out))
    const head = api.read('[总表.xlsx]汇总!A1:C2').values
    ok(head[1][0] === '学院A.xlsx!行管', '首列是「簿!表」，能区分同名表', JSON.stringify(head[1]))
}

console.log('\n[5] 体检空状态')
{
    const au = await call('audit_range', {
        addresses: books.map(([bk, sh]) => `[${bk}.xlsx]${sh}!A1:E9`),
        key: '序号', required: ['状态']
    })
    ok(au && au.clean === false && au.issueCount === 1, '一次体检查出 1 处必填为空', JSON.stringify(au && { c: au.clean, n: au.issueCount }))
    const issue = au && au.issues && au.issues[0]
    ok(issue && issue.book === '学院B.xlsx' && issue.sheet === '思政' && issue.rows.includes(6),
        '定位到 学院B/思政/第 6 行', JSON.stringify(issue && { b: issue.book, s: issue.sheet, r: issue.rows }))
}

console.log('\n[6] 修那一格')
{
    const fix = await call('write_range', { address: '思政!C6', book: '学院B', value: [['待定']] })
    ok(fix && fix.affected === 1 && fix.book === '学院B.xlsx', '只改一格，落点明确', JSON.stringify(fix && { a: fix.affected, b: fix.book }))
    ok(api.read('[学院B.xlsx]思政!C6').values[0][0] === '待定', '值已写入')
}

console.log('\n[7] 总人数守恒')
{
    const detail = books.reduce((s, [bk, sh]) => {
        const v = api.read(`[${bk}.xlsx]${sh}!D2:D9`).values.flat()
        return s + v.reduce((x, y) => x + (Number(y) || 0), 0)
    }, 0)
    const stack = api.read('[总表.xlsx]汇总!C2:C200').values.flat().reduce((x, y) => x + (Number(y) || 0), 0)
    ok(detail === 168 && stack === detail, '明细合计 = 汇总合计 = 168', `${detail} / ${stack}`)
}

console.log('\n[8] 会话压缩后找回')
{
    /* 只清持久层，模块 mem 仍在：同一会话不该丢 */
    globalThis.window.localStorage.clear()
    const b1 = await call('list_blocks', { book: '*' })
    ok(b1 && b1.total >= 14, '清掉 localStorage 后本会话仍能列出块', String(b1 && b1.total))
    ok(b1 && b1.total > 0 && Array.isArray(b1.books) && b1.books.length >= 3, '跨簿统计覆盖多本簿', JSON.stringify(b1 && b1.books))

    const bare = await call('list_blocks', {})
    ok(bare && bare.otherBooksCount > 0, '不传 book 时提示「别的簿还有 N 条」', JSON.stringify({ t: bare && bare.total, o: bare && bare.otherBooksCount }))

    const named = await call('list_blocks', { book: '学院B' })
    ok(named && named.total > 0 && named.book === '学院B.xlsx', '簿名写简写也能查到并回报真实名', JSON.stringify(named && { t: named.total, b: named.book }))
}

console.log(`\n调用 ${calls} 次，失败 ${errs} 次`)
ok(errs === 0, '整条链路没有一次工具报错', String(errs))
ok(calls <= 10, '整条链路 ≤ 10 次调用', String(calls))

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join(' | ')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
