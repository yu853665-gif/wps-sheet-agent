/**
 * deep-read-r7.mjs —— 第七轮：表头与结构的四个工具口径。
 *
 * 只问一件事：**表头不在第 1 行时，audit / analyze / profile 是否说同一种话，
 * 取错时有没有喊出来。**
 *
 * 运行：node bench/deep-read-r7.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
}
const errOf = async (p) => {
    try { await p; return '' }
    catch (e) { return `${e.code || ''}|${e.message || e}` }
}

const store = new Map()
const wps = makeWpsApp({
    workbooks: [{ name: '总表.xlsx', sheetNames: ['报表', '双标题', '重名', '空格表头', '数字表头', '无表头', '合并表头'], evaluate: true }]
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

console.log('\n[0] 夹具：标题 + 空行 + 第 3 行表头')
{
    api.write('报表!A1:E1', [['XX学院2026届毕业生就业情况统计表']])
    api.range('报表!A1').ws.Range('A1:E1').Merge()
    api.write('报表!A3', [['序号', '姓名', '学院', '去向', '人数']])
    const rows = [[1, '张三', '行管', '签约', 3], [2, '李四', '环工', '升学', 5], [3, '王五', '行管', '签约', 4], [4, '赵六', '思政', '待定', 2]]
    api.write('报表!A4', rows)

    api.write('双标题!A1:E1', [['2026 届就业质量分析']])
    api.range('双标题!A1').ws.Range('A1:E1').Merge()
    api.write('双标题!A2', [['副标题：截至 9 月']])
    api.write('双标题!A3', [['序号', '姓名', '学院', '去向', '人数']])
    api.write('双标题!A4', rows.map((r, i) => [i + 1, r[1], r[2], r[3], r[4]]))

    api.write('重名!A1', [['序号', '姓名', '人数', '人数']])
    api.write('重名!A2', [[1, '张三', 3, 30], [2, '李四', 5, 50]])

    api.write('空格表头!A1', [['序号', '姓名', ' 学院 ', '去向', '人数\n(人)']])
    api.write('空格表头!A2', [[1, '张三', '行管', '签约', 3], [2, '李四', '环工', '升学', 5]])

    api.write('数字表头!A1', [[2024, 2025, 2026, '合计'], [10, 20, 30, 60], [5, 5, 5, 15]])

    api.write('无表头!A1', [[1, '张三', '签约', 3], [2, '李四', '签约', 4], [3, '王五', '升学', 5]])

    api.write('合并表头!A1', [['序号', '姓名', '学院', '去向', '人数', null]])
    api.range('合并表头!A1').ws.Range('E1:F1').Merge()
    api.write('合并表头!A2', [[1, '张三', '行管', '签约', 3, null]])
    ok(true, '夹具写入')
}

console.log('\n[1] header:3 在区域从 A1 / A3 开始时都指第 3 行')
{
    const a1 = await run.__run('audit_range', { address: '报表!A1:E7', header: 3 })
    ok(a1.headerRow === 3 && a1.headerMode === 'absolute', 'A1:E7 + header:3 → 第 3 行', JSON.stringify({ r: a1.headerRow, m: a1.headerMode }))
    const a3 = await run.__run('audit_range', { address: '报表!A3:E7', header: 3 })
    ok(a3.headerRow === 3 && a3.headerRel === 1, 'A3:E7 + header:3 → 仍是第 3 行（rel 1）', JSON.stringify({ r: a3.headerRow, rel: a3.headerRel }))
    ok((a1.header || []).join(',') === '序号,姓名,学院,去向,人数', '列名取到真表头', JSON.stringify(a1.header))
    ok(a1.headerOk === true && !a1.headerWarning, '表头正常时不报警', String(a1.headerWarning))
}

console.log('\n[2] merge+N：取错行要指名道姓')
{
    const m3 = await run.__run('audit_range', { address: '双标题!A1:E6', header: 'merge+3' })
    ok(m3.headerRow === 3 && (m3.header || [])[0] === '序号', 'merge+3 命中两个标题行之后的表头', JSON.stringify({ r: m3.headerRow }))

    const m2 = await run.__run('audit_range', { address: '双标题!A1:E6', header: 'merge+2' })
    ok(m2.headerRow === 2 && /标题行/.test(m2.headerWarning || ''), 'merge+2 停在副标题时提示「更像标题行」', String(m2.headerWarning))
    ok(m2.headerOk === false, 'headerOk:false（clean 只代表数据格）', JSON.stringify({ ok: m2.headerOk }))
}

console.log('\n[3] 表头重名：按列名必须报歧义')
{
    const req = await errOf(run.__run('audit_range', { address: '重名!A1:D3', required: '人数' }))
    ok(/^EAMBIG/.test(req) && /出现了 2 次/.test(req), 'audit required 重名 → EAMBIG', req.slice(0, 100))

    const gb = await errOf(run.__run('analyze_sheet', { sheets: ['重名'], groupBy: '人数', address: 'A1:D3', out: 'F1' }))
    ok(/^EAMBIG/.test(gb), 'analyze groupBy 重名 → EAMBIG（不是 ENODATA）', gb.slice(0, 120))
    ok(!/没有一张表成功/.test(gb), '不把参数错误说成「没有数据」', gb.slice(0, 120))

    const byLetter = await run.__run('analyze_sheet', { sheets: ['重名'], groupBy: 'C', address: 'A1:D3', out: 'F1' })
    ok(byLetter.ok === true, '改用列字母 C 就能算（有路可走）', JSON.stringify({ g: byLetter.totalGroups }))
}

console.log('\n[3b] profile 也必须喊表头取错')
{
    const p2 = await run.__run('profile_range', { address: '报表!A1:E7', header: 2 })
    ok(p2.headerRow === 2 && /空/.test(p2.headerWarning || '') && p2.headerOk === false,
        'header 指到空行 → headerWarning + headerOk:false', JSON.stringify({ r: p2.headerRow, w: p2.headerWarning }))
    const p1 = await run.__run('profile_range', { address: '报表!A1:E7', header: 1 })
    ok(/标题行/.test(p1.headerWarning || ''), 'header 指到大标题 → 提示更像标题行', String(p1.headerWarning))
    ok((p1.columns || []).every((c) => 'name' in c), '每列恒定有 name 键（无表头时为 null）', JSON.stringify((p1.columns || [])[0]))
}

console.log('\n[4] 表头里的空格/换行不该影响匹配')
{
    const g = await run.__run('analyze_sheet', { sheets: ['空格表头'], groupBy: '人数(人)', address: 'A1:E3', header: 1, out: 'G1' })
    ok(g.ok === true, '「人数(人)」能匹配表头「人数\\n(人)」', JSON.stringify({ ok: g.ok, groups: g.totalGroups }))

    const g2 = await run.__run('analyze_sheet', { sheets: ['空格表头'], groupBy: '学院', address: 'A1:E3', header: 1, out: 'G5' })
    ok(g2.ok === true, '「学院」能匹配表头「 学院 」', JSON.stringify({ groups: g2.totalGroups }))
}

console.log('\n[4b] 多表体检：每张表的表头判定都要给')
{
    const many = await run.__run('audit_range', { addresses: ['报表!A1:E7', '双标题!A1:E7'], header: 3 })
    ok((many.bySheet || []).length === 2 && many.bySheet.every((x) => x.headerRow === 3), 'bySheet 带 headerRow', JSON.stringify(many.bySheet))
    ok(many.bySheet.every((x) => x.headerOk === true && x.headerMode === 'absolute'), 'bySheet 带 headerOk/headerMode', JSON.stringify(many.bySheet))
}

console.log('\n[5] 表头是数字：警告要有，列名照给')
{
    const a = await run.__run('audit_range', { address: '数字表头!A1:D3', header: 1 })
    ok(/数字/.test(a.headerWarning || ''), '数字表头 → headerWarning', String(a.headerWarning))
    ok((a.header || [])[0] === '2024', '列名仍按原值给出（便于核对）', JSON.stringify(a.header))
}

console.log('\n[6] 无表头：三个工具都不能把首行当表头')
{
    const a = await run.__run('audit_range', { address: '无表头!A1:D4', header: false })
    ok(a.headerRow === null && a.header === null, 'audit header:false → 无表头', JSON.stringify({ r: a.headerRow }))
    const p = await run.__run('profile_range', { address: '无表头!A1:D4', header: false })
    ok(!(p.columns || []).some((c) => c.name), 'profile header:false → 不给列名（不硬编首行）', JSON.stringify((p.columns || [])[0]))
}

console.log('\n[7] analyze 跨表：每张表的表头行单独给')
{
    api.write('合并表头!A3', [['序号', '姓名', '学院', '去向', '人数', null]])
    const g = await run.__run('analyze_sheet', { sheets: ['报表', '双标题'], groupBy: '去向', address: 'A1:E7', header: 3, out: 'J1' })
    const rows = g.results || []
    ok(rows.length === 2 && rows.every((r) => r.headerRow === 3), '每张表都带 headerRow', JSON.stringify(rows.map((r) => r.headerRow)))
    ok(rows.every((r) => r.headerMode === 'absolute'), '每张表都带 headerMode', JSON.stringify(rows.map((r) => r.headerMode)))
}

console.log('\n[7b] 堆叠模式不能吞掉表头告警')
{
    const g = await run.__run('analyze_sheet', {
        sheets: ['数字表头'], groupBy: 'A', address: 'A1:D3', header: 1, out: '汇总!A1'
    })
    ok((g.results || []).some((r) => r.headerWarning), 'out 带 ! 的堆叠模式也有 headerWarning', JSON.stringify(g.results))
}

console.log('\n[8] 表头取错行时，不要报成「没有数据」')
{
    const bad = await errOf(run.__run('analyze_sheet', { sheets: ['报表'], groupBy: '去向', address: 'A1:E7', header: 1, out: 'L1' }))
    ok(/^EARGS/.test(bad) && /找不到列/.test(bad), 'header 指到标题行 → EARGS + 找不到列', bad.slice(0, 120))
    ok(!/没有一张表成功/.test(bad), '不伪装成 ENODATA', bad.slice(0, 100))
}

console.log('\n[9] 文字结论核对：可跳过表头行')
{
    api.write('数字表头!A5', [['合计 75']])
    const withHeader = await run.__run('verify_text_claims', {
        address: '数字表头!A5',
        checks: [{ label: '合计', range: '数字表头!A1:C3', stat: 'sum' }]
    })
    const skip = await run.__run('verify_text_claims', {
        address: '数字表头!A5',
        checks: [{ label: '合计', range: '数字表头!A1:C3', stat: 'sum', header: true }]
    })
    ok(withHeader.ok === false && skip.ok === true, 'header:true 跳过表头后 sum 才对（75 ≠ 6130）', JSON.stringify({ a: withHeader.ok, b: skip.ok }))
    /* 文本表头：range 首行是「人数」，后面才是数字 */
    api.write('报表!G1', [['人数合计 14']])
    const textHead = await run.__run('verify_text_claims', {
        address: '报表!G1',
        checks: [{ label: '合计', range: '报表!E3:E6', stat: 'sum' }]
    })
    ok((textHead.headerHints || []).length === 1 && /表头/.test(textHead.headerHints[0].hint),
        '不传 header 时提示「可能把表头算进来了」', JSON.stringify(textHead.headerHints))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join('；')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
