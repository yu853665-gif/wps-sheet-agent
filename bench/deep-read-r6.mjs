/**
 * deep-read-r6.mjs —— 第六轮：读取手感（预算、分页、筛选、越界、版式）。
 *
 * 这一轮只问一件事：**把一张 20 列 × 290 行的表读清楚，要不要靠猜。**
 * 覆盖：默认预算、maxCells/maxChars、formula 模式、offset 各种写法、
 * 尾部空白裁剪、越界地址、版式读不到时的说明、profile 列名。
 *
 * 运行：node bench/deep-read-r6.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { truncateToolResult, estimateTokens } from '../src/core/budget.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
}

const store = new Map()
const wps = makeWpsApp({
    workbooks: [{
        name: '就业宽表.xlsx',
        sheetNames: ['明细', '版式', '筛选表', '超宽单行', '窄表'],
        evaluate: true
    }, {
        name: '学院甲-2026届毕业生就业质量年度报告（含研究生）.xlsx',
        sheetNames: ['全区汇总表（截至十二月）', '本科分专业明细表'],
        evaluate: true
    }, {
        name: '学院乙-2026届毕业生就业质量年度报告（含专升本）.xlsx',
        sheetNames: ['汇总'],
        evaluate: true
    }]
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

console.log('\n[0] 夹具：20 列 × 290 行')
{
    const head = ['序号', '姓名', '学院', '专业', '状态', '人数', '基数', '比例', 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L']
    const rows = [head]
    for (let i = 1; i <= 290; i++) {
        rows.push([i, `姓名${i}`, i % 2 ? '信息学院' : '管理学院', `专业${i % 10}`, i % 4 ? '在' : '走',
            (i % 5) + 1, i * 2, (i % 5) / 7, i, i + 1, i + 2, i + 3, i + 4, i + 5, i + 6, i + 7, i + 8, i + 9, i + 10, i + 11])
    }
    api.write('明细!A1', rows)
    ok(api.read('明细!A1:T1').values[0].length === 20, '20 列表头写入')
}

console.log('\n[1] 默认按预算返回，并能续读')
{
    /* 只给表名（整表读）也要按预算装满，不能再退回 40 行 */
    const autoRead = await run.__run('read_range', { address: '明细' })
    ok(autoRead.rows > 100, '整表读默认按预算装满（不再只给 40 行）', JSON.stringify({ rows: autoRead.rows }))
    const p1 = await run.__run('read_range', { address: '明细!A1:T291' })
    ok(p1.rows > 100 && p1.rows < 291, '默认一次返回上百行（不再卡 200 行）', JSON.stringify({ rows: p1.rows }))
    ok(p1.truncatedReason === 'budget' && p1.budget && p1.budget.maxChars === 12000, '说明是预算截断并给出数值', JSON.stringify(p1.budget))
    const p2 = await run.__run('read_range', { address: '明细!A1:T291', offset: p1.nextOffset })
    ok(p2.values[0][0] === p1.nextOffset, '第二页从断点开始，不重不漏', JSON.stringify({ first: p2.values[0][0], next: p1.nextOffset }))
}

console.log('\n[2] 显式预算不再被默认行数挡住')
{
    const big = await run.__run('read_range', { address: '明细!A1:T291', maxChars: 30000 })
    ok(big.rows > 200, 'maxChars:30000 能读到 200 行以上', String(big.rows))
    ok(big.rows === big.totalRows || big.truncatedReason === 'budget', '要么读完、要么说清为什么没读完', JSON.stringify({ r: big.rows, t: big.totalRows }))

    const cell = await run.__run('read_range', { address: '明细!A1:T291', maxCells: 5 })
    ok(cell.rows === 1 && cell.truncatedWhy === 'maxCells', 'maxCells:5 → 1 行，原因写 maxCells', JSON.stringify({ r: cell.rows, w: cell.truncatedWhy }))
}

console.log('\n[3] formula 模式同样受预算约束，且不被传输层二次砍')
{
    api.write('明细!H2', [[`=IFERROR(G2/F2,0)`]])
    const f = await run.__run('read_range', { address: '明细!A1:T291', formula: true })
    ok(f.truncatedReason === 'budget' && f.rows > 0, 'formula 模式回 truncatedReason', JSON.stringify({ r: f.rows, why: f.truncatedReason }))
    const text = truncateToolResult(f, { maxChars: 3000 })
    const back = JSON.parse(text)
    ok(back.values.length === f.rows && !back.valuesTruncated, '传输裁剪后行数与工具一致', JSON.stringify({ n: back.values.length, r: f.rows }))
}

console.log('\n[4] offset 的三种坏写法')
{
    const s = await run.__run('read_range', { address: '明细!A1:T291', offset: '10' })
    ok(s.values[0][0] === 10 && s.offset === 10, 'offset:"10" 真的跳过 10 行（不静默回第一页）', JSON.stringify({ first: s.values[0][0] }))

    const neg = await run.__run('read_range', { address: '明细!A1:T291', offset: -5 })
    ok(neg.values[0][0] === '序号', 'offset 为负数按 0 处理', String(neg.values[0][0]))

    const beyond = await run.__run('read_range', { address: '明细!A1:T291', offset: 999 })
    ok(beyond.rows === 0 && beyond.offsetBeyond === true, 'offset 越界给可判定标记', JSON.stringify(beyond).slice(0, 120))
}

console.log('\n[5] 尾部空白不该吃预算、也不该造成无限翻页')
{
    api.write('窄表!A1', Array.from({ length: 10 }, (_, i) => [i + 1, 'x']))
    const r = await run.__run('read_range', { address: '窄表!A1:C100' })
    ok(r.rows === 10 && r.hasMore === false, '10 行有字 + 90 行空白 → 只回 10 行且没有下一页', JSON.stringify({ rows: r.rows, more: r.hasMore }))
    ok(/90 行/.test(r.blankTrailing || ''), '说明省略了多少空白', String(r.blankTrailing))

    const wide = await run.__run('read_range', { address: '明细!A1:AZ1000' })
    ok(wide.cols === 20, 'A1:AZ1000 的尾部空列被裁到 20 列', String(wide.cols))
    ok(wide.rows > 80, '列裁掉后预算能装下更多行', String(wide.rows))
}

console.log('\n[5b] 请求区域超出数据区时，翻页以数据区为界')
{
    const big = await run.__run('read_range', { address: '明细!A1:T3000' })
    ok(big.dataRows === 291 && /明细!T291/.test(big.dataEndsAt || ''), '回执给出真实数据区', JSON.stringify({ d: big.dataRows, e: big.dataEndsAt }))
    const past = await run.__run('read_range', { address: '明细!A1:T3000', offset: 295 })
    ok(past.rows === 0 && past.offsetBeyond === true && !past.empty, '翻过数据区 → offsetBeyond（不是 empty/空表）', JSON.stringify({ r: past.rows, e: past.empty, n: past.offsetBeyondNote }))
    const col = await run.__run('read_range', { address: '明细!A:A' })
    ok(col.totalRows === 291 && col.hasMore === false, '整列收缩后 totalRows 跟数据区（不是 1048576）', JSON.stringify({ t: col.totalRows }))
}

console.log('\n[6] 越界地址必须报错')
{
    const codes = []
    for (const addr of ['明细!A1048577', '明细!XFE1', '明细!A1:A1048577']) {
        try { await run.__run('read_range', { address: addr }); codes.push('NO_ERROR') }
        catch (e) { codes.push(String(e.code || 'ERR')) }
    }
    ok(codes.every((c) => c === 'ERANGE'), '三种越界都报 ERANGE', JSON.stringify(codes))
}

console.log('\n[7] 版式：读不到的要说明')
{
    api.write('版式!A1:D3', [['标题', null, null, null], ['序号', '金额', '比例', '备注'], [1, 1234.5, 0.25, 'x']])
    api.range('版式!A1:D1').ws.Range('A1:D1').Merge()
    api.write('版式!B2', [[0]]) // 不改变格式，保证表存在
    api.range('版式!B2').ws.Range('B2').NumberFormat = '#,##0.00'
    api.range('版式!C2').ws.Range('C2').NumberFormat = '0.0%'
    /* 表头在第 2 行、数据在第 3 行以后：格式设在数据行，采样必须走到那里 */
    api.write('版式!A4:D20', Array.from({ length: 17 }, (_, i) => [i, 1000 + i, 0.1, 'x']))
    api.range('版式!B4:B20').ws.Range('B4:B20').NumberFormat = '¥#,##0.00'

    const fmt = await run.__run('read_format', { address: '版式!A1:D3' })
    ok((fmt.merges || []).includes('A1:D1'), '读到合并区', JSON.stringify(fmt.merges))
    ok((fmt.numberFormats || []).some((x) => x.format === '#,##0.00'), '读到自定义数字格式', JSON.stringify(fmt.numberFormats))
    const deep = await run.__run('read_format', { address: '版式!A1:D20' })
    ok((deep.numberFormats || []).some((x) => x.format === '¥#,##0.00'), '格式设在第 4 行也能读到（不只抽前两行）', JSON.stringify((deep.numberFormats || []).filter((x) => x.custom)))
    ok(Array.isArray(fmt.unavailable) && fmt.unavailable.length > 0 && /columnWidths/.test(fmt.unavailable.join('')),
        '读不到的项明确列出（不是静默空数组）', JSON.stringify(fmt.unavailable))
}

console.log('\n[8] profile 带列名')
{
    const pr = await run.__run('profile_range', { address: '明细!A1:T21', header: 1 })
    ok((pr.columns || []).every((c) => 'name' in c), '每列都有 name 字段', JSON.stringify((pr.columns || [])[0]))
    ok((pr.columns || [])[0].name === '序号' && (pr.columns || [])[2].name === '学院', '列名取的是真表头', JSON.stringify((pr.columns || []).slice(0, 3).map((c) => c.name)))
}

console.log('\n[9] compact 清单体积')
{
    const c = await run.__run('list_sheets', { compact: true })
    ok(c.books.length === 3 && c.books.some((b) => /学院甲/.test(b.name)), 'compact 带出 3 本簿的名字', JSON.stringify(c.books.map((b) => b.name)))
    const tokens = estimateTokens(JSON.stringify(c))
    ok(tokens < 300, '三本簿的 compact 清单 < 300 token', String(tokens))
    ok(c.sheets.length === 5, '当前簿 5 张表齐全', String(c.sheets.length))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join('；')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
