/**
 * probe-r6.mjs —— 「把一张真实宽表读清楚」这一层的破坏性实测。
 *
 * 只测读取：预算（maxCells / maxChars）、分页续读、公式模式、筛选隐藏行、
 * offset 边界、整列/含空列的读法、超宽单行、read_format、list_sheets compact、
 * 报错信息。
 *
 * 规则：只读 src/，不改；每条结论都要有回读佐证。
 * 运行：node bench/probe-r6.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { truncateToolResult, estimateTokens } from '../src/core/budget.js'

const store = new Map()
const LONG = '就业质量年度报告数据说明文字'.repeat(5) // 65 字，用来做「长文本」

const wps = makeWpsApp({
    workbooks: [
        { name: '就业宽表.xlsx', sheetNames: ['明细', '版式', '筛选表', '超宽单行', '超宽三行'], evaluate: true },
        { name: '学院甲-2026届毕业生就业质量年度报告（含研究生）.xlsx', sheetNames: ['全区汇总表（截至十二月）', '本科分专业明细表', '研究生分专业明细表'], evaluate: true },
        { name: '学院乙-2026届毕业生就业质量年度报告（含专升本）.xlsx', sheetNames: ['思政教育专业明细', '行政管理专业明细'], evaluate: true }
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

const cap = (s, n = 160) => {
    const t = typeof s === 'string' ? s : JSON.stringify(s)
    return t === undefined ? 'undefined' : (t.length > n ? `${t.slice(0, n)}…` : t)
}
const line = (label, v) => console.log(`  ${label}: ${cap(v)}`)

/* ============ 造数据 ============ */
const HEAD20 = ['序号', '姓名', '学院', '专业', '状态', '人数', '签约人数', '签约率', '升学率', '平均起薪',
    '最高起薪', '城市', '单位性质', '岗位', '备注', '甲', '乙', '丙', '丁', '戊']
{
    const rows = [HEAD20]
    for (let i = 1; i <= 289; i++) {
        rows.push([i, `姓名${i}`, '信息学院', `专业${i % 12}`, i % 3 ? '在' : '走',
            100 + i, 60 + (i % 40),
            `=IFERROR(G${i + 1}/F${i + 1},0)`, `=ROUND(H${i + 1}*0.3,3)`, `=ROUND(6000+A${i + 1}*13.7,2)`,
            9000 + i, '北京', '企业', '技术岗', '—',
            i, i + 1, i + 2, i + 3, i + 4])
    }
    api.write('明细!A1', rows)
}

/* 版式：合并标题 + 第 3 行表头 + 自定义数字格式 + 条件格式 + 列宽 */
{
    api.write('版式!A1', [['2026 届毕业生就业质量年度报告（数据截至 12 月）']])
    api.range('版式!A1:D1').ws.Range('A1:D1').Merge()
    api.write('版式!A2', [['（制表：就业指导中心）']])
    api.write('版式!A3', [['序号', '专业', '金额', '占比']])
    const rows = []
    for (let i = 1; i <= 17; i++) rows.push([i, `专业${i}`, 1234.5 + i, 0.42 + i / 1000])
    api.write('版式!A4', rows)
}

/* 筛选表：20 列 × 120 行，第 5 列「状态」做筛选 */
{
    const rows = [HEAD20]
    for (let i = 1; i <= 119; i++) {
        rows.push([i, `姓名${i}`, '信息学院', `专业${i % 8}`, i % 4 === 0 ? '走' : '在',
            100 + i, 60 + (i % 40), 0.6, 0.3, 7000, 9000, '北京', '企业', '技术岗', '—',
            i, i + 1, i + 2, i + 3, i + 4])
    }
    api.write('筛选表!A1', rows)
}

/* 超宽单行 / 三行：200 列 × 长文本 */
{
    const one = [new Array(200).fill(LONG)]
    api.write('超宽单行!A1', one)
    const three = []
    for (let k = 0; k < 3; k++) three.push(new Array(200).fill(`${LONG}${k}`))
    api.write('超宽三行!A1', three)
}

console.log('=== 0. 夹具确认 ===')
{
    const r = await run.__run('read_range', { address: '明细!A1:T1' })
    line('明细表头', r.values[0].slice(0, 5))
    line('明细已用区', api.usedBounds(api.range('明细!A1').ws))
    line('单行 200 列 1 行 JSON 长度', JSON.stringify(api.read('超宽单行!A1:GR1', { maxRows: 1 }).values).length)
    line('超宽三行 1 行 JSON 长度', JSON.stringify(api.read('超宽三行!A1:GR1', { maxRows: 1 }).values).length)
}

/* ================= 1. 20 列 × 290 行：预算三连 ================= */
console.log('\n=== 1. 整表读（address 只给表名）===')
const s1a = await run.__run('read_range', { address: '明细' })
line('无参数 rows/totalRows', `${s1a.rows}/${s1a.totalRows}`)
line('无参数 truncated/reason/why', `${s1a.truncated} / ${s1a.truncatedReason} / ${s1a.truncatedWhy}`)
line('无参数 nextOffset', s1a.nextOffset)
line('无参数首末行 A 列', `${s1a.values[0][0]} … ${s1a.values[s1a.rows - 1][0]}`)

const s1b = await run.__run('read_range', { address: '明细', maxCells: 4000 })
line('maxCells:4000 rows/total', `${s1b.rows}/${s1b.totalRows}`)
line('maxCells:4000 reason/nextOffset', `${s1b.truncatedReason} / ${s1b.nextOffset}`)
line('maxCells:4000 末行 A', s1b.values[s1b.rows - 1][0])

const s1c = await run.__run('read_range', { address: '明细', maxChars: 30000 })
line('maxChars:30000 rows/total', `${s1c.rows}/${s1c.totalRows}`)
line('maxChars:30000 reason/next', `${s1c.truncatedReason} / ${s1c.nextOffset}`)

const s1d = await run.__run('read_range', { address: '明细', maxRows: 400 })
line('maxRows:400（手工绕路） rows', `${s1d.rows}/${s1d.totalRows}`)
line('maxRows:400 reason/budget', `${s1d.truncatedReason} ${cap(s1d.budget, 120)}`)

/* 续读：严格按 nextOffset 走两页 */
console.log('\n=== 2. 续读是否无缝（严格按 nextOffset）===')
{
    const p1 = await run.__run('read_range', { address: '明细', maxRows: 400 })
    const p2 = await run.__run('read_range', { address: '明细', maxRows: 400, offset: p1.nextOffset })
    line('p1 末行 A / nextOffset', `${p1.values[p1.rows - 1][0]} / ${p1.nextOffset}`)
    line('p2 首行 A / rows', `${p2.values[0][0]} / ${p2.rows}`)
    line('p2 末行 A / hasMore', `${p2.values[p2.rows - 1][0]} / ${p2.hasMore}`)
    line('p2 首行整行', p2.values[0].slice(0, 5))

    /* 三种预算各自翻第二页，核对首行是否接上 */
    for (const [tag, args] of [
        ['maxCells:4000', { address: '明细', maxCells: 4000 }],
        ['maxChars:30000', { address: '明细', maxChars: 30000 }],
        ['formula:true', { address: '明细!A1:T290', formula: true }]
    ]) {
        const a = await run.__run('read_range', args)
        const b = await run.__run('read_range', { ...args, offset: a.nextOffset })
        line(`${tag} 页1末A/next → 页2首A`, `${a.values[a.rows - 1][0]} / ${a.nextOffset} → ${b.values[0] && b.values[0][0]}`)
    }

    /* maxChars:30000 的结果过传输层会不会被二次砍 */
    const big = await run.__run('read_range', { address: '明细', maxChars: 30000 })
    const bigTxt = truncateToolResult(big, { maxChars: 3000 })
    line('maxChars:30000 values JSON / _maxChars', `${JSON.stringify(big.values).length} / ${big._maxChars}`)
    line('maxChars:30000 传输后 length / 行数', `${bigTxt.length} / ${JSON.parse(bigTxt).values.length}`)

    /* 给到上限 40000 能不能一趟读完 290×20 */
    const once = await run.__run('read_range', { address: '明细!A1:T290', maxChars: 40000 })
    line('maxChars:40000 rows/total/truncated', `${once.rows}/${once.totalRows}/${once.truncated}`)
    line('maxChars:40000 _maxChars / values JSON', `${once._maxChars} / ${JSON.stringify(once.values).length}`)
    const onceTxt = truncateToolResult(once, { maxChars: 3000 })
    line('maxChars:40000 传输后行数', JSON.parse(onceTxt).values.length)
}

/* ================= 3. formula:true ================= */
console.log('\n=== 3. formula:true（公式更长）===')
{
    const f1 = await run.__run('read_range', { address: '明细!A1:T290', formula: true })
    line('formula rows/total', `${f1.rows}/${f1.totalRows}`)
    line('formula reason/budget', `${f1.truncatedReason} ${cap(f1.budget, 140)}`)
    line('formula H2 原文', f1.values[1][7])
    const size = JSON.stringify(f1.values).length
    line('formula values JSON 长度', size)
    line('_maxChars（不可枚举）', f1._maxChars)
    const t = truncateToolResult(f1, { maxChars: 3000 })
    const back = JSON.parse(t)
    line('传输裁剪后 length / values 行数', `${t.length} / ${back.values.length}`)
    line('传输裁剪后 valuesTruncated / detailOmitted', `${back.valuesTruncated} / ${back.detailOmitted}`)
    const v1 = await run.__run('read_range', { address: '明细!A1:T290' })
    line('值模式 rows / reason', `${v1.rows} / ${v1.truncatedReason}`)
    line('值模式 _maxChars', v1._maxChars)
}

/* ================= 4. maxCells 与 maxChars 冲突 ================= */
console.log('\n=== 4. maxCells vs maxChars ===')
{
    const both = await run.__run('read_range', { address: '明细!A1:T290', maxCells: 400, maxChars: 30000 })
    line('maxCells:400 + maxChars:30000 → rows', `${both.rows}/${both.totalRows}`)
    line('  reason/budget.maxCells?', `${both.truncatedReason} ${cap(both.budget, 120)}`)
    const both2 = await run.__run('read_range', { address: '明细!A1:T290', maxCells: 4000, maxChars: 3000 })
    line('maxCells:4000 + maxChars:3000 → rows', `${both2.rows}/${both2.totalRows}`)
    line('  reason/budget', `${both2.truncatedReason} ${cap(both2.budget, 120)}`)
    const tiny = await run.__run('read_range', { address: '明细!A1:T290', maxCells: 5 })
    line('maxCells:5 → rows/cols', `${tiny.rows}/${tiny.cols}`)
    line('  why/nextOffset/note', `${tiny.truncatedWhy} / ${tiny.nextOffset} / ${cap(tiny.truncatedNote, 100)}`)
    line('  实际返回格数', JSON.stringify(tiny.values).length + ' 字符, ' + tiny.rows * tiny.cols + ' 格')
    const m500 = await run.__run('read_range', { address: '明细!A1:T290', maxCells: 500 })
    line('maxCells:500 → rows/cols', `${m500.rows}/${m500.cols}`)
}

/* ================= 5. 筛选表 ================= */
console.log('\n=== 5. 带筛选：visibleOnly 默认 true ===')
{
    const f = await run.__run('set_filter', { address: '筛选表!A1:T120', field: 5, criteria: '在' })
    line('set_filter 回执', cap(f, 200))
    const hidden = api.range('筛选表!A1').ws._hiddenRows.size
    line('夹具：假对象隐藏行数', hidden)

    const v1 = await run.__run('read_range', { address: '筛选表' })
    line('默认 rows/totalRows', `${v1.rows}/${v1.totalRows}`)
    line('默认 hiddenRows / filter.on', `${v1.hiddenRows} / ${cap(v1.filter, 100)}`)
    line('默认 reason/nextOffset/hasMore', `${v1.truncatedReason} / ${v1.nextOffset} / ${v1.hasMore}`)
    line('默认首末 A 列', `${v1.values[0][0]} … ${v1.values[v1.rows - 1][0]}`)
    line('默认是否出现隐藏行（A 值应不含 4 的倍数）', v1.values.map((r) => r[0]).filter((x) => x % 4 === 0))

    const v2 = await run.__run('read_range', { address: '筛选表', offset: v1.nextOffset })
    line('第二页 rows / 首末 A', `${v2.rows} / ${v2.values[0] && v2.values[0][0]} … ${v2.values[v2.rows - 1] && v2.values[v2.rows - 1][0]}`)
    line('第二页 hiddenRows / reason', `${v2.hiddenRows} / ${v2.truncatedReason}`)
    const seen = [...v1.values.map((r) => r[0]), ...v2.values.map((r) => r[0])]
    line('两页合计行数 / 去重后', `${seen.length} / ${new Set(seen).size}`)
    line('是否有 4 的倍数（隐藏行漏出）', seen.filter((x) => x % 4 === 0))

    const all = await run.__run('read_range', { address: '筛选表', visibleOnly: false, maxRows: 200 })
    line('visibleOnly:false rows / hiddenRows', `${all.rows} / ${all.hiddenRows}`)
    line('visibleOnly:false hiddenNote', cap(all.hiddenNote, 120))

    /* 一路翻到 hasMore=false，核对「可见行一行不漏、一行不重」 */
    const got = []
    let off = 0
    let pages = 0
    while (pages < 20) {
        const p = await run.__run('read_range', { address: '筛选表', offset: off })
        got.push(...p.values.map((r) => r[0]))
        pages++
        if (!p.hasMore) break
        if (p.nextOffset === undefined || p.nextOffset <= off) { line('翻页卡住', `${off} → ${p.nextOffset}`); break }
        off = p.nextOffset
    }
    const expect = []
    for (let i = 1; i <= 119; i++) if (i % 4 !== 0) expect.push(i)
    line('筛选翻页 页数/总行数', `${pages} / ${got.length}`)
    line('应为可见行数', expect.length)
    line('漏掉的行', expect.filter((x) => !got.includes(x)))
    line('重复的行', got.filter((x, i) => got.indexOf(x) !== i))
    line('多出来的行（隐藏漏出）', got.filter((x) => x % 4 === 0))

    /* 筛选 + 字符预算同时压：仍要一行不漏、不重 */
    const got2 = []
    let off2 = 0
    let pages2 = 0
    while (pages2 < 40) {
        const p = await run.__run('read_range', { address: '筛选表', offset: off2, maxChars: 4000 })
        got2.push(...p.values.map((r) => r[0]))
        pages2++
        if (!p.hasMore) break
        if (p.nextOffset === undefined || p.nextOffset <= off2) break
        off2 = p.nextOffset
    }
    const nums2 = got2.filter((x) => typeof x === 'number')
    line('筛选+maxChars:4000 页数/行数/去重', `${pages2} / ${nums2.length} / ${new Set(nums2).size}`)
    line('筛选+maxChars:4000 漏/重/隐藏漏出', `${expect.filter((x) => !nums2.includes(x))} / ${nums2.filter((x, i) => nums2.indexOf(x) !== i)} / ${nums2.filter((x) => x % 4 === 0)}`)
    line('首末行', `${nums2[0]} … ${nums2[nums2.length - 1]}`)
}

/* ================= 6. offset 边界 ================= */
console.log('\n=== 6. offset 边界 ===')
{
    const eq = await run.__run('read_range', { address: '明细!A1:T290', offset: 290 })
    line('offset=290（正好等于总行数）', cap(eq, 220))
    const gt = await run.__run('read_range', { address: '明细', offset: 999 })
    line('offset=999（超总行数，整表地址）', cap(gt, 260))
    const neg = await run.__run('read_range', { address: '明细!A1:T290', offset: -5 })
    line('offset=-5 首行 A / rows / offset', `${neg.values[0] && neg.values[0][0]} / ${neg.rows} / ${neg.offset}`)
    const str = await run.__run('read_range', { address: '明细!A1:T290', offset: '150' })
    line('offset="150"（字符串）首行 A / rows / offset', `${str.values[0] && str.values[0][0]} / ${str.rows} / ${str.offset}`)
}

/* ================= 7. 整列 / 空列 ================= */
console.log('\n=== 7. A:A 与 A1:AZ1000 ===')
{
    const col = await run.__run('read_range', { address: '明细!A:A' })
    line('A:A rows/totalRows/clippedTo', `${col.rows}/${col.totalRows} / ${col.clippedTo}`)
    line('A:A reason/nextOffset', `${col.truncatedReason} / ${col.nextOffset}`)
    const az = await run.__run('read_range', { address: '明细!A1:AZ1000' })
    line('A1:AZ1000 rows/cols/totalRows', `${az.rows}/${az.cols}/${az.totalRows}`)
    line('A1:AZ1000 reason/budget', `${az.truncatedReason} ${cap(az.budget, 140)}`)
    line('A1:AZ1000 首行第 21~26 格', az.values[0].slice(20, 26))
    const t = await run.__run('read_range', { address: '明细!A1:T1000' })
    line('A1:T1000（同起点、只到 T）rows/cols', `${t.rows}/${t.cols}`)
    line('A1:T1000 reason/budget', `${t.truncatedReason} ${cap(t.budget, 140)}`)
    const az2 = await run.__run('read_range', { address: '明细!A1:AZ1000', offset: az.nextOffset })
    line('AZ 第二页首行 A / rows', `${az2.values[0] && az2.values[0][0]} / ${az2.rows}`)

    /* 地址写得比数据区大：totalRows 跟地址走还是跟数据走？翻过数据末尾会读到什么 */
    const big = await run.__run('read_range', { address: '明细!A1:T3000' })
    line('A1:T3000 rows/totalRows/next', `${big.rows}/${big.totalRows}/${big.nextOffset}`)
    const past = await run.__run('read_range', { address: '明细!A1:T3000', offset: 295 })
    line('A1:T3000 offset:295 → rows/values', `${past.rows} / ${cap(past.values, 80)}`)
    line('A1:T3000 offset:295 → empty/blankTrailing/hasMore', `${past.empty} / ${cap(past.blankTrailing, 60)} / ${past.hasMore}`)
    const past2 = await run.__run('read_range', { address: '明细!A1:AZ1000', offset: 300 })
    line('A1:AZ1000 offset:300 → rows/empty/hasMore/next', `${past2.rows} / ${past2.empty} / ${past2.hasMore} / ${past2.nextOffset}`)
}

/* ================= 8. 超宽单行 ================= */
console.log('\n=== 8. 单行超预算（200 列长文本）===')
{
    const one = await run.__run('read_range', { address: '超宽单行!A1:GR1' })
    line('单行 rows/cols/reason', `${one.rows}/${one.cols}/${one.truncatedReason}`)
    line('单行 budget / truncated', `${cap(one.budget, 120)} / ${one.truncated}`)
    line('单行 首格/末格长度', `${String(one.values[0][0]).length} / ${String(one.values[0][one.cols - 1]).length}`)
    line('单行 _maxChars', one._maxChars)
    const tt = truncateToolResult(one, { maxChars: 3000 })
    line('单行传输裁剪后 length / values 行', `${tt.length} / ${JSON.parse(tt).values.length}`)
    const three = await run.__run('read_range', { address: '超宽三行!A1:GR3' })
    line('三行 rows/reason/droppedRows', `${three.rows} / ${three.truncatedReason} / ${three.budget && three.budget.droppedRows}`)
    line('三行 nextOffset/hasMore', `${three.nextOffset} / ${three.hasMore}`)
}

/* ================= 9. read_format ================= */
console.log('\n=== 9. read_format ===')
{
    await run.__run('format_range', { address: '版式!C4:C20', format: { numberFormat: '#,##0.00' } })
    await run.__run('format_range', { address: '版式!D4:D20', format: { numberFormat: '0.0%' } })
    await run.__run('format_range', {
        address: '版式!C4:C20',
        format: { conditional: { type: 'greater', value: 2000, bgColor: '#FFC7CE' } }
    })
    await run.__run('format_range', { address: '版式!A1:A20', format: { columnWidth: 24 } })

    const f = await run.__run('read_format', { address: '版式!A1:D20' })
    line('merges/mergeCount/mergeSource', `${cap(f.merges, 80)} / ${f.mergeCount} / ${f.mergeSource}`)
    line('numberFormats 条数', (f.numberFormats || []).length)
    line('numberFormats 非 General 的', (f.numberFormats || []).filter((x) => x.custom))
    line('columnWidths', cap(f.columnWidths, 80))
    line('unavailable', cap(f.unavailable, 160))
    line('conditionalFormats', cap(f.conditionalFormats, 160))

    const f2 = await run.__run('read_format', { address: '版式!C4:D20' })
    line('请求 C4:D20 → numberFormats', cap((f2.numberFormats || []).filter((x) => x.custom), 200))
    line('请求 C4:D20 → conditionalFormats', cap(f2.conditionalFormats, 200))
    const f3 = await run.__run('read_format', { address: '版式!C4:C20' })
    line('请求 C4:C20 → conditionalFormats', cap(f3.conditionalFormats, 200))

    const out1 = await run.__run('read_format', { address: '版式!B2:C3' })
    line('B2:C3（合并区 A1:D1 在范围外）merges/源', `${cap(out1.merges, 60)} / ${out1.mergeSource}`)
    const out2 = await run.__run('read_format', { address: '版式!B1:C1' })
    line('B1:C1（合并区的一部分）merges/源', `${cap(out2.merges, 60)} / ${out2.mergeSource}`)
    line('B1:C1 rows/cols', `${out2.rows}/${out2.cols}`)
}

/* ================= 10. list_sheets compact ================= */
console.log('\n=== 10. list_sheets compact 体积 ===')
{
    const c = await run.__run('list_sheets', { compact: true })
    const txt = JSON.stringify(c)
    line('compact 字符数 / tokens', `${txt.length} / ${estimateTokens(txt)}`)
    line('compact count/sheets', `${c.count} / ${cap(c.sheets, 120)}`)
    line('compact books 条数 / 名称', `${(c.books || []).length} / ${cap((c.books || []).map((b) => b.name), 160)}`)
    line('compact 含 allSheets?', c.allSheets === undefined ? '否' : '是')
    const withStar = await run.__run('list_sheets', { compact: true, book: '*' })
    line('book:"*" compact count', withStar.count)
    line('book:"*" compact books 数', (withStar.books || []).length)
    const full = await run.__run('list_sheets', {})
    const fullTxt = JSON.stringify(full)
    line('非 compact 字符数 / tokens', `${fullTxt.length} / ${estimateTokens(fullTxt)}`)
    const fullTrunc = truncateToolResult(full, { maxChars: 3000 })
    line('非 compact 经 3000 字符裁剪后 tokens', estimateTokens(fullTrunc))
    line('裁剪后 sheets 数 / 是否含 books', `${JSON.parse(fullTrunc).sheets ? JSON.parse(fullTrunc).sheets.length : '无'} / ${JSON.parse(fullTrunc).books ? '是' : '否'}`)
}

/* ================= 11. 报错信息 ================= */
console.log('\n=== 11. 不存在表 / 越界地址 ===')
{
    let e1 = ''
    try { await run.__run('read_range', { address: '不存在的表!A1' }) } catch (e) { e1 = String(e.message || e) }
    line('不存在表 报错', e1)
    let e2 = ''
    try { await run.__run('read_range', { address: '明细!A1048577' }) } catch (e) { e2 = String(e.message || e) }
    line('A1048577 报错', e2 || '（没报错）')
    const e3 = await run.__run('read_range', { address: '明细!ZZ99999' }).catch((e) => ({ err: String(e.message || e) }))
    line('ZZ99999 rows/cols/empty', `${e3.rows}/${e3.cols}/${e3.empty} ${cap(e3.err, 120)}`)
    let e4 = ''
    try { await run.__run('read_range', { address: '[学院甲-2026届毕业生就业质量年度报告（含研究生）.xlsx]不存在的表!A1' }) } catch (e) { e4 = String(e.message || e) }
    line('跨簿不存在表 报错', e4 || '（没报错）')
}

/* ================= 12. 细节回执（字段面） ================= */
console.log('\n=== 12. 关键回执字段 ===')
{
    const a = await run.__run('read_range', { address: '明细' })
    line('整表无参数 keys', Object.keys(a).join(','))
    line('整表无参数 note/note2', `${cap(a.truncatedNote, 120)} / ${cap(a.hint, 100)}`)

    const mc = await run.__run('read_range', { address: '明细!A1:T290', maxCells: 400 })
    line('maxCells:400 keys', Object.keys(mc).join(','))
    line('maxCells:400 truncated/why/note', `${mc.truncated} / ${mc.truncatedWhy} / ${cap(mc.truncatedNote, 130)}`)

    const col = await run.__run('read_range', { address: '明细!A:A' })
    line('A:A keys', Object.keys(col).join(','))
    line('A:A truncated/why/hasMore/note', `${col.truncated} / ${col.truncatedWhy} / ${col.hasMore} / ${cap(col.truncatedNote, 130)}`)
    const col2 = await run.__run('read_range', { address: '明细!A:A', offset: col.nextOffset })
    line('A:A 第二页 rows/empty/emptyNote', `${col2.rows} / ${col2.empty} / ${cap(col2.emptyNote, 90)}`)
    line('A:A 第二页 keys', Object.keys(col2).join(','))
    line('A:A 第二页 全文', cap(col2, 300))

    const one = await run.__run('read_range', { address: '超宽单行!A1:GR1' })
    line('单行 keys', Object.keys(one).join(','))
    line('单行 hasMore/nextOffset', `${one.hasMore} / ${one.nextOffset}`)

    const neg = await run.__run('read_range', { address: '明细!A1:T290', offset: -5 })
    line('offset=-5 回执 offset 字段 / note', `${neg.offset} / ${cap(neg.truncatedNote, 110)}`)
    const str = await run.__run('read_range', { address: '明细!A1:T290', offset: '150' })
    line('offset="150" 回执 offset 字段 / note', `${str.offset} / ${cap(str.truncatedNote, 110)}`)

    const fmtAll = await run.__run('read_format', { address: '版式' })
    line('read_format 整表 numberFormats custom 数', (fmtAll.numberFormats || []).filter((x) => x.custom).length)
    line('read_format 整表 rows/cols/merges', `${fmtAll.rows}/${fmtAll.cols} / ${cap(fmtAll.merges, 60)}`)
}

console.log('\n=== 结束 ===')
