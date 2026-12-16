/**
 * deep-read.mjs —— 「看得见」这一层的验收：表名、读取预算、表头、公式血缘、
 * 公式体检、版式、文字结论核对、外链预检。
 *
 * 这些能力共同回答同一个问题：**不靠猜，能不能把一张复杂表看清。**
 * 场景取自一张真实报表：1 张依赖源 + 21 张同构源表 + 20 列宽表 +
 * 首行合并标题（表头在第 3 行）+ 底部 52 行手写结论。
 *
 * 运行：node bench/deep-read.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { truncateToolResult } from '../src/core/budget.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 240)}`}`) }
}

const srcNames = Array.from({ length: 23 }, (_, i) => `专业${String(i + 1).padStart(2, '0')}`)
const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '工作簿1.xlsx', sheetNames: ['汇总', '各专业分析', ...srcNames], evaluate: true },
        { name: '工作簿2.xlsx', sheetNames: ['参数'], evaluate: true }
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

console.log('\n[0] 造一张「复杂表」')
{
    /* 汇总：第 1 行合并大标题，第 2 行表头，第 3 行起 21 个专业 */
    api.write('汇总!A1:D1', [['2026 届毕业生就业情况汇总']])
    api.range('汇总!A1:D1').ws.Range('A1:D1').Merge()
    api.write('汇总!A2', [['序号', '专业', '人数', '签约率']])
    for (let i = 1; i <= 21; i++) api.write(`汇总!A${2 + i}`, [[i, `专业${i}`, 100 + i, 0.5 + i / 1000]])

    /* 各专业分析：标题 + 副标题 + 第 3 行表头 + 逐行硬对齐 + N 列常量阈值 */
    api.write('各专业分析!A1:N2', [['各专业就业分析'], ['（数据截至 12 月）']])
    api.write('各专业分析!A3', [['序号', '专业', '人数', '签约率', '升学率', '甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '类型']])
    for (let i = 0; i < 21; i++) {
        api.write(`各专业分析!A${4 + i}`, [[
            `=汇总!A${3 + i}`, `=汇总!B${3 + i}`, `=汇总!C${3 + i}`, `=汇总!D${3 + i}`,
            0.42 + i / 1000, 1, 2, 3, 4, 5, 6, i % 2 ? 0.2 : 2, 8,
            `=IF(AND(D${4 + i}>=0.5343,G${4 + i}>=0.3516),"双高",IF(OR(D${4 + i}>=0.6,G${4 + i}>=0.9),"高","低"))`
        ]])
    }
    /* 结论区 52 行都要有字：只有两行时，尾部空白裁剪会把其余行收掉，测不到「52 行」 */
    const notes = []
    for (let i = 0; i < 52; i++) {
        if (i === 0) notes.push(['升学率 41.9%–51.9%'])
        else if (i === 1) notes.push(['签约率 54.1%–66.3%'])
        else notes.push([`第 ${i + 1} 条结论：就业质量稳中有升`])
    }
    api.write('各专业分析!A75', notes)
    /* 每张专业表 120 行，21 张 */
    for (const sh of srcNames) {
        const rows = [['序号', '姓名', '状态', '人数', '去向']]
        for (let i = 1; i <= 120; i++) rows.push([i, `人${sh}-${i}`, i % 3 ? '在' : '走', (i % 5) + 1, ['机关', '企业', '升学', '待定'][i % 4]])
        api.write(`${sh}!A1`, rows)
    }
    api.write('[工作簿2.xlsx]参数!A1', [['阈值'], [0.5]])
    ok(api.read('各专业分析!N4', { formula: true }).values[0][0].startsWith('=IF'), '夹具：N4 是 IF 公式')
}

console.log('\n[1] 表名必须可全量拿到')
{
    const rich = await run.__run('list_sheets', {})
    ok(Array.isArray(rich.sheets) && rich.sheets.length === 25, 'list_sheets 的 sheets 有全部 25 张表', JSON.stringify({ n: rich.sheets && rich.sheets.length }))
    ok(!(rich.sheets || []).some((x) => /…/.test(String(x))), 'sheets 里没有省略号占位', JSON.stringify((rich.sheets || []).slice(-2)))

    /* 真机上结果还要过 3000 字符的传输裁剪 —— 表名这类结构字段不能被压 */
    const text = truncateToolResult(rich, { maxChars: 3000 })
    const back = JSON.parse(text)
    ok(Array.isArray(back.sheets) && back.sheets.length === 25, '传输裁剪后 25 个表名仍在', JSON.stringify({ n: back.sheets && back.sheets.length, len: text.length }))

    const ctx = api.context()
    ok(/专业23/.test(ctx), '上下文里的表清单带出全部表名（不被折叠掉）', ctx.slice(-140))

    const compact = await run.__run('list_sheets', { compact: true })
    ok(compact.count === 25 && compact.sheets.length === 25, 'compact 模式只回清单且完整', JSON.stringify({ c: compact.count }))
}

console.log('\n[2] 读取预算：52 行 × 14 列必须一次读完')
{
    const r = await run.__run('read_range', { address: '各专业分析!A75:N126' })
    ok(r.rows === 52 && r.totalRows === 52, '工具一次返回 52 行', JSON.stringify({ rows: r.rows, total: r.totalRows }))
    ok(!r.truncatedReason, '没有被预算截断', String(r.truncatedReason))
    const text = truncateToolResult(r, { maxChars: 3000 })
    const back = JSON.parse(text)
    ok(back.values.length === 52 && !back.valuesTruncated, '传输裁剪不再把它砍成 3 行', JSON.stringify({ n: back.values.length, t: back.valuesTruncated }))
}

console.log('\n[3] 超预算时说清原因并可续读')
{
    api.write('专业01!AA1', [['序号', '甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '壬', '癸', '子', '丑', '寅']])
    const rows = []
    for (let i = 1; i <= 400; i++) rows.push([i, `比较长的文本内容${i}`, 1.11, 2.22, 3.33, 4.44, 5.55, 6.66, 7.77, 8.88, 9.99, 10.1, 11.11, 12.12])
    api.write('专业01!AA2', rows)

    const p1 = await run.__run('read_range', { address: '专业01!AA1:AN401' })
    ok(p1.truncatedReason === 'budget' || p1.truncatedWhy === 'both', '说明是预算/行数导致的截断', JSON.stringify({ r: p1.truncatedReason, w: p1.truncatedWhy }))
    ok(p1.budget && p1.budget.maxChars === 12000, '回执里给出预算数值', JSON.stringify(p1.budget))
    ok(p1.nextOffset > 0 && p1.nextOffset < 401, 'nextOffset 指向下一段', String(p1.nextOffset))

    const p2 = await run.__run('read_range', { address: '专业01!AA1:AN401', offset: p1.nextOffset })
    const firstRowNo = p2.values[0][0]
    ok(firstRowNo === p1.nextOffset, '第二页从断点继续，不重叠不跳行', JSON.stringify({ first: firstRowNo, offset: p1.nextOffset }))

    const wide = await run.__run('read_range', { address: '专业01!AA1:AN401', maxCells: 1400 })
    ok(wide.rows <= 100 && wide.budget && wide.budget.limitBy === 'maxCells', 'maxCells 按格数收窄（14 列 → 100 行）', JSON.stringify({ rows: wide.rows, why: wide.truncatedWhy, b: wide.budget }))
}

console.log('\n[4] 表头：显式 header 必须生效')
{
    const au = await run.__run('audit_range', { address: '各专业分析!A3:N23', header: 3 })
    ok(au.headerRow === 3 && au.headerRel === 1 && au.headerMode === 'absolute', 'header:3 就是工作表第 3 行', JSON.stringify({ r: au.headerRow, rel: au.headerRel, m: au.headerMode }))
    ok((au.header || [])[0] === '序号' && (au.header || [])[3] === '签约率', '列名取到真表头（不是「资源/559」）', JSON.stringify((au.header || []).slice(0, 4)))
    ok(!au.headerWarning, '表头是文字，没有误报', String(au.headerWarning))

    const m = await run.__run('audit_range', { address: '汇总!A1:D23', header: 'merge+2' })
    ok(m.headerRow === 2 && (m.header || [])[1] === '专业', 'merge+2 = 跳过合并标题、第 2 行表头', JSON.stringify({ r: m.headerRow, h: (m.header || []).slice(0, 3) }))

    const bad = await run.__run('audit_range', { address: '各专业分析!A3:N23', header: 4 })
    ok(bad.headerWarning && /数字/.test(bad.headerWarning), '表头指到数据行时明确警告', String(bad.headerWarning))

    /* 整张表都是文本时不能误报「表头取早了」 */
    api.write('专业02!A1:C3', [['姓名', '部门', '城市'], ['张三', '人事', '北京'], ['李四', '财务', '上海']])
    const txt = await run.__run('audit_range', { address: '专业02!A1:C3', header: 1 })
    ok(!txt.headerWarning, '全文本表不误报表头', String(txt.headerWarning))
}

console.log('\n[5] 公式血缘：谁依赖谁')
{
    const pre = await run.__run('trace_formula', { address: '各专业分析!A4', mode: 'precedents' })
    const ref = (pre.refs || [])[0] || {}
    ok(pre.crossSheetRefs === 1 && ref.sheet === '汇总' && ref.address === 'A3', 'precedents 解出「汇总!A3」', JSON.stringify(ref))
    ok(pre.externalRefs === 0, '同簿引用不算外部引用', String(pre.externalRefs))

    const dep = await run.__run('trace_formula', { address: '汇总!A3:A23', mode: 'dependents' })
    ok(dep.hitCount === 21, 'dependents 找到 21 个引用格', String(dep.hitCount))
    const fa = (dep.fragileAlignment || [])[0] || {}
    ok(fa.rows === 21 && /逐行硬对齐/.test(fa.note || ''), '点出「21 行逐行硬对齐」', JSON.stringify({ r: fa.rows }))
    ok(!/undefined/.test(String(fa.note)), '提示文案没有占位符残留', String(fa.note).slice(0, 80))
}

console.log('\n[6] 公式体检：常量阈值 + 死分支')
{
    const lint = await run.__run('lint_range', { address: '各专业分析!N4:N24' })
    const hard = (lint.issues || []).find((x) => x.kind === 'hardcodedThreshold' && x.literal === '0.5343')
    ok(!!hard && hard.cells === 21 && hard.severity === 'high', '21 个公式的 0.5343 被标为硬编码阈值', JSON.stringify(hard && { c: hard.cells, s: hard.severity }))
    const dead = (lint.issues || []).find((x) => x.kind === 'deadBranch')
    ok(!!dead && dead.cells === 21, '「双高」分支被判为永不命中（聚合为 1 条）', JSON.stringify(dead && { n: dead.cells, c: dead.condition }))
    ok(lint.byKind.deadBranch === 1, '同一写法不逐格刷屏', String(lint.byKind.deadBranch))
}

console.log('\n[7] 版式：合并区可见')
{
    const fmt = await run.__run('read_format', { address: '汇总!A1:T3' })
    ok(fmt.mergeCount >= 1 && (fmt.merges || []).includes('A1:D1'), '读到合并区 A1:D1', JSON.stringify(fmt.merges))
    ok(fmt.mergeSource !== 'none', '说明合并区从哪读到的', fmt.mergeSource)
    ok(Array.isArray(fmt.numberFormats) && fmt.numberFormats.length > 0, '读到数字格式', JSON.stringify(fmt.numberFormats && fmt.numberFormats[0]))
}

console.log('\n[8] 文字结论与数据对不上')
{
    const good = await run.__run('verify_text_claims', {
        address: '各专业分析!A75:B76',
        checks: [{ label: '升学率', range: '各专业分析!E4:E24' }]
    })
    ok(good.ok === false && (good.mismatches || []).length === 1, '区间 41.9%–51.9% 被判为与 42.0%–44.0% 不符', JSON.stringify(good.mismatches && good.mismatches[0]))
    ok(good.mismatches && good.mismatches[0].cell === 'A75', '给出具体单元格 A75', JSON.stringify(good.mismatches && good.mismatches[0] && good.mismatches[0].cell))

    /* 造一句完全对的：42.0%–44.0% */
    api.write('各专业分析!A77', [['升学率 42.0%–44.0%']])
    const exact = await run.__run('verify_text_claims', {
        address: '各专业分析!A77',
        checks: [{ label: '升学率', range: '各专业分析!E4:E24' }]
    })
    ok(exact.ok === true, '写对的区间能通过（不制造假警报）', JSON.stringify(exact.mismatches))

    /* 数据区只写 D4:D24（不带表名）也要按文字区所在的表算 */
    const rel = await run.__run('verify_text_claims', {
        address: '各专业分析!A77',
        checks: [{ label: '升学率', range: 'E4:E24' }]
    })
    ok(rel.ok === true, '数据区省略表名时按文字区所在表解析', JSON.stringify(rel.mismatches))
}

console.log('\n[9] 外部引用：写之前就拦住')
{
    let code = ''
    try {
        await run.__run('write_range', { address: '汇总!F1', book: '工作簿1', value: [['=[工作簿2.xlsx]不存在!A1*2']] })
    } catch (e) { code = String(e.code || e.message) }
    ok(/EBADREF/.test(code), '引用已打开簿里不存在的表 → EBADREF', code.slice(0, 60))
    ok(api.read('汇总!F1').values[0][0] === null, '被拦下时没有写进任何内容')

    const good = await run.__run('write_range', { address: '汇总!F2', book: '工作簿1', value: [['=[工作簿2.xlsx]参数!A2*2']] })
    ok(good.externalRefs && good.externalRefs.open.includes('工作簿2.xlsx'), '合法的外部引用照常写入并回报', JSON.stringify(good.externalRefs))

    const empty = await run.__run('write_range', { address: '汇总!F3', book: '工作簿1', value: [['=[工作簿2.xlsx]参数!C9*2']] })
    ok(empty.externalRefs && empty.externalRefs.empty && empty.externalRefs.empty.length === 1, '引用空区域给警告但允许写入', JSON.stringify(empty.externalRefs && empty.externalRefs.empty))
}

console.log('\n[10] 备份生命周期')
{
    await run.__run('write_range', { address: '专业01!A1:B2', value: [[1, 2], [3, 4]], backup: true })
    await run.__run('write_range', { address: '专业01!A1:B2', value: [[5, 6], [7, 8]], backup: true })
    const w = await run.__run('write_range', { address: '专业01!A1:B2', value: [[9, 10], [11, 12]], backup: true })
    ok(w.backup && w.backup.backupSheets >= 2 && /cleanup_backups/.test(w.backup.backupTip || ''), '备份攒到 2 张后主动提示清理', JSON.stringify(w.backup))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join('；')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
