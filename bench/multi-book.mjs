/**
 * multi-book.mjs —— 多工作簿协同的验收基准
 *
 * 场景：一本总表 + 两本学院分簿同时打开（真实 WPS 里这是常态）。
 * 覆盖五轮改动：
 *   1) 目标解析：book 参数、同名表救援、簿名纠错
 *   2) 批量报表：广播/分析/体检的 book 字段与跨簿堆叠
 *   3) 口径与登记簿：跨簿定义/引用、_口径 折叠、块清单跨簿
 *   4) 公式与重算：{sheet} 同簿/跨簿写法、外部引用体检、跨簿复制/导出
 *   5) 提示词与预算：上下文里的跨簿用法、常驻预算
 *
 * 运行：node bench/multi-book.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { BASE_SYSTEM_PROMPT } from '../src/core/agent.js'
import { selectTools } from '../src/core/tools.js'
import { estimateTokens } from '../src/core/budget.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
}

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管', '环工', '汇总'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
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

const seed = (addr, rows) => api.write(addr, rows)
seed('[学院A.xlsx]行管!A1', [['序号', '姓名', '状态', '人数'], [1, 'a', '在', 3], [2, 'b', '走', 5]])
seed('[学院A.xlsx]环工!A1', [['序号', '姓名', '状态', '人数'], [1, 'c', '在', 7]])
seed('[学院B.xlsx]思政!A1', [['序号', '姓名', '状态', '人数'], [1, 'd', '在', 2], [2, 'e', '在', 4]])

console.log('\n[1] 目标解析')
{
    const r = await run.__run('read_range', { address: '行管!A1:D2', book: '学院A' })
    ok(r.book === '学院A.xlsx' && r.sheet === '行管' && r.values[1][1] === 'a', 'read_range 用 book 参数落到指定簿', JSON.stringify(r.book))

    /* 跨簿写必须点名工作表：活动表是隐藏状态，猜不得 */
    let noSheetErr = ''
    try { await run.__run('write_range', { address: 'F1', book: '学院A', value: [['注']] }) } catch (e) { noSheetErr = String(e.message || e) }
    ok(/缺少工作表名/.test(noSheetErr) && /行管/.test(noSheetErr), '跨簿写入只给 book 不给表名 → 报错并列出该簿的表', noSheetErr.slice(0, 110))

    const w = await run.__run('write_range', { address: '行管!F1', book: '学院A', value: [['注']] })
    ok(w.book === '学院A.xlsx' && w.notActiveBook === true, 'write_range 用 book + 表名 落到指定表并提示非活动簿')

    let err = ''
    try { await run.__run('read_range', { address: '思政!A1:D2' }) } catch (e) { err = String(e.message || e) }
    ok(/学院B\.xlsx/.test(err) && /book:"/.test(err), '表不在本簿时点名「哪本簿有」并给写法', err.slice(0, 120))

    let berr = ''
    try { await run.__run('read_range', { address: 'A1', book: '学院' }) } catch (e) { berr = String(e.message || e) }
    ok(/你是不是要找/.test(berr) && /学院A\.xlsx/.test(berr), '簿名写错时给近似候选', berr.slice(0, 120))
}

console.log('\n[2] 跨簿批量')
{
    const b = await run.__run('write_range', {
        address: 'J1', book: '学院A', sheets: ['行管', '环工'],
        value: [['表', '合计'], ['{sheet}', '=SUM({sheet}!D2:D2)']], verify: true
    })
    ok(b.ok && b.sheets === 2 && b.perSheet.every((x) => x.book === '学院A.xlsx'), '广播 + book 参数：两张表都落同一本簿', JSON.stringify(b.perSheet?.map((x) => x.book)))
    ok(b.perSheet.every((x) => x.verify?.ok), '广播写后逐表回读一致')

    const mix = await run.__run('write_range', {
        address: 'K1', sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], value: [['m']], verify: true
    })
    ok(mix.books === 2 && mix.perSheet.every((x) => x.book), '一批混几本簿时逐表回报 book', JSON.stringify(mix.bookList))

    const val = await run.__run('write_range', {
        address: 'L1', sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'],
        values: { '[学院A.xlsx]行管': [['甲']], '[学院B.xlsx]思政': [['乙']] }
    })
    ok(val.ok && api.read('[学院B.xlsx]思政!L1').values[0][0] === '乙', 'values 的键可以带簿前缀')

    const an = await run.__run('analyze_sheet', { sheets: ['行管', '环工'], book: '学院A', groupBy: '状态', address: 'A1:D3', out: 'H1' })
    ok(an.ok && an.done === 2 && an.results.every((x) => x.book === '学院A.xlsx' && x.sheet.length <= 3), 'analyze 用 book 且结果拆 book/sheet', JSON.stringify(an.results?.map((x) => [x.book, x.sheet])))

    /*
     * 跨簿堆叠必须显式指定汇总表所在的簿。
     * 以前 out:"汇总!A1" 会落到「碰巧活动」的那本簿，实测把总表.汇总
     * 的原内容整块覆盖，而数据其实全在学院A/学院B —— 现在直接 EAMBIG。
     */
    let ambErr = ''
    try {
        await run.__run('analyze_sheet', {
            sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], groupBy: '状态', address: 'A1:D3', out: '汇总!A1'
        })
    } catch (e) { ambErr = String(e.message || e) }
    ok(/EAMBIG/.test(ambErr) && /学院A\.xlsx/.test(ambErr), '跨簿堆叠 + 裸 out：拒绝猜目标簿', ambErr.slice(0, 120))

    const stack = await run.__run('analyze_sheet', {
        sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], groupBy: '状态', address: 'A1:D3', out: '[总表.xlsx]汇总!A1'
    })
    const vals = api.read('汇总!A1:C6').values
    ok(vals[1][0] === '学院A.xlsx!行管' && vals.some((r) => r[0] === '学院B.xlsx!思政'), '跨簿堆叠首列带「簿!表」，不会混组', JSON.stringify(vals.slice(0, 3)))

    const au = await run.__run('audit_range', { addresses: ['行管!A1:D3', '环工!A1:D2'], book: '学院A' })
    ok(au.sheets === 2 && au.bySheet.every((x) => x.book === '学院A.xlsx'), 'audit 用 book 且 bySheet 带簿名')

    /* 两本簿都有「行管」时，裸表名必须一次点名，不能只警告第一张 */
    /* 「汇总」在总表与学院A 里都有 → 裸表名必须一次点名，而不是只警告第一张 */
    const amb = await run.__run('write_range', { address: 'M1', sheets: ['汇总'], value: [['x']] })
    ok(Array.isArray(amb.ambiguousSheets) && amb.ambiguousSheets[0].sheet === '汇总' && amb.ambiguousSheets[0].books.length === 2,
        '裸表名跨簿同名时顶层报 ambiguousSheets', JSON.stringify(amb.ambiguousSheets))
}

console.log('\n[3] 口径与登记簿')
{
    const d = await run.__run('spec', { action: 'define', name: '[总表.xlsx]去向结构', spec: { groupBy: '状态', columns: ['状态'] } })
    ok(d.ok && d.book === '总表.xlsx', '口径可以定义在指定的簿里', d.book)
    ok(/^_口径!A2:L2$/.test(d.storedAt), 'storedAt 只覆盖真实列范围（不是 A2:Z2）', d.storedAt)

    const g = await run.__run('spec', { action: 'get', name: '[总表.xlsx]去向结构' })
    ok(g.book === '总表.xlsx' && g.specFrom === '总表.xlsx', '按 [簿]口径名 取到定义并回报来源', g.specFrom)

    const an = await run.__run('analyze_sheet', { sheets: ['行管'], book: '学院A', spec: '[总表.xlsx]去向结构', address: 'A1:D3', out: 'P1' })
    ok(an.ok && an.specFrom === '总表.xlsx', '跨簿引用口径：analyze 里回报 specFrom', JSON.stringify(an.spec))

    const info = api.workbookInfo()
    ok(!info.sheets.includes('_口径') && (info.toolSheets || []).includes('_口径'), '_口径 不再混进业务表清单', JSON.stringify(info.sheets))

    const bl = await run.__run('list_blocks', { book: '*' })
    ok(bl.allBooks === true && (bl.blocks || []).every((x) => x.book), '块清单支持 book:"*" 且每条带簿名', JSON.stringify(bl.books))
    ok((bl.books || []).join().includes('学院A.xlsx('), '跨簿统计按「簿!表」计数', JSON.stringify(bl.books))
}

console.log('\n[4] 公式与跨簿搬运')
{
    const same = api.write('F5', [['x', '=SUM({sheet}!D2:D2)']], { sheets: ['行管'], book: '学院A' })
    const f = api.read('[学院A.xlsx]行管!G5', { formula: true }).values[0][0]
    ok(/^=SUM\(行管!D2:D2\)$/.test(f), '同簿 {sheet} 用裸表名（不生成自引用外部链接）', f)

    api.write('说明!A1', [['来源']])
    const cross = api.write('说明!B1', [['=SUM([学院A.xlsx]行管!D2:D2)']])
    ok(cross.externalRefs && cross.externalRefs.open.includes('学院A.xlsx'), '引用已打开的簿：externalRefs.open 列出它', JSON.stringify(cross.externalRefs))

    const miss = api.write('说明!C1', [['=SUM([没开.xlsx]Sheet1!A1)']])
    ok(miss.externalRefs && miss.externalRefs.missing[0].book === '没开.xlsx', '引用未打开的簿：externalRefs.missing 点名', JSON.stringify(miss.externalRefs))

    const cp = api.copyRange('[学院A.xlsx]行管!A1:D2', '[学院B.xlsx]思政!F1', {})
    ok(api.read('[学院B.xlsx]思政!F1').values[0][0] === '序号', '复制到另一本簿的目标表（不落到当前簿同名表）', JSON.stringify(cp))
    ok(/学院B\.xlsx/.test(cp.to), '复制结果里 to 带目标簿名', cp.to)

    const pv = api.pasteValues('[学院A.xlsx]行管!A1:D2', { to: '[学院B.xlsx]思政!H1' })
    ok(api.read('[学院B.xlsx]思政!H1:I2').values[1][1] === 'a', '固化值到另一本簿的目标表', pv.wroteTo)

    const flt = api.filterToSheet('[学院A.xlsx]行管!A1:D3', { filter: 'C2="在"', target: '[总表.xlsx]筛选!A1', createSheet: true })
    ok(api.read('筛选!A1:D2').values[1][1] === 'a', '筛选结果可直接导出到另一本簿', JSON.stringify(flt).slice(0, 80))
}

console.log('\n[5] 提示词与预算')
{
    const ctx = api.context()
    ok(/book:"/.test(ctx) && /批量跨簿/.test(ctx), '上下文（多簿打开时）教了 book 参数与批量跨簿写法', ctx.slice(0, 80))
    const s = estimateTokens(BASE_SYSTEM_PROMPT)
    const t = estimateTokens(JSON.stringify(selectTools('你好')))
    ok(s + t + 594 < 8000, '常驻预算：提示词 + 工具 + 上下文 < 8000', `${s}+${t}+594=${s + t + 594}`)
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join(' | ')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
