/**
 * multi-book-r1.mjs —— 第 1 轮实测固化：目标定位与歧义
 *
 * 每条都对应一次真实踩坑（子 agent 实测 + 主控复核）：
 *   · 地址里的 [簿] 与 book 参数冲突却静默按地址执行
 *   · 带路径/反斜杠的簿名匹配失败
 *   · 只给 book 不给地址 → 「非法单元格地址」
 *   · 只给表名 + book → 把表名当地址
 *   · 整块快路径不回报 book
 *   · copy/filter 目标裸表名 → 落活动簿且回报不带簿名
 *   · list_blocks 的 book 不容忍省略扩展名
 *   · spec get 忽略 book
 *   · manage_sheet list 的 activeSheet 串到活动簿
 *
 * 运行：node bench/multi-book-r1.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 200)}`}`) }
}
const errOf = async (p) => { try { await p; return '' } catch (e) { return String(e.message || e) } }

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管', '环工', '汇总'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) }
const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

api.write('[学院A.xlsx]行管!A1', [['序号', '姓名', '状态'], [1, 'a', '在'], [2, 'b', '走']])
api.write('[学院A.xlsx]汇总!A1', [['k', 'v'], ['A1', 1]])
api.write('[学院A.xlsx]汇总!D1', [['d1', 'e1', 'f1'], ['d2', 'e2', 'f2']])
api.write('说明!A1', [['来源']])

console.log('\n[1] 冲突与簿名容错')
{
    const e = await errOf(run.__run('write_range', {
        address: '[学院B.xlsx]思政!A1', book: '学院A', value: [['x']]
    }))
    ok(/EARGS/.test(e) && /自相矛盾/.test(e) && /学院B/.test(e) && /学院A/.test(e), '地址 [簿] 与 book 冲突 → 明确报错，不静默执行', e)
    ok(api.read('[学院B.xlsx]思政!A1').values?.[0]?.[0] !== 'x', '冲突时没有写入任何一本簿')

    const p1 = await run.__run('read_range', { address: '行管!A1:B1', book: 'C:/tmp/学院A.xlsx' })
    const p2 = await run.__run('read_range', { address: '行管!A1:B1', book: 'C:\\tmp\\学院A.xlsx' })
    const p3 = await run.__run('read_range', { address: '行管!A1:B1', book: 'D:/数据/学院A.XLSX' })
    ok(p1.book === '学院A.xlsx' && p2.book === '学院A.xlsx' && p3.book === '学院A.xlsx', '带路径（正/反斜杠、其他盘、大写扩展名）都能命中同一本簿', JSON.stringify([p1.book, p2.book, p3.book]))

    const e2 = await errOf(run.__run('read_range', { address: '行管!A1', book: '学院甲' }))
    ok(/当前打开的有/.test(e2) && /学院A\.xlsx/.test(e2), '簿名写错时列出全部打开的簿', e2.slice(0, 100))
}

console.log('\n[2] 只给簿 / 只给表名')
{
    const r = await run.__run('read_range', { book: '学院A' })
    ok(r.sheet === '行管' && r.book === '学院A.xlsx' && Array.isArray(r.values), '只给 book：读该簿活动表整表', `${r.sheet}/${r.book}`)

    const r2 = await run.__run('read_range', { address: '行管', book: '学院A' })
    ok(r2.sheet === '行管' && r2.values[1][1] === 'a', '只给表名 + book：按整表读，不把表名当地址', JSON.stringify(r2.values?.[0]))

    const r3 = await run.__run('read_range', { address: '[学院A.xlsx]环工', })
    ok(r3.sheet === '环工' && r3.book === '学院A.xlsx', '地址里只写 [簿]表名 也按整表读', `${r3.sheet}/${r3.book}`)
}

console.log('\n[3] 写类一律回报 book')
{
    const fast = await run.__run('write_range', {
        address: '[学院A.xlsx]汇总!K1:M2', value: [['a', 'b', 'c'], ['d', 'e', 'f']]
    })
    ok(fast.affected === 6 && fast.book === '学院A.xlsx', '整块快路径（6 格纯值）也带 book', JSON.stringify({ a: fast.affected, b: fast.book }))

    const slow = await run.__run('write_range', {
        address: '[学院A.xlsx]汇总!K4:L5', value: [['x', '=1+1'], ['y', '=2+2']]
    })
    ok(slow.book === '学院A.xlsx', '逐格路径同样带 book', String(slow.book))
}

console.log('\n[4] 复制 / 导出：裸目标也要能核对落点')
{
    const cp = await run.__run('copy_range', { from: '[学院A.xlsx]汇总!A1:B2', to: '汇总!A20', onlyValues: true })
    ok(/^\[总表\.xlsx\]汇总!A20$/.test(cp.to), 'copy 的 to 带实际落点簿名', cp.to)
    ok(api.read('汇总!A20:B21').values[0][0] === 'k', 'copy 确实落在活动簿的汇总表')
    ok(cp.ambiguousSheet && cp.ambiguousSheet.alsoIn.includes('学院A.xlsx'), '同名表在两本簿里 → 报 ambiguousSheet', JSON.stringify(cp.ambiguousSheet))

    const flt = await run.__run('filter_to_sheet', {
        source: '[学院A.xlsx]行管!A1:C3', filter: 'C2="在"', target: '导出!A1', createSheet: true
    })
    ok(/^\[总表\.xlsx\]导出!A1$/.test(flt.target) && flt.matched === 1, 'filter 的 target 带簿名且结果正确', `${flt.target} matched=${flt.matched}`)
    ok(flt.bookWarning === undefined || /总表\.xlsx/.test(flt.bookWarning), '落在活动簿时不误报跨簿告警')

    const flt2 = await run.__run('filter_to_sheet', {
        source: '[学院A.xlsx]行管!A1:C3', filter: 'C2="在"', target: '[学院B.xlsx]筛选!A1', createSheet: true
    })
    ok(/^\[学院B\.xlsx\]筛选!A1$/.test(flt2.target) && flt2.targetBook === '学院B.xlsx', '显式跨簿导出落点正确', flt2.target)
}

console.log('\n[5] 登记簿与口径也要认 book')
{
    const bl1 = await run.__run('list_blocks', { book: '学院A' })
    const bl2 = await run.__run('list_blocks', { book: '学院A.xlsx' })
    ok(bl1.total > 0 && bl1.total === bl2.total, 'list_blocks 的 book 可省略扩展名', `${bl1.total} vs ${bl2.total}`)
    ok(bl1.book === '学院A.xlsx', 'list_blocks 回报实际匹配到的簿名', String(bl1.book))

    await run.__run('spec', { action: 'define', name: '[学院A.xlsx]去向', spec: { groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '序号', op: 'count' }] } })
    await run.__run('spec', { action: 'define', name: '去向', spec: { groupBy: '姓名', columns: ['姓名'] } })
    const g1 = await run.__run('spec', { action: 'get', name: '去向', book: '学院A' })
    ok(g1.book === '学院A.xlsx' && g1.specFrom === '学院A.xlsx' && String(g1.groupBy) === '状态', 'spec get 认 book 参数（不是拿当前簿同名口径）', JSON.stringify({ b: g1.book, g: g1.groupBy }))
    const g2 = await run.__run('spec', { action: 'get', name: '去向' })
    ok(String(g2.groupBy) === '姓名', '不带 book 时仍取当前簿口径（未破坏原行为）', String(g2.groupBy))
}

console.log('\n[6] 表管理回报哪本簿')
{
    const l = await run.__run('manage_sheet', { action: 'list', book: '学院A' })
    ok(l.book === '学院A.xlsx' && l.sheets.includes('行管'), 'manage_sheet list 回报 book 与那本簿的表', `${l.book}`)
    ok(l.activeSheet === '行管', 'activeSheet 取指定簿的活动表，不串到总表', String(l.activeSheet))

    const a = await run.__run('manage_sheet', { action: 'add', name: '临时表', book: '学院B' })
    ok(a.book === '学院B.xlsx', 'add 回报建在哪本簿', String(a.book))
    const bInfo = api.workbookInfo().books.find((x) => x.name === '学院B.xlsx')
    ok(bInfo && bInfo.sheets.includes('临时表'), 'add 真的建在学院B（不是活动簿）', JSON.stringify(bInfo?.sheets))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join(' | ')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
