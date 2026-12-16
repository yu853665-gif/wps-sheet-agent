/**
 * multi-book-r2.mjs —— 第 2 轮：口径（spec）跨簿协同
 *
 * 固化点：
 *   · analyze 的 out 落在哪本簿（book 限定 / 显式 [簿] / 兜底活动簿）
 *   · 堆叠首列的簿名写法必须统一（简写 book 与全名 sheets 不能出现两种键）
 *   · 单表 write_range({spec}) 的落点不能用「该簿活动表」（会被 _口径 污染）
 *   · 单表 spec 的 {sheet} 必须替换
 *   · book 指定簿里有同名口径时优先用那一份
 *   · 口径升版后 block 是否保留
 *
 * 运行：node bench/multi-book-r2.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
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

api.write('[学院A.xlsx]行管!A1', [['序号', '状态', '人数'], [1, '在', 3], [2, '走', 5], [3, '在', 2]])
api.write('[学院A.xlsx]环工!A1', [['序号', '状态', '人数'], [1, '在', 7]])
api.write('[学院B.xlsx]思政!A1', [['序号', '状态', '人数'], [1, '在', 4], [2, '在', 1]])
api.write('汇总!A1', [['总表原值']])
api.write('说明!A1', [['说明表']])
api.write('[学院A.xlsx]汇总!A1', [['学院A原值']])

console.log('\n[1] analyze 的 out 落在哪本簿')
{
    const r = await run.__run('analyze_sheet', {
        sheets: ['行管', '环工'], book: '学院A', groupBy: '状态', address: 'A1:C4', out: '汇总!A3'
    })
    ok(r.ok && /^\[学院A\.xlsx\]汇总!A3/.test(r.out), 'book 指定簿：out 的裸表名跟随 book', r.out)
    ok(api.read('[学院A.xlsx]汇总!A3').values[0][0] === '表', '结果真的写进学院A 的汇总表')
    ok(api.read('汇总!A1').values[0][0] === '总表原值', '活动簿的同名汇总表没有被误写')

    const r2 = await run.__run('analyze_sheet', {
        sheets: ['行管'], book: '学院A', groupBy: '状态', address: 'A1:C4', out: '[总表.xlsx]汇总!A8'
    })
    ok(/^\[总表\.xlsx\]汇总!A8/.test(r2.out), 'out 显式 [簿] 优先于 book', r2.out)
    ok(api.read('汇总!A8').values[0][0] === '表', '显式指定时确实写进总表')
}

console.log('\n[2] 堆叠首列的簿名必须统一')
{
    const a = await run.__run('analyze_sheet', {
        sheets: ['行管'], book: '学院A', groupBy: '状态', address: 'A1:C4', out: '汇总!K1'
    })
    const first = api.read('[学院A.xlsx]汇总!K2').values[0][0]
    ok(first === '学院A.xlsx!行管', '用 book:"学院A"（简写）时首列是实际簿名', String(first))

    const b = await run.__run('analyze_sheet', {
        sheets: ['[学院A.xlsx]环工'], groupBy: '状态', address: 'A1:C4', out: '[学院A.xlsx]汇总!K20'
    })
    const second = api.read('[学院A.xlsx]汇总!K21').values[0][0]
    ok(second === '学院A.xlsx!环工', '用 sheets:["[学院A.xlsx]环工"] 时首列同一种写法', String(second))
    ok(first.split('!')[0] === second.split('!')[0], '两种写法得到的簿名完全一致，不会把一个簿拆成两组')
}

console.log('\n[3] 单表 spec 的落点与占位符')
{
    await run.__run('spec', {
        action: 'define', name: '块模板', book: '学院A', spec: {
            groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }],
            block: [['状态', '合计'], ['{sheet}', '=SUM({sheet}!C2:C2)']]
        }
    })
    /* define 会新建 _口径 并可能占住该簿的活动表 —— 正是这条链路的危险处 */
    const w = await run.__run('write_range', { address: '行管!E1', spec: '块模板', book: '学院A' })
    ok(w.sheet === '行管', '单表 spec 落到第一张业务表，不是 _口径', `${w.sheet}`)
    const grid = api.read('[学院A.xlsx]行管!E1:F2', { formula: true }).values
    ok(grid[1][0] === '行管', '文本里的 {sheet} 替换为表名', JSON.stringify(grid[1]))
    ok(/^=SUM\(行管!C2:C2\)$/.test(String(grid[1][1])), '公式里的 {sheet} 替换为裸表名（同簿）', String(grid[1][1]))

    const y = await run.__run('write_range', {
        address: 'J1', sheets: ['行管', '环工'], book: '学院A', spec: '块模板'
    })
    ok(y.ok && y.sheets === 2, '广播 spec 两张表都写成功')
    const f2 = api.read('[学院A.xlsx]环工!K2', { formula: true }).values[0][0]
    ok(/^=SUM\(环工!C2:C2\)$/.test(String(f2)), '广播时每张表的公式引用自己', String(f2))
}

console.log('\n[4] 口径归属：book 指定的簿优先')
{
    await run.__run('spec', {
        action: 'define', name: '分工', spec: { groupBy: '姓名', columns: ['姓名'] }
    })
    await run.__run('spec', {
        action: 'define', name: '分工', book: '学院A', spec: {
            groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }]
        }
    })
    api.write('[学院A.xlsx]行管!M1', [['姓名'], ['甲']])

    const g = await run.__run('spec', { action: 'get', name: '分工', book: '学院A' })
    ok(String(g.groupBy) === '状态' && g.book === '学院A.xlsx', 'spec get 取 book 指定簿的定义', JSON.stringify({ g: g.groupBy, b: g.book }))

    const an = await run.__run('analyze_sheet', {
        sheets: ['行管'], book: '学院A', spec: '分工', address: 'A1:C4', out: 'N1'
    })
    ok(an.specFrom === '学院A.xlsx' && String(an.groupBy) === '状态', 'analyze 用 book 指定簿的口径，不回落到活动簿', JSON.stringify({ from: an.specFrom, g: an.groupBy }))
    ok((an.failed || []).length === 0, '没有因口径分组列不同而失败', JSON.stringify(an.failed))

    const an2 = await run.__run('analyze_sheet', {
        sheets: ['行管'], book: '学院A', spec: '分工', address: 'A1:C4', out: 'N20'
    })
    ok(an2.specFrom === '学院A.xlsx', '重复调用仍是同一份口径', String(an2.specFrom))
}

console.log('\n[5] 口径升版')
{
    const v1 = await run.__run('spec', {
        action: 'define', name: '版本口径', book: '学院B', spec: {
            groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }],
            block: [['状态', '合计']]
        }
    })
    const v2 = await run.__run('spec', {
        action: 'define', name: '版本口径', book: '学院B', spec: {
            groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '序号', op: 'count' }]
        }
    })
    ok(v1.version === 1 && v2.version === 2, '同名再定义版本递增', `${v1.version}→${v2.version}`)
    ok(v2.action === 'updated', '第二次是更新而不是新建', String(v2.action))
    const got = await run.__run('spec', { action: 'get', name: '版本口径', book: '学院B' })
    ok(got.version === 2 && JSON.stringify(got.aggs).includes('count'), '读回的是 v2 的聚合', JSON.stringify(got.aggs))
    /* 升版没再传 block：旧模板必须保住，不能当场消失 */
    ok(v2.blockKept === true, '未传 block 时沿用上一版块模板（并回报 blockKept）', JSON.stringify(v2.blockKept))
    const w = await errOf(run.__run('write_range', { address: '思政!B2', spec: '版本口径', book: '学院B' }))
    ok(w === '' || /没有块模板/.test(w), '升版后 write_range({spec}) 有明确结果（不静默写错）', w.slice(0, 160))

    /* 内容一字未改再 define 一次：不该把 v2 顶成 v3 */
    const again = await run.__run('spec', {
        action: 'define', name: '版本口径', book: '学院B', spec: {
            groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '序号', op: 'count' }]
        }
    })
    ok(again.action === 'unchanged' && again.version === 2, '内容未变不升版本', JSON.stringify({ a: again.action, v: again.version }))
}

console.log('\n[6] write_range({spec}) 核对目标表表头')
{
    await run.__run('spec', {
        action: 'define', name: '表头校验', book: '总表', spec: {
            groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }],
            block: [['状态', '合计']]
        }
    })
    /* 说明表首行是「说明表」，与口径输出列完全不同 */
    const w = await run.__run('write_range', { address: '说明!C3', spec: '表头校验', book: '总表', verify: false })
    ok(w.headerMismatch && JSON.stringify(w.headerMismatch.actual).includes('说明表'), '块写到列义不同的表 → 回报 headerMismatch', JSON.stringify(w.headerMismatch))
    ok(w.ok !== false || w.headerMismatch, '不阻断写入，但把不一致说清楚')
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join(' | ')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
