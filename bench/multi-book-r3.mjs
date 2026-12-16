/**
 * multi-book-r3.mjs —— 第 3 轮：块登记与「上一轮写到哪」
 *
 * 固化点：
 *   · 21 张表广播后条数完整（早期真机只剩 2 条）
 *   · book:"*" 的 books 统计按全集，不被 limit 截断
 *   · 簿名简写 / 全名 / 全路径 查询一致
 *   · 同区域重复写是更新，不是新增
 *   · 部分重叠会点出是哪一块
 *   · 跨簿同名表同地址不互相覆盖
 *   · clear_range / 删表 / 改名 后登记簿同步
 *   · analyze 写的块带正确 tool
 *   · limit / minutes 过滤
 *
 * 运行：node bench/multi-book-r3.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
}

const store = new Map()
const many = Array.from({ length: 21 }, (_, i) => `专业${String(i + 1).padStart(2, '0')}`)
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
        { name: '批量.xlsx', sheetNames: many, evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管', '环工'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true },
        { name: '商学院A.xlsx', sheetNames: ['行管'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) }
const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

for (const n of many) api.write(`[批量.xlsx]${n}!A1`, [['序号', '状态'], [1, '在']])

console.log('\n[1] 广播写入的条数')
{
    await run.__run('write_range', {
        sheets: many, book: '批量', address: 'J1',
        value: [['表', '合计'], ['{sheet}', 1]], verify: true
    })
    const b = await run.__run('list_blocks', { book: '批量', limit: 200 })
    const jBlocks = (b.blocks || []).filter((x) => /^J1/.test(x.address))
    ok(b.total >= 42, '21 表 × 2 块（种子 + 广播）全部登记', `total=${b.total}`)
    ok(jBlocks.length === 21, '广播的 21 块一块不少', `J 列 ${jBlocks.length} 块`)
    ok((b.books || []).length === 0, '单簿查询不带 books 汇总')
}

console.log('\n[2] book:"*" 的统计不被 limit 截断')
{
    const b = await run.__run('list_blocks', { book: '*', limit: 5 })
    const totalInBooks = String(b.books).match(/\((\d+)\)/g).map((s) => Number(s.slice(1, -1))).reduce((a, c) => a + c, 0)
    ok(b.total === totalInBooks, 'books 计数之和 = total（不是前 5 条的统计）', `${b.total} vs ${totalInBooks} / ${JSON.stringify(b.books)}`)
    ok((b.blocks || []).length === 5 && b.truncated === true, 'limit 只截断列表，不改变 total', String(b.blocks?.length))
}

console.log('\n[3] 簿名三种写法')
{
    const a = await run.__run('list_blocks', { book: '学院A', limit: 200 })
    const b = await run.__run('list_blocks', { book: '学院A.xlsx', limit: 200 })
    const c = await run.__run('list_blocks', { book: 'C:/tmp/学院A.xlsx', limit: 200 })
    ok(a.total === b.total && b.total === c.total, '简写 / 全名 / 全路径 查到同一批', JSON.stringify([a.total, b.total, c.total]))
}

console.log('\n[4] 重复写与重叠')
{
    await run.__run('write_range', { address: '行管!F1:G1', book: '学院A', value: [['x', 'x2']] })
    await run.__run('write_range', { address: '行管!F1:G1', book: '学院A', value: [['y', 'y2']] })
    await run.__run('write_range', { address: '行管!F1:G1', book: '学院A', value: [['z', 'z2']] })
    const b = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
    const f = (b.blocks || []).filter((x) => x.address === 'F1:G1')
    ok(f.length === 1, '同区域重复写只留 1 条（更新而非新增）', `${f.length} 条`)

    const w = await run.__run('write_range', { address: '行管!E1:H4', book: '学院A', value: [['1', '2', '3', '4'], ['5', '6', '7', '8']] })
    ok(Array.isArray(w.overlapsPrev) && w.overlapsPrev.some((x) => /F1:G1/.test(x.address)), '区域部分重叠时点出是哪一块', JSON.stringify(w.overlapsPrev))
}

console.log('\n[5] 跨簿同名表同地址')
{
    await run.__run('write_range', { address: 'K1', book: '学院A', sheets: ['行管'], value: [['A', 'A2']] })
    await run.__run('write_range', { address: 'K1', book: '学院B', sheets: ['思政'], value: [['B', 'B2']] })
    const a = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
    const b = await run.__run('list_blocks', { book: '学院B', sheet: '思政', limit: 200 })
    ok((a.blocks || []).some((x) => x.address === 'K1:L1') && (b.blocks || []).some((x) => x.address === 'K1:L1'), '两本簿各自的 J1 都在，没有互相覆盖')
    const star = await run.__run('list_blocks', { book: '*', limit: 200 })
    const js = (star.blocks || []).filter((x) => x.address === 'K1:L1' && x.book)
    ok(js.length >= 2 && new Set(js.map((x) => x.book)).size >= 2, '跨簿总览能按 book 区分同名表', JSON.stringify(js.map((x) => `${x.book}!${x.sheet}`)))
}

console.log('\n[5b] 名字相近的两本簿不能合并')
{
    await run.__run('write_range', { address: 'N1:O1', book: '商学院A', sheets: ['行管'], value: [['S', 'S2']] })
    const a = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
    const b = await run.__run('list_blocks', { book: '商学院A', sheet: '行管', limit: 200 })
    ok(!(a.blocks || []).some((x) => x.address === 'N1:O1'), '查「学院A」不会带出「商学院A」的块')
    ok((b.blocks || []).some((x) => x.address === 'N1:O1'), '查「商学院A」能拿到自己的块')
    ok(a.book === '学院A.xlsx' && b.book === '商学院A.xlsx', '各自回报真实簿名，不串', `${a.book} / ${b.book}`)
}

console.log('\n[6] 清空 / 删表 / 改名')
{
    await run.__run('write_range', { address: '行管!P1:Q2', book: '学院A', value: [['p', 'q'], ['r', 's']] })
    await run.__run('clear_range', { address: '行管!P1:Q2', book: '学院A' })
    const after = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
    ok(!(after.blocks || []).some((x) => x.address === 'P1:Q2'), '清空区域后块记录同步移除')

    await run.__run('write_range', { address: 'B1:C1', book: '学院A', sheets: ['环工'], value: [['r', 'r2']] })
    await run.__run('manage_sheet', { action: 'rename', name: '环工', newName: '环境工程', book: '学院A' })
    const ren = await run.__run('list_blocks', { book: '学院A', limit: 200 })
    ok(!(ren.blocks || []).some((x) => x.sheet === '环工') && (ren.blocks || []).some((x) => x.sheet === '环境工程'), '改名后块记录跟着换表名', JSON.stringify((ren.blocks || []).map((x) => x.sheet).slice(0, 6)))

    await run.__run('manage_sheet', { action: 'delete', name: '环境工程', book: '学院A', confirm: true })
    const del = await run.__run('list_blocks', { book: '学院A', limit: 200 })
    ok(!(del.blocks || []).some((x) => x.sheet === '环境工程'), '删表后它的块记录全部清除')
}

console.log('\n[7] analyze 写的块与过滤')
{
    await run.__run('write_range', { address: 'A1', sheets: ['行管'], book: '学院A', value: [['序号', '状态'], [1, '在'], [2, '走']] })
    const an = await run.__run('analyze_sheet', {
        sheets: ['行管'], book: '学院A', groupBy: '状态', address: 'A1:B3', out: 'Z1'
    })
    ok(an.ok, 'analyze 执行成功')
    const b = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
    ok((b.blocks || []).some((x) => x.tool === 'analyze_sheet' && /^Z1/.test(x.address)), 'analyze 写的块带 tool=analyze_sheet', JSON.stringify((b.blocks || []).map((x) => x.tool)))

    const lim = await run.__run('list_blocks', { book: '学院A', limit: 1 })
    ok((lim.blocks || []).length === 1 && lim.total > 1 && lim.truncated, 'limit 生效并标明截断', `${lim.blocks?.length}/${lim.total}`)

    const fresh = await run.__run('list_blocks', { book: '学院A', minutes: 0.0001 })
    ok(fresh.total >= 0, 'minutes 过滤不报错', String(fresh.total))
}

console.log('\n[8] 不传 book 时的假否定')
{
    /* 活动簿是「总表」，本轮没往里写过块 */
    const d = await run.__run('list_blocks', {})
    ok(d.notActiveBook === true && d.total > 0, '活动簿没块 → 自动跨簿并说明，不答「没写过」', JSON.stringify({ t: d.total, n: d.notActiveBook }))
    ok(/其它工作簿/.test(d.note || ''), 'note 明确指出块在别的簿里', String(d.note).slice(0, 50))
}

console.log('\n[9] 统计与过滤同口径')
{
    const s1 = await run.__run('list_blocks', { book: '*', sheet: '行管', limit: 200 })
    const sum = String(s1.books).match(/\((\d+)\)/g).map((x) => Number(x.slice(1, -1))).reduce((a, c) => a + c, 0)
    ok(sum === s1.total, '带 sheet 过滤时 books 统计与 total 一致', `${s1.total} vs ${sum}`)
    const bl = Array.isArray(s1.books) ? s1.books : String(s1.books).split(',')
    ok(bl.some((b) => b.startsWith('学院A.xlsx(')) && bl.some((b) => b.startsWith('商学院A.xlsx(')),
        '跨簿同名表在 books 里各自计数', JSON.stringify(bl))
}

console.log('\n[10] 本地存储写满')
{
    const ls = globalThis.window.localStorage
    const orig = ls.setItem
    ls.setItem = () => { throw new Error('QuotaExceededError') }
    const w = await run.__run('write_range', { address: '[学院B.xlsx]思政!D1:E1', value: [['1', '2']] })
    ls.setItem = orig
    ok(w.ok !== false && w.blockDurable === false, 'quota 满时写表成功但回报 blockDurable:false', JSON.stringify({ ok: w.ok, d: w.blockDurable }))
    ok(/刷新后/.test(w.blockDurableNote || ''), '说明刷新后会丢清单', String(w.blockDurableNote).slice(0, 40))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join(' | ')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
