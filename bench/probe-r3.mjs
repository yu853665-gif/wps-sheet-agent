/**
 * probe-r3.mjs —— 「这个区域我上一轮写过吗」的破坏性实测
 *
 * 只测块登记簿（blocks.js）的可靠性：写满 2 格 → recordBlock → list_blocks。
 * 不修 bug，只出证据。运行：node bench/probe-r3.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

/* ---------------- 环境：可控的 localStorage ---------------- */
const store = new Map()
let quotaFull = false
const ls = {
    getItem: (k) => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => {
        if (quotaFull) {
            const e = new Error('QuotaExceededError')
            e.name = 'QuotaExceededError'
            throw e
        }
        store.set(k, String(v))
    },
    removeItem: (k) => { store.delete(k) },
    clear: () => { store.clear() },
    key: (i) => [...store.keys()][i] ?? null,
    get length() { return store.size }
}

const S21 = ['行管', '环工', '环科', '给排', '建环', '安全', '思政', '法学', '社工', '英语', '数学',
    '物理', '化学', '生物', '地理', '历史', '哲学', '新闻', '心理', '教育', '体育']

const wps = makeWpsApp({
    workbooks: [
        /* 第 1 本 = 活动簿 */
        { name: '学院A.xlsx', sheetNames: [...S21, '汇总', '说明'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['行管', '思政', '汇总'], evaluate: true },
        { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
        /* 与「学院A.xlsx」互为后缀的一本干净簿：不涉案乱码，专门测串簿 */
        { name: '商学院A.xlsx', sheetNames: ['行管'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = ls

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)
const blocks = await import('../src/core/blocks.js')
/* 模拟「页面 reload / 另一个模块实例」：mem 为空、只读 localStorage */
const freshBlocks = async () => import('../src/core/blocks.js?fresh=' + Math.random())

/* ---------------- 输出工具 ---------------- */
const j = (v, n = 1800) => JSON.stringify(v, null, 2).slice(0, n)
const sec = (t) => console.log(`\n\n========== ${t} ==========`)
const out = (label, v) => console.log(`\n--- ${label}\n${j(v)}`)
const brief = (r) => (r && r.blocks ? {
    total: r.total,
    books: r.books,
    sheets: r.sheets,
    truncated: r.truncated,
    bookRepaired: r.bookRepaired,
    note: r.note,
    n: r.blocks.length,
    sample: r.blocks.slice(0, 3)
} : r)

const call = async (name, args) => {
    try {
        return { ok: true, r: await run.__run(name, args) }
    } catch (e) {
        return { ok: false, err: String(e && e.message || e).slice(0, 400) }
    }
}

/* ================= 1. 21 张表广播写 J1 ================= */
sec('1) 21 张表广播写 J1:K2')
const w1 = await call('write_range', {
    book: '学院A', sheets: S21, address: 'J1',
    value: [['去向', '人数'], ['机关', 12], ['企业', 30]]
})
out('write 回报（前 2 张）', { ok: w1.ok, done: w1.r?.done, failed: w1.r?.failed?.length, first: w1.r?.results?.[0] })

for (const [label, book] of [['简写 学院A', '学院A'], ['全名 学院A.xlsx', '学院A.xlsx'], ['全路径', 'C:/tmp/学院A.xlsx']]) {
    const q = await call('list_blocks', { book })
    out(`list_blocks book="${book}"`, brief(q.r))
}

/* ================= 2. 跨簿总览 * ================= */
sec('2) book:"*" 跨簿（3 本簿 + 同名表）')
await call('write_range', { address: '[总表.xlsx]汇总!A1', value: [['k', 'v'], ['a', 1]] })
await call('write_range', { address: '[学院B.xlsx]思政!A1', value: [['姓名', '去向'], ['a', '机关']] })
await call('write_range', { address: '[学院B.xlsx]行管!A1', value: [['姓名', '去向'], ['b', '企业']] })
const star = await call('list_blocks', { book: '*' })
out('list_blocks book="*"', brief(star.r))
out('* 的 books/sheets 原文', { books: star.r?.books, sheets: star.r?.sheets, total: star.r?.total })

/* ================= 3. 同名表按簿区分 ================= */
sec('3) sheet:"行管" 跨簿只回该表、且带 book')
const xing = await call('list_blocks', { book: '*', sheet: '行管' })
out('list_blocks {book:"*", sheet:"行管"}', brief(xing.r))

/* ================= 4. 同簿名互为后缀 → 串簿 ================= */
sec('4) 学院A.xlsx 与 商学院A.xlsx 互为后缀')
await call('write_range', { address: '[商学院A.xlsx]行管!A1', value: [['x', 'y'], [1, 2]] })
const suff = await call('list_blocks', { book: '学院A' })
out('list_blocks book="学院A"（看 total 与 bookRepaired）', {
    total: suff.r?.total, bookRepaired: suff.r?.bookRepaired, bookNote: suff.r?.bookNote,
    sheets: suff.r?.sheets, n: suff.r?.blocks?.length
})
const xg = await call('list_blocks', { book: '学院A', sheet: '行管', limit: 50 })
out('book="学院A" + sheet="行管" 的全部块（商学院A!行管!A1:B2 是否被算进来）',
    (xg.r?.blocks || []).map((b) => `${b.book || '(无book)'}|${b.sheet}!${b.address}`))
const direct = await call('list_blocks', { book: '商学院A' })
out('对照：book="商学院A"', brief(direct.r))
/* 反过来查：商学院A 会不会也把 学院A 的 21 条吞进来 */
console.log('学院A total =', suff.r?.total, ' 单纯 学院A 应有 =', 21, '（21 张 J1:K3）')

/* ================= 5. 同址重复写 3 次 / 部分重叠 ================= */
sec('5) 同一区域写 3 次 + 部分重叠 A1:D10 vs C8:E12')
await call('write_range', { address: '[学院B.xlsx]思政!A1', value: Array.from({ length: 10 }, (_, i) => ['r' + i, 1, 2, 3]) })
for (let i = 0; i < 3; i++) {
    const w = await call('write_range', { address: '[学院B.xlsx]思政!A1', value: [['重写', i], ['x', i + 1]] })
    out(`第 ${i + 1} 次重写 A1 的两个格子（看 overlapsPrev）`, { overlapsPrev: w.r?.overlapsPrev, address: w.r?.address })
}
const cnt = await call('list_blocks', { book: '学院B', sheet: '思政' })
out('学院B!思政 的块清单（同址应只有 1 条）', brief(cnt.r))

const ov = await call('write_range', { address: '[学院B.xlsx]思政!C8', value: [['覆盖测试', 1], ['y', 2]] })
out('写 C8（与 A1:D10 部分重叠）', { address: ov.r?.address, overlapsPrev: ov.r?.overlapsPrev, overlapNote: ov.r?.overlapNote })

/* ================= 6. 跨簿同名同址 ================= */
sec('6) 学院A!行管!M1:N2 与 学院B!行管!M1:N2 同址')
await call('write_range', { address: '[学院A.xlsx]行管!M1', value: [['A簿', 1], ['a', 2]] })
await call('write_range', { address: '[学院B.xlsx]行管!M1', value: [['B簿', 1], ['b', 2]] })
const both = await call('list_blocks', { book: '*', sheet: '行管' })
out('* + sheet:"行管" 全部块', (both.r?.blocks || []).map((b) => `${b.book}|${b.sheet}!${b.address}`))

/* ================= 7. clear_range 后是否还列出 ================= */
sec('7) clear_range 清掉写过的块')
const cl = await call('clear_range', { address: '[学院A.xlsx]环工!J1:K2' })
out('clear_range 回报', { ok: cl.ok, r: cl.r })
const afterCl = await call('list_blocks', { book: '学院A' })
out('清空后 学院A 的块（环工!J1:K2 是否还在）', {
    total: afterCl.r?.total,
    hasHuanGongJ: (afterCl.r?.blocks || []).some((b) => b.sheet === '环工' && b.address === 'J1:K2')
})
/* 只清一半：A1 那格 */
await call('write_range', { address: '[学院A.xlsx]说明!A1', value: [['h1', 'h2'], [1, 2], [3, 4]] })
await call('clear_range', { address: '[学院A.xlsx]说明!A1:A1' })
const half = await call('list_blocks', { book: '学院A', sheet: '说明' })
out('清掉 A1:A1（块是 A1:B3）后', brief(half.r))

/* ================= 8. 删表 / 改名后残留 ================= */
sec('8) manage_sheet delete / rename 后块是否残留')
const del = await call('manage_sheet', { action: 'delete', book: '学院A', name: '体育', confirm: true })
out('删表 体育', { ok: del.ok, deleted: del.r?.deleted, sheets: del.r?.sheets?.length })
const afterDel = await call('list_blocks', { book: '学院A' })
out('删表后 学院A 的块', {
    total: afterDel.r?.total,
    sheets: afterDel.r?.sheets,
    tiYuInSheets: /体育/.test(afterDel.r?.sheets || '') ? '残留' : '已移除'
})
const rn = await call('manage_sheet', { action: 'rename', book: '学院A', name: '教育', newName: '教育2' })
out('改名 教育→教育2', { ok: rn.ok, r: rn.r && Object.keys(rn.r) })
const afterRn = await call('list_blocks', { book: '学院A' })
out('改名后 教育 / 教育2 的块', {
    jiaoYu: (afterRn.r?.blocks || []).filter((b) => /教育/.test(b.sheet)).map((b) => `${b.sheet}!${b.address}`)
})
/* 删表后去读这块，会发生什么 */
const dead = await call('read_range', { address: '[学院A.xlsx]体育!J1:K2' })
out('按残留块去读已删除的表', { ok: dead.ok, err: dead.err?.slice(0, 160) })

/* ================= 9. analyze_sheet 5 张表 ================= */
sec('9) analyze_sheet 广播 5 张表')
const FIVE = ['行管', '环工', '环科', '给排', '建环']
await call('write_range', {
    book: '学院A', sheets: FIVE, address: 'A1',
    value: [['姓名', '去向', '人数'], ['a', '机关', 3], ['b', '企业', 5], ['c', '机关', 7]]
})
const an = await call('analyze_sheet', {
    book: '学院A', sheets: FIVE, groupBy: '去向',
    aggs: [{ column: '人数', fn: 'sum' }], out: 'Z1'
})
out('analyze_sheet 回报（摘要）', {
    ok: an.ok, done: an.r?.done, failed: an.r?.failed?.length,
    outs: (an.r?.blocks || an.r?.results || []).slice?.(0, 5),
    err: an.err
})
const anBlocks = await call('list_blocks', { book: '学院A', sheet: '环科' })
out('环科 的块（看 tool 是否 analyze_sheet）', brief(anBlocks.r))

/* ================= 10. minutes / limit / limit:0 ================= */
sec('10) limit / minutes / limit:0')
/* 先把 学院A 的块堆到 >40：21 张表再写一块 P1 */
await call('write_range', { book: '学院A', sheets: S21.filter((s) => s !== '体育' && s !== '教育'), address: 'P1', value: [['x', 1], [2, 3]] })
const big = await call('list_blocks', { book: '学院A', limit: 200 })
out('学院A 全量（limit:200）', { total: big.r?.total, n: big.r?.blocks?.length, truncated: big.r?.truncated })
const l5 = await call('list_blocks', { book: '学院A', limit: 5 })
out('limit:5', { total: l5.r?.total, n: l5.r?.blocks?.length, truncated: l5.r?.truncated, note: l5.r?.note })
const truncNote = l5.r?.note
const l0 = await call('list_blocks', { book: '学院A', limit: 0 })
out('limit:0', { total: l0.r?.total, n: l0.r?.blocks?.length, truncated: l0.r?.truncated, note: l0.r?.note })
const lm = await call('list_blocks', { book: '学院A', limit: 1 })
out('limit:1（看 books/sheets 统计是否也被截断）', {
    total: lm.r?.total, n: lm.r?.blocks?.length, sheets: lm.r?.sheets
})
/* minutes：往共享 mem 里塞一条 2 小时前的块 */
blocks.recordBlock({
    book: '学院A.xlsx', sheet: '说明', address: 'Q1:R2', rows: 2, cols: 2,
    tool: 'write_range', label: '两小时前写的', at: Date.now() - 2 * 3600 * 1000
})
const m30 = await call('list_blocks', { book: '学院A', minutes: 30, limit: 200 })
const m30hit = (m30.r?.blocks || []).some((b) => b.address === 'Q1:R2')
const m300 = await call('list_blocks', { book: '学院A', minutes: 300, limit: 200 })
const m300hit = (m300.r?.blocks || []).some((b) => b.address === 'Q1:R2')
out('minutes:30 是否排除了 2 小时前的块 / minutes:300 是否包含', {
    m30: { total: m30.r?.total, hit: m30hit }, m300: { total: m300.r?.total, hit: m300hit }
})

/* ================= 11. 绝对引用 / 大小写 ================= */
sec('11) 绝对引用 $A$1:$D$10 与大小写')
const abs = await call('write_range', { address: '[学院B.xlsx]汇总!$A$1:$D$10', value: Array.from({ length: 10 }, () => [1, 1, 1, 1]) })
out('写 $A$1:$D$10 的回报 address', { address: abs.r?.address })
const absQ = await call('list_blocks', { book: '学院B', sheet: '汇总' })
out('回读 学院B!汇总 的块 address', (absQ.r?.blocks || []).map((b) => b.address))
const absOv = await call('write_range', { address: '[学院B.xlsx]汇总!C3:D4', value: [['z', 1], [2, 3]] })
out('再写 C3:D4（应与 A1:D10 判重叠）', { overlapsPrev: absOv.r?.overlapsPrev })
const lower = await call('write_range', { address: '[学院B.xlsx]汇总!a1:d10', value: Array.from({ length: 10 }, () => [2, 2, 2, 2]) })
out('小写 a1:d10 再写一次', { overlapsPrev: lower.r?.overlapsPrev, address: lower.r?.address })
const lowerQ = await call('list_blocks', { book: '学院B', sheet: '汇总' })
out('大小写两次写之后 学院B!汇总 的条数（应仍 1 条）', (lowerQ.r?.blocks || []).map((b) => `${b.address} ${b.size}`))

/* ================= 12. 写入失败不能留块 ================= */
sec('12) 写入失败 / 单格写入 是否留块')
const er = await call('write_range', {
    address: '[学院B.xlsx]汇总!H1:I2',
    value: [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
})
out('越界写 H1:I2 塞 3×3', { ok: er.ok, err: er.err?.slice(0, 200) })
const noSheet = await call('write_range', { address: '[学院B.xlsx]不存在的表!A1', value: [[1, 1]] })
out('写不存在的表', { ok: noSheet.ok, err: noSheet.err?.slice(0, 200) })
const erQ = await call('list_blocks', { book: '学院B', limit: 200 })
out('两次失败后 学院B 的块里有没有 H1 / 不存在的表', {
    h1: (erQ.r?.blocks || []).filter((b) => /^H1/.test(b.address)),
    ghost: (erQ.r?.blocks || []).filter((b) => /不存在/.test(b.sheet))
})
const one = await call('write_range', { address: '[学院B.xlsx]汇总!P1', value: '单格文本' })
out('单格写 P1（1×1）的回报字段', { ok: one.ok, keys: Object.keys(one.r || {}), affected: one.r?.affected })
const oneQ = await call('list_blocks', { book: '学院B', sheet: '汇总', limit: 200 })
out('单格写之后 学院B!汇总 的块', (oneQ.r?.blocks || []).map((b) => b.address))

/* ================= 13. 会话压缩 / localStorage 场景 ================= */
sec('13) localStorage 清空 / mem 清空 / quota 满 / 无 localStorage')
const before = await call('list_blocks', { book: '学院A', limit: 1 })
console.log('清空前 学院A total =', before.r?.total, ' localStorage 键存在 =', store.has('sheet_agent_blocks_v1'))

ls.clear() /* 模拟：用户清缓存 / 换端口 / reload 后 localStorage 空 */
const afterLs = await call('list_blocks', { book: '学院A', limit: 1 })
console.log('清 localStorage 后（本实例 mem 还在）total =', afterLs.r?.total)

const fb1 = await freshBlocks()
const freshA = await fb1.listBlocksDurable({ book: '学院A', limit: 1 })
console.log('清 localStorage + 新模块实例（mem 空）total =', freshA.total, ' note =', freshA.note)

/* 反过来：mem 空，localStorage 有数据 */
store.set('sheet_agent_blocks_v1', JSON.stringify({
    '学院B.xlsx': [{ id: '汇总!A1:B2', sheet: '汇总', address: 'A1:B2', rows: 2, cols: 2, tool: 'write_range', at: Date.now() }]
}))
const fb2 = await freshBlocks()
const freshB = await fb2.listBlocksDurable({ book: '学院B', limit: 5 })
console.log('mem 空 + localStorage 有数据 → total =', freshB.total, JSON.stringify(freshB.blocks?.[0] || null))

/* quota 满：写成功但落不了盘 */
quotaFull = true
const qw = await call('write_range', { book: '总表', sheets: ['说明'], address: 'D1', value: [['q1', 'q2'], ['q3', 'q4']] })
const qList = await call('list_blocks', { book: '总表', limit: 50 })
console.log('quota 满时写 2×2：write ok =', qw.ok, ' 本实例 list total =', qList.r?.total)
quotaFull = false
store.delete('sheet_agent_blocks_v1')
const fb3 = await freshBlocks()
const freshQ = await fb3.listBlocksDurable({ book: '总表', limit: 50 })
console.log('quota 满 + 新模块实例 → total =', freshQ.total, ' warning 字段 =', freshQ.warning ?? '(无)')

/* 无 localStorage 的环境 */
const savedLs = globalThis.window.localStorage
delete globalThis.window.localStorage
const noLs = await call('list_blocks', { book: '学院A', limit: 1 })
console.log('delete window.localStorage 后本实例 total =', noLs.r?.total, ' err =', noLs.err)
const fb4 = await freshBlocks()
await fb4.recordBlock({ book: '学院A.xlsx', sheet: '说明', address: 'T1:U2', rows: 2, cols: 2, tool: 'write_range' })
const noLs2 = await fb4.listBlocksDurable({ book: '学院A', limit: 5 })
console.log('无 localStorage 的新实例：recordBlock 后 total =', noLs2.total)
globalThis.window.localStorage = savedLs

/* ================= 14. list_blocks() 不传 book = 活动簿 ================= */
sec('14) list_blocks 不传 book 时用哪个簿')
blocks.clearBlocks()
const wOther = await call('write_range', { address: '[总表.xlsx]说明!A1', value: [['写在总表', 1], [2, 3]] })
out('写别本簿时 write 回报里的提醒', {
    book: wOther.r?.book, notActiveBook: wOther.r?.notActiveBook, bookWarning: wOther.r?.bookWarning
})
const noBook = await call('list_blocks', {})
const realTotal = await call('list_blocks', { book: '*' })
out('只写了 总表.xlsx 一块，list_blocks() 不传 book', { total: noBook.r?.total, book: noBook.r?.book, note: noBook.r?.note })
out('同一次 book:"*"', { total: realTotal.r?.total, books: realTotal.r?.books })

/* 拼错簿名 */
const typo = await call('list_blocks', { book: '学院A_' })
out('簿名打错一个字', { total: typo.r?.total, book: typo.r?.book, note: typo.r?.note })

/* ================= 15. truncated 提示里的 since 参数不存在 ================= */
sec('15) 提示让用 since —— 这个参数存在吗')
blocks.clearBlocks()
await call('write_range', { book: '学院B', sheets: ['行管', '思政'], address: 'A1', value: [[1, 2], [3, 4], [5, 6]] })
const sinceTry = await call('list_blocks', { book: '学院B', sheet: '行管', since: 999999999999 })
out('list_blocks({since: 未来时间戳})', { ok: sinceTry.ok, err: sinceTry.err, r: sinceTry.r })
out('截断提示的原文（第 10 段 limit:5 时给的）', truncNote)

/* ================= 16. 广播里有一张表不存在 ================= */
sec('16) 广播 3 张表，其中 1 张不存在')
blocks.clearBlocks()
const part = await call('write_range', {
    book: '学院B', sheets: ['行管', '思政', '幽灵表'], address: 'Q1',
    value: [['p', 1], [2, 3]]
})
out('广播回报', { ok: part.ok, done: part.r?.done, failed: part.r?.failed })
const partQ = await call('list_blocks', { book: '学院B', limit: 50 })
out('登记条数（应为 2，不含幽灵表）', {
    total: partQ.r?.total,
    all: (partQ.r?.blocks || []).map((b) => `${b.sheet}!${b.address}`)
})

/* ================= 17. 跨簿同名表不误报重叠 ================= */
sec('17) 商学院A!行管!A1:B2 已存在，写 学院A!行管!A1:B2 会不会误报 overlapsPrev')
await call('write_range', { address: '[商学院A.xlsx]行管!A1', value: [['s', 1], [2, 3]] })
const crossOv = await call('write_range', { address: '[学院A.xlsx]行管!A1', value: [['a', 1], [2, 3]] })
out('写 学院A!行管!A1', { overlapsPrev: crossOv.r?.overlapsPrev, book: crossOv.r?.book })
const crossQ = await call('list_blocks', { book: '学院A', sheet: '行管', limit: 50 })
out('学院A 行管 的块（别把 商学院A 的 A1:B2 算进来）',
    (crossQ.r?.blocks || []).map((b) => `${b.book || '(无book)'}|${b.address}`))

console.log('\n\n========== 结束 ==========')
