/**
 * multi-sheet.mjs —— 21 张同构表的一站式分析基准
 *
 * 目的：验证「多表批处理」在规模下的表现 —— 轮次（1 次调用）、耗时、
 * 以及回报体积（21 张表的摘要要能塞进 7K 上下文）。
 *
 * 运行：node bench/multi-sheet.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { estimateTokens } from '../src/core/budget.js'
const names = Array.from({ length: 21 }, (_, i) => `专业${String(i + 1).padStart(2, '0')}`)
const wps = makeWpsApp({ workbooks: [{ name: '薪酬大表.xlsx', sheetNames: [...names, '汇总'], evaluate: true }] })
globalThis.window = wps.window
const api = (await import('../src/core/sheet.js')).default
const qu = ['机关', '企业', '升学', '待业', '基层']
for (const n of names) {
    const rows = [[`${n}去向`, null, null, null], ['序号', '姓名', '去向', '人数']]
    for (let i = 0; i < 200; i++) rows.push([i + 1, `姓名${i}`, qu[i % 5], (i % 9) + 1])
    api.write(`${n}!A1`, rows)
}
const t0 = Date.now()
const r = api.analyzeSheets(names, { address: 'A1:D202', header: 2, groupBy: '去向', aggs: [{ column: '人数', fn: 'sum', as: '合计' }], out: 'J1' })
const ms = Date.now() - t0
console.log('ms', ms, 'ok', r.ok, 'done', r.done, 'rows', r.totalRows, 'groups', r.totalGroups)
console.log('result tokens', estimateTokens(JSON.stringify(r)))
console.log(r.summary.slice(0, 3))
const t1 = Date.now()
const r2 = api.analyzeSheets(names, { address: 'A1:D202', header: 2, groupBy: '去向', aggs: [{ column: '人数', fn: 'sum', as: '合计' }], out: '汇总!A1' })
console.log('stack ms', Date.now() - t1, 'ok', r2.ok, 'out', r2.out, 'tokens', estimateTokens(JSON.stringify(r2)))
console.log('汇总前3行', JSON.stringify(api.read('汇总!A1:C3').values))
