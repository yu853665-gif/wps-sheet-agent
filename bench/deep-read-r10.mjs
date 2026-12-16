/**
 * deep-read-r10.mjs —— 第十轮：端到端「看清一本簿」。
 *
 * 冷启动，一本 8 张表的簿：1 张依赖源 + 5 张同构专业表 + 1 张 20 列分析宽表
 * + 1 张结论表。用最少的调用回答四个问题：
 *   1) 这簿里有什么、哪些表表头在第 3 行
 *   2) 公式区有哪些雷（常量阈值 / 死分支）
 *   3) 改「汇总」会波及谁（逐行硬对齐）
 *   4) 底部手写结论哪几条是错的
 * 然后改一处，再验一遍。
 *
 * 运行：node bench/deep-read-r10.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
let calls = 0
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 240)}`}`) }
}

const store = new Map()
const src = ['行管', '环工', '思政', '法学', '英语']
const wps = makeWpsApp({
    workbooks: [{
        name: '就业分析.xlsx',
        sheetNames: ['汇总', '各专业分析', ...src, '结论'],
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
const call = async (name, args) => { calls++; return run.__run(name, args) }

console.log('\n[0] 夹具：8 张表')
{
    api.write('汇总!A1', [['序号', '专业', '人数', '签约率', '升学率', '均值']])
    for (let i = 0; i < 21; i++) {
        api.write(`汇总!A${2 + i}`, [[i + 1, `专业${i + 1}`, 100 + i, 0.5 + i / 1000, 0.42 + i / 1000, null]])
    }
    api.write('汇总!D24', [['=AVERAGE(D2:D22)', '=AVERAGE(E2:E22)']])

    /* 各专业分析：合并标题 + 副标题 + 第 3 行表头 + 逐行硬对齐 + 常量阈值 */
    api.write('各专业分析!A1:N1', [['各专业就业质量分析']])
    api.range('各专业分析!A1').ws.Range('A1:N1').Merge()
    api.write('各专业分析!A2', [['（数据截至 12 月）']])
    api.write('各专业分析!A3', [['序号', '专业', '人数', '签约率', '升学率', '甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '类型']])
    for (let i = 0; i < 21; i++) {
        api.write(`各专业分析!A${4 + i}`, [[
            `=汇总!A${2 + i}`, `=汇总!B${2 + i}`, `=汇总!C${2 + i}`, `=汇总!D${2 + i}`, `=汇总!E${2 + i}`,
            1, 2, 3, 4, 5, 6, 7, 8,
            `=IF(AND(D${4 + i}>=0.5343,G${4 + i}>=0.3516),"双高",IF(OR(D${4 + i}>=0.9,G${4 + i}>=0.9),"高","低"))`
        ]])
    }

    /* 结论：6 条，2 条故意错（升学率区间、签约率区间） */
    api.write('结论!A1', [
        ['升学率 42.0%–44.0%'],
        ['升学率 41.9%–51.9%'],
        ['签约率 50.0%–52.0%'],
        ['签约率 54.1%–66.3%'],
        ['专业数 21 个'],
        ['人数合计 2520 人']
    ])
    ok(api.read('各专业分析!A1').values[0][0] === '各专业就业质量分析', '夹具：合并标题')
}

console.log('\n[1] 一次摸底：几张表')
{
    const ls = await call('list_sheets', { compact: true })
    ok(ls.count === 8 && ls.sheets.length === 8, '一次调用拿到 8 个表名', JSON.stringify(ls.sheets))
    ok((ls.sizes || []).length === 8 && ls.sizes.every((x) => x.used), 'compact 同时给出各表规模（不必再调一次）', JSON.stringify((ls.sizes || []).slice(0, 2)))
}

console.log('\n[2] 一次确认：哪些表表头在第 3 行')
{
    const an = await call('analyze_sheet', { sheets: ['各专业分析'], groupBy: '类型', address: 'A3:N24', header: 3, out: 'P1' })
    ok(an.ok === true && (an.results || [])[0].headerRow === 3, 'header:3 生效并回 headerRow', JSON.stringify((an.results || [])[0]))
    ok((an.results || [])[0].headerMode === 'absolute', 'headerMode=absolute（可核对）', JSON.stringify((an.results || [])[0]))
}

console.log('\n[2b] 一次体检顺带看清「哪些表有合并标题」')
{
    const many = await call('audit_range', { addresses: ['各专业分析!A1:N3', '汇总!A1:F3'], header: 3 })
    const hit = (many.bySheet || []).find((x) => x.sheet === '各专业分析')
    ok(hit && hit.mergeCount >= 1 && (hit.merges || []).some((m) => /^A1:/.test(m)), 'bySheet 带合并区（不必逐表 read_format）', JSON.stringify(hit))
    const plain = (many.bySheet || []).find((x) => x.sheet === '汇总')
    ok(plain && !plain.mergeCount, '没有合并区的表不误报', JSON.stringify(plain))
}

console.log('\n[3] 一次体检：常量阈值 + 死分支')
{
    const lint = await call('lint_range', { address: '各专业分析!N4:N24' })
    ok(lint.byKind.hardcodedThreshold === 2, '两个常量阈值', JSON.stringify(lint.byKind))
    ok(lint.byKind.deadBranch >= 1, '至少一个死分支', JSON.stringify(lint.byKind))
    ok((lint.issues || []).some((x) => x.kind === 'deadBranch' && x.cells === 21), '死分支聚合 21 格', JSON.stringify((lint.issues || []).find((x) => x.kind === 'deadBranch')))
}

console.log('\n[4] 一次血缘：排序会波及谁')
{
    const dep = await call('trace_formula', { address: '汇总!A2:A22', mode: 'dependents' })
    ok(dep.hitCount >= 21, '找到 21 行逐行引用', String(dep.hitCount))
    const fa = (dep.fragileAlignment || [])[0] || {}
    ok(fa.rows === 21 && /逐行硬对齐/.test(fa.note || ''), '点名逐行硬对齐', JSON.stringify({ r: fa.rows }))
    /* 只查单列会漏掉同行其它列：必须有提示 */
    const narrow = await call('trace_formula', { address: '汇总!D2:D22', mode: 'dependents' })
    ok(narrow.otherColumnHits >= 1 && /其它列/.test(narrow.otherColumnNote || ''), '单列查询提示「同行其它列还有 N 条」', JSON.stringify({ n: narrow.otherColumnHits }))
}

console.log('\n[5] 一次核对：结论哪几条错')
{
    const vc = await call('verify_text_claims', {
        address: '结论!A1:A6',
        checks: [
            { label: '升学率', range: '各专业分析!E4:E24' },
            { label: '签约率', range: '各专业分析!D4:D24' }
        ]
    })
    const bad = (vc.mismatches || []).filter((x) => x.status === 'mismatch')
    ok(bad.length === 2, '正好指出 2 条错的', JSON.stringify(bad.map((x) => [x.cell, x.claimed, x.actual])))
    ok(bad.every((x) => ['A2', 'A4'].includes(x.cell)), '定位到 A2 与 A4', JSON.stringify(bad.map((x) => x.cell)))
    ok(bad.every((x) => /%$/.test(String(x.actual))), 'actual 与结论同单位（百分比不写成 0.5x）', JSON.stringify(bad.map((x) => x.actual)))
}

console.log('\n[6] 一次版式：A1 是不是合并区')
{
    const fmt = await call('read_format', { address: '各专业分析!A1:T3' })
    ok((fmt.merges || []).includes('A1:N1'), 'A1:N1 合并区可见', JSON.stringify(fmt.merges))
}

console.log('\n[7] 改一处：阈值改成引用合计行')
{
    const w = await call('write_range', {
        address: '各专业分析!N4:N24',
        value: Array.from({ length: 21 }, (_, i) =>
            [`=IF(AND(D${4 + i}>=汇总!$D$24,G${4 + i}>=汇总!$G$24),"双高",IF(OR(D${4 + i}>=0.9,G${4 + i}>=0.9),"高","低"))`])
    })
    ok(w.ok !== false && w.affected === 21, '21 格改写成功', JSON.stringify({ a: w.affected }))

    const again = await call('lint_range', { address: '各专业分析!N4:N24' })
    ok(!again.byKind.hardcodedThreshold, '硬编码阈值消失', JSON.stringify(again.byKind))

    const dep = await call('trace_formula', { address: '汇总!D24', mode: 'dependents', sheets: ['各专业分析'] })
    ok(dep.hitCount === 21, '阈值现在依赖 汇总!D24（21 条）', String(dep.hitCount))
}

console.log('\n[7b] 批量改公式也要能「改前留底、改后可验」')
{
    api.write('各专业分析!P1:P5', [['=N1&"旧"'], ['=N2&"旧"'], ['=N3&"旧"'], ['=N4&"旧"'], ['=N5&"旧"']])
    const f = await call('fill_formula', { address: '各专业分析!P1:P5', template: '=N1&"新"' })
    ok(f.overwritten === 5 && (f.overwrittenBefore || []).length >= 3, '覆盖前公式随回执返回', JSON.stringify(f.overwrittenBefore))
    ok((f.previewRows || []).length === 2 && f.previewRows[1].cell === 'P5', '给出首末行公式预览', JSON.stringify(f.previewRows))
}

console.log('\n[8] 总账')
{
    console.log(`  调用次数：${calls}`)
    ok(calls <= 13, '整条链 ≤13 次调用', String(calls))
    ok(api.read('各专业分析!N4', { formula: true }).values[0][0] === '=IF(AND(D4>=汇总!$D$24,G4>=汇总!$G$24),"双高",IF(OR(D4>=0.9,G4>=0.9),"高","低"))',
        '最终公式原文可核对', String(api.read('各专业分析!N4', { formula: true }).values[0][0]))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join('；')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败（整条链 ${calls} 次调用）`)
}
