/**
 * 第十四轮回归：对账（勾稽）
 *
 * 真实场景：汇总表说「就业 287」，7 张分表加起来是 281。
 * 这种错不会报错，只会让人拿错数去汇报；而汇总格往往是
 * `=COUNTA(INDIRECT("'"&$A3&"'!A:A"))-1`，血缘根本查不到。
 * 所以对账不能靠「公式引用了谁」，只能靠「汇总数 vs 分项之和」。
 *
 *   1) 纵向一列：逐项给出 汇总/合计/差额，异常项按差额排序。
 *   2) 横向一行同样支持（指标横着排的表）。
 *   3) 长度不一致 / 二维块 → 明确报错，不硬算。
 *   4) 简写：partsAt + sheets / sheetNamesFrom（对应 INDIRECT 拼表名的写法）。
 *   5) 漏表：表名不存在时直说，这是「对不上」最常见的原因。
 *   6) 非数字格（"—"、"/"）跳过并计数，不让它悄悄把合计变小。
 *
 * 运行：node bench/deep-read-r14.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [{ name: '就业.xlsx', sheetNames: ['汇总', '行管', '环工', '思政', '对照'], evaluate: true }]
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

let pass = 0
const failures = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) } else {
        failures.push(name)
        console.log(`  ✗ ${name} — ${detail === undefined ? '' : String(detail).slice(0, 240)}`)
    }
}
const call = async (name, args) => {
    try { return await run.__run(name, args) } catch (e) { return { __error: String(e && e.message || e), __code: e && e.code } }
}

api.write('汇总!A1:B5', [['指标', '人数'], ['就业', 287], ['升学', 96], ['待就业', 41], ['合计', 424]])
api.write('行管!A1:B4', [['指标', '人数'], ['就业', 101], ['升学', 33], ['待就业', 12]])
api.write('环工!A1:B4', [['指标', '人数'], ['就业', 92], ['升学', 30], ['待就业', 9]])
api.write('思政!A1:B4', [['指标', '人数'], ['就业', 88], ['升学', 28], ['待就业', 15]])

/* ------------------------------------------------------------------ */
console.log('\n[1] 纵向一列：汇总 vs 分项之和')
{
    const r = await call('reconcile', {
        total: '汇总!B2:B4',
        parts: ['行管!B2:B4', '环工!B2:B4', '思政!B2:B4']
    })
    ok(r.verdict === 'mismatch', '判为对不上', JSON.stringify(r.verdict))
    ok(r.compared === 3 && r.mismatchCount === 3, '逐项比对 3 项', JSON.stringify({ c: r.compared, m: r.mismatchCount }))
    const employment = (r.rows || [])[0]
    ok(employment.label === '就业', '标签取自汇总区左一列（就业）', JSON.stringify(employment.label))
    ok(employment.total === 287 && employment.computed === 281, '287 vs 281 算对', JSON.stringify(employment))
    ok(employment.diff === -6, '差额 -6（分项少了 6 人）', JSON.stringify(employment.diff))
    ok(r.biggestGaps && r.biggestGaps[0].diff === -6, '差额最大的排在最前', JSON.stringify(r.biggestGaps))
    ok(/就业/.test(r.biggestNote || '') && /287/.test(r.biggestNote || ''),
        '一句话说清「哪一项差多少」', r.biggestNote)
}

console.log('\n[2] 单格对账（合计 vs 各表合计）')
{
    const r = await call('reconcile', { total: '汇总!B5', parts: ['行管!B4', '环工!B4', '思政!B4'] })
    ok(r.compared === 1, '只比一项', JSON.stringify(r.compared))
    ok(r.rows[0].label === '合计', '标签是「合计」', JSON.stringify(r.rows[0].label))
    ok(r.rows[0].total === 424 && r.rows[0].computed === 36, '424 vs 36', JSON.stringify(r.rows[0]))
}

console.log('\n[3] 对得上时必须是 ok；自己跟自己比必须被戳穿')
{
    /* 分项和汇总同一块：必然「对得上」，但那是照镜子，不是对账 */
    const self = await call('reconcile', { total: '行管!B2', parts: ['行管!B2'] })
    ok(self.selfCompare === true && self.verdict === undefined,
        'parts 指向 total 自己 → selfCompare，不给「对得上」',
        JSON.stringify({ s: self.selfCompare, v: self.verdict }))
    ok(/自己跟自己比|照镜子|没有核对意义/.test(self.note || ''), '说清为什么没有意义', self.note)

    /* 真的对得上：另建一张数值相同的表 */
    api.write('对照!A1:B4', [['指标', '人数'], ['就业', 101], ['升学', 33], ['待就业', 12]])
    const r2 = await call('reconcile', { total: '行管!B2:B4', parts: ['对照!B2:B4'], tolerance: 0 })
    ok(r2.verdict === 'ok' && r2.mismatchCount === 0, '数值一致 → ok（容差 0）', JSON.stringify(r2.verdict))
    ok(r2.rows.every((x) => x.status === 'ok'), '每一项都是 ok', JSON.stringify(r2.rows.map((x) => x.status)))

    /* parts 传字符串必须报错（以前会被静默包成一项） */
    const bad = await call('reconcile', { total: '行管!B2:B4', parts: '对照!B2:B4' })
    ok(bad.__code === 'EARGS' && /数组/.test(bad.__error || ''), 'parts 传字符串 → EARGS（不再静默包成一项）', bad.__error)
}

console.log('\n[4] 形状不一致：报错而不是硬算')
{
    const bad = await call('reconcile', { total: '汇总!B2:B4', parts: ['行管!B2:B3'] })
    ok(bad.ok === false && (bad.shapeErrors || []).length === 1, '长度不一致进 shapeErrors', JSON.stringify(bad.shapeErrors))
    ok(/长度|对齐/.test((bad.shapeErrors || [{}])[0].error || ''), '错误文案说得清是长度问题', JSON.stringify(bad.shapeErrors))
    const twoD = await call('reconcile', { total: '汇总!A1:B4', parts: ['行管!B2:B2'] })
    ok(twoD.__code === 'EARGS' && /二维/.test(twoD.__error || ''), '二维块拒绝并给改法', twoD.__error)
    const noParts = await call('reconcile', { total: '汇总!B2:B4' })
    ok(noParts.__code === 'EARGS', '没给分项 → EARGS', noParts.__error)
    const badOp = await call('reconcile', { total: '汇总!B2', parts: ['行管!B2'], op: 'avg' })
    ok(badOp.__code === 'EARGS' && /sum|count/.test(badOp.__error || ''), '不认识的 op 列出可用值', badOp.__error)
}

console.log('\n[5] 简写：21 张表不用写 21 个地址')
{
    const bySheets = await call('reconcile', {
        total: '汇总!B2:B4', partsAt: 'B2:B4', sheets: ['行管', '环工', '思政']
    })
    ok(bySheets.parts && bySheets.parts.length === 3, 'parts 自动展开成 3 个', JSON.stringify(bySheets.parts))
    ok(bySheets.parts[0] === '行管!B2:B4', '展开的是「表名!地址」', JSON.stringify(bySheets.parts[0]))
    ok(bySheets.rows[0].computed === 281, '结果与手写地址一致', JSON.stringify(bySheets.rows[0]))

    api.write('汇总!A8:A10', [['行管'], ['环工'], ['思政']])
    const byCol = await call('reconcile', {
        total: '汇总!B2:B4', partsAt: 'B2:B4', sheetNamesFrom: '汇总!A8:A10'
    })
    ok(byCol.parts && byCol.parts.length === 3, '表名写在单元格里也能展开（INDIRECT 那种写法）',
        JSON.stringify(byCol.parts))
    ok(byCol.rows[0].computed === 281, '结果一致', JSON.stringify(byCol.rows[0]))
}

console.log('\n[6] 漏表：直说哪张表不存在')
{
    const r = await call('reconcile', { total: '汇总!B2:B4', partsAt: 'B2:B4', sheets: ['行管', '环境'] })
    ok(r.ok === false && JSON.stringify(r.missingSheets) === JSON.stringify(['环境']),
        'missingSheets 指出「环境」', JSON.stringify(r.missingSheets))
    ok(/不存在/.test(r.note || '') && /漏表/.test(r.note || ''), '文案点出「漏表正是对不上的常见原因」', r.note)
}

console.log('\n[7] 非数字格：跳过并计数，不悄悄变小')
{
    api.write('思政!B4', [['—']])
    const r = await call('reconcile', {
        total: '汇总!B2:B4',
        parts: ['行管!B2:B4', '环工!B2:B4', '思政!B2:B4']
    })
    ok(r.nonNumeric >= 1, '非数字格被计数（"—"）', JSON.stringify(r.nonNumeric))
    ok(/跳过/.test(r.nonNumericNote || ''), '说明已按空值跳过', r.nonNumericNote)
    ok(r.rows[2].computed === 21, '待就业 = 12+9（"—" 不计）', JSON.stringify(r.rows[2]))
}

console.log('\n[8] 横向一行：指标横着排也能对')
{
    api.write('汇总!D1:H2', [['就业', '升学', '待就业', '出国', '创业'], [287, 96, 41, 12, 3]])
    api.write('行管!D1:H2', [['就业', '升学', '待就业', '出国', '创业'], [101, 33, 12, 4, 1]])
    const r = await call('reconcile', { total: '汇总!D2:H2', parts: ['行管!D2:H2'] })
    ok(r.compared === 5, '一行 5 个指标逐项比', JSON.stringify(r.compared))
    ok(r.rows[0].label === '就业', '标签取上一行', JSON.stringify(r.rows[0].label))
    ok(r.rows[0].total === 287 && r.rows[0].computed === 101, '逐列对齐', JSON.stringify(r.rows[0]))
    ok(r.mismatchCount === 5, '5 项全不一致（只有一张分表）', JSON.stringify(r.mismatchCount))
}

console.log('\n[9] 意图路由：原话里没有「对账」也要能拿到工具')
{
    const { selectTools } = await import('../src/core/tools.js')
    for (const q of ['汇总的人数跟各专业加起来对不上', '帮我勾稽一下总数', '汇总表和分表差了几个']) {
        const names = selectTools(q).map((t) => t.function.name)
        ok(names.includes('reconcile'), `「${q}」→ reconcile`, names.join(','))
    }
}

/* ------------------------------------------------------------------ */
console.log(`\n结果：${pass} 通过，${failures.length} 失败`)
if (failures.length) {
    console.log('失败项：')
    for (const f of failures) console.log(`  - ${f}`)
    process.exit(1)
}
