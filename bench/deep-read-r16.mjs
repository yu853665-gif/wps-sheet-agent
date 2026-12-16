/**
 * 第十六轮回归：复检（recheck）—— 改完之后的一道闸
 *
 * 真实使用里最贵的是「改完再确认一遍」：体检、脏数据、结论、对账各调一次，
 * 三次回执要自己拼，而轮次最先耗尽。recheck 把它们合成一次，只回问题摘要。
 *
 * 这一轮钉住的是「**不许静默通过**」：
 *   · 有对账差额 → ok:false，且说清差几项、差多少；
 *   · 结论对不上 → 计入问题；
 *   · 结论里根本没抽到数字（skipped）→ 也算问题，不能当「已核对」；
 *   · 某一步跑不成（表名错）→ errors 里点名是哪一步，不整块崩；
 *   · 什么都没配 → 直说「什么都没配」，而不是回一个空 ok:true。
 *
 * 运行：node bench/deep-read-r16.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [{ name: '复检.xlsx', sheetNames: ['汇总', '行管', '环工', '结论'], evaluate: true }]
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
    try { return await run.__run(name, args) } catch (e) {
        return { __error: String(e && e.message || e), __code: e && e.code }
    }
}

/* 车间：汇总 287/96，两张分表合计 202/184 —— 对不上 */
api.write('汇总!A1:B3', [['指标', '人数'], ['就业', 287], ['升学', 96]])
api.write('行管!A1:D4', [
    ['姓名', '人数', '就业率', '判定'],
    ['张三', 101, 0.91, '=IF(C2>=0.5343,"达标","未达标")'],
    ['李四', 101, 0.62, '=IF(C3>=0.5343,"达标","未达标")'],
    ['王五', 0, 0.55, '=IF(C4>=0.5343,"达标","未达标")']
])
api.write('环工!A1:D4', [
    ['姓名', '人数', '就业率', '判定'],
    ['赵六', 92, 0.88, '=IF(C2>=0.5343,"达标","未达标")'],
    ['钱七', 92, 0.64, '=IF(C3>=0.5343,"达标","未达标")'],
    ['孙八', 0, 0.51, '=IF(C4>=0.5343,"达标","未达标")']
])
api.write('结论!A1:B2', [['结论', '依据'], ['就业人数 287 人', '汇总!B2']])

const PLAN = { total: '汇总!B2:B3', partsAt: 'B2:B3', sheets: ['行管', '环工'] }

/* ------------------------------------------------------------------ */
console.log('\n[1] 对账差额：必须 ok:false，并说清差几项')
{
    const r = await call('recheck', { ranges: ['行管!A1:D4'], reconcile: PLAN })
    ok(r.ok === false, '整体判 ok:false', JSON.stringify(r.ok))
    ok(r.ran.includes('lint') && r.ran.includes('audit') && r.ran.includes('reconcile'),
        'ran 列出真跑过的检查', JSON.stringify(r.ran))
    ok(r.reconcile && r.reconcile.mismatchCount === 2, '对账 2 项差额', JSON.stringify(r.reconcile))
    ok((r.reconcile.biggestGaps || []).length >= 1 && r.reconcile.biggestGaps[0].diff !== undefined,
        '带差额明细（差多少）', JSON.stringify(r.reconcile.biggestGaps))
    ok(/对账差额/.test(r.digest || ''), 'digest 一句话点出对账差额', r.digest)
    ok(/先修/.test(r.nextHint || ''), 'nextHint 给出修理顺序', r.nextHint)
}

console.log('\n[2] 体检：写死阈值/相对引用这类隐患要冒出来')
{
    const r = await call('recheck', { ranges: ['行管!A1:D4'] })
    ok(r.lint.issues > 0, 'lint 检出问题', JSON.stringify(r.lint))
    ok(r.lint.byKind && Object.keys(r.lint.byKind).length > 0, 'byKind 分类计数', JSON.stringify(r.lint.byKind))
    ok((r.lint.top || []).length > 0 && r.lint.top[0].note, 'top 里带人话说明', JSON.stringify(r.lint.top && r.lint.top[0]))
    ok(/公式隐患/.test(r.digest || ''), 'digest 提到公式隐患', r.digest)
}

console.log('\n[3] 结论对不上 / 没抽到数：都不许当通过')
{
    const bad = await call('recheck', {
        claims: { address: '结论!A1:B2', checks: [{ label: '就业人数', range: '行管!B2' }] }
    })
    ok(bad.claims && bad.claims.mismatch === 1, '结论 287 vs 101 → mismatch', JSON.stringify(bad.claims))
    ok(/结论对不上/.test(bad.digest || ''), 'digest 点出结论对不上', bad.digest)

    /* 文字里没有数字：verify 自己会说「没比对」，recheck 不许把它吞成通过 */
    api.write('结论!A5:B5', [['升学情况', '见附表']])
    const skipped = await call('recheck', {
        claims: { address: '结论!A5:B5', checks: [{ label: '升学情况', range: '汇总!B3' }] }
    })
    ok(skipped.claims && skipped.claims.skipped === 1, '一条没抽到数 → skipped', JSON.stringify(skipped.claims))
    ok(skipped.ok === false, 'skipped 也算问题（不能静默通过）', JSON.stringify(skipped.ok))
    ok(/没比对/.test(skipped.digest || ''), 'digest 明说「没比对」', skipped.digest)
}

console.log('\n[4] 全部通过时要真的说「通过」')
{
    const r = await call('recheck', {
        ranges: ['汇总!A1:B3'],
        claims: { address: '结论!A1:B2', checks: [{ label: '就业人数', range: '汇总!B2' }] }
    })
    ok(r.ok === true, '没有问题 → ok:true', JSON.stringify({ ok: r.ok, d: r.digest }))
    ok(/全部通过/.test(r.digest || ''), 'digest 说「全部通过」', r.digest)
    ok(!r.nextHint, '通过时不给 nextHint（不制造无谓动作）', JSON.stringify(r.nextHint))
}

console.log('\n[5] 什么都没配 / 某一步失败：不许假装跑过')
{
    const empty = await call('recheck', {})
    ok(empty.ok === false && empty.ran.length === 0, '什么都没配 → ok:false', JSON.stringify({ o: empty.ok, r: empty.ran }))
    ok(/什么都没配/.test(empty.digest || ''), 'digest 说清缺什么', empty.digest)

    const broken = await call('recheck', { ranges: ['不存在的表!A1:B2'] })
    ok((broken.errors || []).length >= 1, '坏表名进 errors（不整块崩）', JSON.stringify(broken.errors))
    ok(broken.errors.some((e) => e.step === 'lint' || e.step === 'audit'), 'errors 里点名是哪一步失败的',
        JSON.stringify(broken.errors.map((e) => e.step)))
    ok(/没跑成/.test(broken.digest || ''), 'digest 提到有步骤没跑成', broken.digest)
}

console.log('\n[6] 意图路由：说「改完再确认」就能拿到 recheck')
{
    const { selectTools } = await import('../src/core/tools.js')
    for (const q of ['改完了，帮我复检一遍', '最后再确认一下有没有问题', '重新检查这张表']) {
        const names = selectTools(q).map((t) => t.function.name)
        ok(names.includes('recheck'), `「${q}」→ recheck`, names.join(','))
    }
}

/* ------------------------------------------------------------------ */
console.log(`\n结果：${pass} 通过，${failures.length} 失败`)
if (failures.length) {
    console.log('失败项：')
    for (const f of failures) console.log(`  - ${f}`)
    process.exit(1)
}
