/**
 * deep-read-r8.mjs —— 第八轮：公式血缘与公式体检的可信度。
 *
 * 只看两件事：**误报**（让人白改）和**漏报**（让人以为安全）。
 *
 * 运行：node bench/deep-read-r8.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
}

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '前驱', '体检', '行管'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['汇总'], evaluate: true },
        { name: '异步.xlsx', sheetNames: ['体检'], evaluate: false }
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

console.log('\n[0] 夹具')
{
    api.write('汇总!A1', Array.from({ length: 24 }, (_, i) => [i + 1]))
    api.write('前驱!A1', [['=汇总!A3']])
    api.write('前驱!A2', [['=SUM(汇总!A2:A9)']])
    api.write('前驱!A3', [['=$A$1+B1']])
    api.write('前驱!A4', [['=IF(A1>0,B1,C1)']])
    api.write('前驱!A5', [['="A1"']])
    api.write('前驱!A6', [['=INDIRECT("A"&B1)']])
    api.write('前驱!A7', [['=LOG10(A1)']])
    api.write('前驱!A8', [['=Rate1*2']])
    ok(true, '夹具写入')
}

console.log('\n[1] 前驱：不该把函数名/字符串当引用')
{
    const pre = await run.__run('trace_formula', { address: '前驱!A1:A9', mode: 'precedents' })
    const refs = (pre.refs || []).map((x) => `${x.sheet}!${x.address}`)
    ok(refs.includes('汇总!A3') && refs.includes('汇总!A2:A9'), '跨表引用解出来', JSON.stringify(refs))
    ok(!refs.some((x) => /LOG10/.test(x)), 'LOG10 不被当成 LOG 列', JSON.stringify(refs))
    ok(!refs.some((x) => /Rate1/.test(x)), '命名区域不硬解成 A1 形式', JSON.stringify(refs))

    const s = await run.__run('trace_formula', { address: '前驱!A5', mode: 'precedents' })
    ok(s.refCount === 0, '字符串 "A1" 不算引用', JSON.stringify(s.refs))

    const ind = await run.__run('trace_formula', { address: '前驱!A6', mode: 'precedents' })
    ok(ind.refCount === 1, 'INDIRECT 只算到它用到的 B1（其余靠 note 说明局限）', JSON.stringify({ n: ind.refCount }))
}

console.log('\n[2] 后继：范围/本表/跨簿')
{
    for (let i = 0; i < 21; i++) api.write(`行管!A${4 + i}`, [[`=汇总!A${3 + i}`]])
    const dep = await run.__run('trace_formula', { address: '汇总!A10', mode: 'dependents' })
    ok(dep.hitCount === 1, '单格命中：只有引用该行的那一条', String(dep.hitCount))

    const rev = await run.__run('trace_formula', { address: '汇总!A3:A23', mode: 'dependents' })
    ok(rev.hitCount === 23, '目标区域命中 21 条逐行引用 + 前驱的 2 条', String(rev.hitCount))
    const fa = (rev.fragileAlignment || [])[0] || {}
    ok(fa.rows === 21, '21 行逐行硬对齐被识别', JSON.stringify({ r: fa.rows }))
    ok(!/undefined/.test(String(fa.note)), '提示文案无占位残留', String(fa.note).slice(0, 60))

    const sheetOnly = await run.__run('trace_formula', { address: '汇总!A3:A23', mode: 'dependents', scope: 'sheet' })
    ok(sheetOnly.hitCount === 0, 'scope:sheet 只扫本表（不再误给跨表命中）', String(sheetOnly.hitCount))

    const limited = await run.__run('trace_formula', { address: '汇总!A3:A23', mode: 'dependents', maxScan: 50 })
    ok(limited.scanTruncated === true, 'maxScan 不够时明说没扫完', JSON.stringify({ s: limited.scanned }))
}

console.log('\n[3] 跨簿后继：默认只扫目标簿，scope:all 才全扫')
{
    api.write('[学院A.xlsx]汇总!A1', [[1], [2], [3]])
    api.write('体检!A1', [['=SUM([学院A.xlsx]汇总!A1:A3)']])
    const d1 = await run.__run('trace_formula', { address: '[学院A.xlsx]汇总!A1:A3', mode: 'dependents', book: '学院A' })
    ok(d1.hitCount === 1 && (d1.hits || [])[0].sheet === '体检', '默认就跨簿（找到主表里的引用）', JSON.stringify((d1.hits || [])[0]))
    const d2 = await run.__run('trace_formula', { address: '[学院A.xlsx]汇总!A1:A3', mode: 'dependents', book: '学院A', scope: 'book' })
    ok(d2.hitCount === 0, 'scope:"book" 只扫目标簿（明确限定才漏）', String(d2.hitCount))
}

console.log('\n[3b] 给了 book 却没表名：不许落到活动表')
{
    let code = ''
    try { await run.__run('trace_formula', { address: 'A1:A3', book: '学院A', mode: 'precedents' }) }
    catch (e) { code = String(e.code || e.message) }
    ok(/EARGS/.test(code), 'book + 裸地址 → EARGS（不静默查活动表）', code.slice(0, 60))
}

console.log('\n[4] 结构性变化后不再误报硬对齐')
{
    api.write('行管!A15', [[7]])
    const dep = await run.__run('trace_formula', { address: '汇总!A3:A23', mode: 'dependents' })
    ok(!(dep.fragileAlignment || []).some((x) => x.rows === 21), '中间插入常量后不再报「21 行硬对齐」', JSON.stringify(dep.fragileAlignment))
}

console.log('\n[5] lint：区间、IFERROR、阈值')
{
    const R = 21
    api.write('体检!D2', Array.from({ length: R }, (_, i) => [0.55 + i / 1000]))
    api.write('体检!G2', Array.from({ length: R }, () => [0.2]))
    api.write('体检!O2', Array.from({ length: R }, (_, i) => [`=RANK(D${i + 2},D2:D22)`]))
    api.write('体检!P2', Array.from({ length: R }, (_, i) => [`=RANK(D${i + 2},$D$2:$D$22)`]))
    api.write('体检!U2', Array.from({ length: R }, (_, i) => [`=IFERROR(D${i + 2}/0,0)`]))
    api.write('体检!V2', Array.from({ length: R }, (_, i) => [`=IFERROR(VLOOKUP(D${i + 2},$D$2:$G$22,4,0),"查无")`]))
    api.write('体检!X2', Array.from({ length: R }, (_, i) => [`=IF(D${i + 2}>=0.5343,"高","低")`]))
    api.write('体检!Y2', Array.from({ length: R }, (_, i) => [`=IF(D${i + 2}>=0.5,"高","低")`]))
    api.write('体检!Z2', Array.from({ length: R }, (_, i) => [`=IF(D${i + 2}>=100000,"大","小")`]))
    api.write('体检!AB2', Array.from({ length: R }, (_, i) => [`=IF(D${i + 2}>=0.60,"高于60%","低于60%")`]))

    const unlocked = await run.__run('lint_range', { address: '体检!O2:O22' })
    ok(unlocked.byKind.relativeRange === 1 && unlocked.issues[0].cells === 21, '未锁区间：21 条聚合成 1 条', JSON.stringify(unlocked.byKind))
    const locked = await run.__run('lint_range', { address: '体检!P2:P22' })
    ok(locked.issueCount === 0, '已锁区间不报', JSON.stringify(locked.byKind))

    const swallowed = await run.__run('lint_range', { address: '体检!U2:U22' })
    ok(swallowed.byKind.swallowedError === 1, 'IFERROR(...,0) 报吞错', JSON.stringify(swallowed.byKind))
    const lookup = await run.__run('lint_range', { address: '体检!V2:V22' })
    ok(!lookup.byKind.swallowedError, 'IFERROR(...,"查无") 不误报（VLOOKUP 里的 ,0 不算）', JSON.stringify(lookup.byKind))

    const hard = await run.__run('lint_range', { address: '体检!X2:X22' })
    const h0 = (hard.issues || []).find((x) => x.kind === 'hardcodedThreshold')
    ok(h0 && h0.literal === '0.5343' && h0.severity === 'high', '小数阈值 high', JSON.stringify(h0 && { s: h0.severity }))
    const simple = await run.__run('lint_range', { address: '体检!Y2:Y22' })
    ok(simple.issueCount === 0, '0.5 这种整数阈值不报', JSON.stringify(simple.byKind))
    const integer = await run.__run('lint_range', { address: '体检!Z2:Z22' })
    const i0 = (integer.issues || []).find((x) => x.kind === 'hardcodedThreshold')
    ok(i0 && i0.severity === 'info', '整数业务常量降级为 info', JSON.stringify(i0 && { s: i0.severity, l: i0.literal }))

    const short = await run.__run('lint_range', { address: '体检!AB2:AB22' })
    const s0 = (short.issues || []).find((x) => x.kind === 'hardcodedThreshold')
    ok(s0 && s0.literal === '0.60' && s0.cells === 21, '0.60 这种两位小数也要报（不再只看有效数字个数）', JSON.stringify(s0 && { l: s0.literal, c: s0.cells }))
}

console.log('\n[6] lint：死分支（静态代入 + 修数据后消失）')
{
    const R = 21
    api.write('体检!N2', Array.from({ length: R }, (_, i) =>
        [`=IF(AND(D${i + 2}>=0.5343,G${i + 2}>=0.3516),"双高",IF(OR(D${i + 2}>=0.6,G${i + 2}>=0.9),"高","低"))`]))
    const dead = await run.__run('lint_range', { address: '体检!N2:N22' })
    const d0 = (dead.issues || []).find((x) => x.kind === 'deadBranch')
    ok(d0 && d0.cells === 21 && /AND/.test(d0.condition), '死分支聚合成 1 条（cells:21）', JSON.stringify(d0 && { c: d0.cells }))

    api.write('体检!G2', Array.from({ length: R }, () => [0.5]))
    const fixed = await run.__run('lint_range', { address: '体检!N2:N22' })
    /* 内层 OR(D>=0.6,G>=0.9) 仍然是死分支（D<0.6、G=0.5）—— 只断言 AND 那条消失 */
    ok(!(fixed.issues || []).some((x) => x.kind === 'deadBranch' && /AND/.test(x.condition || '')),
        'G 列有值后 AND 不再报死分支（内层 OR 仍该报）', JSON.stringify(fixed.byKind))
}

console.log('\n[7] lint：没公式 / 未求值')
{
    api.write('体检!AA1', [['a', 'b'], [1, 2]])
    const none = await run.__run('lint_range', { address: '体检!AA1:AB2' })
    ok(none.formulaCells === 0 && /没有公式/.test(none.note || ''), '全常量区域明说「lint 不适用」', String(none.note))

    api.write('[异步.xlsx]体检!D2', Array.from({ length: 21 }, () => ['=0.7']))
    api.write('[异步.xlsx]体检!G2', Array.from({ length: 21 }, () => ['=0.25']))
    api.write('[异步.xlsx]体检!N2', Array.from({ length: 21 }, (_, i) =>
        [`=IF(AND(D${i + 2}>=0.5343,G${i + 2}>=0.3516),"双高","")`]))
    const asyncLint = await run.__run('lint_range', { address: '[异步.xlsx]体检!N2:N22' })
    ok(asyncLint.deadBranchSkipped === true && /跳过/.test(asyncLint.deadBranchNote || ''),
        '未求值时明说「跳过」而不是「没发现问题」', JSON.stringify({ skip: asyncLint.deadBranchSkipped }))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join('；')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
