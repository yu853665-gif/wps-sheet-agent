/**
 * 第十五轮回归：错误路径不能「静默按另一个东西执行」
 *
 * 实测里最危险的错误不是抛异常，而是「没抛异常但做了另一件事」：
 *   · reconcile 的 parts 传成字符串 → 被包成一项 → 和 total 自比 → verdict:"ok"；
 *   · write_range 的 sheets 传成字符串/数字 → 当成没传 → 只写 1 张表，其余不动；
 *   · read_range 不传 address → 静默读活动表 → 给出确定性结论；
 *   · 含数字的表名（Q1汇总）写错 → 报「不像合法的单元格地址」，让人去改地址。
 * 外加三条口径：错误要带 code、数字参数要收数字字符串、备份表名打错要区别于「没备份」。
 *
 * 运行：node bench/deep-read-r15.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '边界.xlsx', sheetNames: ['汇总', '空白', '数据', 'Q1汇总'], evaluate: true },
        { name: '另一本.xlsx', sheetNames: ['S1'], evaluate: true }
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

api.write('数据!A1:B4', [['姓名', '分数'], ['张三', 80], ['李四', 90], ['王五', 70]])
api.write('Q1汇总!A1:B2', [['指标', '值'], ['人数', 3]])

/* ------------------------------------------------------------------ */
console.log('\n[1] 参数形状不对：不能静默改成另一个语义')
{
    const r = await call('reconcile', { total: '数据!B2:B4', parts: '数据!B2:B4' })
    ok(r.__code === 'EARGS', 'reconcile.parts 传字符串 → EARGS（以前静默包成一项）', r.__error)
    ok(/数组/.test(r.__error || ''), '文案说清「要是数组」', r.__error)

    const w = await call('write_range', { address: '数据!D1', value: 'x', sheets: '数据' })
    ok(w.__code === 'EARGS' && /sheets/.test(w.__error || ''),
        'write_range.sheets 传字符串 → EARGS（以前只写 1 张表其余不动）', w.__error)
    const w2 = await call('write_range', { address: '数据!D1', value: 'x', sheets: 123 })
    ok(w2.__code === 'EARGS', 'sheets 传数字 → 也报', w2.__error)
    const okArray = await call('write_range', { address: 'E1', value: 'y', sheets: ['数据'] })
    ok(!okArray.__error, '正常的 sheets 数组照常工作', okArray.__error)
    const withSheetInAddr = await call('write_range', { address: '数据!E2', value: 'z', sheets: ['数据'] })
    ok(withSheetInAddr.__code === 'EARGS' && /不要带表名/.test(withSheetInAddr.__error || ''),
        '广播时地址里带表名 → 明确报冲突（表名由 sheets 决定）', withSheetInAddr.__error)
}

console.log('\n[2] 不传 address：必须说出「其实读了哪块」')
{
    for (const tool of ['read_range', 'profile_range', 'lint_range', 'audit_range', 'read_format']) {
        const out = await call(tool, {})
        ok(out.assumedAddress && /!/.test(out.assumedAddress),
            `${tool} 回执带 assumedAddress（实际读的区域）`, JSON.stringify(out.assumedAddress))
        ok(/没传 address/.test(out.assumedNote || ''),
            `${tool} 说明「没传 address，读的是活动表」`, out.assumedNote)
    }
    const explicit = await call('read_range', { address: '数据!A1:B2' })
    ok(!explicit.assumedAddress, '显式给了 address 就不加这段噪声', JSON.stringify(explicit.assumedAddress))
}

console.log('\n[3] 表名写错：含数字的表名不能被当成坏地址')
{
    const exact = await call('read_range', { address: 'Q1汇总' })
    ok(!exact.__error, '含数字的表名本身能读（整表模式）', exact.__error)
    const typo = await call('read_range', { address: 'Q2汇总' })
    ok(typo.__code === 'ENOSHEET', '含数字的表名写错 → ENOSHEET', JSON.stringify({ c: typo.__code, e: typo.__error }))
    ok(/Q2汇总!A1/.test(typo.__error || ''), '给出「若这是表名，写成 X!A1」', typo.__error)
    const badAddr = await call('read_range', { address: 'A1:' })
    ok(badAddr.__code === 'ERANGE' && /地址/.test(badAddr.__error || ''),
        '真正写坏的地址仍报 ERANGE（不误判成表名）', badAddr.__error)
}

console.log('\n[4] 错误要带 code（上层才能分支）')
{
    const noSheet = await call('read_range', { address: '不存在的表!A1' })
    ok(noSheet.__code === 'ENOSHEET', '表不存在 → code=ENOSHEET', JSON.stringify(noSheet.__code))
    const badArg = await call('read_range', { address: '数据!A1', maxrows: 3 })
    ok(badArg.__code === 'EARGS', '参数名拼错 → code=EARGS（文案里早写了，code 以前是空的）', JSON.stringify(badArg.__code))
    const badBook = await call('read_range', { address: 'S1!A1', book: '没有这本' })
    ok(!!badBook.__code, '簿名不存在 → 有 code', JSON.stringify(badBook.__code))
}

console.log('\n[5] 数字参数：能转就转，不能转就报')
{
    const two = await call('read_range', { address: '数据!A1:A4', maxRows: '2' })
    ok(two.rows === 2, 'maxRows:"2" 按 2 行处理（以前静默忽略、返回全部）', JSON.stringify(two.rows))
    const bad = await call('read_range', { address: '数据!A1:A4', maxRows: 'ten' })
    ok(bad.__code === 'EARGS' && /maxRows/.test(bad.__error || ''), 'maxRows:"ten" → EARGS', bad.__error)
}

console.log('\n[6] 备份表名打错 ≠ 没有备份')
{
    const noSheet = await call('restore_backup', { sheet: '不存在的表' })
    ok(noSheet.__code === 'ENOSHEET', 'sheet 不存在 → ENOSHEET', JSON.stringify({ c: noSheet.__code, e: noSheet.__error }))
    const noBackup = await call('restore_backup', {})
    ok(noBackup.__code === 'ENOBACKUP', '确实没备份 → ENOBACKUP', JSON.stringify(noBackup.__code))
}

console.log('\n[7] batch 失败步骤要能定位到「哪一步、什么类型的错」')
{
    const r = await call('batch', {
        operations: [
            { tool: 'read_range', args: { address: '数据!A1:B2' } },
            { tool: 'read_range', args: { address: '数据!A1', bogus: 1 } },
            { tool: 'read_range', args: { address: '数据!A1' } }
        ]
    })
    const bad = (r.results || []).find((x) => x.ok === false)
    ok(!!bad && bad.step === 2, '定位到第 2 步', JSON.stringify(bad && bad.step))
    ok(bad.code === 'EARGS', '失败步骤带 code', JSON.stringify(bad && bad.code))
    ok(bad.replay && bad.replay.args, '带 replay 参数（改一个字段重发即可）', JSON.stringify(bad && bad.replay))
    ok(r.partial === true && /被改动一部分/.test(r.partialNote || ''), '部分成功要说清表格已被改动', r.partialNote)
}

console.log('\n[8] 空表 / 只有表头：不许假装有结论')
{
    const rd = await call('read_range', { address: '空白' })
    ok(rd.empty === true && /不要沿用上一轮/.test(rd.emptyNote || ''), '空表读 → empty + 提醒别沿用旧结论', rd.emptyNote)
    const lint = await call('lint_range', { address: '空白' })
    ok(/没有公式/.test(lint.note || ''), '空表 lint → 说明不适用', lint.note)
    api.write('空白!A1:C1', [['甲', '乙', '丙']])
    const pf = await call('profile_range', { address: '空白!A1:C1' })
    ok(pf.headerOk !== false || pf.headerWarning, '只有表头时至少给出表头判断', JSON.stringify({ h: pf.headerOk, w: pf.headerWarning }))
}

/* ------------------------------------------------------------------ */
console.log(`\n结果：${pass} 通过，${failures.length} 失败`)
if (failures.length) {
    console.log('失败项：')
    for (const f of failures) console.log(`  - ${f}`)
    process.exit(1)
}
