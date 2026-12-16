/**
 * 第十三轮回归：写入侧「写进去了，但你看不出来」的六件事
 *
 *   1) 覆盖公式：只报「覆盖 3 格」不够，要说出哪几格是公式、下游会跟着变；
 *      被覆盖的旧值/旧公式要能当场看到（否则只能自己开 backup 才能核对）。
 *   2) 写进合并区：只有左上角能存值，必须 mergeRisk 提醒，不能 affected:6 交差。
 *   3) asText 写 "=..."：要说明这是文本不是公式（storedAsText）。
 *   4) 百分比列写 53.43 / 日期列写 20245292：写成功但显示成 5343.00% 和
 *      错误日期，必须 formatRisk 说破。
 *   5) verify:true 只抽查几行时，不能再用 ok:true 冒充「全核过」（sampled）。
 *   6) 备份要能**还原**：restore_backup 一条命令写回去；备份落同地址，
 *      公式相对引用零位移；空区不建空备份表。
 *
 * 运行：node bench/deep-read-r13.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '写.xlsx', sheetNames: ['明细', '合并', '比率', '日期', '备份源', '空白'], evaluate: true },
        { name: '无簿.xlsx', sheetNames: ['S1'], evaluate: true }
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
    try { return await run.__run(name, args) } catch (e) { return { __error: String(e && e.message || e), __code: e && e.code } }
}

/* ------------------------------------------------------------------ */
console.log('\n[1] 覆盖公式：不能只说「覆盖了 3 格」')
{
    api.write('明细!A1:C5', [
        ['项目', '数量', '小计'],
        ['甲', 2, '=B2*10'],
        ['乙', 3, '=B3*10'],
        ['丙', 4, '=B4*10'],
        ['丁', 5, '=B5*10']
    ])
    const w = await call('write_range', { address: '明细!C2:C3', value: [[99], [88]] })
    ok(w.overwritten === 2, 'overwritten 仍是 2（行为不变）', JSON.stringify(w.overwritten))
    ok(w.overwrittenFormulas && w.overwrittenFormulas.count === 2,
        '单独给出「覆盖了几格公式」', JSON.stringify(w.overwrittenFormulas))
    ok((w.overwrittenFormulas.samples || []).some((x) => x.formula === '=B2*10'),
        '给出被覆盖的公式原文（能核对、能手抄回去）', JSON.stringify(w.overwrittenFormulas && w.overwrittenFormulas.samples))
    ok(/公式/.test(w.overwriteNote || '') && /trace_formula/.test(w.overwriteNote || ''),
        '文案说清「下游会跟着变」并指向 trace_formula', w.overwriteNote)
    ok(/未备份/.test(w.overwriteNote || ''), '本次没备份时明确说出来', w.overwriteNote)
}

console.log('\n[2] 覆盖普通值：旧值当场可见')
{
    const w = await call('write_range', { address: '明细!A2:A3', value: [['改1'], ['改2']] })
    const before = w.overwrittenBefore || []
    ok(before.length === 2, '覆盖前抽样带回旧内容', JSON.stringify(before))
    ok(before.some((x) => x.cell === 'A2' && x.before === '甲'),
        '旧值是真的旧值（A2 原本是「甲」）', JSON.stringify(before))
}

console.log('\n[3] 写进合并区：必须提醒只有左上角能存')
{
    await call('merge_cells', { address: '合并!A1:C2' })
    const w = await call('write_range', { address: '合并!B1', value: '塞进合并区' })
    ok(w.mergeRisk && w.mergeRisk.count >= 1, 'mergeRisk 报出相交的合并区', JSON.stringify(w.mergeRisk))
    ok(/左上角/.test(w.mergeRiskNote || ''), '说清「只有左上角能存值」', w.mergeRiskNote)
    const title = await call('write_range', { address: '合并!A1', value: '合并标题' })
    ok(!title.mergeRisk, '往合并区左上角写一个值（写标题）不报警', JSON.stringify(title.mergeRisk))
    /* 目标区正好等于合并区、但写的是多格矩阵：真机只留左上角，必须报 */
    const exact = await call('write_range', {
        address: '合并!A1:C2',
        value: [['a', 'b', 'c'], ['d', 'e', 'f']]
    })
    ok(exact.mergeRisk && exact.mergeRisk.kind === 'exact',
        '整块矩阵正好写合并区 → kind:"exact" 也要报',
        JSON.stringify(exact.mergeRisk))
    ok(/合并/.test(exact.mergeRiskNote || '') && /merge_cells/.test(exact.mergeRiskNote || ''),
        '文案给出「先取消合并」的下一步', exact.mergeRiskNote)
}

console.log('\n[4] asText 写 "=..."：要说明这是文本')
{
    const t = await call('write_range', { address: '空白!A1', value: '=1+1', asText: true })
    ok(t.storedAsText === 1, 'storedAsText 计数', JSON.stringify(t.storedAsText))
    ok(/不会计算|文本/.test(t.storedAsTextNote || ''), '文案说清不参与计算', t.storedAsTextNote)
    const back = await call('read_range', { address: '空白!A1' })
    ok(String(back.values[0][0]) === '=1+1', '确实存成了字面文本', JSON.stringify(back.values))
    const real = await call('write_range', { address: '空白!A2', value: '=1+1' })
    ok(!real.storedAsText, '真公式不报 storedAsText', JSON.stringify(real.storedAsText))
}

console.log('\n[5] 百分比列写 53.43：必须算出「会显示成 5343.00%」')
{
    api.write('比率!A1:B3', [['专业', '就业率'], ['行管', 0.91], ['环工', 0.88]])
    await call('format_range', { address: '比率!B2:B3', format: { numberFormat: '0.00%' } })
    const w = await call('write_range', { address: '比率!B2', value: 53.43 })
    ok(w.formatRisk && w.formatRisk.kind === 'percent', 'formatRisk.kind=percent', JSON.stringify(w.formatRisk))
    ok(/5343\.00%/.test(JSON.stringify(w.formatRisk)), '算出实际会显示成 5343.00%', JSON.stringify(w.formatRisk))
    ok(/0\.5343|改写成/.test(w.formatRiskNote || ''), '给出改法（写 0.5343 或改格式）', w.formatRiskNote)
    const fine = await call('write_range', { address: '比率!B3', value: 0.88 })
    ok(!fine.formatRisk, '写 0.88 不报警（这才是百分比列该有的值）', JSON.stringify(fine.formatRisk))
}

console.log('\n[6] 日期列写数字：不能让它变成 1905 年的某天')
{
    api.write('日期!A1:A2', [['入职日期'], ['2024-01-01']])
    await call('format_range', { address: '日期!A2:A2', format: { numberFormat: 'yyyy-mm-dd' } })
    const w = await call('write_range', { address: '日期!A2', value: 2024 })
    ok(w.formatRisk && w.formatRisk.kind === 'date', 'formatRisk.kind=date', JSON.stringify(w.formatRisk))
    ok(/1905|序列值/.test(w.formatRiskNote || ''), '说清会被当成日期序列值', w.formatRiskNote)
    const txt = await call('write_range', { address: '日期!A2', value: '2024-01-01' })
    ok(!txt.formatRisk, '写日期文本不报警', JSON.stringify(txt.formatRisk))
}

console.log('\n[7] verify:true 只抽查时，不许用 ok:true 冒充全核')
{
    const vals = Array.from({ length: 40 }, (_, i) => [i + 1])
    const w = await call('write_range', { address: '空白!C1:C40', value: vals, verify: true })
    ok(w.verify && w.verify.ok === true, '抽查一致 → ok:true', JSON.stringify(w.verify))
    ok(w.verify.rowsWritten === 40, '回报写了多少行', JSON.stringify(w.verify))
    ok(w.verify.rows >= 4 && w.verify.rows < 40, '抽查行数多于首末两行、少于全部', JSON.stringify(w.verify.rows))
    ok(w.verify.sampled === true && /不代表所有行/.test(w.verify.sampledNote || ''),
        'sampled 说明「ok 只对抽到的行负责」', w.verify.sampledNote)
}

console.log('\n[8] 空区写入不该建空备份表')
{
    const w = await call('write_range', { address: '空白!E1:G3', value: [[1, 2, 3], [4, 5, 6], [7, 8, 9]], backup: true })
    ok(w.backupSkipped === true && w.backupSkipReason === 'empty',
        '目标区本来是空 → 跳过备份并说明原因', JSON.stringify({ s: w.backupSkipped, r: w.backupSkipReason }))
    ok(!w.backup, '没有生成备份表', JSON.stringify(w.backup))
    const sheets = (await call('list_sheets', {})).allSheets || []
    ok(!sheets.some((n) => String(n).startsWith('_备份_空白_')), '簿里没有多出空备份表', JSON.stringify(sheets))
}

console.log('\n[9] 有内容才备份，且备份落在同一地址')
{
    api.write('备份源!A1:C3', [['项目', '预算', '差额'], ['教学', 120, '=B2-100'], ['科研', 80, '=B3-100']])
    const w = await call('write_range', { address: '备份源!A2:C3', value: [[1, 2, 3], [4, 5, 6]], backup: true })
    ok(w.backup && w.backup.cells === 6, '6 格备份', JSON.stringify(w.backup))
    ok(w.backup.layout === 'same', '备份声明同地址摆法', JSON.stringify(w.backup && w.backup.layout))
    const bak = await call('read_range', { address: `${w.backup.sheet}!A2:C3`, formula: true })
    ok(JSON.stringify(bak.values[0]) === JSON.stringify(['教学', 120, '=B2-100']),
        '备份里是同一条公式（相对引用没被位移）', JSON.stringify(bak.values))
    ok(/restore_backup/.test(w.backupNote || ''), 'backupNote 指向 restore_backup（不是「自己复制回去」）', w.backupNote)
}

console.log('\n[10] restore_backup：一条命令还原')
{
    const w = await call('restore_backup', {})
    ok(w.restored && w.restored.address === '备份源!A2:C3', '默认按登记地址还原到原区域', JSON.stringify(w.restored))
    ok(w.changedBack > 0, '说清改回去了几格', JSON.stringify(w.changedBack))
    ok(w.from && w.from.layout === 'same', '还原来源标注摆法', JSON.stringify(w.from))
    const vals = await call('read_range', { address: '备份源!A2:C3' })
    ok(vals.values[0][0] === '教学' && vals.values[1][0] === '科研', '值确实回来了', JSON.stringify(vals.values))
    const forms = await call('read_range', { address: '备份源!C2:C3', formula: true })
    ok(JSON.stringify(forms.values) === JSON.stringify([['=B2-100'], ['=B3-100']]),
        '公式也原样回来（不是固化成了值）', JSON.stringify(forms.values))
    ok(w.verify && w.verify.ok === true, '还原后自校验通过', JSON.stringify(w.verify))
    ok(w.verify && w.verify.formulaChecked >= 2, '公式格按公式原文核对，不是拿算出来的值比', JSON.stringify(w.verify && w.verify.formulaChecked))
}

console.log('\n[11] restore_backup 的错误路径')
{
    const bad = await call('restore_backup', { backup: '_备份_不存在的表_0101-000000' })
    ok(bad.__code === 'ENOBACKUP' && /现有备份/.test(bad.__error || ''), '备份名不存在 → ENOBACKUP 并列出可用的', bad.__error)
    const wrongSize = await call('restore_backup', { to: '备份源!A2:C4' })
    ok(wrongSize.__code === 'ERANGE' && /尺寸/.test(wrongSize.__error || ''), '尺寸不符 → ERANGE', wrongSize.__error)
    /* 没有登记簿的备份（旧版/换会话）必须要求 to，不能瞎猜 A1 */
    const metas = JSON.parse(store.get('sheet_agent_backups_v1') || '{}')
    const anyName = Object.keys(metas)[0]
    ok(!!anyName, '登记簿里记下了备份 → 原表/原地址/摆法',
        JSON.stringify(metas[anyName]))
    ok(metas[anyName].layout === 'same' && metas[anyName].address === 'A2:C3',
        '登记的是原地址（不是备份表里的地址）', JSON.stringify(metas[anyName]))
}

console.log('\n[12] 备份表不污染业务视图')
{
    const ls = await call('list_sheets', {})
    ok(!(ls.sheets || []).some((n) => String(n).startsWith('_备份_')), 'list_sheets.sheets 不含备份表', JSON.stringify(ls.sheets))
    ok((ls.allSheets || []).some((n) => String(n).startsWith('_备份_')), 'allSheets 里能看到（排查时用）', JSON.stringify(ls.allSheets))
    const dry = await call('cleanup_backups', { dryRun: true })
    ok(dry.dryRun === true, 'cleanup 默认只预览', JSON.stringify(dry.dryRun))
}

console.log('\n[13] 意图路由：说「恢复」就能拿到 restore_backup')
{
    const { selectTools } = await import('../src/core/tools.js')
    const names = selectTools('刚才那步改错了，帮我恢复一下').map((t) => t.function.name)
    ok(names.includes('restore_backup'), '「恢复」命中 restore_backup', names.join(','))
    const names2 = selectTools('把备份清理一下').map((t) => t.function.name)
    ok(names2.includes('cleanup_backups'), '「清理备份」仍命中 cleanup_backups', names2.join(','))
}

console.log('\n[14] 备份表是只读的：写/分析/整块搬都要拦住或说清')
{
    const sheets = (await call('list_sheets', {})).allSheets || []
    const bak = sheets.find((n) => String(n).startsWith('_备份_'))
    ok(!!bak, '簿里有备份表可测', JSON.stringify(sheets))

    const w = await call('write_range', { address: `${bak}!A1`, value: '改备份' })
    ok(w.__code === 'EBACKUPSHEET' && /原表/.test(w.__error || ''), '往备份表写 → EBACKUPSHEET 并指向原表', w.__error)
    const f = await call('format_range', { address: `${bak}!A1:B2`, format: { bold: true } })
    ok(f.__code === 'EBACKUPSHEET', '给备份表设格式 → 也拒绝', f.__error)
    const an = await call('analyze_sheet', { sheets: [bak], groupBy: 'A' })
    ok(an.__code === 'EBACKUPSHEET' && /restore_backup/.test(an.__error || ''),
        'analyze_sheet 不接受备份表（否则结果块会写进备份）', an.__error)
    const cp = await call('copy_range', { from: `${bak}!A1:C3`, to: '备份源!H1' })
    ok(cp.fromBackup === true, 'copy_range 从备份表搬 → 标注 fromBackup', JSON.stringify(cp.fromBackup))
    ok(/restore_backup/.test(cp.fromBackupNote || '') && /原坐标/.test(cp.fromBackupNote || ''),
        '并说明「备份保留原坐标、别整块搬」', cp.fromBackupNote)
}

console.log('\n[15] verify 什么都没核时不能回 ok:true')
{
    api.write('空白!J1', [['=1+1']])
    await call('format_range', { address: '空白!J1', format: { numberFormat: '@' } })
    const w = await call('write_range', { address: '空白!J1', value: '=1+1', verify: true })
    ok(w.verify && w.verify.ok === null && w.verify.unchecked === true,
        '全是公式格 → ok:null + unchecked', JSON.stringify(w.verify))
    ok(/没做逐格核对|未做逐格/.test(w.verify.uncheckedNote || ''), '说明为什么没核', w.verify.uncheckedNote)
}

console.log('\n[16] 取样要说「取样」，别让人以为看到了全部')
{
    api.write('空白!L1:N3', [[1, 2, 3], [4, 5, 6], [7, 8, 9]])
    const w = await call('write_range', { address: '空白!L1:N3', value: [[0, 0, 0], [0, 0, 0], [0, 0, 0]] })
    ok(w.overwritten === 9, '9 格全被覆盖', JSON.stringify(w.overwritten))
    ok(w.overwrittenBefore && w.overwrittenBefore.length === 3, '只取样 3 格', JSON.stringify(w.overwrittenBefore.length))
    ok(/取样|共覆盖 9/.test(w.overwrittenBeforeNote || ''), '明说「取样 3/共 9」', w.overwrittenBeforeNote)
}

console.log('\n[17] 文本型数字要认出千分位')
{
    const r = await call('read_range', { address: '空白!P1:Q1', value: undefined })
    api.write('空白!P1:Q1', [['1,234', '1,2']])
    const rr = await call('read_range', { address: '空白!P1:Q1' })
    const nt = rr.numericText || {}
    ok(nt.count === 1, '「1,234」被认作文本型数字、「1,2」不算', JSON.stringify(nt))
}

/* ------------------------------------------------------------------ */
console.log(`\n结果：${pass} 通过，${failures.length} 失败`)
if (failures.length) {
    console.log('失败项：')
    for (const f of failures) console.log(`  - ${f}`)
    process.exit(1)
}
