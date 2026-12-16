/**
 * probe-r7.mjs —— 表头口径一致性实测（真实用户视角）
 *
 * 目标：一张「上方有大标题、表头不在第 1 行」的表，四类会用到表头的工具
 * （audit_range / analyze_sheet / profile_range / verify_text_claims）对表头的理解
 * 是否一致；取错时会不会喊出来。只读证据，不修 bug。
 *
 * 运行：node bench/probe-r7.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const SHEETS = ['报表', '双标题', '重名', '合并表头', '数字表头', '空格表头', '无表头', '多表A', '多表B', '汇总']
const wps = makeWpsApp({
    workbooks: [{ name: '总表.xlsx', sheetNames: SHEETS, evaluate: true }]
})
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => store.set(k, String(v))
}

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

const log = (label, v) => console.log(`\n### ${label}\n` + JSON.stringify(v).slice(0, 1600))
const errText = (e) => String((e && e.message) || e)
const calls = []
const call = async (name, tool, args) => {
    try {
        const r = await run.__run(tool, args)
        calls.push({ name, tool, ok: true })
        return { ok: true, r }
    } catch (e) {
        calls.push({ name, tool, ok: false, err: errText(e) })
        return { ok: false, err: errText(e) }
    }
}

/* 只保留与「表头口径」相关的字段，避免被长输出淹掉 */
const auditView = (r) => r && {
    headerRow: r.headerRow, headerRel: r.headerRel, headerMode: r.headerMode,
    headerWarning: r.headerWarning, headerNote: r.headerNote, headerAuto: r.headerAuto,
    header: r.header,
    colHeaders: (r.columns || []).map((c) => `${c.col}=${c.header}`),
    clean: r.clean
}
const analyzeView = (r) => r && {
    headerWarnings: r.headerWarnings,
    results: (r.results || []).map((x) => ({
        sheet: x.sheet, headerRow: x.headerRow, headerRel: x.headerRel,
        headerMode: x.headerMode, headerWarning: x.headerWarning, out: x.out
    })),
    groups: (r.results || []).map((x) => x.top),
    failed: r.failed && r.failed.map((f) => `${f.sheet}: ${String(f.error).split('\n')[0]}`)
}
const profileView = (r) => r && {
    headerRow: r.headerRow, headerAuto: r.headerAuto, headerNote: r.headerNote,
    names: (r.columns || []).map((c) => `${c.col}=${c.name === undefined ? '<无name键>' : c.name}`),
    firsts: (r.columns || []).map((c) => `${c.col}首值=${c.first}(filled${c.filled})`),
    hasWarn: ('headerWarning' in r),
    emptyCols: r.emptyCols
}

/* ============================================================
 * 种子数据
 * ============================================================ */
console.log('===== 写入种子数据 =====')

// 报表：第1行合并大标题，第2行空，第3行表头，第4行起数据（A:E）
await run.__run('write_range', {
    address: '[总表.xlsx]报表!A1', value: [
        ['XX学院2026届毕业生就业情况统计表'],
        [],
        ['序号', '姓名', '学院', '去向', '人数'],
        [1, '张三', '行管', '签约', 3],
        [2, '李四', '环工', '升学', 5],
        [3, '王五', '行管', '签约', 4],
        [4, '赵六', '思政', '待定', 2],
        [5, '钱七', '行管', '签约', 6]
    ]
})
await run.__run('merge_cells', { address: '[总表.xlsx]报表!A1:E1' })
await run.__run('write_range', { address: '[总表.xlsx]报表!J2', value: [['签约合计 20 人']] })

// 双标题：第1行大标题、第2行副标题，第3行表头
await run.__run('write_range', {
    address: '[总表.xlsx]双标题!A1', value: [
        ['总标题：就业质量报告'],
        ['副标题：2026 届 · 截至 9 月'],
        ['序号', '姓名', '学院', '去向', '人数'],
        [1, '甲', '行管', '签约', 3],
        [2, '乙', '环工', '升学', 5],
        [3, '丙', '行管', '签约', 4],
        [4, '丁', '思政', '待定', 2]
    ]
})
await run.__run('merge_cells', { address: '[总表.xlsx]双标题!A1:E1' })
await run.__run('merge_cells', { address: '[总表.xlsx]双标题!A2:E2' })

// 重名：表头有两个「人数」，两列数值不同
await run.__run('write_range', {
    address: '[总表.xlsx]重名!A1', value: [
        ['重名表'],
        [],
        ['序号', '姓名', '学院', '去向', '人数', '人数'],
        [1, '张三', '行管', '签约', 3, 99],
        [2, '李四', '环工', '升学', 5, 88],
        [3, '王五', '行管', '签约', 4, 77],
        [4, '赵六', '思政', '待定', 2, 66]
    ]
})
await run.__run('merge_cells', { address: '[总表.xlsx]重名!A1:F1' })

// 合并表头：E3:F3 合并成「人数」，F 无独立列名
await run.__run('write_range', {
    address: '[总表.xlsx]合并表头!A1', value: [
        ['合并表头样本'],
        [],
        ['序号', '姓名', '学院', '去向', '人数', null],
        [1, '张三', '行管', '签约', 3, 100],
        [2, '李四', '环工', '升学', 5, 200],
        [3, '王五', '行管', '签约', 4, 300],
        [4, '赵六', '思政', '待定', 2, 400]
    ]
})
await run.__run('merge_cells', { address: '[总表.xlsx]合并表头!A1:F1' })
await run.__run('merge_cells', { address: '[总表.xlsx]合并表头!E3:F3' })

// 数字表头：年份当列名
await run.__run('write_range', {
    address: '[总表.xlsx]数字表头!A1', value: [
        ['分年度在校生'],
        [],
        [2024, 2025, 2026, '合计'],
        [10, 20, 30, 60],
        [11, 21, 31, 63],
        [12, 22, 32, 66]
    ]
})
await run.__run('merge_cells', { address: '[总表.xlsx]数字表头!A1:D1' })

// 空格表头：首尾空格 + 换行
await run.__run('write_range', {
    address: '[总表.xlsx]空格表头!A1', value: [
        ['空格表头'],
        [],
        [' 序号 ', ' 姓名 ', '学院 ', '去向', '人数\n(人)'],
        [1, '张三', '行管', '签约', 3],
        [2, '李四', '环工', '升学', 5],
        [3, '王五', '行管', '签约', 4]
    ]
})
await run.__run('merge_cells', { address: '[总表.xlsx]空格表头!A1:E1' })

// 无表头：数据从第 1 行开始（首行 4 格里有 2 格数字 = 恰好 0.5）
await run.__run('write_range', {
    address: '[总表.xlsx]无表头!A1', value: [
        [1, '张三', '签约', 3],
        [2, '李四', '升学', 5],
        [3, '王五', '签约', 4],
        [4, '赵六', '待定', 2]
    ]
})

// 多表A（表头第3行）/ 多表B（表头第1行）
await run.__run('write_range', {
    address: '[总表.xlsx]多表A!A1', value: [
        ['A 表标题'],
        [],
        ['序号', '姓名', '学院', '去向', '人数'],
        [1, '甲', '行管', '签约', 3],
        [2, '乙', '环工', '升学', 5]
    ]
})
await run.__run('merge_cells', { address: '[总表.xlsx]多表A!A1:E1' })
await run.__run('write_range', {
    address: '[总表.xlsx]多表B!A1', value: [
        ['姓名', '学院', '去向', '人数'],
        ['丙', '行管', '签约', 4],
        ['丁', '思政', '待定', 2]
    ]
})

/* 回读佐证 */
const seed = await api.read('[总表.xlsx]报表!A1:E8', { maxRows: 8, noBudget: true })
log('种子回读 报表!A1:E8', seed.values)

/* ============================================================
 * S1 同一张表（报表：标题1/空2/表头3）五种 header × 三工具
 * ============================================================ */
console.log('\n===== S1 报表 五种 header × 三工具，表头口径是否一致 =====')
for (const h of [3, 'merge+2', 'auto', 1, 'rel:3']) {
    const a = await call(`audit 报表 header=${JSON.stringify(h)}`, 'audit_range', { address: '[总表.xlsx]报表!A1:E8', header: h })
    const b = await call(`analyze 报表 header=${JSON.stringify(h)}`, 'analyze_sheet', { sheets: ['报表'], book: '总表.xlsx', header: h, groupBy: '去向', out: '[总表.xlsx]汇总!A1' })
    const c = await call(`profile 报表 header=${JSON.stringify(h)}`, 'profile_range', { address: '[总表.xlsx]报表!A1:E8', header: h })
    log(`S1 header=${JSON.stringify(h)}`,
        { audit: a.ok ? auditView(a.r) : a.err, analyze: b.ok ? analyzeView(b.r) : b.err, profile: c.ok ? profileView(c.r) : c.err })
}

/* ============================================================
 * S2 区域 A3:E8 vs A1:E8，header:3 / header:2
 * ============================================================ */
console.log('\n===== S2 区域起点不同，header:3 / header:2 是否都指对 =====')
for (const addr of ['[总表.xlsx]报表!A1:E8', '[总表.xlsx]报表!A3:E8']) {
    for (const h of [3, 2]) {
        const a = await call(`audit ${addr} header=${h}`, 'audit_range', { address: addr, header: h })
        const p = await call(`profile ${addr} header=${h}`, 'profile_range', { address: addr, header: h })
        log(`S2 ${addr} header=${h}`, { audit: a.ok ? auditView(a.r) : a.err, profile: p.ok ? profileView(p.r) : p.err })
    }
}

/* ============================================================
 * S3 双标题（标题1/副标题2/表头3）
 * ============================================================ */
console.log('\n===== S3 双标题行：merge+2 / merge+3 / auto 各取哪行 =====')
for (const h of ['merge+2', 'merge+3', 'auto']) {
    const a = await call(`audit 双标题 ${h}`, 'audit_range', { address: '[总表.xlsx]双标题!A1:E8', header: h })
    const b = await call(`analyze 双标题 ${h}`, 'analyze_sheet', { sheets: ['双标题'], book: '总表.xlsx', header: h, groupBy: '去向', out: '[总表.xlsx]汇总!A1' })
    const p = await call(`profile 双标题 ${h}`, 'profile_range', { address: '[总表.xlsx]双标题!A1:E8', header: h })
    log(`S3 ${h}`, { audit: a.ok ? auditView(a.r) : a.err, analyze: b.ok ? analyzeView(b.r) : b.err, profile: p.ok ? profileView(p.r) : p.err })
}

/* ============================================================
 * S4 表头行有合并单元格（人数 E3:F3）
 * ============================================================ */
console.log('\n===== S4 表头合并单元格「人数」跨 E:F =====')
{
    const a = await call('audit 合并表头 h3', 'audit_range', { address: '[总表.xlsx]合并表头!A1:F8', header: 3, key: '人数' })
    const b = await call('analyze 合并表头 h3 groupBy人数', 'analyze_sheet', { sheets: ['合并表头'], book: '总表.xlsx', header: 3, groupBy: '人数', aggs: [{ column: '人数', fn: 'sum' }], out: '[总表.xlsx]汇总!A1' })
    const p = await call('profile 合并表头 h3', 'profile_range', { address: '[总表.xlsx]合并表头!A1:F8', header: 3 })
    log('S4 结果', { audit: a.ok ? auditView(a.r) : a.err, analyze: b.ok ? analyzeView(b.r) : b.err, profile: p.ok ? profileView(p.r) : p.err })
}

/* ============================================================
 * S5 重复列名（两个「人数」）
 * ============================================================ */
console.log('\n===== S5 表头重复列名「人数」出现两次 =====')
{
    const a = await call('audit 重名', 'audit_range', { address: '[总表.xlsx]重名!A1:F7', header: 3, key: '人数' })
    const b = await call('analyze 重名 groupBy人数', 'analyze_sheet', { sheets: ['重名'], book: '总表.xlsx', header: 3, groupBy: '姓名', aggs: [{ column: '人数', fn: 'sum' }], out: '[总表.xlsx]汇总!A1' })
    const p = await call('profile 重名', 'profile_range', { address: '[总表.xlsx]重名!A1:F7', header: 3 })
    log('S5 结果（注意人数聚合取的是哪一列）', {
        audit: a.ok ? auditView(a.r) : a.err,
        analyze: b.ok ? analyzeView(b.r) : b.err,
        profile: p.ok ? profileView(p.r) : p.err
    })
    // 明确验证 analyze 取第一列还是报歧义：看 sum 是否 3+5+4+2=14（第一列）还是 99+88+77+66
    if (b.ok) {
        const groups = b.r.results && b.r.results[0] && b.r.results[0].top ? null : null
        log('S5 analyze 全组数值（验证取哪一列人数）', b.r.results && b.r.results[0])
    }
}

/* ============================================================
 * S6 数字表头（年份）
 * ============================================================ */
console.log('\n===== S6 表头行是数字（2024/2025/2026） =====')
for (const h of [3, 'auto']) {
    const a = await call(`audit 数字表头 ${h}`, 'audit_range', { address: '[总表.xlsx]数字表头!A1:D6', header: h })
    const b = await call(`analyze 数字表头 ${h}`, 'analyze_sheet', { sheets: ['数字表头'], book: '总表.xlsx', header: h, groupBy: '合计', out: '[总表.xlsx]汇总!A1' })
    const p = await call(`profile 数字表头 ${h}`, 'profile_range', { address: '[总表.xlsx]数字表头!A1:D6', header: h })
    log(`S6 header=${JSON.stringify(h)}`, { audit: a.ok ? auditView(a.r) : a.err, analyze: b.ok ? analyzeView(b.r) : b.err, profile: p.ok ? profileView(p.r) : p.err })
}

/* ============================================================
 * S7 表头首尾空格 / 换行
 * ============================================================ */
console.log('\n===== S7 表头带首尾空格与换行 =====')
{
    const a = await call('audit 空格表头 key:姓名', 'audit_range', { address: '[总表.xlsx]空格表头!A1:E6', header: 3, key: '姓名' })
    const b1 = await call('analyze 空格表头 groupBy:姓名', 'analyze_sheet', { sheets: ['空格表头'], book: '总表.xlsx', header: 3, groupBy: '姓名', out: '[总表.xlsx]汇总!A1' })
    // 用「去掉了换行」的名字去分组，看能不能命中
    const b2 = await call('analyze 空格表头 groupBy:人数(人) 无换行', 'analyze_sheet', { sheets: ['空格表头'], book: '总表.xlsx', header: 3, groupBy: '人数(人)', out: '[总表.xlsx]汇总!A1' })
    const b3 = await call('analyze 空格表头 groupBy:人数\\n(人) 带换行', 'analyze_sheet', { sheets: ['空格表头'], book: '总表.xlsx', header: 3, groupBy: '人数\n(人)', out: '[总表.xlsx]汇总!A1' })
    log('S7 结果', {
        audit: a.ok ? auditView(a.r) : a.err,
        analyze_姓名: b1.ok ? analyzeView(b1.r) : b1.err,
        analyze_人数无换行: b2.ok ? analyzeView(b2.r) : b2.err,
        analyze_人数带换行: b3.ok ? analyzeView(b3.r) : b3.err
    })
}

/* ============================================================
 * S8 无表头（数据从第 1 行开始）
 * ============================================================ */
console.log('\n===== S8 无表头：header:false vs 默认 true（首行恰好 50% 数字） =====')
{
    const f = await call('audit 无表头 header:false', 'audit_range', { address: '[总表.xlsx]无表头!A1:D4', header: false })
    const t = await call('audit 无表头 header:true', 'audit_range', { address: '[总表.xlsx]无表头!A1:D4', header: true })
    const bf = await call('analyze 无表头 header:false', 'analyze_sheet', { sheets: ['无表头'], book: '总表.xlsx', header: false, groupBy: 'C', out: '[总表.xlsx]汇总!A1' })
    const bt = await call('analyze 无表头 header:true', 'analyze_sheet', { sheets: ['无表头'], book: '总表.xlsx', header: true, groupBy: 'C', out: '[总表.xlsx]汇总!A1' })
    const p = await call('profile 无表头 header:false', 'profile_range', { address: '[总表.xlsx]无表头!A1:D4', header: false })
    log('S8 结果', {
        audit_false: f.ok ? auditView(f.r) : f.err,
        audit_true: t.ok ? auditView(t.r) : t.err,
        analyze_false: bf.ok ? analyzeView(bf.r) : bf.err,
        analyze_true: bt.ok ? analyzeView(bt.r) : bt.err,
        profile_false: p.ok ? profileView(p.r) : p.err
    })
}

/* ============================================================
 * S9 profile 列名覆盖（空列名 / 有表头 / header:false）
 * ============================================================ */
console.log('\n===== S9 profile_range 每列是否都有 name =====')
{
    const p1 = await call('profile 合并表头（F列无独立名）', 'profile_range', { address: '[总表.xlsx]合并表头!A1:F8', header: 3 })
    const p2 = await call('profile 报表 header:false', 'profile_range', { address: '[总表.xlsx]报表!A1:E8', header: false })
    log('S9 结果', { withEmptyName: p1.ok ? profileView(p1.r) : p1.err, noHeader: p2.ok ? profileView(p2.r) : p2.err })
}

/* ============================================================
 * S10 analyze 跨表：表头行不同（多表A=3 / 多表B=1）
 * ============================================================ */
console.log('\n===== S10 analyze 跨表，两张表表头行不同 =====')
{
    const auto = await call('analyze A+B auto', 'analyze_sheet', { sheets: ['多表A', '多表B'], book: '总表.xlsx', header: 'auto', groupBy: '去向', out: '[总表.xlsx]汇总!A1' })
    const fixed = await call('analyze A+B header:3', 'analyze_sheet', { sheets: ['多表A', '多表B'], book: '总表.xlsx', header: 3, groupBy: '去向', out: '[总表.xlsx]汇总!A1' })
    log('S10 auto', auto.ok ? analyzeView(auto.r) : auto.err)
    log('S10 fixed header:3', fixed.ok ? analyzeView(fixed.r) : fixed.err)
}

/* ============================================================
 * S11 verify_text_claims：区域含数字表头行时会不会被算进数值
 * ============================================================ */
console.log('\n===== S11 verify_text_claims 对表头的处理（numericStatsOf 不含表头概念） =====')
{
    // 表内 H2 写一句文字结论「合计 189」；数据列 D4:D6 的 sum 正好 189
    await run.__run('write_range', { address: '[总表.xlsx]数字表头!H2', value: [['合计 189']] })
    // 1) 只框数据列的 range：应 ok
    const dataOnly = await call('verify range=D4:D6', 'verify_text_claims', {
        address: '[总表.xlsx]数字表头!A1:H6',
        checks: [{ label: '合计', stat: 'sum', range: 'D4:D6' }]
    })
    // 2) 框整块 A3:D6（含 2024/2025/2026 数字表头）：sum 被年份抬高
    const withYearHeader = await call('verify range=A3:D6（含年份表头）', 'verify_text_claims', {
        address: '[总表.xlsx]数字表头!A1:H6',
        checks: [{ label: '合计', stat: 'sum', range: 'A3:D6' }]
    })
    log('S11 dataOnly', dataOnly.ok ? dataOnly.r.results : dataOnly.err)
    log('S11 withYearHeader（应为 189，实际被 2024+2025+2026 抬高）', withYearHeader.ok ? withYearHeader.r.results : withYearHeader.err)
}

/* ============================================================
 * S13 analyze 堆叠(out带!) vs 非堆叠(out单格) 的 headerWarning 是否都在
 * ============================================================ */
console.log('\n===== S13 analyze_sheet headerWarning：堆叠 vs 非堆叠 =====')
{
    const nonStack = await call('analyze 数字表头 out=Z1', 'analyze_sheet', { sheets: ['数字表头'], book: '总表.xlsx', header: 3, groupBy: '合计', out: 'Z1' })
    const stack = await call('analyze 数字表头 out=汇总!A1', 'analyze_sheet', { sheets: ['数字表头'], book: '总表.xlsx', header: 3, groupBy: '合计', out: '[总表.xlsx]汇总!A1' })
    log('S13 数字表头(3/4数字表头)——非堆叠带 headerWarning？', nonStack.ok ? analyzeView(nonStack.r) : nonStack.err)
    log('S13 数字表头——堆叠模式带 headerWarning？', stack.ok ? analyzeView(stack.r) : stack.err)
}

/* ============================================================
 * S14 无表头 header:true：audit(>0.5) 与 analyze(>=0.5) 阈值不一致
 * ============================================================ */
console.log('\n===== S14 无表头默认 true：首行恰 2/4 数字，audit 静默 / analyze 告警 =====')
{
    const a = await call('audit 无表头 header:true', 'audit_range', { address: '[总表.xlsx]无表头!A1:D4', header: true })
    const b = await call('analyze 无表头 header:true out=Z1', 'analyze_sheet', { sheets: ['无表头'], book: '总表.xlsx', header: true, groupBy: 'C', out: 'Z1' })
    const p = await call('profile 无表头 header:true', 'profile_range', { address: '[总表.xlsx]无表头!A1:D4', header: true })
    log('S14 结果', { audit: a.ok ? auditView(a.r) : a.err, analyze: b.ok ? analyzeView(b.r) : b.err, profile: p.ok ? profileView(p.r) : p.err })
}

/* ============================================================
 * S12 read_format 读合并标题区
 * ============================================================ */
console.log('\n===== S12 read_format 读同一张表的合并标题区 =====')
{
    const f = await call('read_format 报表 A1:E5', 'read_format', { address: '[总表.xlsx]报表!A1:E5' })
    log('S12 结果', f.ok ? { merges: f.r.merges, mergeCount: f.r.mergeCount, mergeSource: f.r.mergeSource, note: f.r.note } : f.err)
}

/* ============================================================
 * 汇总
 * ============================================================ */
console.log('\n===== 调用统计 =====')
console.log(JSON.stringify({
    total: calls.length,
    ok: calls.filter((c) => c.ok).length,
    failed: calls.filter((c) => !c.ok).map((c) => `${c.name} :: ${c.err}`)
}, null, 2))
