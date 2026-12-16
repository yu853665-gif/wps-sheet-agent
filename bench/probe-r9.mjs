/**
 * probe-r9.mjs —— 「读得清」收尾能力实测（真实用户视角）
 *
 * 只测三件收尾能力：
 *   1) verify_text_claims  核对手写结论里的数字
 *   2) read_format         合并区 / 数字格式 / 列宽 / 条件格式 / 冻结
 *   3) 备份生命周期         write_range({backup:true}) 的 backupTip、cleanup_backups
 *
 * 规则：只读证据、不修 bug；只改 bench/ 下文件。
 * 运行：node bench/probe-r9.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['分析', '单值', '统计', '数字表头', '版式', '备份源', '粒度'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => store.set(k, String(v))
}

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

const log = (label, v) => console.log(`\n### ${label}\n` + JSON.stringify(v, null, 2).slice(0, 2600))
const errText = (e) => String((e && e.message) || e)
const calls = []
/** 调一次工具，返回 {ok, r} 或 {ok:false, err} */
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
/** 回读一块区域的值（佐证用） */
const readBack = async (address, maxRows = 30) => {
    try {
        const o = await api.read(address, { maxRows, noBudget: true })
        return o && o.values
    } catch (e) { return `READ_ERR:${errText(e)}` }
}
/** 看一本簿里现在有哪些备份表（真实工具回执，不用假对象内部字段） */
const listBackups = async (book) => {
    const r = await run.__run('manage_sheet', { action: 'list', book })
    return { all: r.allSheets, backups: r.backupSheets || [] }
}

/* ============================================================
 * 种子数据
 * ============================================================ */
console.log('===== 写入种子数据 =====')

// 分析!：数据表（含升学率小数百分比）+ 结论区
await run.__run('write_range', {
    address: '[总表.xlsx]分析!A1', value: [
        ['专业', '人数', '升学率', '签约率'],
        ['行管', 1000, 0.419, 0.541],
        ['环工', 1200, 0.45, 0.60],
        ['思政', 986, 0.51, 0.663],
        ['计科', 900, 0.50, 0.58],
        ['法学', 900, 0.519, 0.60]
    ]
})
// 结论区：五种区间写法 + 两句同格（分号）/（逗号）
await run.__run('write_range', {
    address: '[总表.xlsx]分析!A10', value: [
        ['升学率 41.9%–51.9%'],                       // en dash
        ['升学率 41.9%-51.9%'],                       // 连字符
        ['升学率 41.9%~51.9%'],                       // 波浪号
        ['升学率 41.9%至51.9%'],                      // 「至」
        ['升学率 41.9—51.9'],                         // 中文破折号、无 %
        ['（占位行）'],
        ['升学率 41.9%–51.9%；签约率 54.1%–66.3%'],    // 全角分号分隔
        ['升学率 41.9%–51.9%，签约率 54.1%–66.3%']     // 全角逗号分隔
    ]
})
await run.__run('write_range', { address: '[总表.xlsx]分析!A20', value: [['行管人数 16'], ['行管人数 16']] })

// 单值!：类别数字 + 结论文本
await run.__run('write_range', {
    address: '[总表.xlsx]单值!A1', value: [
        [4986, '合计 4986 人', '2024 年招生 500 人', 500],
        [1234, '标记 1,234 件', 'ROI 12.5%', 0.125],
        [-0.035, '同比 -3.5%', '升学 率 41.9%', 0.419],
        [0.42, '完成率约 42%', null, null],
        [0.534, '样本占比 53.4%', null, null],
        [null, '正确率 42.0％', null, null]
    ]
})

// 统计!：四种 stat
await run.__run('write_range', { address: '[总表.xlsx]统计!A1', value: [[10], [20], [30], [5], [5], [10]] })
await run.__run('write_range', { address: '[总表.xlsx]统计!C1', value: [['总数 80'], ['均值 13.333'], ['最小 5'], ['最大 30']] })

// 数字表头!：表头是年份数字（header 跳过测试）
await run.__run('write_range', { address: '[总表.xlsx]数字表头!A1', value: [[2024], [10], [20], [30], [40]] })
await run.__run('write_range', { address: '[总表.xlsx]数字表头!B1', value: [['合计 100']] })

// 容差!（借用单值表旁的空列不方便，另开一区）：A 放数据，B 放结论
await run.__run('write_range', {
    address: '[总表.xlsx]统计!E1', value: [
        [100.001, '合计 100'],
        [100.01, '合计 100'],
        [100.1, '合计 100']
    ]
})

// 版式!：B1:C1 合并标题、A3:D3 合并表头、C4:C20 数字格式（远端行）
const fmtRows = [['基本情况表']]
for (let i = 4; i <= 20; i++) fmtRows.push([`第${i}行`])
await run.__run('write_range', { address: '[总表.xlsx]版式!A1', value: [['', 'XX学院版式样例'], [], ...fmtRows] })
await run.__run('merge_cells', { address: '[总表.xlsx]版式!B1:C1' })
await run.__run('merge_cells', { address: '[总表.xlsx]版式!A4:D4' })
await run.__run('format_range', { address: '[总表.xlsx]版式!C5:C20', format: { numberFormat: '#,##0.00' } })

// 学院A.行管!B2:B4（跨簿 range）
await run.__run('write_range', { address: '[学院A.xlsx]行管!B2', value: [[3], [5], [8]] })

// 备份源!
await run.__run('write_range', {
    address: '[总表.xlsx]备份源!A1', value: [
        ['项目', '值', '说明'],
        ['a', 1, 'x'],
        ['b', 2, 'y'],
        ['c', 3, 'z'],
        ['d', 4, 'w']
    ]
})

// 粒度!：单格地址 + 矩阵自动扩区的备份粒度测试
await run.__run('write_range', {
    address: '[总表.xlsx]粒度!A1', value: [
        ['项目', '值', '说明'], ['a', 1, 'x'], ['b', 2, 'y'], ['c', 3, 'z'], ['d', 4, 'w']
    ]
})

console.log('\n=== 种子回读佐证 ===')
log('分析!A1:D6', await readBack('[总表.xlsx]分析!A1:D6'))
log('分析!A10:A17（结论区原文）', await readBack('[总表.xlsx]分析!A10:A17'))
log('单值!A1:D3', await readBack('[总表.xlsx]单值!A1:D3'))
log('版式!A1:D6', await readBack('[总表.xlsx]版式!A1:D6'))

/* ============================================================
 * 场景 0：备份粒度 —— 单格地址 + 矩阵自动扩区，备份只盖左上角？
 * ============================================================ */
console.log('\n===== S0 write_range 单格地址+矩阵扩区，backup 覆盖范围 =====')
{
    const res = await call('备份粒度 单格+矩阵', 'write_range', {
        address: '[总表.xlsx]粒度!A1', backup: true,
        value: [['项目', '值', '说明'], ['a', 1, 'x'], ['b', 2, 'y'], ['c', 3, 'z'], ['d', 9, '第2版']]
    })
    log('S0 写入回执', res.ok ? { affected: res.r.affected, expandedFrom: res.r.expandedFrom, expandNote: res.r.expandNote, backupAddress: res.r.backup && res.r.backup.address, backupCells: res.r.backup && res.r.backup.cells, backupSheet: res.r.backup && res.r.backup.sheet } : res.err)
    log('S0 源表写后 A1:C5', await readBack('[总表.xlsx]粒度!A1:C5'))
    if (res.ok && res.r.backup) {
        log('S0 备份表实际内容', await readBack(`[总表.xlsx]${res.r.backup.sheet}!A1:C5`, 6))
    }
}

/* ============================================================
 * 场景 1 / 3 / 4：五种区间写法 + 同格两句 + 同 label 多行
 * ============================================================ */
console.log('\n===== S1 五种区间写法，stat:range 都能认吗（一次核 5 格）=====')
{
    const res = await call('区间五种 A10:A14', 'verify_text_claims', {
        address: '[总表.xlsx]分析!A10:A14',
        checks: [{ label: '升学率', stat: 'range', range: '分析!C2:C6' }]
    })
    // 只挑关键字段，避免长输出
    log('S1 结果（每个变体一行）', res.ok ? res.r.results.map((x) => ({
        cell: x.cell, claimed: x.claimed, actual: x.actual, status: x.status, delta: x.delta
    })) : res.err)
    log('S1 回执头', res.ok ? { matchedCells: res.r.matchedCells, ok: res.r.ok, tolerance: res.r.tolerance } : res.err)
}

console.log('\n===== S3 同一格两句结论：分号 vs 逗号 分隔，是否互相串 =====')
{
    const res = await call('同格两句 A16:A17', 'verify_text_claims', {
        address: '[总表.xlsx]分析!A16:A17',
        checks: [
            { label: '升学率', stat: 'range', range: '分析!C2:C6' },
            { label: '签约率', stat: 'range', range: '分析!D2:D6' }
        ]
    })
    log('S3 结果', res.ok ? res.r.results.map((x) => ({
        label: x.label, cell: x.cell, claimed: x.claimed, actual: x.actual, status: x.status
    })) : res.err)
}

/* ============================================================
 * 场景 2：单值（sum/千分位/负号/约/全角%）
 * ============================================================ */
console.log('\n===== S2 单值核对：合计/千分位/负数/约/全角百分号 =====')
for (const [name, addr, chk] of [
    ['合计(4986)', '[总表.xlsx]单值!B1', { label: '合计', stat: 'sum', range: '单值!A1' }],
    ['千分位(1,234)', '[总表.xlsx]单值!B2', { label: '标记', stat: 'sum', range: '单值!A2' }],
    ['负号(-3.5%)', '[总表.xlsx]单值!B3', { label: '同比', stat: 'min', range: '单值!A3' }],
    ['约(约42%)', '[总表.xlsx]单值!B4', { label: '完成率', stat: 'avg', range: '单值!A4' }],
    ['占比(53.4%)', '[总表.xlsx]单值!B5', { label: '占比', stat: 'avg', range: '单值!A5' }],
    ['全角%(42.0％)', '[总表.xlsx]单值!B6', { label: '正确率', stat: 'max', range: '单值!A4' }]
]) {
    const res = await call(`单值 ${name}`, 'verify_text_claims', { address: addr, checks: [chk] })
    log(`S2 ${name}`, res.ok ? res.r.results.map((x) => ({
        status: x.status, claimed: x.claimed, actual: x.actual, delta: x.delta
    })) : res.err)
}

/* ============================================================
 * 场景 5：label 不存在 / 数字 / 英文 / 带空格
 * ============================================================ */
console.log('\n===== S5 label 边缘：不存在 / 数字label / 英文 / 带空格 =====')
{
    const cases = [
        ['数字label 2024', { address: '[总表.xlsx]单值!C1', checks: [{ label: '2024', stat: 'sum', range: '单值!D1' }] }],
        ['英文label ROI', { address: '[总表.xlsx]单值!C2', checks: [{ label: 'ROI', stat: 'max', range: '单值!D2' }] }],
        ['带空格label「升学 率」', { address: '[总表.xlsx]单值!C3', checks: [{ label: '升学 率', stat: 'max', range: '单值!D3' }] }],
        ['不存在的label', { address: '[总表.xlsx]单值!C1', checks: [{ label: '不存在的标签', stat: 'sum', range: '单值!D1' }] }]
    ]
    for (const [name, args] of cases) {
        const res = await call(`label ${name}`, 'verify_text_claims', args)
        log(`S5 ${name}`, res.ok ? { ok: res.r.ok, results: res.r.results } : res.err)
    }
}

/* ============================================================
 * 场景 6：四种 stat（一次核 4 条） + header 跳过
 * ============================================================ */
console.log('\n===== S6 四种 stat =====')
{
    const res = await call('四种 stat', 'verify_text_claims', {
        address: '[总表.xlsx]统计!C1:C4',
        checks: [
            { label: '总数', stat: 'sum', range: '统计!A1:A6' },
            { label: '均值', stat: 'avg', range: '统计!A1:A6' },
            { label: '最小', stat: 'min', range: '统计!A1:A6' },
            { label: '最大', stat: 'max', range: '统计!A1:A6' }
        ]
    })
    log('S6 四种 stat 结果', res.ok ? res.r.results.map((x) => ({
        label: x.label, claimed: x.claimed, actual: x.actual, status: x.status
    })) : res.err)
}

console.log('\n===== S6b header:true 是否跳过年份表头（同一格两种核对）=====')
{
    const res = await call('header 跳过 数字表头', 'verify_text_claims', {
        address: '[总表.xlsx]数字表头!B1',
        checks: [
            { label: '合计', stat: 'sum', range: '数字表头!A1:A5' },                  // 含 2024
            { label: '合计', stat: 'sum', range: '数字表头!A1:A5', header: true }      // 跳过 2024
        ]
    })
    log('S6b 结果（不含/含 header）', res.ok ? res.r.results.map((x) => ({
        claimed: x.claimed, actual: x.actual, status: x.status
    })) : res.err)
}

/* ============================================================
 * 场景 7：tolerance（默认 0.001；差 0.001/0.01/0.1）
 * ============================================================ */
console.log('\n===== S7 tolerance：默认值 / 0.001 边界 / 0.01 / 0.1 =====')
{
    const mk = (addr, range, tol) => ({ address: addr, checks: [{ label: '合计', stat: 'sum', range }], ...(tol !== undefined ? { tolerance: tol } : {}) })
    const t1 = await call('tol 默认 差0.001', 'verify_text_claims', mk('[总表.xlsx]统计!F1', '统计!E1'))
    const t2 = await call('tol 默认 差0.01', 'verify_text_claims', mk('[总表.xlsx]统计!F2', '统计!E2'))
    const t3 = await call('tol=0.01 差0.01', 'verify_text_claims', mk('[总表.xlsx]统计!F2', '统计!E2', 0.01))
    const t4 = await call('tol 默认 差0.1', 'verify_text_claims', mk('[总表.xlsx]统计!F3', '统计!E3'))
    const t5 = await call('tol=0.1 差0.1', 'verify_text_claims', mk('[总表.xlsx]统计!F3', '统计!E3', 0.1))
    for (const [n, x] of [['默认/差0.001', t1], ['默认/差0.01', t2], ['tol0.01/差0.01', t3], ['默认/差0.1', t4], ['tol0.1/差0.1', t5]]) {
        log(`S7 ${n}`, x.ok ? { tolerance: x.r.tolerance, status: x.r.results.map((y) => y.status), delta: x.r.results.map((y) => y.delta) } : x.err)
    }
}

/* ============================================================
 * 场景 8：range 指向别的表 / 别的簿 / 不存在 / 省略表名
 * ============================================================ */
console.log('\n===== S8 range 作用域：跨簿 / 跨表无簿 / 不存在区域 / 省略表名 =====')
{
    const cases = [
        ['跨簿 [学院A]行管!B2:B4', { address: '[总表.xlsx]分析!A20', checks: [{ label: '行管人数', stat: 'sum', range: '[学院A.xlsx]行管!B2:B4' }] }],
        ['跨表无簿 行管!B2:B4(总表无此表)', { address: '[总表.xlsx]分析!A20', checks: [{ label: '行管人数', stat: 'sum', range: '行管!B2:B4' }] }],
        ['不存在表 不存在!A1:A5', { address: '[总表.xlsx]分析!A20', checks: [{ label: '行管人数', stat: 'sum', range: '不存在!A1:A5' }] }],
        ['不存在区域 ZZ900:ZZ905', { address: '[总表.xlsx]分析!A20', checks: [{ label: '行管人数', stat: 'sum', range: 'ZZ900:ZZ905' }] }],
        ['省略表名 B2:B4(落到分析表)', { address: '[总表.xlsx]分析!A20', checks: [{ label: '行管人数', stat: 'sum', range: 'B2:B4' }] }]
    ]
    for (const [name, args] of cases) {
        const res = await call(`范围 ${name}`, 'verify_text_claims', args)
        log(`S8 ${name}`, res.ok
            ? { ok: res.r.ok, results: res.r.results.map((x) => ({ claimed: x.claimed, actual: x.actual, status: x.status, err: x.error })) }
            : `ERR ${res.err}`)
    }
}

/* ============================================================
 * 场景 9：read_format 合并区（范围内 / 跨边界 / 范围外）
 * ============================================================ */
console.log('\n===== S9 read_format 合并区 在/跨/外 =====')
for (const [name, addr] of [
    ['范围内 A1:D5', '[总表.xlsx]版式!A1:D5'],
    ['跨边界 A1:B1', '[总表.xlsx]版式!A1:B1'],
    ['范围外 E7:G9', '[总表.xlsx]版式!E7:G9']
]) {
    const res = await call(`rf中出现 ${name}`, 'read_format', { address: addr })
    log(`S9 ${name}`, res.ok ? { merges: res.r.merges, mergeCount: res.r.mergeCount, mergeSource: res.r.mergeSource } : res.err)
}

/* ============================================================
 * 场景 10：数字格式设在远端行（表头3、数据4~20），整表读是否读得到
 * ============================================================ */
console.log('\n===== S10 read_format 远端行数字格式（C5:C20 = #,##0.00，整表 A1:C20）=====')
{
    const res = await call('rf远端数字格式', 'read_format', { address: '[总表.xlsx]版式!A1:C20' })
    log('S10 结果', res.ok ? {
        numberFormatSample: res.r.numberFormatSample,
        nonGeneral: (res.r.numberFormats || []).filter((x) => x.format !== 'General'),
        total: (res.r.numberFormats || []).length
    } : res.err)
}

/* ============================================================
 * 场景 11：条件格式 & 列宽 —— 假对象读不到时 unavailable 是否列；真没有是否不列
 * ============================================================ */
console.log('\n===== S11 read_format unavailable：列宽 / 条件格式 / 冻结 =====')
{
    // 先看一张从没设过任何格式的表（真没有规则时应「不列」条件格式）
    const fresh = await call('rf 干净表 分析!A1:C5', 'read_format', { address: '[总表.xlsx]分析!A1:C5' })
    log('S11 干净表 unavailable', fresh.ok ? { unavailable: fresh.r.unavailable, columnWidths: fresh.r.columnWidths, conditionalFormats: fresh.r.conditionalFormats, frozen: fresh.r.frozen } : fresh.err)

    // 通过假对象给子区域 C5:C20 加一条条件格式规则
    try {
        wps.sheet('版式').Range('C5:C20').FormatConditions.Add(1, 0, '>1000')
        console.log('（已通过 FormatConditions.Add 在 版式!C5:C20 加了一条 >1000 规则）')
    } catch (e) { console.log('FormatConditions.Add 失败：', errText(e)) }

    // 用「更大的区域」读：看子区域规则会不会被漏掉（请求区域 ≠ 规则区域）
    const wide = await call('rf 大区域 版式!A1:C20', 'read_format', { address: '[总表.xlsx]版式!A1:C20' })
    log('S11 大区域 A1:C20（规则在 C5:C20 子区）', wide.ok ? { unavailable: wide.r.unavailable, conditionalFormats: wide.r.conditionalFormats } : wide.err)

    // 用「精确区域」读：应能读到那条规则
    const exact = await call('rf 精确 版式!C5:C20', 'read_format', { address: '[总表.xlsx]版式!C5:C20' })
    log('S11 精确 C5:C20', exact.ok ? { conditionalFormats: exact.r.conditionalFormats, unavailable: exact.r.unavailable } : exact.err)

    // 冻结：假对象默认没有 ws.Parent，先补一个 Parent 看 readFormat 的冻结分支是否生效
    try {
        wps.sheet('版式').Parent = { Windows: () => ({ SplitRow: 2, SplitColumn: 1 }) }
    } catch (e) { console.log('注入 Parent 失败：', errText(e)) }
    const fz = await call('rf 冻结（补 Parent 后）', 'read_format', { address: '[总表.xlsx]版式!A1:C5' })
    log('S11 冻结', fz.ok ? { frozen: fz.r.frozen } : fz.err)
    // 说明：不注入 Parent 时 readFormat 恒返回 frozen:null —— 假对象缺 ws.Parent
    try { delete wps.sheet('版式').Parent } catch { /* ignore */ }
}

/* ============================================================
 * 场景 12 / 13：备份生命周期
 * ============================================================ */
// 先把 S0 遗留的「粒度」备份清掉，让 S12 的计数从 0 起（顺带验证 keep:0 = 全删）
{
    const c0 = await call('cleanup keep:0 清空', 'cleanup_backups', { keep: 0, dryRun: false })
    log('S12 前清理 keep:0（全删）', c0.ok ? { scanned: c0.r.scanned, deleted: c0.r.deleted } : c0.err)
}

console.log('\n===== S12 连续 4 次 write_range({backup:true})（整块地址）：backupSheets / backupTip / 名字唯一 =====')
const backupReceipts = []
const backupContent = []
for (let i = 1; i <= 4; i++) {
    const res = await call(`备份第${i}次`, 'write_range', {
        address: '[总表.xlsx]备份源!A1:C5', backup: true,
        value: [['项目', '值', '说明'], ['a', 1, 'x'], ['b', 2, 'y'], ['c', 3, 'z'], ['d', i, `第${i}版`]]
    })
    const b = res.ok ? res.r.backup : null
    backupReceipts.push(b)
    const snap = b && b.sheet ? await readBack(`[总表.xlsx]${b.sheet}!A5:C5`, 2) : null
    backupContent.push({ sheet: b && b.sheet, dRow: snap })
    log(`S12 第${i}次回执`, res.ok ? {
        backupSheet: b && b.sheet,
        sourceSheet: b && b.sourceSheet,
        backupSheets: b && b.backupSheets,
        backupTip: b && b.backupTip,
        backupAddress: b && b.address, backupCells: b && b.cells,
        '备份里A5行(=快照时的d值)': snap && snap[0] && snap[0][1]
    } : res.err)
}
{
    const names = backupReceipts.map((b) => b && b.sheet)
    log('S12 四次备份表名（唯一性）', { names, unique: new Set(names).size === names.length, 说明: '同一秒内第4次会复用被 prune 删掉的名字' })
    const lb = await listBackups('总表.xlsx')
    log('S12 备份后 全簿备份表清单', lb)
    log('S12 备份源 现有备份张数（prune 后应≤3）', lb.backups.filter((n) => n.includes('备份源')).length)
    // 名字复用验证：若第1名与第4名相同，读它现在的 d 值（应已变成"第3版"内容而非原始4）
    const n1 = names[0], n4 = names[3]
    if (n1 && n4 && n1 === n4) {
        log(`S12 名字复用「${n1}」当前内容（原第1份 d=4，现应变成第3状态）`, await readBack(`[总表.xlsx]${n1}!A5:C5`, 2))
    }
}

console.log('\n===== S12b cleanup_backups：dryRun:true 预览 / keep:1 实删 =====')
{
    const dry = await call('cleanup dryRun', 'cleanup_backups', { keep: 1, dryRun: true })
    log('S12b dryRun:true', dry.ok ? { scanned: dry.r.scanned, keep: dry.r.keep, kept: dry.r.kept, wouldDelete: dry.r.wouldDelete } : dry.err)

    const real = await call('cleanup 实删 keep1', 'cleanup_backups', { keep: 1, dryRun: false })
    log('S12b dryRun:false,keep:1', real.ok ? { scanned: real.r.scanned, deleted: real.r.deleted, blocked: real.r.blocked } : real.err)

    const after = await listBackups('总表.xlsx')
    log('S12b 清理后剩余备份', { all: after.all, backups: after.backups, count: after.backups.length })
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
