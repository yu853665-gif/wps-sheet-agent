/**
 * probe-r13.mjs —— 第十三轮：写入侧安全实测（用户就是要改这张表）
 *
 * 只测「写」：覆盖前有没有交代 / 写完有没有回读 / 备份能不能用 /
 *            备份边界 / batch 事务 / 写入规模。
 * 结论只来自实际返回值与回读结果，不读实现猜。
 *
 * 运行：node bench/probe-r13.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { truncateToolResult } from '../src/core/budget.js'

const BOOK = '写测.xlsx'
/** 地址前缀：[写测.xlsx]数据!A1 —— 工具与 api.read 都认这种写法 */
const BK = `[${BOOK}]`
const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: BOOK, sheetNames: ['数据', '空白', '合并', '日期列', '备份源', '排序', '事务'], evaluate: true },
        { name: '不重算.xlsx', sheetNames: ['S1'], evaluate: false }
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

/* ------------------------------ 打印工具 ------------------------------ */
const sec = (t) => console.log(`\n\n========== ${t} ==========`)
const j = (o, n = 1500) => {
    let s
    try { s = JSON.stringify(o) } catch { s = String(o) }
    if (s === undefined) s = String(o)
    return s.length > n ? `${s.slice(0, n)}…【原长 ${s.length}】` : s
}
const keysOf = (o) => (o && typeof o === 'object' ? Object.keys(o).join(',') : typeof o)
const typed = (m) => (m || []).map((row) => (row || []).map(
    (v) => `${JSON.stringify(v)}(${v === null ? 'null' : typeof v})`
))

async function call(name, args) {
    try {
        const r = await run.__run(name, args)
        return { ok: true, r }
    } catch (e) {
        return { ok: false, err: String((e && e.message) || e).slice(0, 400) }
    }
}
/** 用工具读一块区域（值/公式），拿到「用户视角」的回读结果 */
async function rd(address, { formula = false, book } = {}) {
    const out = await api.read(address, { formula, noBudget: true, maxRows: 400, ...(book ? { book } : {}) })
    return out
}
async function backupCount(book = BOOK) {
    const r = await run.__run('manage_sheet', { action: 'list', book })
    return { count: (r.backupSheets || []).length, names: r.backupSheets || [], all: r.allSheets || [] }
}

/* ============================ 种子数据 ============================ */
sec('种子：数据 / 合并 / 日期列 / 备份源 / 排序 / 事务')
await call('write_range', {
    address: `${BK}数据!A1`, value: [
        ['编号', '金额', '数量', '小计'],
        ['A001', 100, 2, '=B2*C2'],
        ['A002', 200, 3, '=B3*C3'],
        ['A003', 300, 4, '=B4*C4'],
        ['A004', 400, 5, '=B5*C5'],
        ['A005', 500, 6, '=B6*C6']
    ]
})
await call('format_range', { address: `${BK}数据!B2:B6`, format: { numberFormat: '#,##0.00' } })
await call('write_range', { address: `${BK}合并!A1`, value: [['合并标题（跨 A1:C2）', null, null], [null, null, null]] })
await call('merge_cells', { address: `${BK}合并!A1:C2` })
await call('write_range', {
    address: `${BK}日期列!A1`, value: [['日期'], ['2024-01-01'], ['2024-02-01'], ['2024-03-01']]
})
await call('format_range', { address: `${BK}日期列!A2:A6`, format: { numberFormat: 'yyyy-mm-dd' } })
await call('write_range', {
    address: `${BK}备份源!A1`, value: [
        ['项目', '预算', '差额'],
        ['教学', 120, '=B2-100'],
        ['科研', 80, '=B3-100']
    ]
})
await call('write_range', {
    address: `${BK}排序!A1`, value: [['名称', '分值'], ['甲', 3], ['乙', 1], ['丙', 2]]
})
await call('write_range', {
    address: `${BK}事务!A1`, value: [
        [1, 10, '=A1+1'],
        [2, 20, '=A2+1'],
        [3, 30, '=A3+1']
    ]
})
await call('format_range', { address: `${BK}事务!B1:B3`, format: { numberFormat: '0.00' } })
await call('write_range', { address: `${BK}事务!E1`, value: '旧值' })
console.log('  种子完成。数据!A1:D6 回读 =', j((await rd(`${BK}数据!A1:D6`)).values))

/* ================================================================== *
 * A. 覆盖前有没有交代
 * ================================================================== */
sec('A1 覆盖已有数据/公式：回执里能不能看到被覆盖了什么')
let r = await call('write_range', { address: `${BK}数据!D2:D3`, value: [[111], [222]] })
console.log('  回执 =', j(r.r))
console.log('  回执字段 =', keysOf(r.r))
console.log('  「被覆盖格子的旧值/旧公式」字段存在？', 'overwrittenSamples' in (r.r || {}), '/', 'replaced' in (r.r || {}))
console.log('  回读 D2:D3 公式 =', j((await rd(`${BK}数据!D2:D3`, { formula: true })).values))
console.log('  旁边 D4 公式仍在？', j((await rd(`${BK}数据!D4`, { formula: true })).values))
console.log('  —— 覆盖普通数值（不是公式）——')
r = await call('write_range', { address: `${BK}数据!B2:C2`, value: [[1, 1]] })
console.log('  回执 =', j(r.r), '| 有旧值字段？', ['overwrittenBefore', 'overwrittenValues', 'overwrittenSamples']
    .filter((k) => k in (r.r || {})), '| overwrittenBefore =', j(r.r.overwrittenBefore))

sec('A2 往合并区里写（部分格落在合并内）')
console.log('  合并前 read_format merges =', j((await call('read_format', { address: `${BK}合并!A1:C2` })).r.merges))
r = await call('write_range', { address: `${BK}合并!B1`, value: 'B1-写进合并区' })
console.log('  写 B1 回执 =', j(r.r))
console.log('  写 B1 回执字段 =', keysOf(r.r))
console.log('  回读 A1:C2 =', j((await rd(`${BK}合并!A1:C2`)).values))
console.log('  合并区还在？ merges =', j((await call('read_format', { address: `${BK}合并!A1:C2` })).r.merges))
r = await call('write_range', {
    address: `${BK}合并!A1:C2`,
    value: [['整块1', '整块2', '整块3'], ['整块4', '整块5', '整块6']]
})
console.log('  整块写 2×3 到合并区回执 =', j(r.r))
console.log('  回读 =', j((await rd(`${BK}合并!A1:C2`)).values))

sec('A3 看起来像公式的字符串：真公式 vs 文本')
r = await call('write_range', { address: `${BK}空白!A1`, value: '=1+2' })
console.log('  真公式回执 =', j(r.r))
r = await call('write_range', { address: `${BK}空白!A2`, value: '=1+2', asText: true })
console.log('  asText 回执 =', j(r.r), '| 字段 =', keysOf(r.r))
console.log('  A1 读值 =', j((await rd(`${BK}空白!A1`)).values), ' A2 读值 =', j((await rd(`${BK}空白!A2`)).values))
console.log('  A1 读公式 =', j((await rd(`${BK}空白!A1`, { formula: true })).values),
    ' A2 读公式 =', j((await rd(`${BK}空白!A2`, { formula: true })).values))
console.log('  asText 回执里有没有「这串是公式但按文本写了」的字段？',
    Object.keys(r.r || {}).filter((k) => /text|formula/i.test(k)))

sec('A4 数字字符串落进去是什么类型')
r = await call('write_range', {
    address: `${BK}空白!C1`,
    value: [['00123', '2024-01-01', '1,234', '50%', 123]]
})
console.log('  回执 =', j(r.r))
const back = await rd(`${BK}空白!C1:G1`)
console.log('  回读 values =', j(back.values))
console.log('  回读类型 =', j(typed(back.values)))
console.log('  回执/回读里的类型提示 =', j({
    numericText: back.numericText, numericTextNote: back.numericTextNote, writtenTypes: back.writtenTypes
}))
console.log('  C1:G1 数字格式 =', j((await call('read_format', { address: `${BK}空白!C1:G1` })).r.numberFormats))

/* ================================================================== *
 * B. 写完有没有回读校验
 * ================================================================== */
sec('B5a verify:true 到底回读了多少')
const forty = Array.from({ length: 40 }, (_, i) => [i + 1])
r = await call('write_range', { address: `${BK}空白!F1`, value: forty, verify: true })
console.log('  40 行写 verify 回执 verify =', j(r.r.verify), '| written =', j(r.r.written))

sec('B5b verify:true 遇到区域中间的公式错误')
r = await call('write_range', {
    address: `${BK}空白!H1`,
    value: [['正常', 1], ['中间', '=1/0'], ['正常', 3]],
    verify: true
})
console.log('  回执 verify =', j(r.r.verify))
console.log('  formulaErrors =', r.r.formulaErrors, ' formulaEmpty =', r.r.formulaEmpty, ' warning =', j(r.r.warning, 300))

sec('B5c 文本格式格子上写公式（真机上不计算）')
await call('format_range', { address: `${BK}空白!J1`, format: { numberFormat: '@' } })
r = await call('write_range', { address: `${BK}空白!J1`, value: '=1+1', verify: true })
console.log('  回执 =', j(r.r))
console.log('  回读值 =', j((await rd(`${BK}空白!J1`)).values),
    ' 回读公式 =', j((await rd(`${BK}空白!J1`, { formula: true })).values))

sec('B5d 超范围 / 表不存在：会不会还报 ok:true')
r = await call('write_range', { address: `${BK}空白!K1`, value: [[1, 2], [3, 4], [5, 6]] })
console.log('  3×2 写进单格地址 =', r.ok ? j(r.r) : `抛错：${r.err}`)
r = await call('write_range', { address: `${BK}没有这张表!A1`, value: 1 })
console.log('  写不存在的表 =', r.ok ? j(r.r) : `抛错：${r.err}`)
r = await call('write_range', { address: `${BK}空白!K1:L1`, value: [[1, 2], [3, 4], [5, 6]] })
console.log('  3×2 数据写进 1×2 区域 =', r.ok ? j(r.r) : `抛错：${r.err.slice(0, 220)}`)
console.log('  该区域事后内容（上一轮扩区写过的 K1:L3，本次没再加 5/6） =', j((await rd(`${BK}空白!K1:L2`)).values))

sec('B6 写完立刻回读同一区域：值 / 公式 / 数字格式')
r = await call('write_range', { address: `${BK}数据!B2:C3`, value: [[999, 7], [888, 8]] })
console.log('  写回执字段 =', keysOf(r.r), '| overwritten =', r.r.overwritten)
const rb = await rd(`${BK}数据!B2:C3`)
console.log('  回读值 =', j(rb.values), '| 类型 =', j(typed(rb.values)))
console.log('  回读公式 =', j((await rd(`${BK}数据!B2:C3`, { formula: true })).values))
console.log('  B2:C3 数字格式 =', j((await call('read_format', { address: `${BK}数据!B2:B3` })).r.numberFormats))
console.log('  —— 往日期列写数字 ——')
r = await call('write_range', { address: `${BK}日期列!A6`, value: 45292 })
console.log('  回执 =', j(r.r), '| 字段 =', keysOf(r.r))
console.log('  日期列 A2:A6 回读 =', j((await rd(`${BK}日期列!A2:A6`)).values))
console.log('  日期列数字格式 =', j((await call('read_format', { address: `${BK}日期列!A2:A6` })).r.numberFormats))
console.log('  回执里提到数字格式/日期？', Object.keys(r.r || {}).filter((k) => /format|date|number/i.test(k)))

sec('B7 写公式后不重算：读回是公式还是缓存值')
r = await call('write_range', { address: `${BK}空白!L1`, value: '=1+1' })
console.log('  evaluate=true 簿 回执 =', j(r.r))
console.log('  读值 =', j((await rd(`${BK}空白!L1`)).values),
    ' 读公式 =', j((await rd(`${BK}空白!L1`, { formula: true })).values))
r = await call('write_range', { address: `[不重算.xlsx]S1!A1`, value: '=1+1' })
console.log('  evaluate=false 簿 回执 =', j(r.r))
console.log('  读值 =', j((await rd(`[不重算.xlsx]S1!A1`)).values))

/* ================================================================== *
 * C. 备份能不能用
 * ================================================================== */
sec('C8 备份生成了什么，能不能恢复')
r = await call('write_range', { address: `${BK}备份源!A2:C3`, value: [[1, 2, 3], [4, 5, 6]], backup: true })
console.log('  回执 backup =', j(r.r.backup))
console.log('  backupNote =', j(r.r.backupNote, 400))
const bkName = (r.r.backup && r.r.backup.sheet) || (r.r.backupSkipped ? null : null)
console.log('  备份表现有表 =', j((await backupCount()).names))
console.log('  备份表内容(A1 起) =', bkName ? j((await rd(`${BK}${bkName}!A1:C3`)).values) : '（没有备份表）')
console.log('  备份表公式(A1 起) =', bkName ? j((await rd(`${BK}${bkName}!A1:C3`, { formula: true })).values) : '（没有备份表）')
console.log('  原表现已被覆盖 =', j((await rd(`${BK}备份源!A1:C3`)).values))
console.log('  —— 有没有「一键恢复」工具 ——')
const noTool = await call('restore_backup', { backup: bkName || '' })
console.log('  调 restore_backup =', noTool.ok ? j(noTool.r) : `抛错：${noTool.err.slice(0, 200)}`)
console.log('  —— 用 copy_range 把备份复制回去 ——')
r = await call('copy_range', { from: `${BK}${bkName || 'AAA'}!A1:C3`, to: `${BK}备份源!A1` })
console.log('  copy_range 回执 =', j(r.r))
console.log('  恢复后值 =', j((await rd(`${BK}备份源!A1:C3`)).values))
console.log('  恢复后公式 =', j((await rd(`${BK}备份源!A1:C3`, { formula: true })).values))

sec('C9 备份表会不会污染 list_sheets / analyze_sheet / audit_range')
const ls = await call('list_sheets', { compact: true })
console.log('  list_sheets.sheets =', j(ls.r.sheets), '| backupCount =', ls.r.backupCount)
const an = await call('analyze_sheet', {})
console.log('  analyze_sheet({}) 返回 =', an.ok ? j(an.r, 400) : `抛错：${an.err}`)
const an2 = await call('analyze_sheet', { sheets: [bkName], groupBy: 'A' })
console.log('  把备份表当业务表分析 analyze_sheet({sheets:[备份表],groupBy:"A"}) =',
    an2.ok ? j({ summary: an2.r.summary, table: an2.r.table && an2.r.table.sheet, out: an2.r.out }, 400) : `抛错：${an2.err.slice(0, 160)}`)
const au = await call('audit_range', { address: `${BK}数据!A1:D6` })
console.log('  audit_range 回执 keys =', keysOf(au.r), '| 有备份表混入？', JSON.stringify(au.r || {}).includes('_备份_'))

sec('C10 cleanup_backups 的 dryRun / keep')
for (let i = 0; i < 4; i++) {
    await call('write_range', { address: `${BK}备份源!A2:C2`, value: [[i, i, i]], backup: true })
}
console.log('  建了 4 次备份后 =', j((await backupCount()).names))
r = await call('cleanup_backups', {})
console.log('  默认(dryRun) =', j({ scanned: r.r.scanned, dryRun: r.r.dryRun, keep: r.r.keep, kept: r.r.kept, wouldDelete: r.r.wouldDelete }, 800))
r = await call('cleanup_backups', { dryRun: false, keep: 1 })
console.log('  dryRun:false keep:1 =', j({ deleted: r.r.deleted, kept: r.r.kept, blocked: r.r.blocked }, 800))
console.log('  清理后剩余 =', j((await backupCount()).names))

/* ================================================================== *
 * D. 备份的边界
 * ================================================================== */
sec('D11 往空白区写 200 行：备份的是原区域还是扩后的区域')
const big = Array.from({ length: 200 }, (_, i) => [i + 1, 0, 0, 0, 0, 0])
r = await call('write_range', { address: `${BK}空白!N100`, value: big, backup: true })
console.log('  回执 address =', r.r.address, '| written =', j(r.r.written), '| overwritten =', r.r.overwritten)
console.log('  backup =', j(r.r.backup), '| backupSkipped =', r.r.backupSkipped, '| backupNote =', j(r.r.backupNote, 200))
console.log('  备份表里真的有内容吗？ =', r.r.backup ? j({ values: (await rd(`${BK}${r.r.backup.sheet}!A1:F2`)).values, empty: (await rd(`${BK}${r.r.backup.sheet}!A1:F200`)).empty }) : '（本次没建备份）')

sec('D12 backup:false 与默认：有没有提醒「本次无备份」')
let before = (await backupCount()).count
r = await call('write_range', { address: `${BK}数据!A1`, value: [['编号', '金额', '数量', '小计']] })
console.log('  默认写(不传 backup) 回执有 backup 字段？', 'backup' in (r.r || {}), '| backupSkipped？', 'backupSkipped' in (r.r || {}))
console.log('  备份表数量变化 =', before, '→', (await backupCount()).count)
before = (await backupCount()).count
r = await call('write_range', { address: `${BK}数据!B1`, value: '金额', backup: false })
console.log('  backup:false 回执 =', j(r.r), '| 字段 =', keysOf(r.r))
console.log('  备份表数量变化 =', before, '→', (await backupCount()).count)
before = (await backupCount()).count
r = await call('sort_range', { address: `${BK}排序!A1:B4`, column: 2 })
console.log('  sort_range 默认回执 backup =', j(r.r.backup))
console.log('  备份表数量变化 =', before, '→', (await backupCount()).count)

/* ================================================================== *
 * E. 批量/事务
 * ================================================================== */
sec('E13 batch transaction:3 步第 3 步失败，回滚值/公式/格式/合并')
r = await call('batch', {
    transaction: true,
    operations: [
        { tool: 'write_range', args: { address: `${BK}事务!A1:B1`, value: [[777, 888]] } },
        { tool: 'write_range', args: { address: `${BK}事务!C1:C3`, value: [[9], [9], [9]] } },
        { tool: 'write_range', args: { address: `${BK}不存在!A1`, value: 1 } }
    ]
})
console.log('  回执 =', j({ executed: r.r.executed, failed: r.r.failed, transaction: r.r.transaction, note: r.r.note }, 900))
console.log('  回读 A1:C3 值 =', j((await rd(`${BK}事务!A1:C3`)).values))
console.log('  回读 A1:C3 公式 =', j((await rd(`${BK}事务!A1:C3`, { formula: true })).values))
console.log('  B1:B3 数字格式 =', j((await call('read_format', { address: `${BK}事务!B1:B3` })).r.numberFormats))

sec('E13b 事务里的 format_range：回滚后格式回不回去')
r = await call('batch', {
    transaction: true,
    operations: [
        { tool: 'write_range', args: { address: `${BK}事务!E1`, value: '新值' } },
        { tool: 'format_range', args: { address: `${BK}事务!E1`, format: { bgColor: 'FF0000', bold: true } } },
        { tool: 'write_range', args: { address: `${BK}不存在!A1`, value: 1 } }
    ]
})
console.log('  回执 transaction =', j(r.r.transaction, 900))
console.log('  E1 值 =', j((await rd(`${BK}事务!E1`)).values))
console.log('  E1 底色(假环境读回) =', wps.sheet('事务').Range('E1').Interior.Color, '(0=无底色, 0xFF0000=红)')

sec('E13c merge_cells 放进 transaction')
r = await call('batch', {
    transaction: true,
    operations: [
        { tool: 'write_range', args: { address: `${BK}事务!A1`, value: 1 } },
        { tool: 'merge_cells', args: { address: `${BK}事务!A1:B1` } }
    ]
})
console.log('  回执 =', r.ok ? j(r.r, 600) : `抛错：${r.err}`)

sec('E14 batch 里写操作后紧跟 read_range 读同一区域')
r = await call('batch', {
    operations: [
        { tool: 'write_range', args: { address: `${BK}空白!P1`, value: [['新值', 42]] } },
        { tool: 'read_range', args: { address: `${BK}空白!P1:Q1` } }
    ]
})
const step2 = (r.r.results || [])[1]
console.log('  read_range 那步的 values =', j(step2 && step2.result && step2.result.values))

/* ================================================================== *
 * F. 写入规模
 * ================================================================== */
sec('F15 300 行 × 6 列写的回执大小')
const huge = Array.from({ length: 300 }, (_, i) => [i + 1, `名称${i + 1}`, i * 1.5, '备注', i % 7, i % 3])
r = await call('write_range', { address: `${BK}空白!Y1`, value: huge })
const raw = JSON.stringify(r.r)
console.log('  回执原文 =', j(r.r))
console.log('  回执字符数 =', raw.length, '| 自声明 _maxChars =', r.r._maxChars, '| 有 values 字段？', 'values' in r.r)
const after = truncateToolResult(r.r)
console.log('  过传输层后长度 =', after.length, '| 被裁剪？', after.includes('已裁剪') || after.includes('省略'))
console.log('  过传输层后文本 =', j(after, 700))
console.log('  回读末行 =', j((await rd(`${BK}空白!Y300:AD300`)).values))

sec('F15b 300 行 × 6 列「覆盖已有数据」的回执大小')
const huge2 = huge.map((row) => row.map((v) => (typeof v === 'number' ? v + 1 : v)))
r = await call('write_range', { address: `${BK}空白!Y1`, value: huge2 })
const raw2 = JSON.stringify(r.r)
console.log('  回执字符数 =', raw2.length, '| overwritten =', r.r.overwritten,
    '| overwrittenBefore 条数 =', (r.r.overwrittenBefore || []).length,
    '| 自声明 _maxChars =', r.r._maxChars)
const after2 = truncateToolResult(r.r)
console.log('  过传输层后长度 =', after2.length, '| 被裁剪？', /已裁剪|省略/.test(after2))
console.log('  过传输层后文本(前 600) =', j(after2, 600))

console.log('\n\n===== 完 =====')
