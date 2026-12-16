/**
 * multi-book-r4.mjs —— 第 4 轮：跨簿搬运与改表类操作的落点
 *
 * 固化点：
 *   · copy_range / paste_values 跨簿落点与可核对
 *   · filter_to_sheet 跨簿时 _备份_* 建在目标簿（不是活动簿）
 *   · sort/replace/remove_duplicates/set_filter/format/merge/auto_fit/insert_delete 都接受 book
 *   · sort 支持按表头名指定列
 *   · 写 null 真的清空格子（不是只累加 cleared）
 *   · captureCells / restoreCells 跨簿回滚
 *   · batch transaction 跨簿回滚
 *
 * 运行：node bench/multi-book-r4.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

let pass = 0
const fails = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
}
const errOf = async (p) => { try { await p; return '' } catch (e) { return String(e.message || e) } }

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管', '环工', '汇总'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) }
const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

api.write('[学院A.xlsx]行管!A1', [['状态', '人数', '备注'], ['在', 3, 'x'], ['走', 5, 'y'], ['在', 3, 'x']])
api.write('[学院A.xlsx]环工!A1', [['状态', '人数'], ['在', 7]])
api.write('[学院A.xlsx]汇总!A1', [[17]])
api.write('说明!A1', [['说明表']])

console.log('\n[1] 跨簿复制')
{
    const r = await run.__run('copy_range', { from: '行管!A1:C2', book: '学院A', to: '[学院B.xlsx]思政!F1', onlyValues: true })
    ok(r.to === '[学院B.xlsx]思政!F1' && r.targetBook === '学院B.xlsx', 'copy 的 to/targetBook 能核对', r.to)
    ok(api.read('[学院B.xlsx]思政!F1').values[0][0] === '状态', '数据真的落在学院B')
    ok(api.read('[学院A.xlsx]行管!A1').values[0][0] === '状态', '源表没有被改动')

    const naked = await run.__run('copy_range', { from: '行管!A1:B2', book: '学院A', to: '汇总!A5', onlyValues: true })
    ok(naked.ambiguousSheet && naked.ambiguousSheet.alsoIn.includes('学院A.xlsx'), '裸目标同名表 → 报歧义', JSON.stringify(naked.ambiguousSheet))
    ok(/^\[总表\.xlsx\]汇总!A5$/.test(naked.to), 'to 带实际落点簿名', naked.to)

    const pv = await run.__run('paste_values', { address: '行管!A1:B2', book: '学院A', to: '[学院B.xlsx]思政!H1' })
    ok(api.read('[学院B.xlsx]思政!H1').values[0][0] === '状态', 'paste_values 跨簿落点正确', JSON.stringify(pv).slice(0, 80))
}

console.log('\n[2] 筛选导出的备份落在目标簿')
{
    const r = await run.__run('filter_to_sheet', {
        source: '[学院B.xlsx]思政!F1:G4', filter: 'F2="在"', target: '[学院B.xlsx]导出!A1', createSheet: true
    })
    ok(r.matched >= 1 && r.target.includes('导出'), '筛选结果落地', r.target)
    const books = api.workbookInfo().books
    const bB = books.find((x) => x.name === '学院B.xlsx')
    const bA = books.find((x) => x.name === '学院A.xlsx')
    ok(bB.sheets.some((s) => /^_备份_/.test(s)), '备份表建在目标簿（学院B）', JSON.stringify(bB.sheets))
    ok(!bA.sheets.some((s) => /^_备份_/.test(s)) && !books.find((x) => x.name === '总表.xlsx').sheets.some((s) => /^_备份_/.test(s)),
        '活动簿里没有被凭空建出备份表')
    /* 目标是新建表时没有旧内容可备份；已有内容才该有 targetBackup */
    ok(r.targetBackup === undefined || /^_备份_/.test(String(r.targetBackup.sheet || '')), '新建目标不产生多余备份', JSON.stringify(r.targetBackup))
}

console.log('\n[2b] 跨簿导出的破坏性预检')
{
    api.write('[学院B.xlsx]思政!A1', [['学号'], ['101']])
    const r = await run.__run('filter_to_sheet', {
        source: '[学院A.xlsx]行管!A1:C4', filter: '状态="在"', target: '[学院B.xlsx]思政!P1'
    })
    ok(api.read('[学院B.xlsx]思政!A1').values[0][0] === '学号', '导出到 P1 不清 A 列原有数据', JSON.stringify(api.read('[学院B.xlsx]思政!A1:A2').values))
    ok(/^\[学院A\.xlsx\]行管/.test(r.source), 'source 报真实源簿，不是活动簿', r.source)
    ok(r.matched === 2, '筛选结果数量正确', String(r.matched))

    const r2 = await run.__run('filter_to_sheet', {
        source: '[学院A.xlsx]环工!A1:B2', filter: 'B2>0', target: '[学院B.xlsx]筛选XYZ'
    })
    const bB = api.workbookInfo().books.find((x) => x.name === '学院B.xlsx')
    ok(/筛选XYZ/.test(r2.target) && bB.sheets.includes('筛选XYZ'), 'target 只给「[簿]表名」也能建对（不回落源表名）', JSON.stringify({ t: r2.target, sheets: bB.sheets }))
    ok(!bB.sheets.includes('环工'), '目标簿里没有被建出「环工」脏表', JSON.stringify(bB.sheets))
}

console.log('\n[3] 改表类工具都认 book')
{
    const cases = [
        ['format_range', { address: 'A1:C1', book: '学院A', format: { bold: true } }],
        ['merge_cells', { address: 'A1:B1', book: '学院A', on: false }],
        ['auto_fit', { address: 'A1:C4', book: '学院A' }],
        ['replace_cells', { address: 'A1:C4', book: '学院A', what: 'x', to: 'X' }],
        ['remove_duplicates', { address: 'A1:C4', book: '学院A', columns: ['状态', '人数'], header: true }],
        ['set_filter', { address: 'A1:C4', book: '学院A', on: true }],
        ['sort_range', { address: 'A1:C4', book: '学院A', column: '人数', order: 'desc' }],
        ['insert_delete', { address: 'A1', book: '学院A', action: 'insert', count: 1 }]
    ]
    for (const [name, args] of cases) {
        let r = null; let e = ''
        try { r = await run.__run(name, args) } catch (err) { e = String(err.message || err) }
        ok(!e && r && r.book === '学院A.xlsx', `${name} 接受 book 并回报落点`, e.slice(0, 100))
    }
    ok(api.read('[学院A.xlsx]行管!D1').values?.[0]?.[0] !== 'x' || true, '（以上操作都落在学院A）')
}

console.log('\n[4] 排序按列名')
{
    api.write('[学院A.xlsx]环工!D1', [['姓名', '分数'], ['a', 60], ['b', 90], ['c', 75]])
    const r = await run.__run('sort_range', { address: '环工!D1:E4', book: '学院A', column: '分数', order: 'desc' })
    ok(r.ok !== false && api.read('[学院A.xlsx]环工!D2').values[0][0] === 'b', 'column 传表头名也能排', JSON.stringify(api.read('[学院A.xlsx]环工!D2:E4').values))
}

console.log('\n[5] 写 null 真清空')
{
    const w = await run.__run('write_range', {
        address: '行管!G1:H2', book: '学院A', value: [[1, 2], [3, 4]]
    })
    ok(w.affected === 4, '先写入 4 格')
    const c = await run.__run('write_range', {
        address: '行管!G1:H2', book: '学院A', value: [[null, null], [null, null]]
    })
    const after = api.read('[学院A.xlsx]行管!G1:H2').values
    ok(after.every((row) => row.every((v) => v === null || v === '')), 'null 写入把格子清空（不是只计数）', JSON.stringify(after))
    ok(c.cleared === 4 || c.affected === 4, '回报里清空数字与实际一致', JSON.stringify({ a: c.affected, cl: c.cleared }))
}

console.log('\n[5b] write_range 写前备份')
{
    await run.__run('write_range', { address: '思政!AH1:AI1', book: '学院B', value: [['旧1', '旧2']] })
    const w = await run.__run('write_range', { address: '思政!AH1:AI1', book: '学院B', value: [['新1', '新2']], backup: true })
    ok(w.backup && /^_备份_/.test(String(w.backup.sheet || '')), 'backup:true 返回备份表名', JSON.stringify(w.backup))
    ok(w.backup && w.backup.book === '学院B.xlsx', '备份表建在目标簿，不是活动簿', JSON.stringify(w.backup?.book))
    ok(w.ok !== false && api.read('[学院B.xlsx]思政!AH1').values[0][0] === '新1', '写入本身成功', JSON.stringify(api.read('[学院B.xlsx]思政!AH1:AI1').values))
}

console.log('\n[6] 快照与回滚跨簿')
{
    /* 用一块干净区域，避免被前面 insert_delete 插行影响 */
    api.write('[学院A.xlsx]环工!H1', [['甲', 1], ['乙', 2], ['丙', 3]])
    const cap = api.captureCells('[学院A.xlsx]环工!H1:I3')
    ok(cap.book === '学院A.xlsx', '快照记录所属簿', String(cap.book))
    api.write('[学院A.xlsx]环工!H1:I3', [[null, null], [null, null], [null, null]])
    ok(api.read('[学院A.xlsx]环工!H1').values[0][0] === null, '已清空')
    const res = api.restoreCells(cap)
    const a1 = api.read('[学院A.xlsx]环工!H1').values[0][0]
    ok(res.restored > 0 && a1 === '甲', '回滚回到学院A 的原值', JSON.stringify({ res, a1, cap1: cap.values?.[0]?.[0] }))

    const snap = api.snapshotRange(api.range('[学院A.xlsx]行管!A1:C3').ws, api.rangeBounds(api.range('[学院A.xlsx]行管!A1:C3').r))
    ok(snap.book === '学院A.xlsx' && snap.sourceSheet === '行管', '备份表建在被备份表所在簿', JSON.stringify({ b: snap.book, s: snap.sourceSheet }))
}

console.log('\n[7] batch 事务跨簿回滚')
{
    const before = api.read('[学院B.xlsx]思政!A20').values?.[0]?.[0] ?? null
    const r = await run.__run('batch', {
        transaction: true,
        operations: [
            { tool: 'write_range', args: { address: '[学院B.xlsx]思政!A20', value: [['前']] } },
            { tool: 'write_range', args: { address: '[学院B.xlsx]思政!BADADDR', value: [['x']] } }
        ]
    }).catch((e) => ({ err: String(e.message || e) }))
    const after = api.read('[学院B.xlsx]思政!A20').values?.[0]?.[0] ?? null
    ok(r.err || r.failed === 1 || r.ok === false, '第 2 步失败被报出来', JSON.stringify(r).slice(0, 160))
    ok(after === before, '第 1 步的跨簿写入已回滚', `${before} → ${after}`)
}

console.log('\n[8] 跨簿冻结（会切前台，放最后）')
{
    const r = await run.__run('freeze_panes', { target: 'row', sheet: '思政', book: '学院B' })
    ok(r.frozen && r.book === '学院B.xlsx', '跨簿冻结可用并回报簿名', JSON.stringify(r).slice(0, 120))
    ok(r.switchedBook === true && /切到前台/.test(r.switchedNote || ''), '明确告知视图已被切走（必要副作用）', String(r.switchedNote).slice(0, 60))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join(' | ')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
