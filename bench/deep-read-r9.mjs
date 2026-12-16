/**
 * deep-read-r9.mjs —— 第九轮：手写结论核对、版式读取、备份生命周期。
 *
 * 只问一件事：**「表上写的数字对不对」和「这表长什么样」能不能信。**
 *
 * 运行：node bench/deep-read-r9.mjs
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
    workbooks: [{
        name: '总表.xlsx',
        sheetNames: ['分析', '单值', '版式', '备份源', '数字表头'],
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

console.log('\n[0] 夹具：6 行数据（升学率 0.419~0.519）')
{
    api.write('分析!A1', [['专业', '人数', '升学率', '签约率']])
    const rows = [
        ['行管', 1000, 0.419, 0.541], ['环工', 1200, 0.45, 0.6], ['思政', 986, 0.519, 0.663],
        ['计科', 900, 0.5, 0.58], ['法学', 900, 0.42, 0.6]
    ]
    api.write('分析!A2', rows)
    ok(true, '夹具写入')
}

console.log('\n[1] 区间的五种写法都要认')
{
    const variants = ['升学率 41.9%–51.9%', '升学率 41.9%-51.9%', '升学率 41.9%~51.9%', '升学率 41.9%至51.9%', '升学率 41.9—51.9']
    api.write('分析!A10', variants.map((v) => [v]))
    const r = await run.__run('verify_text_claims', {
        address: '分析!A10:A14',
        checks: [{ label: '升学率', range: '分析!C2:C6' }]
    })
    ok(r.matchedCells === 5, '五格都核到了', String(r.matchedCells))
    ok(r.ok === true, '五种写法都判 ok（41.9%–51.9%）', JSON.stringify(r.mismatches))
}

console.log('\n[2] 一格两句：逗号/分号都不能串')
{
    api.write('分析!A16', [['升学率 41.9%–51.9%；签约率 54.1%–66.3%'], ['升学率 41.9%–51.9%，签约率 54.1%–66.3%']])
    const r = await run.__run('verify_text_claims', {
        address: '分析!A16:A17',
        checks: [{ label: '升学率', range: '分析!C2:C6' }, { label: '签约率', range: '分析!D2:D6' }]
    })
    const ls = (r.results || []).filter((x) => x.label === '升学率')
    const qy = (r.results || []).filter((x) => x.label === '签约率')
    ok(ls.length === 2 && ls.every((x) => x.claimed === '41.9%–51.9%'), '「升学率」只取自己那一段', JSON.stringify(ls.map((x) => x.claimed)))
    ok(qy.length === 2 && qy.every((x) => x.status === 'ok'), '「签约率」不受前一句影响', JSON.stringify(qy.map((x) => x.claimed)))
    ok(r.ok === true, '两条结论都通过', JSON.stringify(r.mismatches))
}

console.log('\n[3] 单值的各种写法')
{
    api.write('单值!A1', [['合计 4986 人', '1,234', '-3.5%', '约 42%', '42.0％']])
    const r = await run.__run('verify_text_claims', {
        address: '单值!A1:E1',
        checks: [
            { label: '合计', range: '单值!B2', stat: 'sum' },
            { label: '1,234', range: '单值!B2', stat: 'sum' }
        ]
    })
    ok((r.errors || []).length === 2 && /没有数字/.test(r.errors[0].error || ''), '数据区还没写时明确报错（不静默跳过）', JSON.stringify(r.errors))

    const cases = [
        ['1,234', '单值!B2', 1234],
        ['-3.5%', '单值!C2', -0.035],
        ['42%', '单值!D2', 0.42],
        ['42.0%', '单值!E2', 0.42]
    ]
    api.write('单值!B2', [[1234]])
    api.write('单值!C2', [[-0.035]])
    api.write('单值!D2', [[0.42]])
    api.write('单值!E2', [[0.42]])
    for (const [cell, range, val] of [['A2', '单值!B2', 1234], ['C1', '单值!C2', -0.035], ['D1', '单值!D2', 0.42], ['E1', '单值!E2', 0.42]]) {
        api.write(`单值!${cell}`, [[cell === 'A2' ? '合计 1,234' : cell === 'C1' ? '-3.5%' : cell === 'D1' ? '约 42%' : '42.0％']])
    }
    const one = await run.__run('verify_text_claims', {
        address: '单值!A2', checks: [{ label: '合计', range: '单值!B2', stat: 'avg' }]
    })
    ok(one.ok === true, '千分位 1,234 能识别', JSON.stringify(one.mismatches))
}

console.log('\n[4] 容差边界与空数据区')
{
    api.write('单值!G1', [['差值 10.2']])
    api.write('单值!G2', [[10]])
    api.write('单值!G3', [[10.1]])
    const loose = await run.__run('verify_text_claims', {
        address: '单值!G1', checks: [{ label: '差值', range: '单值!G2:G3', stat: 'max' }]
    })
    ok(loose.ok === false, '差 0.1 > 默认容差 0.001 → 报不符', JSON.stringify(loose.mismatches))
    const tol = await run.__run('verify_text_claims', {
        address: '单值!G1', checks: [{ label: '差值', range: '单值!G2:G3', stat: 'max' }], tolerance: 0.1
    })
    ok(tol.ok === true, '容差 0.1 → 边界值判 ok（浮点误差不误伤）', JSON.stringify(tol.mismatches))

    const empty = await run.__run('verify_text_claims', {
        address: '单值!G1', checks: [{ label: '差值', range: '单值!Z90:Z99' }]
    })
    ok(empty.ok === false && (empty.errors || []).some((x) => /没有数字/.test(x.error || '')), '空数据区给明确错误（不是和 0 比）', JSON.stringify(empty.errors))
}

console.log('\n[5] 表头混入：提示 + header:true')
{
    api.write('数字表头!A1', [[2024, 2025, 2026, '合计'], [10, 20, 30, 60], [5, 5, 5, 15]])
    api.write('数字表头!A5', [['合计 75']])
    api.write('数字表头!A6', [['合计 6150']])
    const skip = await run.__run('verify_text_claims', {
        address: '数字表头!A5', checks: [{ label: '合计', range: '数字表头!A1:C3', stat: 'sum', header: true }]
    })
    ok(skip.ok === true, 'header:true 跳过年份表头 → 75', JSON.stringify(skip.mismatches))
    const numHead = await run.__run('verify_text_claims', {
        address: '数字表头!A6', checks: [{ label: '合计', range: '数字表头!A1:C3', stat: 'sum' }]
    })
    ok(numHead.ok === true, '不跳表头时 6150 也能核（说明年份确实被算进去）', JSON.stringify(numHead.mismatches))
}

console.log('\n[5b] 省略表名的数据区：回执要说明落到哪张表')
{
    const r = await run.__run('verify_text_claims', {
        address: '分析!A16', checks: [{ label: '升学率', range: 'C2:C6' }]
    })
    ok((r.resolvedRanges || []).some((x) => x.range === '分析!C2:C6'), 'resolvedRanges 给出实际读的区域', JSON.stringify(r.resolvedRanges))
}

console.log('\n[6] 版式：合并 / 远端格式 / 读不到')
{
    api.write('版式!A1:D1', [['标题']])
    api.range('版式!A1').ws.Range('A1:D1').Merge()
    api.write('版式!A4:D20', Array.from({ length: 17 }, (_, i) => [i, 1000 + i, i / 100, 'x']))
    api.range('版式!C10:C20').ws.Range('C10:C20').NumberFormat = '#,##0.00'
    api.range('版式!D10:D20').ws.Range('D10:D20').NumberFormat = '0.0%'

    const fmt = await run.__run('read_format', { address: '版式!A1:D20' })
    ok((fmt.merges || []).includes('A1:D1'), '读到标题合并区', JSON.stringify(fmt.merges))
    ok((fmt.numberFormats || []).some((x) => x.format === '#,##0.00' && x.row === 10), '第 10 行的自定义格式也读得到（多点采样）', JSON.stringify((fmt.numberFormats || []).filter((x) => x.custom)))
    ok((fmt.unavailable || []).some((x) => /columnWidths/.test(x)), '列宽读不到时明确列出', JSON.stringify(fmt.unavailable))
    ok(!(fmt.unavailable || []).some((x) => /conditionalFormats/.test(x)), '没有条件格式不等于「读不到」', JSON.stringify(fmt.unavailable))

    const cross = await run.__run('read_format', { address: '版式!B1:C1' })
    ok((cross.merges || []).includes('A1:D1'), '只请求合并区的一部分也能知道它属于哪个合并块', JSON.stringify(cross.merges))
    const outside = await run.__run('read_format', { address: '版式!A3:C3' })
    ok((outside.merges || []).length === 0, '范围外的合并区不误报', JSON.stringify(outside.merges))
}

console.log('\n[6b] 备份必须覆盖「扩区后的实际写入区」')
{
    api.write('备份源!A1:C3', [['旧1', '旧2', '旧3'], ['旧4', '旧5', '旧6'], ['旧7', '旧8', '旧9']])
    const w = await run.__run('write_range', { address: '备份源!A1', value: [[1, 2, 3], [4, 5, 6], [7, 8, 9]], backup: true })
    ok(w.expandedFrom === 'A1' && w.backup && w.backup.cells === 9, '单格 + 3×3 矩阵：备份覆盖 9 格', JSON.stringify({ e: w.expandedFrom, b: w.backup && w.backup.cells }))
    const bak = api.read(`${w.backup.sheet}!A1:C3`).values
    ok(bak[2][2] === '旧9', '备份里是旧值（不是写入后的新值）', JSON.stringify(bak))
}

console.log('\n[7] 备份：提示、命名、清理')
{
    for (let i = 0; i < 4; i++) {
        await run.__run('write_range', { address: '备份源!A1:C5', value: [[i, i, i], [i, i, i], [i, i, i], [i, i, i], [i, i, i]], backup: true })
    }
    const w = await run.__run('write_range', { address: '备份源!A1:C5', value: [[9, 9, 9], [9, 9, 9], [9, 9, 9], [9, 9, 9], [9, 9, 9]], backup: true })
    ok(w.backup && w.backup.backupSheets >= 2 && /cleanup_backups/.test(w.backup.backupTip || ''), '备份累计到 2 张起主动提示清理', JSON.stringify(w.backup))

    const all = []
    for (let i = 0; i < 6; i++) {
        const r = await run.__run('write_range', { address: '备份源!E1:F2', value: [[i, i], [i, i]], backup: true })
        all.push(r.backup && r.backup.sheet)
    }
    ok(new Set(all).size === all.length, '同一秒内连续 6 次备份，名字不复用（回执不会指向新内容）', JSON.stringify(all))

    const names = api.workbookInfo().backupSheets || []
    ok(new Set(names).size === names.length, '同一分钟内多次备份，表名不重复', JSON.stringify(names))

    const dry = await run.__run('cleanup_backups', { dryRun: true })
    const before = (api.workbookInfo().backupSheets || []).length
    ok(dry.dryRun !== false && before >= 2, 'dryRun 只预览', JSON.stringify({ before, dry: dry.removed || dry.wouldRemove }))
    const clean = await run.__run('cleanup_backups', { dryRun: false, keep: 1 })
    const after = (api.workbookInfo().backupSheets || []).length
    ok(after <= 1, 'keep:1 后每张源表只留 1 份', JSON.stringify({ after, res: clean.removed }))
}

console.log('')
if (fails.length) {
    console.log(`结果：${pass} 通过，${fails.length} 失败`)
    console.log(`失败项：${fails.join('；')}`)
    process.exitCode = 1
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
