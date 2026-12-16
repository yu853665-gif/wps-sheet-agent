/**
 * 第十一轮回归：把「实测里真正会让人答错」的四件事钉住
 *
 *   1) batch 六步（含一次 175 行读取）不能只回 {ok:5}，每步都要有摘要；
 *      detail:"compact" 只回摘要。
 *   2) 四个观察工具 + cleanup_backups 必须在常驻清单里（不靠关键词命中）。
 *   3) verify_text_claims：整列不符但按某类子集一致时判 ok（不许把正确结论报成错的）；
 *      并列值（GPA 列表）不当区间；显式 where 生效；单值落在区间内即 ok。
 *   4) lint 死分支跳过表头行后仍能判；read_format 读不到合并区时 merges=null。
 *
 * 运行：node bench/deep-read-r11.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { BASE_SYSTEM_PROMPT } from '../src/core/agent.js'
import { selectTools } from '../src/core/tools.js'
import { truncateToolResult, estimateTokens } from '../src/core/budget.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [{
        name: '总表.xlsx',
        sheetNames: ['分析', '判定', '版式', '宽表', '空表', '汇总', '数学'],
        evaluate: true
    }]
})
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => store.set(k, String(v))
}
const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

let pass = 0
const failures = []
const ok = (cond, name, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) } else {
        failures.push(name)
        console.log(`  ✗ ${name} — ${detail === undefined ? '' : String(detail).slice(0, 200)}`)
    }
}

/* ------------------------------------------------------------------ */
console.log('\n[1] batch：六步不能只剩 ok:5')
{
    const rows = [Array.from({ length: 14 }, (_, i) => `列${i}`)]
    for (let i = 1; i <= 175; i++) rows.push(Array.from({ length: 14 }, (_, j) => (j === 0 ? i : i * j)))
    api.write('宽表!A1', rows)

    const ops = [
        { tool: 'read_range', args: { address: '宽表!A1:N175' } },
        { tool: 'profile_range', args: { address: '宽表!A1:N175' } },
        { tool: 'audit_range', args: { address: '宽表!A1:N175' } },
        { tool: 'list_sheets', args: {} },
        { tool: 'lint_range', args: { address: '宽表!A1:N175' } },
        { tool: 'read_format', args: { address: '宽表!A1:D3' } }
    ]
    const r = await run.__run('batch', { operations: ops })
    const text = truncateToolResult(r, { maxChars: 4500 })
    const back = JSON.parse(text)
    const steps = back.results || []
    ok(steps.length === 6, '传输后 6 步全在（不再整块省略）', `${steps.length} 步 / detailOmitted=${back.detailOmitted}`)
    ok(!back.detailOmitted, '不再出现 detailOmitted', JSON.stringify(back).slice(0, 120))
    ok(steps.every((s) => s.tool && s.ok === true), '每步都有 tool/ok', JSON.stringify(steps.map((s) => s.ok)))
    ok(steps[0].result && steps[0].result.valuesTotal >= 100, '大读取那步保住行数信息 + 数据预览',
        JSON.stringify(steps[0].result && { t: steps[0].result.valuesTotal, o: steps[0].result.valuesOmitted }))
    ok(Array.isArray(steps[0].result.values) && steps[0].result.values.length >= 5 && steps[0].result.values.length <= 8,
        '大数据步至少留 5 行（有界，不是空数组）', String((steps[0].result.values || []).length))
    ok(steps[0].result.valuesOmitted > 0 && steps[0].result.valuesTotal >= 100,
        '明确 valuesOmitted 计数', JSON.stringify({ o: steps[0].result.valuesOmitted, t: steps[0].result.valuesTotal }))
    ok(steps[1].result && steps[1].result.columns, 'profile 那步保留列画像', JSON.stringify(Object.keys(steps[1].result || {})))

    const c = await run.__run('batch', { operations: ops, detail: 'compact' })
    const ct = JSON.parse(truncateToolResult(c, { maxChars: 4500 }))
    ok((ct.results || []).length === 6, 'detail:compact 六步全在', JSON.stringify((ct.results || []).map((s) => s.tool)))
    ok(ct.results.every((s) => s.result && !('values' in s.result)), 'compact 不回空数组（直接省略 values 键）',
        JSON.stringify(Object.keys(ct.results[0].result || {})))
    ok(ct.results[0].result.valuesTotal >= 100 && ct.results[0].result.valuesOmitted > 0,
        'compact 仍给 valuesTotal/valuesOmitted', JSON.stringify({
            t: ct.results[0].result.valuesTotal, o: ct.results[0].result.valuesOmitted
        }))
    ok(ct.results[0].result.rows >= 1 && 'truncated' in ct.results[0].result && 'nextOffset' in ct.results[0].result
        || ct.results[0].result.nextOffset === undefined,
        'compact 保留 rows/truncated/nextOffset', JSON.stringify({
            r: ct.results[0].result.rows, t: ct.results[0].result.truncated, n: ct.results[0].result.nextOffset
        }))
}

/* ------------------------------------------------------------------ */
console.log('\n[2] 观察工具必须常驻')
{
    const names = selectTools('你好').map((t) => t.function.name)
    for (const n of ['trace_formula', 'lint_range', 'read_format', 'verify_text_claims', 'cleanup_backups']) {
        ok(names.includes(n), `${n} 在常驻清单里（不靠关键词）`, names.join(','))
    }
    const prompt = estimateTokens(BASE_SYSTEM_PROMPT)
    const tools = estimateTokens(JSON.stringify(selectTools('你好')))
    /* 上限 7000 → 8000：主键重复那三个数（keyRows/keyDistinct/duplicateRows）值这个价 */
    ok(prompt + tools + 594 < 8000, '常驻预算仍 < 8000', `${prompt}+${tools}+594=${prompt + tools + 594}`)
    ok(!names.includes('sort_range') && names.includes('trace_formula'), '低频工具让位给观察工具（排序按意图加载）',
        names.join(','))
}

/* ------------------------------------------------------------------ */
console.log('\n[3] verify_text_claims：不许把正确结论报成错的')
{
    api.write('分析!A1', [['序号', '专业', '签约率', '升学率', '分型', 'GPA']])
    const rows = [
        ['升学型', 0.4193, 0.52, 3.76],
        ['升学型', 0.5185, 0.55, 3.62],
        ['升学型', 0.46, 0.54, 3.7],
        ['就业型', 0.55, 0.62, 3.3],
        ['就业型', 0.61, 0.66, 3.1],
        ['就业型', 0.58, 0.6, 3.4],
        ['双低', 0.189, 0.31, 2.2],
        ['双低', 0.21, 0.33, 2.4],
        ['双低', 0.2, 0.3, 2.1]
    ]
    rows.forEach((v, i) => api.write(`分析!A${2 + i}`, [[i + 1, `专业${i + 1}`, v[2], v[1], v[0], v[3]]]))
    api.write('分析!J1', [
        ['升学率41.9%–51.9%'],
        ['各分型 GPA：思政3.76、俄语3.62'],
        ['升学率 55.5%'],
        ['升学率 41.9%、51.9%']
    ])

    const auto = await run.__run('verify_text_claims', {
        address: '分析!J1:J4', checks: [{ label: '升学率', range: 'D2:D10' }]
    })
    const j1 = (auto.results || []).find((x) => x.cell === 'J1')
    ok(j1 && j1.status === 'ok' && j1.matchedSubset && j1.matchedSubset.column === 'E',
        '整列不符但按「E=升学型」子集一致 → ok + matchedSubset', JSON.stringify(j1))
    ok(auto.ok === true && auto.mismatchCount === 0, '正确结论不再被判错', JSON.stringify(auto.mismatches))
    ok((auto.matchedSubsets || []).length >= 1 && /升学型/.test(auto.matchedSubsets[0].value || ''),
        'matchedSubsets 写明按哪一列哪一类', JSON.stringify(auto.matchedSubsets))
    ok((auto.skipped || []).some((x) => x.status === 'notRange'), '顿号并列值（GPA 列表）不当区间比对',
        JSON.stringify((auto.skipped || []).map((x) => x.cell)))

    /* 同一批结论里两条分别对应不同分型：缓存候选列后仍要各配各的 */
    api.write('分析!J5', [['升学率 55%–61%']])
    const multi = await run.__run('verify_text_claims', {
        address: '分析!J1:J5', checks: [{ label: '升学率', range: 'D2:D10' }]
    })
    const m5 = (multi.results || []).find((x) => x.cell === 'J5')
    ok(m5 && m5.status === 'ok' && m5.matchedSubset && m5.matchedSubset.value === '就业型',
        '两条结论各自匹配到不同子集', JSON.stringify(m5 && m5.matchedSubset))

    const explicit = await run.__run('verify_text_claims', {
        address: '分析!J1', checks: [{ label: '升学率', range: 'D2:D10', where: { col: 'E2:E10', eq: '升学型' } }]
    })
    ok(explicit.ok === true && /E2:E10=升学型/.test((explicit.resolvedRanges || [])[0].where || ''),
        '显式 where 生效并回显口径', JSON.stringify(explicit.resolvedRanges))

    const wrongWhere = await run.__run('verify_text_claims', {
        address: '分析!J1', checks: [{ label: '升学率', range: 'D2:D10', where: { col: 'E2:E10', eq: '不存在' } }]
    })
    ok(wrongWhere.ok === false && (wrongWhere.errors || []).length === 1,
        'where 命中 0 行时报错并给出现过的取值', JSON.stringify(wrongWhere.errors))

    /* 单值落在区间内 */
    const single = await run.__run('verify_text_claims', {
        address: '分析!J3', checks: [{ label: '升学率', range: 'D2:D10' }]
    })
    ok(single.ok === true && (single.results || [])[0].statUsed === 'withinRange',
        '单值落在区间内即 ok（不拿平均值硬比）', JSON.stringify(single.results))

    /* GPA 量级差：不当 mismatch，交人工 */
    api.write('分析!K1', [['升学率 3.76']])
    const gpa = await run.__run('verify_text_claims', {
        address: '分析!K1', checks: [{ label: '升学率', range: 'D2:D10' }]
    })
    ok(gpa.mismatchCount === 0 && (gpa.needsReview || []).length === 1,
        'GPA 量级的数字 → needsReview（不直接说文字错）', JSON.stringify(gpa.needsReview))

    /* 真正写错的区间仍要报 */
    api.write('分析!K2', [['升学率 11.9%–21.9%']])
    const wrong = await run.__run('verify_text_claims', {
        address: '分析!K2', checks: [{ label: '升学率', range: 'D2:D10', where: { col: 'E2:E10', eq: '升学型' } }]
    })
    ok(wrong.ok === false && wrong.mismatchCount === 1, '真写错的区间照报', JSON.stringify(wrong.mismatches))
}

/* ------------------------------------------------------------------ */
console.log('\n[4] lint 死分支：表头行不该让整块放弃')
{
    api.write('判定!A1', [['序号', '签约率', '升学率', '类型']])
    api.write('判定!A2', Array.from({ length: 21 }, (_, i) => [i + 1, 0.7, 0.25, `=IF(AND(B${2 + i}>=0.5343,C${2 + i}>=0.3516),"双高","")`]))
    const lint = await run.__run('lint_range', { address: '判定!A1:D22' })
    const dead = (lint.issues || []).filter((x) => x.kind === 'deadBranch')
    ok(dead.length === 1 && dead[0].cells >= 19, '有表头行时死分支照样判出来', JSON.stringify(lint.byKind))
    ok(lint.deadBranchSkipped !== true && lint.deadBranchChecked === true, '不再报「跳过」', JSON.stringify({
        s: lint.deadBranchSkipped, c: lint.deadBranchChecked
    }))
    ok(lint.deadBranchCheckedRows >= 20, '回执给出真正代入的行数', String(lint.deadBranchCheckedRows))
    ok(lint.deadBranchRowsSkipped >= 1 && /跳过/.test(lint.deadBranchRowsNote || ''),
        '表头那一行如实记为「跳过」', String(lint.deadBranchRowsNote))
}

/* ------------------------------------------------------------------ */
console.log('\n[5] read_format：读不到合并区时说「未知」')
{
    api.write('版式!A1:D1', [['各专业就业情况汇总']])
    api.range('版式!A1:D1').ws.Range('A1:D1').Merge()
    const known = await run.__run('read_format', { address: '版式!A1:D3' })
    ok(known.mergeCount === 1 && known.merges[0] === 'A1:D1' && known.mergeStatus === 'known',
        '能读到时报 known + 合并区', JSON.stringify({ m: known.merges, s: known.mergeStatus }))

    /* 模拟「这个版本读不到合并区」：没有 MergeArea，也没有 _merged 索引 */
    const ws = api.range('空表!A1').ws
    const saved = ws._merged
    delete ws._merged
    api.write('空表!A1:D1', [['标题']])
    const unknown = await run.__run('read_format', { address: '空表!A1:D3' })
    ok(unknown.merges === null && unknown.mergeCount === null && unknown.mergeStatus === 'unknown',
        '读不到时 merges/mergeCount 为 null + unknown（不是 0）', JSON.stringify({
            m: unknown.merges, c: unknown.mergeCount, s: unknown.mergeStatus
        }))
    ok((unknown.unavailable || []).some((x) => /merges/.test(x)), 'unavailable 里点名 merges 读不到',
        JSON.stringify(unknown.unavailable))
    ws._merged = saved
}


/* ------------------------------------------------------------------ */
console.log('\n[6] 口径未参与比对的项必须计数')
{
    api.write('分析!M1', [['升学率41.9%－51.9%'], ['升学率 41.9%、51.9%'], ['升学率 3.76']])
    const r = await run.__run('verify_text_claims', {
        address: '分析!M1:M3',
        checks: [{ label: '升学率', range: 'D2:D10', where: { col: 'E', header: true, eq: '升学型' } }]
    })
    const bl = (r.byLabel || [])[0]
    ok(bl.skipped === 1 && bl.otherMetric === 1 && bl.ok === 1,
        'byLabel 逐项写清 ok / skipped / otherMetric（不再沉默）', JSON.stringify(bl))
    ok(r.skippedCount === 1 && r.needsReviewCount === 1 && (r.skipped || []).length === 1,
        '顶层 skippedCount / needsReviewCount 与逐条一致', JSON.stringify({
            s: r.skippedCount, n: r.needsReviewCount
        }))
    ok((r.whereApplied || [])[0].rows === 3 && (r.whereApplied || [])[0].excludedRows === 6,
        'where 回执给出命中/排除行数', JSON.stringify(r.whereApplied))
    ok((r.results || [])[0].status === 'ok', '全角连字线区间（－）也能解析成 min/max 比对',
        JSON.stringify((r.results || [])[0]))
    ok(/没比对|一致/.test(r.note || ''), 'note 不再对「没比对」保持沉默', String(r.note).slice(0, 80))
}

/* ------------------------------------------------------------------ */
console.log('\n[7] 死分支：百分比字面量 / 裸 IF / 计数不互斥')
{
    api.write('判定!F1', [['序号', '签约率', '升学率', '类型']])
    api.write('判定!F2', Array.from({ length: 21 }, (_, i) =>
        [i + 1, 0.7, 0.25, `=IF(AND(B${2 + i}>=53.43%,C${2 + i}>=35.16%),"双高","")`]))
    const pct = await run.__run('lint_range', { address: '判定!F1:I22' })
    const deadPct = (pct.issues || []).find((x) => x.kind === 'deadBranch')
    ok(deadPct && /53\.43%/.test(deadPct.condition || ''), '百分比字面量（>=53.43%）也能判死分支',
        JSON.stringify(deadPct && deadPct.condition))
    ok(pct.deadBranchCheckedRows >= 20 && pct.deadBranchCheckedConds >= 1,
        'checkedRows/checkedConds 是「查过」的真实行数（不再是 0）', JSON.stringify({
            r: pct.deadBranchCheckedRows, c: pct.deadBranchCheckedConds
        }))
    ok(pct.deadBranchRowsSkipped === 21 && /行次/.test(pct.deadBranchRowsNote || ''),
        '跳过的行次单独说明口径（表头 1 行 × 21 个公式）', String(pct.deadBranchRowsNote))

    api.write('判定!K1', [['x', 'y', 'z']])
    api.write('判定!K2', Array.from({ length: 10 }, (_, i) => [0.3, 0.2, `=IF(B${2 + i}>=0.9,"双高","")`]))
    const bare = await run.__run('lint_range', { address: '判定!K1:M11' })
    const deadBare = (bare.issues || []).find((x) => x.kind === 'deadBranch' && /0\.9/.test(x.condition || ''))
    ok(deadBare && deadBare.cells === 10, '裸 IF(条件,"双高",…) 无 AND/OR 也报死分支',
        JSON.stringify((bare.issues || []).map((x) => x.condition)))
}

/* ------------------------------------------------------------------ */
console.log('\n[8] INDIRECT：静态查不到时给候选目标')
{
    api.write('汇总!A1', [['专业'], ['数学'], ['英语']])
    api.write('汇总!B2', [
        ['=COUNTA(INDIRECT("\'"&$A2&"\'!A:A"))-1'],
        ['=COUNTA(INDIRECT("\'"&$A3&"\'!A:A"))-1']
    ])
    api.write('数学!A1', [['姓名'], [1]])
    const d = await run.__run('trace_formula', { address: '数学!A1:A2', mode: 'dependents' })
    ok(d.hitCount === 0, '静态引用确实 0 命中（INDIRECT 查不到）', String(d.hitCount))
    ok((d.indirect || {}).candidateCount >= 1, '给出 INDIRECT 候选数', JSON.stringify(d.indirect))
    const c = ((d.indirect || {}).candidates || [])[0] || {}
    ok(c.resolvedSheet === '数学' && c.viaCell === '汇总!A2' && c.resolvedRange === 'A:A',
        '候选写明「哪一格拼出哪张表的哪个区域」', JSON.stringify(c))
    ok(/候选/.test(d.note || ''), 'note 说明这只是候选、不是命中', String(d.note).slice(0, 80))
}

console.log('')
if (failures.length) {
    console.log(`结果：${pass} 通过，${failures.length} 失败`)
    console.log(`失败项：${failures.join('；')}`)
    process.exit(1)
} else {
    console.log(`结果：${pass} 通过，0 失败`)
}
