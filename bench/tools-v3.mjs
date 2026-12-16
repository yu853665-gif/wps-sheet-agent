/**
 * tools-v3.mjs —— 第五轮工具层修正的验收脚本
 *
 * 覆盖这一轮用户实测暴露的 6 个问题：
 *   1. 多表 merge 的 pivot 错位 → 默认不给、显式要时先校验同值异型
 *   2. audit_range 整列引用回报 2200 万行 → 收缩到数据区、回报实际扫描范围
 *   3. list_blocks 只剩 2 条 → 200 条保留 + 乱码书名可回捞
 *   4. batch 只回「4 成功 0 失败」→ 每步保留数据摘要
 *   5. read_range 书名为乱码 → bookLabel 重读/清洗
 *   6. 口径漂移 → spec define/list/analyze/write + specDrift
 *
 * 运行：node bench/tools-v3.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { truncateToolResult } from '../src/core/budget.js'
import { createToolRunner } from '../src/core/tools.js'
import { listBlocks, listBlocksDurable, recordBlock, clearBlocks } from '../src/core/blocks.js'

let pass = 0
let fail = 0
const ok = (cond, name, detail = '') => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fail++; console.log(`  ✗ ${name}${detail ? ` — ${detail}` : ''}`) }
}

/* 共享的 localStorage 替身：blocks.js 与 sheet.js 都读它 */
const store = new Map()
globalThis.window = {
    localStorage: {
        getItem: (k) => (store.has(k) ? store.get(k) : null),
        setItem: (k, v) => store.set(k, String(v)),
        removeItem: (k) => store.delete(k)
    }
}

const sheets = ['行管', '环工', '思政', '会计']
const wps = makeWpsApp({ workbooks: [{ name: '序号.xlsx', sheetNames: [...sheets, '汇总'], evaluate: true }] })
/* 假 WPS 的 window 既是 Application 宿主，也要能当 localStorage 用 */
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: (k) => store.delete(k)
}
const api = (await import('../src/core/sheet.js')).default
const run = createToolRunner(api)

const qu = ['机关', '企业', '升学']
for (const [i, n] of sheets.entries()) {
    const rows = [['序号', '学院', '专业', '去向', '人数']]
    for (let k = 0; k < 12; k++) {
        rows.push([k + 1, i < 2 ? '工学院' : '商马学院', n, qu[k % 3], (k % 4) + 1])
    }
    api.write(`${n}!A1`, rows)
}

console.log('\n[1] pivot：多表合并默认不给，显式要时先校验')
{
    const g = api.groupSummary(sheets.map((s) => `${s}!A1:E13`), {
        groupBy: ['学院', '专业'],
        aggs: [{ column: '人数', fn: 'sum', as: '合计' }]
    })
    ok(!g.pivot && g.pivotSkipped?.reason === 'merged', '合并模式默认不给 pivot', JSON.stringify(g.pivotSkipped))
    ok(Array.isArray(g.table) && g.table.length > 1, '长表照常返回')

    const g2 = api.groupSummary(sheets.map((s) => `${s}!A1:E13`), {
        groupBy: ['学院', '专业'],
        aggs: [{ column: '人数', fn: 'sum', as: '合计' }],
        pivot: true
    })
    ok(!!g2.pivot && g2.pivot.table.length > 1, '显式 pivot:true 时给方阵')
    const filled = g2.pivot.table.slice(1).reduce((s, r) => s + r.slice(1).filter((v) => v !== null).length, 0)
    ok(filled === g2.groups.length, '方阵非空格数 == 分组数（没有错位/塌陷）', `${filled} vs ${g2.groups.length}`)

    /* 全角斜杠 vs 半角斜杠：归一化相同、原文不同 —— 正是会让透视多一列的写法 */
    api.write('思政!B2', '文理学院/文化艺术学院')
    api.write('环工!B2', '文理学院／文化艺术学院')
    const g3 = api.groupSummary(sheets.map((s) => `${s}!A1:E13`), {
        groupBy: ['学院', '专业'], pivot: true
    })
    ok(!!g3.keyVariants && g3.keyVariants.count > 0, '识别出同值异型分组键')
    ok(!g3.pivot && /keyVariants/.test(g3.pivotSkipped?.reason || ''), '有异型时拒绝输出 pivot', JSON.stringify(g3.pivotSkipped))
}

console.log('\n[2] audit_range：整列引用要收缩并回报真实范围')
{
    const a = api.auditRange('行管!A:G')
    ok(a.address === 'A1:E13', 'address 收缩到实际数据区（列也收到 E）', a.address)
    ok(a.rows === 12, 'rows 是真正检查过的行数', String(a.rows))
    ok(/A1:E13/.test(a.checks.scope), 'scope 里写着实际范围', a.checks.scope)
    ok(a.requested === '行管!A:G', '回报原始请求，便于对照', String(a.requested))
}


console.log('\n[2b] audit：必填列为空 / 空区域')
{
    /* 造一行「有数据但状态为空」——正是「4985 对不上 4986」的形态 */
    api.write('思政!A14', [[99, '工学院', '思政', '', 3]])
    const a = api.auditRange('思政!A1:E14', { key: '序号', required: ['去向'] })
    const bk = a.issues.find((i) => i.kind === 'blankKey')
    ok(!!bk && bk.rows.includes(14), '必填列为空时给出行号', JSON.stringify(bk && bk.rows))
    ok(!a.clean, '有空白必填列时 clean 为 false')

    const miss = api.auditRange('思政!A1:E14', { key: '序号', required: ['不存在'] })
    ok(miss.issues.some((i) => i.kind === 'requiredNotFound'), 'required 列不存在时点名')

    const empty = api.auditRange('汇总!A1:E20')
    ok(empty.empty === true && empty.dataRows === 0, '空区域标 empty，而不是 clean 合格', JSON.stringify({ empty: empty.empty, rows: empty.rows }))

    let gErr = null
    try { api.groupSummary('汇总!A1:E20', { groupBy: '去向' }) } catch (e) { gErr = e }
    ok(gErr && /区域没有数据/.test(gErr.message), '空区域分组报「没有数据」而不是「找不到列」', gErr && gErr.message.slice(0, 40))
}

console.log('\n[3] list_blocks：全量保留 + 乱码书名回捞')
{
    clearBlocks()
    for (const n of sheets) {
        for (const col of ['I', 'K', 'M']) {
            api.write(`${n}!${col}1`, [['表名', '合计'], ['x', 1]])
        }
    }
    const l = listBlocks({ book: '序号.xlsx' })
    ok(l.total === 12, '12 个块全部登记（不被截成 2 条）', String(l.total))

    /* 模拟 COM 桥把书名读成乱码后写入的那批记录 */
    recordBlock({ book: '���号.xlsx', sheet: '会计', address: 'Q1:R2', rows: 2, cols: 2, tool: 'write_range' })
    const l2 = listBlocks({ book: '序号.xlsx' })
    ok(l2.total === 13 && l2.bookRepaired, '乱码书名下的记录能被回捞并标明', JSON.stringify({ total: l2.total, repaired: l2.bookRepaired }))
}

console.log('\n[4] batch：每步结果保留数据摘要')
{
    const res = await run.__run('batch', {
        operations: [
            { tool: 'profile_range', args: { address: '行管!A1:E13', groupBy: '去向', aggs: [{ column: '人数', fn: 'sum', as: '合计' }] } },
            { tool: 'profile_range', args: { address: '环工!A1:E13', groupBy: '去向', aggs: [{ column: '人数', fn: 'sum', as: '合计' }] } },
            { tool: 'read_range', args: { address: '思政!A1:E3', maxRows: 3 } }
        ]
    })
    const text = truncateToolResult(res, { maxChars: 4500 })
    const parsed = JSON.parse(text)
    ok(parsed.results.length === 3, '三步都在')
    ok(!!parsed.results[0].result, '第一步的 result 没有被删掉')
    ok(Array.isArray(parsed.results[0].result.table) || Array.isArray(parsed.results[0].result.groups), '保留分组结果（table/groups）')
    ok(text.length <= 4500, `摘要体积受控（${text.length} 字符）`)
}

console.log('\n[5] 口径模板：define → list → analyze → write')
{
    /* block 首行与 columns 不一致时必须被拦下（口径的结构就是口径的一部分） */
    let badErr = null
    try {
        await run.__run('spec', {
            action: 'define',
            name: '去向结构',
            spec: {
                groupBy: '去向',
                aggs: [{ column: '人数', fn: 'sum', as: '合计' }],
                columns: ['去向', '合计'],
                block: [['机构', '合计', '占比'], ['{sheet}', 1, 2]]
            }
        })
    } catch (e) { badErr = e }
    ok(badErr && /块模板前 2 列与输出列不一致/.test(badErr.message), '块模板改掉口径列时拒绝定义')

    const def2 = await run.__run('spec', {
        action: 'define',
        name: '去向结构',
        spec: {
            groupBy: '去向',
            aggs: [{ column: '人数', fn: 'sum', as: '合计' }],
            columns: ['去向', '合计'],
            unit: '人',
            block: [['去向', '合计', '占比'], ['{sheet}', '=SUM({sheet}!E2:E13)', '=B2/SUM({sheet}!E2:E13)']],
            note: '21 张表统一按这个口径'
        }
    })
    ok(def2.ok && def2.version >= 1, '口径已写入 _口径 表', JSON.stringify({ v: def2.version, at: def2.storedAt }))

    const list = await run.__run('spec', { action: 'list' })
    ok(list.total >= 1 && list.specs[0].name === '去向结构', 'list 能读回口径')
    ok(/人/.test(JSON.stringify(list.specs[0].unit)), '单位被保留')

    const an = await run.__run('analyze_sheet', { sheets, spec: '去向结构', address: 'A1:E13', out: 'J1' })
    ok(an.ok, 'analyze_sheet 按口径算完并写入', JSON.stringify(an.failed))
    ok(an.spec?.name === '去向结构', '回报里标明用了哪份口径')
    ok(!an.specDrift, '口径列一致时不误报漂移', JSON.stringify(an.specDrift))
    /* 另一份口径把聚合列叫「合计人数」，实际算出来是「合计」—— 必须报漂移 */
    await run.__run('spec', {
        action: 'define',
        name: '去向结构-别名',
        spec: {
            groupBy: '去向',
            aggs: [{ column: '人数', fn: 'sum', as: '合计' }],
            columns: ['去向', '合计人数'],
            block: [['去向', '合计人数'], ['{sheet}', '=SUM({sheet}!E2:E13)']]
        }
    })
    const an2 = await run.__run('analyze_sheet', { sheets: ['会计'], spec: '去向结构-别名', address: 'A1:E13', out: 'T1' })
    ok(Array.isArray(an2.specDrift) && an2.specDrift.length === 1, '表头与口径列名不符时报 specDrift', JSON.stringify(an2.specDrift))

    const wr = await run.__run('write_range', { address: 'P1', sheets, spec: '去向结构', verify: true })
    ok(wr.specApplied?.name === '去向结构' && wr.sheets === sheets.length,
        'write_range 用口径的块模板广播写入（4 张表）',
        JSON.stringify({ ok: wr.ok, applied: wr.specApplied, failed: wr.failed }))
    ok(api.read('行管!P1:R1').values[0].join(',') === '去向,合计,占比', '块模板已按 {sheet} 落位（表头正确）')
    const f = api.read('行管!Q2', { formula: true }).values[0][0]
    ok(/SUM\('?行管'?!E2:E13\)/.test(String(f)), '块内公式按表名替换', String(f))
}

console.log('\n[5b] 块登记落盘：本地 + 服务端取并集')
{
    /* 模拟面板：bridge 注入 HTTP 基地址，fetch 打到服务端 */
    const calls = []
    globalThis.__SHEET_AGENT_HTTP = 'http://fake.local'
    globalThis.fetch = async (url) => {
        calls.push(String(url))
        if (String(url).endsWith('/api/blocks/persisted')) {
            return { json: async () => ({ entries: [{ sheet: '甲', address: 'A1:B2', rows: 2, cols: 2, tool: 'analyze_sheet', at: Date.now() }] }) }
        }
        return { json: async () => ({ saved: true }) }
    }
    recordBlock({ book: '序号.xlsx', sheet: '乙', address: 'C3:D4', rows: 2, cols: 2 })
    await new Promise((r) => setTimeout(r, 10))
    ok(calls.some((u) => u.endsWith('/api/blocks/record')), '写块时镜像到服务端')
    const before = listBlocks({ book: '序号.xlsx' }).total
    const dur = await listBlocksDurable({ book: '序号.xlsx' })
    ok(dur.total === before + 1 && dur.total > 0, '清单合并了服务端落盘的那条', `${dur.total} vs ${before}`)
    ok(dur.durable === true, '回报标明数据来自合并')
    delete globalThis.__SHEET_AGENT_HTTP
}


console.log('\n[5c] 口径自带区域/表头/输出位置')
{
    /* 换个有标题行的结构：第 1 行是大标题，数据从 A2 开始 */
    api.write('会计!A1', [['会计专业去向统计'], ['序号', '学院', '专业', '去向', '人数']])
    for (let k = 0; k < 10; k++) api.write(`会计!A${k + 3}`, [[k + 1, '商马学院', '会计', qu[k % 3], 1]])

    await run.__run('spec', {
        action: 'define',
        name: '带位置',
        spec: {
            groupBy: '去向',
            aggs: [{ column: '人数', fn: 'sum', as: '合计' }],
            columns: ['去向', '合计'],
            block: [['去向', '合计'], ['{sheet}', '=SUM({sheet}!E2:E11)']],
            address: 'A2:E11',
            header: 1,
            out: 'G1'
        }
    })
    const an = await run.__run('analyze_sheet', { sheets: ['会计'], spec: '带位置' })
    ok(an.ok, '只传 spec 就能算（区域/表头/输出都来自口径）', JSON.stringify(an.failed))
    ok(an.out === 'G1', '按口径的 out 落位', String(an.out))
    const head = api.read('会计!G1:H1').values[0]
    ok(head.join(',') === '去向,合计', '表头与口径一致', JSON.stringify(head))
}

console.log('\n[5d] 用户调整过 _口径 列序时按表头写')
{
    try { api.manageSheet('delete', '_口径', null, { confirm: true, backup: false }) } catch { /* 不存在 */ }
    const customHead = ['名称', '版本', '单位', '分组列', '聚合', '输出列', '块模板', '说明', '更新时间', '区域', '表头行', '输出位置']
    api.write('_口径!A1', [customHead], { createSheet: true })
    api.write('_口径!A2', [['手工口径', 1, '人', '去向', '[]', '["去向"]', '', '', '2026-12-08', '', '', '']])

    const d = await run.__run('spec', {
        action: 'define',
        name: '乱序口径',
        spec: { groupBy: '去向', columns: ['去向'], unit: '人', note: '列序被调过' }
    })
    ok(d.ok && d.action === 'created', '在乱序表上仍能定义')
    const row = api.read('_口径!A3:L3').values[0]
    ok(row[2] === '人', '单位写进「单位」列（不是第 3 列写死）', JSON.stringify(row))
    ok(row[0] === '乱序口径' && row[3] === '["去向"]', '名称/分组列也在正确列', JSON.stringify(row.slice(0, 5)))
    const lst = await run.__run('spec', { action: 'list' })
    ok(lst.total === 2, '两条口径都在（没有覆盖手工那条）', String(lst.total))
}


console.log('\n[5e] 旧版 9 列 _口径 自动补列')
{
    try { api.manageSheet('delete', '_口径', null, { confirm: true, backup: false }) } catch { /* 不存在 */ }
    const oldHead = ['名称', '版本', '分组列', '聚合', '输出列', '块模板', '单位', '说明', '更新时间']
    api.write('_口径!A1', [oldHead], { createSheet: true })
    api.write('_口径!A2', [['老口径', 1, '["去向"]', '[]', '["去向"]', '', '', '', '2026-12-01']])

    const d = await run.__run('spec', {
        action: 'define',
        name: '新口径',
        spec: { groupBy: '去向', columns: ['去向'], address: 'A2:E11', header: 1, out: 'G1' }
    })
    ok(d.ok, '旧表上定义新口径成功')
    const head = api.read('_口径!A1:L1').values[0].map((x) => String(x ?? '').trim())
    ok(head.slice(9).join(',') === '区域,表头行,输出位置', '缺少的列被补到右侧', JSON.stringify(head))
    const row = api.read('_口径!A3:L3').values[0]
    ok(row[9] === 'A2:E11' && Number(row[10]) === 1 && row[11] === 'G1', '新字段写进补出来的列', JSON.stringify(row.slice(9)))
    const one = api.getSpec('新口径')
    ok(one.address === 'A2:E11' && one.header === 1 && one.out === 'G1', '读回时三个字段都在', JSON.stringify({ a: one.address, h: one.header, o: one.out }))
}

console.log('\n[6] 书名清洗')
{
    ok(api.bookLabel({ Name: '\uFFFD\uFFFD号.xlsx', FullName: 'C:/x/序号.xlsx' }) === '序号.xlsx', '乱码名回落到 FullName 末段')
    let n = 0
    const flaky = { get Name() { return ++n === 1 ? '\uFFFD号.xlsx' : '序号.xlsx' } }
    ok(api.bookLabel(flaky) === '序号.xlsx', '瞬时乱码靠重读恢复')
}

console.log(`\n结果：${pass} 通过，${fail} 失败`)
process.exit(fail ? 1 : 0)
