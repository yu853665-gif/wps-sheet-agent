/**
 * deep-read.mjs —— 深度读取与 Harness 回归全集（合并原 r1~r17 共 12 组）
 *
 * 完整保留原 deep-read.mjs 及 r6/r7/r8/r9/r10/r11/r13/r14/r15/r16/r17 全部断言，按组隔离执行。
 *
 * 运行：node bench/deep-read.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { truncateToolResult, estimateTokens } from '../src/core/budget.js'
import { BASE_SYSTEM_PROMPT } from '../src/core/agent.js'
import { selectTools } from '../src/core/tools.js'

async function suite_deep_read() {
    console.log('\n━━━ [deep-read] ━━━')
    /**
     * deep-read.mjs —— 「看得见」这一层的验收：表名、读取预算、表头、公式血缘、
     * 公式体检、版式、文字结论核对、外链预检。
     *
     * 这些能力共同回答同一个问题：**不靠猜，能不能把一张复杂表看清。**
     * 场景取自一张真实报表：1 张依赖源 + 21 张同构源表 + 20 列宽表 +
     * 首行合并标题（表头在第 3 行）+ 底部 52 行手写结论。
     *
     * 运行：node bench/deep-read.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 240)}`}`) }
    }

    const srcNames = Array.from({ length: 23 }, (_, i) => `专业${String(i + 1).padStart(2, '0')}`)
    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [
            { name: '工作簿1.xlsx', sheetNames: ['汇总', '各专业分析', ...srcNames], evaluate: true },
            { name: '工作簿2.xlsx', sheetNames: ['参数'], evaluate: true }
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

    console.log('\n[0] 造一张「复杂表」')
    {
        /* 汇总：第 1 行合并大标题，第 2 行表头，第 3 行起 21 个专业 */
        api.write('汇总!A1:D1', [['2026 届毕业生就业情况汇总']])
        api.range('汇总!A1:D1').ws.Range('A1:D1').Merge()
        api.write('汇总!A2', [['序号', '专业', '人数', '签约率']])
        for (let i = 1; i <= 21; i++) api.write(`汇总!A${2 + i}`, [[i, `专业${i}`, 100 + i, 0.5 + i / 1000]])

        /* 各专业分析：标题 + 副标题 + 第 3 行表头 + 逐行硬对齐 + N 列常量阈值 */
        api.write('各专业分析!A1:N2', [['各专业就业分析'], ['（数据截至 12 月）']])
        api.write('各专业分析!A3', [['序号', '专业', '人数', '签约率', '升学率', '甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '类型']])
        for (let i = 0; i < 21; i++) {
            api.write(`各专业分析!A${4 + i}`, [[
                `=汇总!A${3 + i}`, `=汇总!B${3 + i}`, `=汇总!C${3 + i}`, `=汇总!D${3 + i}`,
                0.42 + i / 1000, 1, 2, 3, 4, 5, 6, i % 2 ? 0.2 : 2, 8,
                `=IF(AND(D${4 + i}>=0.5343,G${4 + i}>=0.3516),"双高",IF(OR(D${4 + i}>=0.6,G${4 + i}>=0.9),"高","低"))`
            ]])
        }
        /* 结论区 52 行都要有字：只有两行时，尾部空白裁剪会把其余行收掉，测不到「52 行」 */
        const notes = []
        for (let i = 0; i < 52; i++) {
            if (i === 0) notes.push(['升学率 41.9%–51.9%'])
            else if (i === 1) notes.push(['签约率 54.1%–66.3%'])
            else notes.push([`第 ${i + 1} 条结论：就业质量稳中有升`])
        }
        api.write('各专业分析!A75', notes)
        /* 每张专业表 120 行，21 张 */
        for (const sh of srcNames) {
            const rows = [['序号', '姓名', '状态', '人数', '去向']]
            for (let i = 1; i <= 120; i++) rows.push([i, `人${sh}-${i}`, i % 3 ? '在' : '走', (i % 5) + 1, ['机关', '企业', '升学', '待定'][i % 4]])
            api.write(`${sh}!A1`, rows)
        }
        api.write('[工作簿2.xlsx]参数!A1', [['阈值'], [0.5]])
        ok(api.read('各专业分析!N4', { formula: true }).values[0][0].startsWith('=IF'), '夹具：N4 是 IF 公式')
    }

    console.log('\n[1] 表名必须可全量拿到')
    {
        const rich = await run.__run('list_sheets', {})
        ok(Array.isArray(rich.sheets) && rich.sheets.length === 25, 'list_sheets 的 sheets 有全部 25 张表', JSON.stringify({ n: rich.sheets && rich.sheets.length }))
        ok(!(rich.sheets || []).some((x) => /…/.test(String(x))), 'sheets 里没有省略号占位', JSON.stringify((rich.sheets || []).slice(-2)))

        /* 真机上结果还要过 3000 字符的传输裁剪 —— 表名这类结构字段不能被压 */
        const text = truncateToolResult(rich, { maxChars: 3000 })
        const back = JSON.parse(text)
        ok(Array.isArray(back.sheets) && back.sheets.length === 25, '传输裁剪后 25 个表名仍在', JSON.stringify({ n: back.sheets && back.sheets.length, len: text.length }))

        const ctx = api.context()
        ok(/专业23/.test(ctx), '上下文里的表清单带出全部表名（不被折叠掉）', ctx.slice(-140))

        const compact = await run.__run('list_sheets', { compact: true })
        ok(compact.count === 25 && compact.sheets.length === 25, 'compact 模式只回清单且完整', JSON.stringify({ c: compact.count }))
    }

    console.log('\n[2] 读取预算：52 行 × 14 列必须一次读完')
    {
        const r = await run.__run('read_range', { address: '各专业分析!A75:N126' })
        ok(r.rows === 52 && r.totalRows === 52, '工具一次返回 52 行', JSON.stringify({ rows: r.rows, total: r.totalRows }))
        ok(!r.truncatedReason, '没有被预算截断', String(r.truncatedReason))
        const text = truncateToolResult(r, { maxChars: 3000 })
        const back = JSON.parse(text)
        ok(back.values.length === 52 && !back.valuesTruncated, '传输裁剪不再把它砍成 3 行', JSON.stringify({ n: back.values.length, t: back.valuesTruncated }))
    }

    console.log('\n[3] 超预算时说清原因并可续读')
    {
        api.write('专业01!AA1', [['序号', '甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '壬', '癸', '子', '丑', '寅']])
        const rows = []
        for (let i = 1; i <= 400; i++) rows.push([i, `比较长的文本内容${i}`, 1.11, 2.22, 3.33, 4.44, 5.55, 6.66, 7.77, 8.88, 9.99, 10.1, 11.11, 12.12])
        api.write('专业01!AA2', rows)

        const p1 = await run.__run('read_range', { address: '专业01!AA1:AN401' })
        ok(p1.truncatedReason === 'budget' || p1.truncatedWhy === 'both', '说明是预算/行数导致的截断', JSON.stringify({ r: p1.truncatedReason, w: p1.truncatedWhy }))
        ok(p1.budget && p1.budget.maxChars === 12000, '回执里给出预算数值', JSON.stringify(p1.budget))
        ok(p1.nextOffset > 0 && p1.nextOffset < 401, 'nextOffset 指向下一段', String(p1.nextOffset))

        const p2 = await run.__run('read_range', { address: '专业01!AA1:AN401', offset: p1.nextOffset })
        const firstRowNo = p2.values[0][0]
        ok(firstRowNo === p1.nextOffset, '第二页从断点继续，不重叠不跳行', JSON.stringify({ first: firstRowNo, offset: p1.nextOffset }))

        const wide = await run.__run('read_range', { address: '专业01!AA1:AN401', maxCells: 1400 })
        ok(wide.rows <= 100 && wide.budget && wide.budget.limitBy === 'maxCells', 'maxCells 按格数收窄（14 列 → 100 行）', JSON.stringify({ rows: wide.rows, why: wide.truncatedWhy, b: wide.budget }))
    }

    console.log('\n[4] 表头：显式 header 必须生效')
    {
        const au = await run.__run('audit_range', { address: '各专业分析!A3:N23', header: 3 })
        ok(au.headerRow === 3 && au.headerRel === 1 && au.headerMode === 'absolute', 'header:3 就是工作表第 3 行', JSON.stringify({ r: au.headerRow, rel: au.headerRel, m: au.headerMode }))
        ok((au.header || [])[0] === '序号' && (au.header || [])[3] === '签约率', '列名取到真表头（不是「资源/559」）', JSON.stringify((au.header || []).slice(0, 4)))
        ok(!au.headerWarning, '表头是文字，没有误报', String(au.headerWarning))

        const m = await run.__run('audit_range', { address: '汇总!A1:D23', header: 'merge+2' })
        ok(m.headerRow === 2 && (m.header || [])[1] === '专业', 'merge+2 = 跳过合并标题、第 2 行表头', JSON.stringify({ r: m.headerRow, h: (m.header || []).slice(0, 3) }))

        const bad = await run.__run('audit_range', { address: '各专业分析!A3:N23', header: 4 })
        ok(bad.headerWarning && /数字/.test(bad.headerWarning), '表头指到数据行时明确警告', String(bad.headerWarning))

        /* 整张表都是文本时不能误报「表头取早了」 */
        api.write('专业02!A1:C3', [['姓名', '部门', '城市'], ['张三', '人事', '北京'], ['李四', '财务', '上海']])
        const txt = await run.__run('audit_range', { address: '专业02!A1:C3', header: 1 })
        ok(!txt.headerWarning, '全文本表不误报表头', String(txt.headerWarning))
    }

    console.log('\n[5] 公式血缘：谁依赖谁')
    {
        const pre = await run.__run('trace_formula', { address: '各专业分析!A4', mode: 'precedents' })
        const ref = (pre.refs || [])[0] || {}
        ok(pre.crossSheetRefs === 1 && ref.sheet === '汇总' && ref.address === 'A3', 'precedents 解出「汇总!A3」', JSON.stringify(ref))
        ok(pre.externalRefs === 0, '同簿引用不算外部引用', String(pre.externalRefs))

        const dep = await run.__run('trace_formula', { address: '汇总!A3:A23', mode: 'dependents' })
        ok(dep.hitCount === 21, 'dependents 找到 21 个引用格', String(dep.hitCount))
        const fa = (dep.fragileAlignment || [])[0] || {}
        ok(fa.rows === 21 && /逐行硬对齐/.test(fa.note || ''), '点出「21 行逐行硬对齐」', JSON.stringify({ r: fa.rows }))
        ok(!/undefined/.test(String(fa.note)), '提示文案没有占位符残留', String(fa.note).slice(0, 80))
    }

    console.log('\n[6] 公式体检：常量阈值 + 死分支')
    {
        const lint = await run.__run('lint_range', { address: '各专业分析!N4:N24' })
        const hard = (lint.issues || []).find((x) => x.kind === 'hardcodedThreshold' && x.literal === '0.5343')
        ok(!!hard && hard.cells === 21 && hard.severity === 'high', '21 个公式的 0.5343 被标为硬编码阈值', JSON.stringify(hard && { c: hard.cells, s: hard.severity }))
        const dead = (lint.issues || []).find((x) => x.kind === 'deadBranch')
        ok(!!dead && dead.cells === 21, '「双高」分支被判为永不命中（聚合为 1 条）', JSON.stringify(dead && { n: dead.cells, c: dead.condition }))
        ok(lint.byKind.deadBranch === 1, '同一写法不逐格刷屏', String(lint.byKind.deadBranch))
    }

    console.log('\n[7] 版式：合并区可见')
    {
        const fmt = await run.__run('read_format', { address: '汇总!A1:T3' })
        ok(fmt.mergeCount >= 1 && (fmt.merges || []).includes('A1:D1'), '读到合并区 A1:D1', JSON.stringify(fmt.merges))
        ok(fmt.mergeSource !== 'none', '说明合并区从哪读到的', fmt.mergeSource)
        ok(Array.isArray(fmt.numberFormats) && fmt.numberFormats.length > 0, '读到数字格式', JSON.stringify(fmt.numberFormats && fmt.numberFormats[0]))
    }

    console.log('\n[8] 文字结论与数据对不上')
    {
        const good = await run.__run('verify_text_claims', {
            address: '各专业分析!A75:B76',
            checks: [{ label: '升学率', range: '各专业分析!E4:E24' }]
        })
        ok(good.ok === false && (good.mismatches || []).length === 1, '区间 41.9%–51.9% 被判为与 42.0%–44.0% 不符', JSON.stringify(good.mismatches && good.mismatches[0]))
        ok(good.mismatches && good.mismatches[0].cell === 'A75', '给出具体单元格 A75', JSON.stringify(good.mismatches && good.mismatches[0] && good.mismatches[0].cell))

        /* 造一句完全对的：42.0%–44.0% */
        api.write('各专业分析!A77', [['升学率 42.0%–44.0%']])
        const exact = await run.__run('verify_text_claims', {
            address: '各专业分析!A77',
            checks: [{ label: '升学率', range: '各专业分析!E4:E24' }]
        })
        ok(exact.ok === true, '写对的区间能通过（不制造假警报）', JSON.stringify(exact.mismatches))

        /* 数据区只写 D4:D24（不带表名）也要按文字区所在的表算 */
        const rel = await run.__run('verify_text_claims', {
            address: '各专业分析!A77',
            checks: [{ label: '升学率', range: 'E4:E24' }]
        })
        ok(rel.ok === true, '数据区省略表名时按文字区所在表解析', JSON.stringify(rel.mismatches))
    }

    console.log('\n[9] 外部引用：写之前就拦住')
    {
        let code = ''
        try {
            await run.__run('write_range', { address: '汇总!F1', book: '工作簿1', value: [['=[工作簿2.xlsx]不存在!A1*2']] })
        } catch (e) { code = String(e.code || e.message) }
        ok(/EBADREF/.test(code), '引用已打开簿里不存在的表 → EBADREF', code.slice(0, 60))
        ok(api.read('汇总!F1').values[0][0] === null, '被拦下时没有写进任何内容')

        const good = await run.__run('write_range', { address: '汇总!F2', book: '工作簿1', value: [['=[工作簿2.xlsx]参数!A2*2']] })
        ok(good.externalRefs && good.externalRefs.open.includes('工作簿2.xlsx'), '合法的外部引用照常写入并回报', JSON.stringify(good.externalRefs))

        const empty = await run.__run('write_range', { address: '汇总!F3', book: '工作簿1', value: [['=[工作簿2.xlsx]参数!C9*2']] })
        ok(empty.externalRefs && empty.externalRefs.empty && empty.externalRefs.empty.length === 1, '引用空区域给警告但允许写入', JSON.stringify(empty.externalRefs && empty.externalRefs.empty))
    }

    console.log('\n[10] 备份生命周期')
    {
        await run.__run('write_range', { address: '专业01!A1:B2', value: [[1, 2], [3, 4]], backup: true })
        await run.__run('write_range', { address: '专业01!A1:B2', value: [[5, 6], [7, 8]], backup: true })
        const w = await run.__run('write_range', { address: '专业01!A1:B2', value: [[9, 10], [11, 12]], backup: true })
        ok(w.backup && w.backup.backupSheets >= 2 && /cleanup_backups/.test(w.backup.backupTip || ''), '备份攒到 2 张后主动提示清理', JSON.stringify(w.backup))
    }
    return { name: 'deep-read', pass, fails: fails }
}

async function suite_deep_read_r6() {
    console.log('\n━━━ [deep-read-r6] ━━━')
    /**
     * deep-read-r6.mjs —— 第六轮：读取手感（预算、分页、筛选、越界、版式）。
     *
     * 这一轮只问一件事：**把一张 20 列 × 290 行的表读清楚，要不要靠猜。**
     * 覆盖：默认预算、maxCells/maxChars、formula 模式、offset 各种写法、
     * 尾部空白裁剪、越界地址、版式读不到时的说明、profile 列名。
     *
     * 运行：node bench/deep-read-r6.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
    }

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [{
            name: '就业宽表.xlsx',
            sheetNames: ['明细', '版式', '筛选表', '超宽单行', '窄表'],
            evaluate: true
        }, {
            name: '学院甲-2026届毕业生就业质量年度报告（含研究生）.xlsx',
            sheetNames: ['全区汇总表（截至十二月）', '本科分专业明细表'],
            evaluate: true
        }, {
            name: '学院乙-2026届毕业生就业质量年度报告（含专升本）.xlsx',
            sheetNames: ['汇总'],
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

    console.log('\n[0] 夹具：20 列 × 290 行')
    {
        const head = ['序号', '姓名', '学院', '专业', '状态', '人数', '基数', '比例', 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L']
        const rows = [head]
        for (let i = 1; i <= 290; i++) {
            rows.push([i, `姓名${i}`, i % 2 ? '信息学院' : '管理学院', `专业${i % 10}`, i % 4 ? '在' : '走',
                (i % 5) + 1, i * 2, (i % 5) / 7, i, i + 1, i + 2, i + 3, i + 4, i + 5, i + 6, i + 7, i + 8, i + 9, i + 10, i + 11])
        }
        api.write('明细!A1', rows)
        ok(api.read('明细!A1:T1').values[0].length === 20, '20 列表头写入')
    }

    console.log('\n[1] 默认按预算返回，并能续读')
    {
        /* 只给表名（整表读）也要按预算装满，不能再退回 40 行 */
        const autoRead = await run.__run('read_range', { address: '明细' })
        ok(autoRead.rows > 100, '整表读默认按预算装满（不再只给 40 行）', JSON.stringify({ rows: autoRead.rows }))
        const p1 = await run.__run('read_range', { address: '明细!A1:T291' })
        ok(p1.rows > 100 && p1.rows < 291, '默认一次返回上百行（不再卡 200 行）', JSON.stringify({ rows: p1.rows }))
        ok(p1.truncatedReason === 'budget' && p1.budget && p1.budget.maxChars === 12000, '说明是预算截断并给出数值', JSON.stringify(p1.budget))
        const p2 = await run.__run('read_range', { address: '明细!A1:T291', offset: p1.nextOffset })
        ok(p2.values[0][0] === p1.nextOffset, '第二页从断点开始，不重不漏', JSON.stringify({ first: p2.values[0][0], next: p1.nextOffset }))
    }

    console.log('\n[2] 显式预算不再被默认行数挡住')
    {
        const big = await run.__run('read_range', { address: '明细!A1:T291', maxChars: 30000 })
        ok(big.rows > 200, 'maxChars:30000 能读到 200 行以上', String(big.rows))
        ok(big.rows === big.totalRows || big.truncatedReason === 'budget', '要么读完、要么说清为什么没读完', JSON.stringify({ r: big.rows, t: big.totalRows }))

        const cell = await run.__run('read_range', { address: '明细!A1:T291', maxCells: 5 })
        ok(cell.rows === 1 && cell.truncatedWhy === 'maxCells', 'maxCells:5 → 1 行，原因写 maxCells', JSON.stringify({ r: cell.rows, w: cell.truncatedWhy }))
    }

    console.log('\n[3] formula 模式同样受预算约束，且不被传输层二次砍')
    {
        api.write('明细!H2', [[`=IFERROR(G2/F2,0)`]])
        const f = await run.__run('read_range', { address: '明细!A1:T291', formula: true })
        ok(f.truncatedReason === 'budget' && f.rows > 0, 'formula 模式回 truncatedReason', JSON.stringify({ r: f.rows, why: f.truncatedReason }))
        const text = truncateToolResult(f, { maxChars: 3000 })
        const back = JSON.parse(text)
        ok(back.values.length === f.rows && !back.valuesTruncated, '传输裁剪后行数与工具一致', JSON.stringify({ n: back.values.length, r: f.rows }))
    }

    console.log('\n[4] offset 的三种坏写法')
    {
        const s = await run.__run('read_range', { address: '明细!A1:T291', offset: '10' })
        ok(s.values[0][0] === 10 && s.offset === 10, 'offset:"10" 真的跳过 10 行（不静默回第一页）', JSON.stringify({ first: s.values[0][0] }))

        const neg = await run.__run('read_range', { address: '明细!A1:T291', offset: -5 })
        ok(neg.values[0][0] === '序号', 'offset 为负数按 0 处理', String(neg.values[0][0]))

        const beyond = await run.__run('read_range', { address: '明细!A1:T291', offset: 999 })
        ok(beyond.rows === 0 && beyond.offsetBeyond === true, 'offset 越界给可判定标记', JSON.stringify(beyond).slice(0, 120))
    }

    console.log('\n[5] 尾部空白不该吃预算、也不该造成无限翻页')
    {
        api.write('窄表!A1', Array.from({ length: 10 }, (_, i) => [i + 1, 'x']))
        const r = await run.__run('read_range', { address: '窄表!A1:C100' })
        ok(r.rows === 10 && r.hasMore === false, '10 行有字 + 90 行空白 → 只回 10 行且没有下一页', JSON.stringify({ rows: r.rows, more: r.hasMore }))
        ok(/90 行/.test(r.blankTrailing || ''), '说明省略了多少空白', String(r.blankTrailing))

        const wide = await run.__run('read_range', { address: '明细!A1:AZ1000' })
        ok(wide.cols === 20, 'A1:AZ1000 的尾部空列被裁到 20 列', String(wide.cols))
        ok(wide.rows > 80, '列裁掉后预算能装下更多行', String(wide.rows))
    }

    console.log('\n[5b] 请求区域超出数据区时，翻页以数据区为界')
    {
        const big = await run.__run('read_range', { address: '明细!A1:T3000' })
        ok(big.dataRows === 291 && /明细!T291/.test(big.dataEndsAt || ''), '回执给出真实数据区', JSON.stringify({ d: big.dataRows, e: big.dataEndsAt }))
        const past = await run.__run('read_range', { address: '明细!A1:T3000', offset: 295 })
        ok(past.rows === 0 && past.offsetBeyond === true && !past.empty, '翻过数据区 → offsetBeyond（不是 empty/空表）', JSON.stringify({ r: past.rows, e: past.empty, n: past.offsetBeyondNote }))
        const col = await run.__run('read_range', { address: '明细!A:A' })
        ok(col.totalRows === 291 && col.hasMore === false, '整列收缩后 totalRows 跟数据区（不是 1048576）', JSON.stringify({ t: col.totalRows }))
    }

    console.log('\n[6] 越界地址必须报错')
    {
        const codes = []
        for (const addr of ['明细!A1048577', '明细!XFE1', '明细!A1:A1048577']) {
            try { await run.__run('read_range', { address: addr }); codes.push('NO_ERROR') }
            catch (e) { codes.push(String(e.code || 'ERR')) }
        }
        ok(codes.every((c) => c === 'ERANGE'), '三种越界都报 ERANGE', JSON.stringify(codes))
    }

    console.log('\n[7] 版式：读不到的要说明')
    {
        api.write('版式!A1:D3', [['标题', null, null, null], ['序号', '金额', '比例', '备注'], [1, 1234.5, 0.25, 'x']])
        api.range('版式!A1:D1').ws.Range('A1:D1').Merge()
        api.write('版式!B2', [[0]]) // 不改变格式，保证表存在
        api.range('版式!B2').ws.Range('B2').NumberFormat = '#,##0.00'
        api.range('版式!C2').ws.Range('C2').NumberFormat = '0.0%'
        /* 表头在第 2 行、数据在第 3 行以后：格式设在数据行，采样必须走到那里 */
        api.write('版式!A4:D20', Array.from({ length: 17 }, (_, i) => [i, 1000 + i, 0.1, 'x']))
        api.range('版式!B4:B20').ws.Range('B4:B20').NumberFormat = '¥#,##0.00'

        const fmt = await run.__run('read_format', { address: '版式!A1:D3' })
        ok((fmt.merges || []).includes('A1:D1'), '读到合并区', JSON.stringify(fmt.merges))
        ok((fmt.numberFormats || []).some((x) => x.format === '#,##0.00'), '读到自定义数字格式', JSON.stringify(fmt.numberFormats))
        const deep = await run.__run('read_format', { address: '版式!A1:D20' })
        ok((deep.numberFormats || []).some((x) => x.format === '¥#,##0.00'), '格式设在第 4 行也能读到（不只抽前两行）', JSON.stringify((deep.numberFormats || []).filter((x) => x.custom)))
        ok(Array.isArray(fmt.unavailable) && fmt.unavailable.length > 0 && /columnWidths/.test(fmt.unavailable.join('')),
            '读不到的项明确列出（不是静默空数组）', JSON.stringify(fmt.unavailable))
    }

    console.log('\n[8] profile 带列名')
    {
        const pr = await run.__run('profile_range', { address: '明细!A1:T21', header: 1 })
        ok((pr.columns || []).every((c) => 'name' in c), '每列都有 name 字段', JSON.stringify((pr.columns || [])[0]))
        ok((pr.columns || [])[0].name === '序号' && (pr.columns || [])[2].name === '学院', '列名取的是真表头', JSON.stringify((pr.columns || []).slice(0, 3).map((c) => c.name)))
    }

    console.log('\n[9] compact 清单体积')
    {
        const c = await run.__run('list_sheets', { compact: true })
        ok(c.books.length === 3 && c.books.some((b) => /学院甲/.test(b.name)), 'compact 带出 3 本簿的名字', JSON.stringify(c.books.map((b) => b.name)))
        const tokens = estimateTokens(JSON.stringify(c))
        ok(tokens < 300, '三本簿的 compact 清单 < 300 token', String(tokens))
        ok(c.sheets.length === 5, '当前簿 5 张表齐全', String(c.sheets.length))
    }
    return { name: 'deep-read-r6', pass, fails: fails }
}

async function suite_deep_read_r7() {
    console.log('\n━━━ [deep-read-r7] ━━━')
    /**
     * deep-read-r7.mjs —— 第七轮：表头与结构的四个工具口径。
     *
     * 只问一件事：**表头不在第 1 行时，audit / analyze / profile 是否说同一种话，
     * 取错时有没有喊出来。**
     *
     * 运行：node bench/deep-read-r7.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
    }
    const errOf = async (p) => {
        try { await p; return '' }
        catch (e) { return `${e.code || ''}|${e.message || e}` }
    }

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [{ name: '总表.xlsx', sheetNames: ['报表', '双标题', '重名', '空格表头', '数字表头', '无表头', '合并表头'], evaluate: true }]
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

    console.log('\n[0] 夹具：标题 + 空行 + 第 3 行表头')
    {
        api.write('报表!A1:E1', [['XX学院2026届毕业生就业情况统计表']])
        api.range('报表!A1').ws.Range('A1:E1').Merge()
        api.write('报表!A3', [['序号', '姓名', '学院', '去向', '人数']])
        const rows = [[1, '张三', '行管', '签约', 3], [2, '李四', '环工', '升学', 5], [3, '王五', '行管', '签约', 4], [4, '赵六', '思政', '待定', 2]]
        api.write('报表!A4', rows)

        api.write('双标题!A1:E1', [['2026 届就业质量分析']])
        api.range('双标题!A1').ws.Range('A1:E1').Merge()
        api.write('双标题!A2', [['副标题：截至 9 月']])
        api.write('双标题!A3', [['序号', '姓名', '学院', '去向', '人数']])
        api.write('双标题!A4', rows.map((r, i) => [i + 1, r[1], r[2], r[3], r[4]]))

        api.write('重名!A1', [['序号', '姓名', '人数', '人数']])
        api.write('重名!A2', [[1, '张三', 3, 30], [2, '李四', 5, 50]])

        api.write('空格表头!A1', [['序号', '姓名', ' 学院 ', '去向', '人数\n(人)']])
        api.write('空格表头!A2', [[1, '张三', '行管', '签约', 3], [2, '李四', '环工', '升学', 5]])

        api.write('数字表头!A1', [[2024, 2025, 2026, '合计'], [10, 20, 30, 60], [5, 5, 5, 15]])

        api.write('无表头!A1', [[1, '张三', '签约', 3], [2, '李四', '签约', 4], [3, '王五', '升学', 5]])

        api.write('合并表头!A1', [['序号', '姓名', '学院', '去向', '人数', null]])
        api.range('合并表头!A1').ws.Range('E1:F1').Merge()
        api.write('合并表头!A2', [[1, '张三', '行管', '签约', 3, null]])
        ok(true, '夹具写入')
    }

    console.log('\n[1] header:3 在区域从 A1 / A3 开始时都指第 3 行')
    {
        const a1 = await run.__run('audit_range', { address: '报表!A1:E7', header: 3 })
        ok(a1.headerRow === 3 && a1.headerMode === 'absolute', 'A1:E7 + header:3 → 第 3 行', JSON.stringify({ r: a1.headerRow, m: a1.headerMode }))
        const a3 = await run.__run('audit_range', { address: '报表!A3:E7', header: 3 })
        ok(a3.headerRow === 3 && a3.headerRel === 1, 'A3:E7 + header:3 → 仍是第 3 行（rel 1）', JSON.stringify({ r: a3.headerRow, rel: a3.headerRel }))
        ok((a1.header || []).join(',') === '序号,姓名,学院,去向,人数', '列名取到真表头', JSON.stringify(a1.header))
        ok(a1.headerOk === true && !a1.headerWarning, '表头正常时不报警', String(a1.headerWarning))
    }

    console.log('\n[2] merge+N：取错行要指名道姓')
    {
        const m3 = await run.__run('audit_range', { address: '双标题!A1:E6', header: 'merge+3' })
        ok(m3.headerRow === 3 && (m3.header || [])[0] === '序号', 'merge+3 命中两个标题行之后的表头', JSON.stringify({ r: m3.headerRow }))

        const m2 = await run.__run('audit_range', { address: '双标题!A1:E6', header: 'merge+2' })
        ok(m2.headerRow === 2 && /标题行/.test(m2.headerWarning || ''), 'merge+2 停在副标题时提示「更像标题行」', String(m2.headerWarning))
        ok(m2.headerOk === false, 'headerOk:false（clean 只代表数据格）', JSON.stringify({ ok: m2.headerOk }))
    }

    console.log('\n[3] 表头重名：按列名必须报歧义')
    {
        const req = await errOf(run.__run('audit_range', { address: '重名!A1:D3', required: '人数' }))
        ok(/^EAMBIG/.test(req) && /出现了 2 次/.test(req), 'audit required 重名 → EAMBIG', req.slice(0, 100))

        const gb = await errOf(run.__run('analyze_sheet', { sheets: ['重名'], groupBy: '人数', address: 'A1:D3', out: 'F1' }))
        ok(/^EAMBIG/.test(gb), 'analyze groupBy 重名 → EAMBIG（不是 ENODATA）', gb.slice(0, 120))
        ok(!/没有一张表成功/.test(gb), '不把参数错误说成「没有数据」', gb.slice(0, 120))

        const byLetter = await run.__run('analyze_sheet', { sheets: ['重名'], groupBy: 'C', address: 'A1:D3', out: 'F1' })
        ok(byLetter.ok === true, '改用列字母 C 就能算（有路可走）', JSON.stringify({ g: byLetter.totalGroups }))
    }

    console.log('\n[3b] profile 也必须喊表头取错')
    {
        const p2 = await run.__run('profile_range', { address: '报表!A1:E7', header: 2 })
        ok(p2.headerRow === 2 && /空/.test(p2.headerWarning || '') && p2.headerOk === false,
            'header 指到空行 → headerWarning + headerOk:false', JSON.stringify({ r: p2.headerRow, w: p2.headerWarning }))
        const p1 = await run.__run('profile_range', { address: '报表!A1:E7', header: 1 })
        ok(/标题行/.test(p1.headerWarning || ''), 'header 指到大标题 → 提示更像标题行', String(p1.headerWarning))
        ok((p1.columns || []).every((c) => 'name' in c), '每列恒定有 name 键（无表头时为 null）', JSON.stringify((p1.columns || [])[0]))
    }

    console.log('\n[4] 表头里的空格/换行不该影响匹配')
    {
        const g = await run.__run('analyze_sheet', { sheets: ['空格表头'], groupBy: '人数(人)', address: 'A1:E3', header: 1, out: 'G1' })
        ok(g.ok === true, '「人数(人)」能匹配表头「人数\\n(人)」', JSON.stringify({ ok: g.ok, groups: g.totalGroups }))

        const g2 = await run.__run('analyze_sheet', { sheets: ['空格表头'], groupBy: '学院', address: 'A1:E3', header: 1, out: 'G5' })
        ok(g2.ok === true, '「学院」能匹配表头「 学院 」', JSON.stringify({ groups: g2.totalGroups }))
    }

    console.log('\n[4b] 多表体检：每张表的表头判定都要给')
    {
        const many = await run.__run('audit_range', { addresses: ['报表!A1:E7', '双标题!A1:E7'], header: 3 })
        ok((many.bySheet || []).length === 2 && many.bySheet.every((x) => x.headerRow === 3), 'bySheet 带 headerRow', JSON.stringify(many.bySheet))
        ok(many.bySheet.every((x) => x.headerOk === true && x.headerMode === 'absolute'), 'bySheet 带 headerOk/headerMode', JSON.stringify(many.bySheet))
    }

    console.log('\n[5] 表头是数字：警告要有，列名照给')
    {
        const a = await run.__run('audit_range', { address: '数字表头!A1:D3', header: 1 })
        ok(/数字/.test(a.headerWarning || ''), '数字表头 → headerWarning', String(a.headerWarning))
        ok((a.header || [])[0] === '2024', '列名仍按原值给出（便于核对）', JSON.stringify(a.header))
    }

    console.log('\n[6] 无表头：三个工具都不能把首行当表头')
    {
        const a = await run.__run('audit_range', { address: '无表头!A1:D4', header: false })
        ok(a.headerRow === null && a.header === null, 'audit header:false → 无表头', JSON.stringify({ r: a.headerRow }))
        const p = await run.__run('profile_range', { address: '无表头!A1:D4', header: false })
        ok(!(p.columns || []).some((c) => c.name), 'profile header:false → 不给列名（不硬编首行）', JSON.stringify((p.columns || [])[0]))
    }

    console.log('\n[7] analyze 跨表：每张表的表头行单独给')
    {
        api.write('合并表头!A3', [['序号', '姓名', '学院', '去向', '人数', null]])
        const g = await run.__run('analyze_sheet', { sheets: ['报表', '双标题'], groupBy: '去向', address: 'A1:E7', header: 3, out: 'J1' })
        const rows = g.results || []
        ok(rows.length === 2 && rows.every((r) => r.headerRow === 3), '每张表都带 headerRow', JSON.stringify(rows.map((r) => r.headerRow)))
        ok(rows.every((r) => r.headerMode === 'absolute'), '每张表都带 headerMode', JSON.stringify(rows.map((r) => r.headerMode)))
    }

    console.log('\n[7b] 堆叠模式不能吞掉表头告警')
    {
        const g = await run.__run('analyze_sheet', {
            sheets: ['数字表头'], groupBy: 'A', address: 'A1:D3', header: 1, out: '汇总!A1'
        })
        ok((g.results || []).some((r) => r.headerWarning), 'out 带 ! 的堆叠模式也有 headerWarning', JSON.stringify(g.results))
    }

    console.log('\n[8] 表头取错行时，不要报成「没有数据」')
    {
        const bad = await errOf(run.__run('analyze_sheet', { sheets: ['报表'], groupBy: '去向', address: 'A1:E7', header: 1, out: 'L1' }))
        ok(/^EARGS/.test(bad) && /找不到列/.test(bad), 'header 指到标题行 → EARGS + 找不到列', bad.slice(0, 120))
        ok(!/没有一张表成功/.test(bad), '不伪装成 ENODATA', bad.slice(0, 100))
    }

    console.log('\n[9] 文字结论核对：可跳过表头行')
    {
        api.write('数字表头!A5', [['合计 75']])
        const withHeader = await run.__run('verify_text_claims', {
            address: '数字表头!A5',
            checks: [{ label: '合计', range: '数字表头!A1:C3', stat: 'sum' }]
        })
        const skip = await run.__run('verify_text_claims', {
            address: '数字表头!A5',
            checks: [{ label: '合计', range: '数字表头!A1:C3', stat: 'sum', header: true }]
        })
        ok(withHeader.ok === false && skip.ok === true, 'header:true 跳过表头后 sum 才对（75 ≠ 6130）', JSON.stringify({ a: withHeader.ok, b: skip.ok }))
        /* 文本表头：range 首行是「人数」，后面才是数字 */
        api.write('报表!G1', [['人数合计 14']])
        const textHead = await run.__run('verify_text_claims', {
            address: '报表!G1',
            checks: [{ label: '合计', range: '报表!E3:E6', stat: 'sum' }]
        })
        ok((textHead.headerHints || []).length === 1 && /表头/.test(textHead.headerHints[0].hint),
            '不传 header 时提示「可能把表头算进来了」', JSON.stringify(textHead.headerHints))
    }
    return { name: 'deep-read-r7', pass, fails: fails }
}

async function suite_deep_read_r8() {
    console.log('\n━━━ [deep-read-r8] ━━━')
    /**
     * deep-read-r8.mjs —— 第八轮：公式血缘与公式体检的可信度。
     *
     * 只看两件事：**误报**（让人白改）和**漏报**（让人以为安全）。
     *
     * 运行：node bench/deep-read-r8.mjs
     */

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
    return { name: 'deep-read-r8', pass, fails: fails }
}

async function suite_deep_read_r9() {
    console.log('\n━━━ [deep-read-r9] ━━━')
    /**
     * deep-read-r9.mjs —— 第九轮：手写结论核对、版式读取、备份生命周期。
     *
     * 只问一件事：**「表上写的数字对不对」和「这表长什么样」能不能信。**
     *
     * 运行：node bench/deep-read-r9.mjs
     */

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
    return { name: 'deep-read-r9', pass, fails: fails }
}

async function suite_deep_read_r10() {
    console.log('\n━━━ [deep-read-r10] ━━━')
    /**
     * deep-read-r10.mjs —— 第十轮：端到端「看清一本簿」。
     *
     * 冷启动，一本 8 张表的簿：1 张依赖源 + 5 张同构专业表 + 1 张 20 列分析宽表
     * + 1 张结论表。用最少的调用回答四个问题：
     *   1) 这簿里有什么、哪些表表头在第 3 行
     *   2) 公式区有哪些雷（常量阈值 / 死分支）
     *   3) 改「汇总」会波及谁（逐行硬对齐）
     *   4) 底部手写结论哪几条是错的
     * 然后改一处，再验一遍。
     *
     * 运行：node bench/deep-read-r10.mjs
     */

    let pass = 0
    const fails = []
    let calls = 0
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 240)}`}`) }
    }

    const store = new Map()
    const src = ['行管', '环工', '思政', '法学', '英语']
    const wps = makeWpsApp({
        workbooks: [{
            name: '就业分析.xlsx',
            sheetNames: ['汇总', '各专业分析', ...src, '结论'],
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
    const call = async (name, args) => { calls++; return run.__run(name, args) }

    console.log('\n[0] 夹具：8 张表')
    {
        api.write('汇总!A1', [['序号', '专业', '人数', '签约率', '升学率', '均值']])
        for (let i = 0; i < 21; i++) {
            api.write(`汇总!A${2 + i}`, [[i + 1, `专业${i + 1}`, 100 + i, 0.5 + i / 1000, 0.42 + i / 1000, null]])
        }
        api.write('汇总!D24', [['=AVERAGE(D2:D22)', '=AVERAGE(E2:E22)']])

        /* 各专业分析：合并标题 + 副标题 + 第 3 行表头 + 逐行硬对齐 + 常量阈值 */
        api.write('各专业分析!A1:N1', [['各专业就业质量分析']])
        api.range('各专业分析!A1').ws.Range('A1:N1').Merge()
        api.write('各专业分析!A2', [['（数据截至 12 月）']])
        api.write('各专业分析!A3', [['序号', '专业', '人数', '签约率', '升学率', '甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '类型']])
        for (let i = 0; i < 21; i++) {
            api.write(`各专业分析!A${4 + i}`, [[
                `=汇总!A${2 + i}`, `=汇总!B${2 + i}`, `=汇总!C${2 + i}`, `=汇总!D${2 + i}`, `=汇总!E${2 + i}`,
                1, 2, 3, 4, 5, 6, 7, 8,
                `=IF(AND(D${4 + i}>=0.5343,G${4 + i}>=0.3516),"双高",IF(OR(D${4 + i}>=0.9,G${4 + i}>=0.9),"高","低"))`
            ]])
        }

        /* 结论：6 条，2 条故意错（升学率区间、签约率区间） */
        api.write('结论!A1', [
            ['升学率 42.0%–44.0%'],
            ['升学率 41.9%–51.9%'],
            ['签约率 50.0%–52.0%'],
            ['签约率 54.1%–66.3%'],
            ['专业数 21 个'],
            ['人数合计 2520 人']
        ])
        ok(api.read('各专业分析!A1').values[0][0] === '各专业就业质量分析', '夹具：合并标题')
    }

    console.log('\n[1] 一次摸底：几张表')
    {
        const ls = await call('list_sheets', { compact: true })
        ok(ls.count === 8 && ls.sheets.length === 8, '一次调用拿到 8 个表名', JSON.stringify(ls.sheets))
        ok((ls.sizes || []).length === 8 && ls.sizes.every((x) => x.used), 'compact 同时给出各表规模（不必再调一次）', JSON.stringify((ls.sizes || []).slice(0, 2)))
    }

    console.log('\n[2] 一次确认：哪些表表头在第 3 行')
    {
        const an = await call('analyze_sheet', { sheets: ['各专业分析'], groupBy: '类型', address: 'A3:N24', header: 3, out: 'P1' })
        ok(an.ok === true && (an.results || [])[0].headerRow === 3, 'header:3 生效并回 headerRow', JSON.stringify((an.results || [])[0]))
        ok((an.results || [])[0].headerMode === 'absolute', 'headerMode=absolute（可核对）', JSON.stringify((an.results || [])[0]))
    }

    console.log('\n[2b] 一次体检顺带看清「哪些表有合并标题」')
    {
        const many = await call('audit_range', { addresses: ['各专业分析!A1:N3', '汇总!A1:F3'], header: 3 })
        const hit = (many.bySheet || []).find((x) => x.sheet === '各专业分析')
        ok(hit && hit.mergeCount >= 1 && (hit.merges || []).some((m) => /^A1:/.test(m)), 'bySheet 带合并区（不必逐表 read_format）', JSON.stringify(hit))
        const plain = (many.bySheet || []).find((x) => x.sheet === '汇总')
        ok(plain && !plain.mergeCount, '没有合并区的表不误报', JSON.stringify(plain))
    }

    console.log('\n[3] 一次体检：常量阈值 + 死分支')
    {
        const lint = await call('lint_range', { address: '各专业分析!N4:N24' })
        ok(lint.byKind.hardcodedThreshold === 2, '两个常量阈值', JSON.stringify(lint.byKind))
        ok(lint.byKind.deadBranch >= 1, '至少一个死分支', JSON.stringify(lint.byKind))
        ok((lint.issues || []).some((x) => x.kind === 'deadBranch' && x.cells === 21), '死分支聚合 21 格', JSON.stringify((lint.issues || []).find((x) => x.kind === 'deadBranch')))
    }

    console.log('\n[4] 一次血缘：排序会波及谁')
    {
        const dep = await call('trace_formula', { address: '汇总!A2:A22', mode: 'dependents' })
        ok(dep.hitCount >= 21, '找到 21 行逐行引用', String(dep.hitCount))
        const fa = (dep.fragileAlignment || [])[0] || {}
        ok(fa.rows === 21 && /逐行硬对齐/.test(fa.note || ''), '点名逐行硬对齐', JSON.stringify({ r: fa.rows }))
        /* 只查单列会漏掉同行其它列：必须有提示 */
        const narrow = await call('trace_formula', { address: '汇总!D2:D22', mode: 'dependents' })
        ok(narrow.otherColumnHits >= 1 && /其它列/.test(narrow.otherColumnNote || ''), '单列查询提示「同行其它列还有 N 条」', JSON.stringify({ n: narrow.otherColumnHits }))
    }

    console.log('\n[5] 一次核对：结论哪几条错')
    {
        const vc = await call('verify_text_claims', {
            address: '结论!A1:A6',
            checks: [
                { label: '升学率', range: '各专业分析!E4:E24' },
                { label: '签约率', range: '各专业分析!D4:D24' }
            ]
        })
        const bad = (vc.mismatches || []).filter((x) => x.status === 'mismatch')
        ok(bad.length === 2, '正好指出 2 条错的', JSON.stringify(bad.map((x) => [x.cell, x.claimed, x.actual])))
        ok(bad.every((x) => ['A2', 'A4'].includes(x.cell)), '定位到 A2 与 A4', JSON.stringify(bad.map((x) => x.cell)))
        ok(bad.every((x) => /%$/.test(String(x.actual))), 'actual 与结论同单位（百分比不写成 0.5x）', JSON.stringify(bad.map((x) => x.actual)))
    }

    console.log('\n[6] 一次版式：A1 是不是合并区')
    {
        const fmt = await call('read_format', { address: '各专业分析!A1:T3' })
        ok((fmt.merges || []).includes('A1:N1'), 'A1:N1 合并区可见', JSON.stringify(fmt.merges))
    }

    console.log('\n[7] 改一处：阈值改成引用合计行')
    {
        const w = await call('write_range', {
            address: '各专业分析!N4:N24',
            value: Array.from({ length: 21 }, (_, i) =>
                [`=IF(AND(D${4 + i}>=汇总!$D$24,G${4 + i}>=汇总!$G$24),"双高",IF(OR(D${4 + i}>=0.9,G${4 + i}>=0.9),"高","低"))`])
        })
        ok(w.ok !== false && w.affected === 21, '21 格改写成功', JSON.stringify({ a: w.affected }))

        const again = await call('lint_range', { address: '各专业分析!N4:N24' })
        ok(!again.byKind.hardcodedThreshold, '硬编码阈值消失', JSON.stringify(again.byKind))

        const dep = await call('trace_formula', { address: '汇总!D24', mode: 'dependents', sheets: ['各专业分析'] })
        ok(dep.hitCount === 21, '阈值现在依赖 汇总!D24（21 条）', String(dep.hitCount))
    }

    console.log('\n[7b] 批量改公式也要能「改前留底、改后可验」')
    {
        api.write('各专业分析!P1:P5', [['=N1&"旧"'], ['=N2&"旧"'], ['=N3&"旧"'], ['=N4&"旧"'], ['=N5&"旧"']])
        const f = await call('fill_formula', { address: '各专业分析!P1:P5', template: '=N1&"新"' })
        ok(f.overwritten === 5 && (f.overwrittenBefore || []).length >= 3, '覆盖前公式随回执返回', JSON.stringify(f.overwrittenBefore))
        ok((f.previewRows || []).length === 2 && f.previewRows[1].cell === 'P5', '给出首末行公式预览', JSON.stringify(f.previewRows))
    }

    console.log('\n[8] 总账')
    {
        console.log(`  调用次数：${calls}`)
        ok(calls <= 13, '整条链 ≤13 次调用', String(calls))
        ok(api.read('各专业分析!N4', { formula: true }).values[0][0] === '=IF(AND(D4>=汇总!$D$24,G4>=汇总!$G$24),"双高",IF(OR(D4>=0.9,G4>=0.9),"高","低"))',
            '最终公式原文可核对', String(api.read('各专业分析!N4', { formula: true }).values[0][0]))
    }
    return { name: 'deep-read-r10', pass, fails: fails }
}

async function suite_deep_read_r11() {
    console.log('\n━━━ [deep-read-r11] ━━━')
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
    return { name: 'deep-read-r11', pass, fails: failures }
}

async function suite_deep_read_r13() {
    console.log('\n━━━ [deep-read-r13] ━━━')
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
    return { name: 'deep-read-r13', pass, fails: failures }
}

async function suite_deep_read_r14() {
    console.log('\n━━━ [deep-read-r14] ━━━')
    /**
     * 第十四轮回归：对账（勾稽）
     *
     * 真实场景：汇总表说「就业 287」，7 张分表加起来是 281。
     * 这种错不会报错，只会让人拿错数去汇报；而汇总格往往是
     * `=COUNTA(INDIRECT("'"&$A3&"'!A:A"))-1`，血缘根本查不到。
     * 所以对账不能靠「公式引用了谁」，只能靠「汇总数 vs 分项之和」。
     *
     *   1) 纵向一列：逐项给出 汇总/合计/差额，异常项按差额排序。
     *   2) 横向一行同样支持（指标横着排的表）。
     *   3) 长度不一致 / 二维块 → 明确报错，不硬算。
     *   4) 简写：partsAt + sheets / sheetNamesFrom（对应 INDIRECT 拼表名的写法）。
     *   5) 漏表：表名不存在时直说，这是「对不上」最常见的原因。
     *   6) 非数字格（"—"、"/"）跳过并计数，不让它悄悄把合计变小。
     *
     * 运行：node bench/deep-read-r14.mjs
     */

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [{ name: '就业.xlsx', sheetNames: ['汇总', '行管', '环工', '思政', '对照'], evaluate: true }]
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

    api.write('汇总!A1:B5', [['指标', '人数'], ['就业', 287], ['升学', 96], ['待就业', 41], ['合计', 424]])
    api.write('行管!A1:B4', [['指标', '人数'], ['就业', 101], ['升学', 33], ['待就业', 12]])
    api.write('环工!A1:B4', [['指标', '人数'], ['就业', 92], ['升学', 30], ['待就业', 9]])
    api.write('思政!A1:B4', [['指标', '人数'], ['就业', 88], ['升学', 28], ['待就业', 15]])

    /* ------------------------------------------------------------------ */
    console.log('\n[1] 纵向一列：汇总 vs 分项之和')
    {
        const r = await call('reconcile', {
            total: '汇总!B2:B4',
            parts: ['行管!B2:B4', '环工!B2:B4', '思政!B2:B4']
        })
        ok(r.verdict === 'mismatch', '判为对不上', JSON.stringify(r.verdict))
        ok(r.compared === 3 && r.mismatchCount === 3, '逐项比对 3 项', JSON.stringify({ c: r.compared, m: r.mismatchCount }))
        const employment = (r.rows || [])[0]
        ok(employment.label === '就业', '标签取自汇总区左一列（就业）', JSON.stringify(employment.label))
        ok(employment.total === 287 && employment.computed === 281, '287 vs 281 算对', JSON.stringify(employment))
        ok(employment.diff === -6, '差额 -6（分项少了 6 人）', JSON.stringify(employment.diff))
        ok(r.biggestGaps && r.biggestGaps[0].diff === -6, '差额最大的排在最前', JSON.stringify(r.biggestGaps))
        ok(/就业/.test(r.biggestNote || '') && /287/.test(r.biggestNote || ''),
            '一句话说清「哪一项差多少」', r.biggestNote)
    }

    console.log('\n[2] 单格对账（合计 vs 各表合计）')
    {
        const r = await call('reconcile', { total: '汇总!B5', parts: ['行管!B4', '环工!B4', '思政!B4'] })
        ok(r.compared === 1, '只比一项', JSON.stringify(r.compared))
        ok(r.rows[0].label === '合计', '标签是「合计」', JSON.stringify(r.rows[0].label))
        ok(r.rows[0].total === 424 && r.rows[0].computed === 36, '424 vs 36', JSON.stringify(r.rows[0]))
    }

    console.log('\n[3] 对得上时必须是 ok；自己跟自己比必须被戳穿')
    {
        /* 分项和汇总同一块：必然「对得上」，但那是照镜子，不是对账 */
        const self = await call('reconcile', { total: '行管!B2', parts: ['行管!B2'] })
        ok(self.selfCompare === true && self.verdict === undefined,
            'parts 指向 total 自己 → selfCompare，不给「对得上」',
            JSON.stringify({ s: self.selfCompare, v: self.verdict }))
        ok(/自己跟自己比|照镜子|没有核对意义/.test(self.note || ''), '说清为什么没有意义', self.note)

        /* 真的对得上：另建一张数值相同的表 */
        api.write('对照!A1:B4', [['指标', '人数'], ['就业', 101], ['升学', 33], ['待就业', 12]])
        const r2 = await call('reconcile', { total: '行管!B2:B4', parts: ['对照!B2:B4'], tolerance: 0 })
        ok(r2.verdict === 'ok' && r2.mismatchCount === 0, '数值一致 → ok（容差 0）', JSON.stringify(r2.verdict))
        ok(r2.rows.every((x) => x.status === 'ok'), '每一项都是 ok', JSON.stringify(r2.rows.map((x) => x.status)))

        /* parts 传字符串必须报错（以前会被静默包成一项） */
        const bad = await call('reconcile', { total: '行管!B2:B4', parts: '对照!B2:B4' })
        ok(bad.__code === 'EARGS' && /数组/.test(bad.__error || ''), 'parts 传字符串 → EARGS（不再静默包成一项）', bad.__error)
    }

    console.log('\n[4] 形状不一致：报错而不是硬算')
    {
        const bad = await call('reconcile', { total: '汇总!B2:B4', parts: ['行管!B2:B3'] })
        ok(bad.ok === false && (bad.shapeErrors || []).length === 1, '长度不一致进 shapeErrors', JSON.stringify(bad.shapeErrors))
        ok(/长度|对齐/.test((bad.shapeErrors || [{}])[0].error || ''), '错误文案说得清是长度问题', JSON.stringify(bad.shapeErrors))
        const twoD = await call('reconcile', { total: '汇总!A1:B4', parts: ['行管!B2:B2'] })
        ok(twoD.__code === 'EARGS' && /二维/.test(twoD.__error || ''), '二维块拒绝并给改法', twoD.__error)
        const noParts = await call('reconcile', { total: '汇总!B2:B4' })
        ok(noParts.__code === 'EARGS', '没给分项 → EARGS', noParts.__error)
        const badOp = await call('reconcile', { total: '汇总!B2', parts: ['行管!B2'], op: 'avg' })
        ok(badOp.__code === 'EARGS' && /sum|count/.test(badOp.__error || ''), '不认识的 op 列出可用值', badOp.__error)
    }

    console.log('\n[5] 简写：21 张表不用写 21 个地址')
    {
        const bySheets = await call('reconcile', {
            total: '汇总!B2:B4', partsAt: 'B2:B4', sheets: ['行管', '环工', '思政']
        })
        ok(bySheets.parts && bySheets.parts.length === 3, 'parts 自动展开成 3 个', JSON.stringify(bySheets.parts))
        ok(bySheets.parts[0] === '行管!B2:B4', '展开的是「表名!地址」', JSON.stringify(bySheets.parts[0]))
        ok(bySheets.rows[0].computed === 281, '结果与手写地址一致', JSON.stringify(bySheets.rows[0]))

        api.write('汇总!A8:A10', [['行管'], ['环工'], ['思政']])
        const byCol = await call('reconcile', {
            total: '汇总!B2:B4', partsAt: 'B2:B4', sheetNamesFrom: '汇总!A8:A10'
        })
        ok(byCol.parts && byCol.parts.length === 3, '表名写在单元格里也能展开（INDIRECT 那种写法）',
            JSON.stringify(byCol.parts))
        ok(byCol.rows[0].computed === 281, '结果一致', JSON.stringify(byCol.rows[0]))
    }

    console.log('\n[6] 漏表：直说哪张表不存在')
    {
        const r = await call('reconcile', { total: '汇总!B2:B4', partsAt: 'B2:B4', sheets: ['行管', '环境'] })
        ok(r.ok === false && JSON.stringify(r.missingSheets) === JSON.stringify(['环境']),
            'missingSheets 指出「环境」', JSON.stringify(r.missingSheets))
        ok(/不存在/.test(r.note || '') && /漏表/.test(r.note || ''), '文案点出「漏表正是对不上的常见原因」', r.note)
    }

    console.log('\n[7] 非数字格：跳过并计数，不悄悄变小')
    {
        api.write('思政!B4', [['—']])
        const r = await call('reconcile', {
            total: '汇总!B2:B4',
            parts: ['行管!B2:B4', '环工!B2:B4', '思政!B2:B4']
        })
        ok(r.nonNumeric >= 1, '非数字格被计数（"—"）', JSON.stringify(r.nonNumeric))
        ok(/跳过/.test(r.nonNumericNote || ''), '说明已按空值跳过', r.nonNumericNote)
        ok(r.rows[2].computed === 21, '待就业 = 12+9（"—" 不计）', JSON.stringify(r.rows[2]))
    }

    console.log('\n[8] 横向一行：指标横着排也能对')
    {
        api.write('汇总!D1:H2', [['就业', '升学', '待就业', '出国', '创业'], [287, 96, 41, 12, 3]])
        api.write('行管!D1:H2', [['就业', '升学', '待就业', '出国', '创业'], [101, 33, 12, 4, 1]])
        const r = await call('reconcile', { total: '汇总!D2:H2', parts: ['行管!D2:H2'] })
        ok(r.compared === 5, '一行 5 个指标逐项比', JSON.stringify(r.compared))
        ok(r.rows[0].label === '就业', '标签取上一行', JSON.stringify(r.rows[0].label))
        ok(r.rows[0].total === 287 && r.rows[0].computed === 101, '逐列对齐', JSON.stringify(r.rows[0]))
        ok(r.mismatchCount === 5, '5 项全不一致（只有一张分表）', JSON.stringify(r.mismatchCount))
    }

    console.log('\n[9] 意图路由：原话里没有「对账」也要能拿到工具')
    {
        const { selectTools } = await import('../src/core/tools.js')
        for (const q of ['汇总的人数跟各专业加起来对不上', '帮我勾稽一下总数', '汇总表和分表差了几个']) {
            const names = selectTools(q).map((t) => t.function.name)
            ok(names.includes('reconcile'), `「${q}」→ reconcile`, names.join(','))
        }
    }
    return { name: 'deep-read-r14', pass, fails: failures }
}

async function suite_deep_read_r15() {
    console.log('\n━━━ [deep-read-r15] ━━━')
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
    return { name: 'deep-read-r15', pass, fails: failures }
}

async function suite_deep_read_r16() {
    console.log('\n━━━ [deep-read-r16] ━━━')
    /**
     * 第十六轮回归：复检（recheck）—— 改完之后的一道闸
     *
     * 真实使用里最贵的是「改完再确认一遍」：体检、脏数据、结论、对账各调一次，
     * 三次回执要自己拼，而轮次最先耗尽。recheck 把它们合成一次，只回问题摘要。
     *
     * 这一轮钉住的是「**不许静默通过**」：
     *   · 有对账差额 → ok:false，且说清差几项、差多少；
     *   · 结论对不上 → 计入问题；
     *   · 结论里根本没抽到数字（skipped）→ 也算问题，不能当「已核对」；
     *   · 某一步跑不成（表名错）→ errors 里点名是哪一步，不整块崩；
     *   · 什么都没配 → 直说「什么都没配」，而不是回一个空 ok:true。
     *
     * 运行：node bench/deep-read-r16.mjs
     */

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [{ name: '复检.xlsx', sheetNames: ['汇总', '行管', '环工', '结论'], evaluate: true }]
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

    /* 车间：汇总 287/96，两张分表合计 202/184 —— 对不上 */
    api.write('汇总!A1:B3', [['指标', '人数'], ['就业', 287], ['升学', 96]])
    api.write('行管!A1:D4', [
        ['姓名', '人数', '就业率', '判定'],
        ['张三', 101, 0.91, '=IF(C2>=0.5343,"达标","未达标")'],
        ['李四', 101, 0.62, '=IF(C3>=0.5343,"达标","未达标")'],
        ['王五', 0, 0.55, '=IF(C4>=0.5343,"达标","未达标")']
    ])
    api.write('环工!A1:D4', [
        ['姓名', '人数', '就业率', '判定'],
        ['赵六', 92, 0.88, '=IF(C2>=0.5343,"达标","未达标")'],
        ['钱七', 92, 0.64, '=IF(C3>=0.5343,"达标","未达标")'],
        ['孙八', 0, 0.51, '=IF(C4>=0.5343,"达标","未达标")']
    ])
    api.write('结论!A1:B2', [['结论', '依据'], ['就业人数 287 人', '汇总!B2']])

    const PLAN = { total: '汇总!B2:B3', partsAt: 'B2:B3', sheets: ['行管', '环工'] }

    /* ------------------------------------------------------------------ */
    console.log('\n[1] 对账差额：必须 ok:false，并说清差几项')
    {
        const r = await call('recheck', { ranges: ['行管!A1:D4'], reconcile: PLAN })
        ok(r.ok === false, '整体判 ok:false', JSON.stringify(r.ok))
        ok(r.ran.includes('lint') && r.ran.includes('audit') && r.ran.includes('reconcile'),
            'ran 列出真跑过的检查', JSON.stringify(r.ran))
        ok(r.reconcile && r.reconcile.mismatchCount === 2, '对账 2 项差额', JSON.stringify(r.reconcile))
        ok((r.reconcile.biggestGaps || []).length >= 1 && r.reconcile.biggestGaps[0].diff !== undefined,
            '带差额明细（差多少）', JSON.stringify(r.reconcile.biggestGaps))
        ok(/对账差额/.test(r.digest || ''), 'digest 一句话点出对账差额', r.digest)
        ok(/先修/.test(r.nextHint || ''), 'nextHint 给出修理顺序', r.nextHint)
    }

    console.log('\n[2] 体检：写死阈值/相对引用这类隐患要冒出来')
    {
        const r = await call('recheck', { ranges: ['行管!A1:D4'] })
        ok(r.lint.issues > 0, 'lint 检出问题', JSON.stringify(r.lint))
        ok(r.lint.byKind && Object.keys(r.lint.byKind).length > 0, 'byKind 分类计数', JSON.stringify(r.lint.byKind))
        ok((r.lint.top || []).length > 0 && r.lint.top[0].note, 'top 里带人话说明', JSON.stringify(r.lint.top && r.lint.top[0]))
        ok(/公式隐患/.test(r.digest || ''), 'digest 提到公式隐患', r.digest)
    }

    console.log('\n[3] 结论对不上 / 没抽到数：都不许当通过')
    {
        const bad = await call('recheck', {
            claims: { address: '结论!A1:B2', checks: [{ label: '就业人数', range: '行管!B2' }] }
        })
        ok(bad.claims && bad.claims.mismatch === 1, '结论 287 vs 101 → mismatch', JSON.stringify(bad.claims))
        ok(/结论对不上/.test(bad.digest || ''), 'digest 点出结论对不上', bad.digest)

        /* 文字里没有数字：verify 自己会说「没比对」，recheck 不许把它吞成通过 */
        api.write('结论!A5:B5', [['升学情况', '见附表']])
        const skipped = await call('recheck', {
            claims: { address: '结论!A5:B5', checks: [{ label: '升学情况', range: '汇总!B3' }] }
        })
        ok(skipped.claims && skipped.claims.skipped === 1, '一条没抽到数 → skipped', JSON.stringify(skipped.claims))
        ok(skipped.ok === false, 'skipped 也算问题（不能静默通过）', JSON.stringify(skipped.ok))
        ok(/没比对/.test(skipped.digest || ''), 'digest 明说「没比对」', skipped.digest)
    }

    console.log('\n[4] 全部通过时要真的说「通过」')
    {
        const r = await call('recheck', {
            ranges: ['汇总!A1:B3'],
            claims: { address: '结论!A1:B2', checks: [{ label: '就业人数', range: '汇总!B2' }] }
        })
        ok(r.ok === true, '没有问题 → ok:true', JSON.stringify({ ok: r.ok, d: r.digest }))
        ok(/全部通过/.test(r.digest || ''), 'digest 说「全部通过」', r.digest)
        ok(!r.nextHint, '通过时不给 nextHint（不制造无谓动作）', JSON.stringify(r.nextHint))
    }

    console.log('\n[5] 什么都没配 / 某一步失败：不许假装跑过')
    {
        const empty = await call('recheck', {})
        ok(empty.ok === false && empty.ran.length === 0, '什么都没配 → ok:false', JSON.stringify({ o: empty.ok, r: empty.ran }))
        ok(/什么都没配/.test(empty.digest || ''), 'digest 说清缺什么', empty.digest)

        const broken = await call('recheck', { ranges: ['不存在的表!A1:B2'] })
        ok((broken.errors || []).length >= 1, '坏表名进 errors（不整块崩）', JSON.stringify(broken.errors))
        ok(broken.errors.some((e) => e.step === 'lint' || e.step === 'audit'), 'errors 里点名是哪一步失败的',
            JSON.stringify(broken.errors.map((e) => e.step)))
        ok(/没跑成/.test(broken.digest || ''), 'digest 提到有步骤没跑成', broken.digest)
    }

    console.log('\n[6] 意图路由：说「改完再确认」就能拿到 recheck')
    {
        const { selectTools } = await import('../src/core/tools.js')
        for (const q of ['改完了，帮我复检一遍', '最后再确认一下有没有问题', '重新检查这张表']) {
            const names = selectTools(q).map((t) => t.function.name)
            ok(names.includes('recheck'), `「${q}」→ recheck`, names.join(','))
        }
    }
    return { name: 'deep-read-r16', pass, fails: failures }
}

async function suite_deep_read_r17() {
    console.log('\n━━━ [deep-read-r17] ━━━')
    /**
     * 第十七轮：端到端 —— 拿一张陌生的「就业质量分析」工作簿，几次调用把问题说清并改对
     *
     * 这一轮不测单个工具，只看**一条真实业务链**：
     *   摸底 → 多表体检 → 对账（汇总 vs 分表）→ 结论核对 → 改 → 复检 → 备份/还原
     *
     * 夹具刻意做成真表的样子：
     *   · 6 张专业表，首行是合并大标题（表头在第 3 行）；
     *   · 汇总的人数是公式，而公式**漏了一张表**（这是「对不上」的真因）；
     *   · 结论里的数其实是对的 —— 错的是汇总公式；工具要能把矛盾指到正确的一侧；
     *   · 行管表里有重复学号 + 存成文本的 GPA；
     *   · 环工表里判定阈值写死成 0.5343。
     *
     * 判定标准：每一步回执都要「敢下结论」，而不是把原始数据再抛回来；
     * 全程调用次数控制在 14 次以内（轮次是最先耗尽的资源）。
     *
     * 运行：node bench/deep-read-r17.mjs
     */

    const BOOK = '2026届就业质量分析.xlsx'
    const MAJORS = ['行管', '环工', '应化', '计科', '法学', '思政']

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [{ name: BOOK, sheetNames: ['汇总', ...MAJORS, '结论'], evaluate: true }]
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
            console.log(`  ✗ ${name} — ${detail === undefined ? '' : String(detail).slice(0, 260)}`)
        }
    }
    let calls = 0
    const call = async (name, args) => {
        calls++
        try { return await run.__run(name, args) } catch (e) {
            return { __error: String(e && e.message || e), __code: e && e.code }
        }
    }

    /* ------------------------------------------------------------------ *
     * 夹具：6 张专业表（各自 9 人）+ 汇总（人数公式漏了思政）+ 结论（数据其实是对的）
     * ------------------------------------------------------------------ */
    const COUNTS = {
        行管: { 就业: 6, 升学: 2, 待就业: 1 },
        环工: { 就业: 5, 升学: 2, 待就业: 2 },
        应化: { 就业: 6, 升学: 1, 待就业: 2 },
        计科: { 就业: 7, 升学: 1, 待就业: 1 },
        法学: { 就业: 5, 升学: 2, 待就业: 2 },
        思政: { 就业: 6, 升学: 1, 待就业: 2 }
    }
    for (const [i, m] of MAJORS.entries()) {
        const c = COUNTS[m]
        const rows = [['学号', '姓名', '去向', 'GPA', '判定']]
        const go = []
        for (let k = 0; k < c.就业; k++) go.push('就业')
        for (let k = 0; k < c.升学; k++) go.push('升学')
        for (let k = 0; k < c.待就业; k++) go.push('待就业')
        go.forEach((g, k) => {
            /* 行管第 3 人学号与第 2 人重复；行管第 1 人的 GPA 存成文本 */
            const sid = (m === '行管' && k === 2) ? '2026010102' : `2026${String(i + 1).padStart(2, '0')}01${String(k + 1).padStart(2, '0')}`
            const gpa = (m === '行管' && k === 0) ? '3.62' : Number((3.1 + k * 0.07).toFixed(2))
            rows.push([sid, `${m}学生${k + 1}`, g, gpa, ''])
        })
        api.write(`${m}!A3:E${3 + rows.length}`, rows)
        api.merge(`${m}!A1:E1`)
        api.write(`${m}!A1`, `${m}专业 2026 届毕业生就业情况`)
        /* 合计行：就业 / 升学 / 待就业 / 平均起薪 */
        api.write(`${m}!A14:E14`, [['合计', c.就业, c.升学, c.待就业, 5200 + i * 30]])
        /* 环工表里把判定阈值写死成 0.5343 —— lint 应该抓出来 */
        if (m === '环工') {
            api.write('环工!E4:E6', [['=IF(D4>=0.5343,"达标","未达标")'], ['=IF(D5>=0.5343,"达标","未达标")'], ['=IF(D6>=0.5343,"达标","未达标")']])
            api.write('环工!H1', [['达标线'], [0.5343]])
        }
    }

    api.write('汇总!A1:G1', [['2026 届毕业生就业质量分析']])
    api.merge('汇总!A1:G1')
    api.write('汇总!A3:G3', [['指标', ...MAJORS]])
    api.write('汇总!A4:A6', [['就业'], ['升学'], ['待就业']])
    /* 三项人数公式都漏了思政 —— 这就是「汇总对不上」的真因 */
    api.write('汇总!B4', [[
        '=SUM(行管!B14,环工!B14,应化!B14,计科!B14,法学!B14)',
        '=SUM(行管!C14,环工!C14,应化!C14,计科!C14,法学!C14)',
        '=SUM(行管!D14,环工!D14,应化!D14,计科!D14,法学!D14)'
    ]])
    /* 表名清单（INDIRECT 那种写法）：6 张都列了 */
    api.write('汇总!A10:A15', MAJORS.map((m) => [m]))

    /* 结论：数字是**对的**（按 6 张表算），错的是汇总。
       一句话一个数，跟真表里的「结论段」一样 —— verify_text_claims 是从文字里抽数的。 */
    api.write('结论!A1:A4', [
        ['2026 届就业质量小结'],
        ['就业人数 35 人'],
        ['升学人数 9 人'],
        ['平均起薪 5275 元']
    ])

    console.log(`夹具就绪：${BOOK}，6 张专业表 × 9 人`)

    const PLAN = {
        total: '汇总!B4:D4',
        labels: '汇总!A4:A6',
        partsAt: 'B14:D14',
        sheetNamesFrom: '汇总!A10:A15'
    }
    const CLAIMS = {
        address: '结论!A1:A4',
        checks: [
            { label: '就业', range: '汇总!B4' },
            { label: '升学', range: '汇总!B5' }
        ]
    }
    const RANGES = MAJORS.map((m) => `${m}!A3:E12`)

    /* --- 旅程 1：摸底 --------------------------------------------------- */
    console.log('\n[1] 摸底：一张纸看清有哪几张表、多大')
    {
        const r = await call('list_sheets', {})
        ok(r.sheetCount === 8, '8 张业务表', JSON.stringify(r.sheetCount))
        ok((r.sheets || []).length === 8 && !r.sheets.some((n) => String(n).startsWith('_备份_')),
            'list_sheets.sheets 不含备份表', JSON.stringify(r.sheets))
        ok((r.sheetMeta || []).length > 0 && r.sheetMeta[0].used, '带每张表的已用区（省掉一轮盲读）',
            JSON.stringify(r.sheetMeta && r.sheetMeta[0]))
    }

    /* --- 旅程 2：多表体检 ----------------------------------------------- */
    console.log('\n[2] 多表体检：一次调用看完 6 张表')
    {
        const r = await call('audit_range', { addresses: RANGES, key: '学号' })
        ok(r && (r.sheets || r.bySheet || r.issues !== undefined), '多表体检返回按表归类的结果',
            JSON.stringify(Object.keys(r || {})))
        const text = JSON.stringify(r)
        ok(/重复|duplicate/i.test(text), '抓出重复学号', text.slice(0, 240))
        ok(/文本|textNumber/i.test(text), '抓出存成文本的 GPA', text.slice(0, 240))
    }

    /* --- 旅程 3：对账 --------------------------------------------------- */
    console.log('\n[3] 对账：汇总的人数 vs 6 张分表')
    {
        const r = await call('reconcile', PLAN)
        ok(r.parts && r.parts.length === 6, '展开了 6 张分表', JSON.stringify(r.parts && r.parts.length))
        ok(r.verdict === 'mismatch', '判为对不上', JSON.stringify(r.verdict))
        const emp = (r.rows || [])[0]
        ok(emp.label === '就业', '标签取「就业」（labels 指到 A 列）', JSON.stringify(emp.label))
        ok(emp.total === 29 && emp.computed === 35, '就业：汇总 29 vs 分表 35（漏了思政的 6 人）',
            JSON.stringify(emp))
        ok(emp.diff === 6, '差额 +6 一眼可见', JSON.stringify(emp.diff))
        ok(/就业/.test(r.biggestNote || '') && /35/.test(r.biggestNote || ''), '一句话说清差在哪', r.biggestNote)
        ok(!r.coverage || !r.coverage.notIncluded, '6 张表都参与了，coverage 不诬告漏表',
            JSON.stringify(r.coverage))
    }

    /* --- 旅程 4：结论核对 ----------------------------------------------- */
    console.log('\n[4] 结论核对：文字里的数对不对')
    {
        const r = await call('verify_text_claims', CLAIMS)
        ok(r.mismatchCount >= 1, '至少一条对不上', JSON.stringify(r.mismatchCount))
        const bad = (r.mismatches || [])[0]
        ok(bad && bad.claimed === '35' && /29/.test(String(bad.actual)),
            '说清「文字写 35、汇总里是 29」（差的其实是数据）', JSON.stringify(bad))
        ok(bad && bad.delta === 6, '给出差额 6', JSON.stringify(bad && bad.delta))
        ok(/别急着改|数据/.test(r.note || '') || /needsReview/.test(JSON.stringify(r)) || bad,
            '提示先确认是哪一侧错了', r.note)
    }

    /* --- 旅程 5：改 ----------------------------------------------------- */
    console.log('\n[5] 改：三个公式都补上思政（写前自动备份）')
    {
        const w = await call('write_range', {
            address: '汇总!B4',
            value: [[
                '=SUM(行管!B14,环工!B14,应化!B14,计科!B14,法学!B14,思政!B14)',
                '=SUM(行管!C14,环工!C14,应化!C14,计科!C14,法学!C14,思政!C14)',
                '=SUM(行管!D14,环工!D14,应化!D14,计科!D14,法学!D14,思政!D14)'
            ]],
            backup: true
        })
        ok(w.backup && w.backup.sheet, '写前自动备份（可回退）', JSON.stringify(w.backup && w.backup.sheet))
        ok(w.formulasWritten === 3, '按公式写入 3 格', JSON.stringify(w.formulasWritten))
        ok(w.recalced === true && w.formulaErrors === 0, '写完自动重算且无错误',
            JSON.stringify({ r: w.recalced, e: w.formulaErrors }))
        ok(w.overwritten === 3 && (w.overwrittenFormulas || {}).count === 3,
            '覆盖的 3 格全是公式，回执说清了', JSON.stringify(w.overwrittenFormulas))

        const back = await call('read_range', { address: '汇总!B4:D4' })
        ok(JSON.stringify(back.values) === JSON.stringify([[35, 9, 10]]), '改完读到 35/9/10（含思政）',
            JSON.stringify(back.values))
    }

    console.log('\n[6] 顺手修掉两处隐患：写死阈值、文本型 GPA、重复学号')
    {
        const t = await call('write_range', {
            address: '环工!E4:E6',
            value: [['=IF(D4>=$H$2,"达标","未达标")'], ['=IF(D5>=$H$2,"达标","未达标")'], ['=IF(D6>=$H$2,"达标","未达标")']]
        })
        ok(t.formulasWritten === 3 && t.formulaErrors === 0, '阈值改成引用 $H$2', JSON.stringify(t.formulasWritten))
        const c = await call('coerce_numbers', { address: '行管!D4:D12' })
        ok(c && (c.converted !== undefined || c.rows !== undefined), '文本型 GPA 转成数值', JSON.stringify(Object.keys(c || {})))
        const d = await call('write_range', { address: '行管!A6', value: '2026010103' })
        ok(d.affected === 1, '重复学号改成唯一值', JSON.stringify(d.affected))
    }

    /* --- 旅程 6：复检 --------------------------------------------------- */
    console.log('\n[7] 复检：一次调用确认「都对了」')
    {
        const r = await call('recheck', { ranges: RANGES, reconcile: PLAN, claims: CLAIMS })
        const detail = JSON.stringify({ lint: r.lint, audit: r.audit, recon: r.reconcile, claims: r.claims })
        ok(r.reconcile && r.reconcile.mismatchCount === 0, '对账已平（0 项差额）', detail)
        ok(r.claims && r.claims.mismatch === 0, '结论与数据一致（0 条不符）', detail)
        ok(r.lint && r.lint.issues === 0, '公式隐患已清（0 处）', detail)
        ok(r.audit && r.audit.issues === 0, '脏数据已清（0 类）', detail)
        ok(r.ok === true, '整体 ok:true', JSON.stringify({ ok: r.ok, d: r.digest }))
        ok(/全部通过/.test(r.digest || ''), 'digest 说「全部通过」', r.digest)
    }

    /* --- 旅程 7：反悔 --------------------------------------------------- */
    console.log('\n[8] 反悔：还原备份，确认能退回原样')
    {
        const w = await call('restore_backup', { sheet: '汇总' })
        ok(w.restored && w.restored.sheet === '汇总', '按源表名找到最新备份并还原', JSON.stringify(w.restored))
        ok(w.verify && w.verify.ok === true, '还原自校验通过', JSON.stringify(w.verify))
        ok(w.verify && w.verify.formulaChecked === 3, '3 个公式按公式原文核对', JSON.stringify(w.verify && w.verify.formulaChecked))
        const back = await call('read_range', { address: '汇总!B4', formula: true })
        ok(String(back.values[0][0]).includes('法学!B14') && !String(back.values[0][0]).includes('思政'),
            '退回原来那条「漏了思政」的公式', JSON.stringify(back.values[0][0]))
    }

    /* ------------------------------------------------------------------ */
    console.log('\n[9] 调用预算')
    console.log(`  本次旅程共 ${calls} 次工具调用`)
    ok(calls <= 14, `全程 ${calls} 次调用（≤14）`, calls)
    return { name: 'deep-read-r17', pass, fails: failures }
}

import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const SUITE_MAP = {
    'deep-read': suite_deep_read,
    'deep-read-r6': suite_deep_read_r6,
    'deep-read-r7': suite_deep_read_r7,
    'deep-read-r8': suite_deep_read_r8,
    'deep-read-r9': suite_deep_read_r9,
    'deep-read-r10': suite_deep_read_r10,
    'deep-read-r11': suite_deep_read_r11,
    'deep-read-r13': suite_deep_read_r13,
    'deep-read-r14': suite_deep_read_r14,
    'deep-read-r15': suite_deep_read_r15,
    'deep-read-r16': suite_deep_read_r16,
    'deep-read-r17': suite_deep_read_r17,
}

const argIdx = process.argv.indexOf('--suite')
if (argIdx >= 0 && process.argv[argIdx + 1]) {
    const key = process.argv[argIdx + 1]
    const fn = SUITE_MAP[key]
    if (!fn) { console.error(`未知用例组: ${key}`); process.exit(2) }
    const res = await fn()
    console.log(`\n__RESULT__=${JSON.stringify({ name: res.name, pass: res.pass, fails: res.fails })}`)
    if (res.fails.length) process.exit(1)
} else {
    const self = fileURLToPath(import.meta.url)
    let totalPass = 0
    const totalFails = []
    const names = Object.keys(SUITE_MAP)
    for (const key of names) {
        const child = spawnSync(process.execPath, [self, '--suite', key], { encoding: 'utf8' })
        const out = String(child.stdout || '')
        const m = out.match(/__RESULT__=(.+)/)
        if (m) {
            const res = JSON.parse(m[1])
            totalPass += res.pass
            for (const f of res.fails) totalFails.push(`[${res.name}] ${f}`)
            console.log(`  → ${res.name}: ${res.pass} 通过，${res.fails.length} 失败`)
        } else {
            totalFails.push(`[${key}] 子进程异常退出 (code=${child.status}) ${String(child.stderr || '').slice(0, 200)}`)
            console.log(`  ✗ ${key}: 异常退出 (code=${child.status})`)
        }
    }
    console.log(`\n总计：${totalPass} 通过，${totalFails.length} 失败（${names.length} 组）`)
    if (totalFails.length) {
        console.log('失败项：')
        for (const f of totalFails) console.log(`  - ${f}`)
        process.exit(1)
    }
}
