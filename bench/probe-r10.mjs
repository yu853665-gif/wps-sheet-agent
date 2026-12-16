/**
 * probe-r10.mjs —— 第十轮：端到端「拿到陌生工作簿 → 几次调用看清它 + 说清风险」
 *
 * 不看单个工具的成败，只看**一条业务链**：
 *   摸底 → 结构 → 风险体检 → 血缘 → 结论核对 → 版式 → 修一处 → 收尾
 *
 * 约定（第 10 轮收敛口径）：夹具就 1 本簿 8 张表；每步只跑一次，失败只记录不重试；
 * 全程预算 20~30 次调用。
 *
 * 每一步都记录：调用次数 / 是否失败 / 是否靠返回值才敢确认。
 *
 * 运行：node bench/probe-r10.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const BOOK = '就业质量分析.xlsx'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: BOOK, sheetNames: ['汇总', '行管', '环工', '思政', '计科', '法学', '各专业分析', '结论'], evaluate: true }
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

/* ------------------------------------------------------------------ *
 * 计数器：整条链的「调用账本」
 * ------------------------------------------------------------------ */
let totalCalls = 0
const failures = []
const ledger = []
let cur = null

function begin(step, title) {
    cur = { step, title, calls: 0, fail: 0, relied: '', key: '', t0: Date.now() }
    ledger.push(cur)
    console.log(`\n========== 步骤 ${step}｜${title} ==========`)
}
function end(extra = {}) {
    Object.assign(cur, extra)
    cur.ms = Date.now() - cur.t0
    console.log(`  · 本步调用 ${cur.calls} 次，失败 ${cur.fail} 次，耗时 ${cur.ms}ms` +
        (cur.relied ? `；靠 ${cur.relied} 才敢确认` : '；不靠返回值也能确认'))
    cur = null
}
/** 统一的工具调用：计数 + 失败登记 + 原文截断打印 */
async function call(name, args, { quiet = false } = {}) {
    totalCalls++
    if (cur) cur.calls++
    try {
        const out = await run.__run(name, args)
        if (!quiet) {
            const s = JSON.stringify(out)
            console.log(`  → ${name}(${short(args)}) = ${s.length > 420 ? `${s.slice(0, 420)}…` : s}`)
        }
        return out
    } catch (e) {
        const msg = String(e && e.message ? e.message : e)
        failures.push({ name, args: short(args), err: msg.slice(0, 200) })
        if (cur) cur.fail++
        console.log(`  ✗ ${name}(${short(args)}) 抛错：${msg.slice(0, 220)}`)
        return { __error: msg, __code: e && e.code }
    }
}
const short = (o) => {
    const s = JSON.stringify(o ?? {})
    return s.length > 160 ? `${s.slice(0, 160)}…` : s
}
const check = (cond, label, detail) => {
    if (cond) console.log(`  ✓ ${label}`)
    else {
        console.log(`  ✗ ${label}${detail === undefined ? '' : ` — ${String(JSON.stringify(detail)).slice(0, 300)}`}`)
        failures.push({ name: `[断言] ${label}`, args: '', err: JSON.stringify(detail ?? '').slice(0, 200) })
    }
    return !!cond
}

/* ------------------------------------------------------------------ *
 * 夹具（直接走 api，不计入工具调用；模拟「用户已经打开的两本簿」）
 * ------------------------------------------------------------------ */
const MAJORS = [
    { name: '行管', n: 1000, sign: 541, sr: 0.541, up: 419, ur: 0.419, pay: 6100 },
    { name: '环工', n: 1200, sign: 720, sr: 0.600, up: 540, ur: 0.450, pay: 5800 },
    { name: '思政', n: 986, sign: 654, sr: 0.663, up: 512, ur: 0.519, pay: 6520 },
    { name: '计科', n: 900, sign: 522, sr: 0.580, up: 450, ur: 0.500, pay: 6300 },
    { name: '法学', n: 900, sign: 540, sr: 0.600, up: 378, ur: 0.420, pay: 5600 }
]

console.log('[夹具] 1 本簿、8 张表（不算工具调用）')
{
    /* 记一下被测源码的指纹：本轮运行期间 src 被改过两次，结论要能对上版本 */
    try {
        const fs = await import('node:fs')
        const crypto = await import('node:crypto')
        for (const rel of ['../src/core/sheet.js', '../src/core/tools.js']) {
            const p = new URL(rel, import.meta.url)
            const st = fs.statSync(p)
            const md5 = crypto.createHash('md5').update(fs.readFileSync(p)).digest('hex').slice(0, 8)
            console.log(`  被测版本：${rel.slice(3)} mtime=${st.mtime.toISOString().slice(11, 19)} size=${st.size} md5=${md5}`)
        }
    } catch { /* 忽略 */ }
}
{
    /* 汇总：表头在第 1 行（和那 6 张表形成对照） */
    api.write('汇总!A1:G1', [['专业', '人数', '签约人数', '签约率', '升学人数', '升学率', '平均薪酬']])
    api.write('汇总!A2', MAJORS.map((m) => [m.name, m.n, m.sign, m.sr, m.up, m.ur, m.pay]))
    api.write('汇总!A7:G7', [['合计', '=SUM(B2:B6)', '=SUM(C2:C6)', '=C7/B7', '=SUM(E2:E6)', '=E7/B7', '=AVERAGE(G2:G6)']])

    /* 5 张同构专业表：A1 合并标题 + 第 2 行说明 + 第 3 行表头 + 20 行数据 */
    for (const m of MAJORS) {
        const ws = api.range(`${m.name}!A1`).ws
        ws.Range('A1:G1').Merge()
        api.write(`${m.name}!A1`, [[`${m.name}专业 2026 届毕业生就业质量统计`]])
        api.write(`${m.name}!A2`, [['数据截至 2026-06-30；单位：人']])
        api.write(`${m.name}!A3:G3`, [['序号', '姓名', '专业', '就业状态', '签约', '升学', '备注']])
        const rows = []
        for (let i = 1; i <= 20; i++) {
            const k = i % 3
            const state = k === 0 ? '已签约' : (k === 1 ? '升学' : '待就业')
            rows.push([i, `${m.name}学生${String(i).padStart(2, '0')}`, m.name, state,
                state === '已签约' ? 1 : 0, state === '升学' ? 1 : 0, ''])
        }
        api.write(`${m.name}!A4`, rows)
    }

    /* 各专业分析：A1 合并 20 列标题 + 第 2 行口径 + 第 3 行表头 + 5 行数据 + 合计行 */
    api.range('各专业分析!A1').ws.Range('A1:T1').Merge()
    api.write('各专业分析!A1', [['各专业就业质量横向分析（2026 届）']])
    api.write('各专业分析!A2', [['口径：签约率=签约人数/人数；升学率=升学人数/人数；合计行仅供对账']])
    api.write('各专业分析!A3:T3', [[
        '专业', '学生数', '签约人数', '签约率', '升学人数', '升学率', '签约率同步', '升学率同步',
        '达标签约', '签约率排名', '升学判定', '双优判定', '综合等级', '优先级',
        '明细查询', '阈值对照', '平均薪酬', '薪酬总额', '备注', '签约核查'
    ]])
    const rows = MAJORS.map((m, i) => {
        const r = 4 + i
        const src = `汇总!`;
        const srcRow = 2 + i
        return [
            m.name,
            `=SUM(${src}B${srcRow})`,
            `=SUM(${src}C${srcRow})`,
            m.sr,
            `=SUM(${src}E${srcRow})`,
            m.ur,
            `=${src}D${srcRow}`,                        // 纯引用 → 逐行硬对齐
            `=${src}F${srcRow}`,                        // 纯引用 → 逐行硬对齐
            `=COUNTIF(${m.name}!D4:D23,"已签约")`,       // 未锁区间
            `=RANK(D${r},D4:D8)`,                       // 未锁区间
            `=IF(F${r}>=0.5343,"升学达标","未达标")`,     // 硬编码阈值
            `=IF(AND(D${r}>=0.6000,F${r}>=0.5343),"双高","常规")`,  // 死分支
            `=IFS(D${r}>=0.7,"优",D${r}>=0.6,"良",TRUE,"一般")`,
            `=IF(D${r}>=0.5500,"优先","常规")`,          // ← 第 7 步要修的阈值
            `=IFERROR(VLOOKUP(A${r},${m.name}!A4:G23,4,0),"")`,   // 吞错
            `=IF(D${r}>=0.60,"高于60%","低于60%")`,
            m.pay,
            `=Q${r}*B${r}`,
            '',
            `=SUMIF(${m.name}!D4:D23,"已签约",${m.name}!E4:E23)`  // 未锁区间
        ]
    })
    api.write('各专业分析!A4', rows)
    api.write('各专业分析!A9:E9', [['合计', '=SUM(B4:B8)', '=SUM(C4:C8)', '=C9/B9', '=SUM(E4:E8)']])
    api.write('各专业分析!Q9:R9', [[null, '=SUM(R4:R8)']])

    /* 结论：6 条手写数字，第 4、5 条故意写错 */
    api.write('结论!A1:A6', [
        ['签约率 54.1%–66.3%，整体处于中上水平'],
        ['升学率 41.9%–51.9%，较去年提升 2.1 个百分点'],
        ['五个专业合计 4986 人，与学籍库一致'],
        ['思政专业签约率 65.3%，为全院最高'],
        ['平均薪酬 6520 元，同比上涨 4.2%'],
        ['升学人数合计 2299 人，占比 46.1%']
    ])
    api.write('结论!A8', [['以上结论为 2026-07 手工整理，未与上方公式联动']])

    /* 8 张表就到顶：不再加「旁证簿」，免得摸底结论被稀释 */

    /* 真实回读抽查（确认夹具本身是对的，不算调用） */
    const a1 = api.read('各专业分析!A1', {})
    const b4 = api.read('各专业分析!B4:D4', {})
    const d7 = api.read('汇总!D7', {})
    console.log('  抽查 各专业分析!A1 =', JSON.stringify(a1.values))
    console.log('  抽查 各专业分析!B4:D4 =', JSON.stringify(b4.values))
    console.log('  抽查 汇总!D7（全院签约率）=', JSON.stringify(d7.values))
}

/* ------------------------------------------------------------------ *
 * 1 摸底：不传 book、不先读数据
 * ------------------------------------------------------------------ */
begin(1, '摸底：几本簿 / 几张表 / 各表规模（不传 book、不读数据）')
const ls1 = await call('list_sheets', { compact: true })
{
    const bookCount = Array.isArray(ls1.books) ? ls1.books.length : 0
    const sizes = ls1.sizes || []
    console.log('  compact 返回键：', Object.keys(ls1).join(','))
    console.log('  sizes：', sizes.map((x) => `${x.name} ${x.used}(${x.rows}行/${x.cols}列)`).join('｜'))
    check(bookCount === 1 && ls1.count === 8, '一次拿到 1 本簿 / 8 张表', { bookCount, count: ls1.count })
    check(sizes.length === 8 && sizes.every((x) => x.rows > 0 && x.cols > 0), 'compact 已带 sizes（8 张表的行/列）——1 次就够摸底', sizes.map((x) => `${x.name}:${x.rows}x${x.cols}`))
    check(sizes.find((x) => x.name === '各专业分析')?.cols === 20, '20 列宽表在 size 里就看得出来', sizes.find((x) => x.name === '各专业分析'))
}
end({ relied: 'compact.count + compact.sizes[]', key: '1 本簿 / 8 张表 / 各表规模（1 次）' })

/* ------------------------------------------------------------------ *
 * 2 结构：哪些表「首行合并标题、表头在第 3 行」——一次调用确认
 * ------------------------------------------------------------------ */
begin(2, '结构：首行合并标题、表头在第 3 行（一次调用）')
const six = ['行管', '环工', '思政', '计科', '法学', '各专业分析']
const auditStruct = await call('audit_range', {
    addresses: [...six.map((s) => (s === '各专业分析' ? `${s}!A1:T9` : `${s}!A1:G23`)), '汇总!A1:G7'],
    header: 3
})
{
    const bs = auditStruct.bySheet || []
    console.log('  bySheet 字段：', Object.keys(bs[0] || {}).join(','))
    for (const r of bs) {
        console.log(`    ${r.sheet}: headerRow=${r.headerRow} headerMode=${r.headerMode} headerOk=${r.headerOk}` +
            (r.headerWarning ? ` ⚠${String(r.headerWarning).slice(0, 40)}` : ''))
    }
    const pro = bs.filter((r) => six.includes(r.sheet))
    check(pro.length === 6 && pro.every((r) => r.headerRow === 3), '6 张表 headerRow 都是 3', pro.map((r) => [r.sheet, r.headerRow]))
    check(pro.every((r) => r.headerOk === true), '6 张表 headerOk 都是 true（第 3 行确实是业务表头）', pro.map((r) => [r.sheet, r.headerOk]))
    const hz = bs.find((r) => r.sheet === '汇总')
    check(hz && hz.headerOk === false, '对照组 汇总 在第 3 行取表头 → headerOk=false（工具自己否掉了）', hz)
    /* 「首行合并标题」也在这同一次调用里给出来了 */
    console.log('  merges：', bs.map((r) => `${r.sheet}:${JSON.stringify(r.merges || [])}`).join(' '))
    check(pro.every((r) => (r.merges || []).length === 1 && /^A1:/.test(r.merges[0])), '6 张表的首行合并区一次全部给出', pro.map((r) => [r.sheet, r.merges]))
    check((hz?.merges || []).length === 0, '汇总 没有合并标题（对照）', hz?.merges)
}
/* 独立核对：read_format 与 audit 的 merges 口径一致（版式工具的常规用法） */
const fmtRow = await call('read_format', { address: '行管!A1:G3' })
check((fmtRow.merges || []).includes('A1:G1'), 'read_format 独立读到 行管 A1:G1（与 audit 一致）', fmtRow.merges)
const hz5 = await call('read_range', { address: '汇总!A1:G2' })
console.log('  汇总前两行：', JSON.stringify(hz5.values))
check(String(hz5.values?.[0]?.[0]) === '专业', '汇总 的表头在第 1 行（对照，不是第 3 行）', hz5.values?.[0])
end({ relied: 'bySheet[].headerRow/headerOk/merges（一次调用）+ read_format 独立复核', key: '6 表=合并标题+表头第3行；汇总=无合并、表头第1行' })

/* ------------------------------------------------------------------ *
 * 3 风险体检：各专业分析 的公式区
 * ------------------------------------------------------------------ */
begin(3, '风险体检：各专业分析 公式区 lint + 脏数据')
const lint1 = await call('lint_range', { address: '各专业分析!A4:T8' })
const hard1 = (lint1.issues || []).filter((i) => i.kind === 'hardcodedThreshold')
const dead1 = (lint1.issues || []).filter((i) => i.kind === 'deadBranch')
const rel1 = (lint1.issues || []).filter((i) => i.kind === 'relativeRange')
const swal1 = (lint1.issues || []).filter((i) => i.kind === 'swallowedError')
console.log('  硬编码阈值：', hard1.map((i) => `${i.literal}×${i.cells}格(${i.severity})`).join('，'))
console.log('  死分支：', dead1.map((i) => `${i.condition} ${i.cells}处`).join('，'))
console.log('  未锁区间：', rel1.map((i) => `${i.detail}×${i.cells}`).join('，'))
check(hard1.length >= 2 && hard1.some((i) => i.cells >= 5), '列出硬编码阈值（含格数）', hard1.map((i) => [i.literal, i.cells]))
check(dead1.length >= 1, '列出死分支', dead1.map((i) => [i.condition, i.cells]))
check(rel1.length >= 1, '列出未锁区间', rel1.map((i) => [i.detail, i.cells]))
check(swal1.length >= 1, '顺带抓到 IFERROR 吞错', swal1.map((i) => i.detail))

/* 公式原文抽样：按预算读，看它是怎么被截断的 */
const formulaPeek = await call('read_range', { address: '各专业分析!A4:T8', formula: true, maxCells: 60 })
console.log('  预算读取：truncated=%s nextAddress=%s values行数=%s',
    formulaPeek.truncated, formulaPeek.nextAddress, (formulaPeek.values || []).length)
check(formulaPeek.truncated === true && !!formulaPeek.nextAddress, 'maxCells:60 明确截断并给 nextAddress', [formulaPeek.truncated, formulaPeek.nextAddress])

/* 5 张同构表的脏数据（一次扫 5 张） */
const dirt = await call('audit_range', {
    addresses: ['行管!A1:G23', '环工!A1:G23', '思政!A1:G23', '计科!A1:G23', '法学!A1:G23'],
    header: 3, key: '序号'
})
console.log('  脏数据：clean=%s issueCount=%s scope=%s', dirt.clean, dirt.issueCount, dirt.checks?.scope)
check(dirt.sheets === 5 && dirt.clean === true, '5 张同构表零脏数据（重复/文本数字/空格）', { clean: dirt.clean, issueCount: dirt.issueCount })

/* 源表自己也体检一遍：隐患是不是只长在分析表上 */
const lintHz = await call('lint_range', { address: '汇总!A1:G7' })
console.log('  汇总 lint：issueCount=%s note=%s', lintHz.issueCount, lintHz.note)
check(lintHz.issueCount === 0, '源表 汇总 没有公式隐患（问题集中在分析表）', lintHz.issues)
end({ relied: 'issues[].kind/literal/cells + dirty.clean + truncated/nextAddress', key: `hardcoded ${hard1.length} 类/ dead ${dead1.length}/ relative ${rel1.length}/ 脏数据 0` })

/* ------------------------------------------------------------------ *
 * 4 血缘：汇总 按签约率排序，会波及哪些格子
 * ------------------------------------------------------------------ */
begin(4, '血缘：汇总 整表被谁引用（含逐行硬对齐）')
const dep = await call('trace_formula', { address: '汇总!A1:G7', mode: 'dependents', scope: 'book' })
{
    const fa = dep.fragileAlignment || []
    console.log(`  命中 ${dep.hitCount} 格；逐行硬对齐 ${fa.length} 组：`)
    for (const g of fa) console.log(`    ${g.targetCol} ${g.first}–${g.last} ← ${g.sourceCol}，${g.rows} 行`)
    console.log('  命中分布：', JSON.stringify(
        [...new Set((dep.hits || []).map((h) => `${h.sheet}!${h.address.replace(/\d+/g, '#')}`))].slice(0, 8)))
    check(dep.hitCount >= 20, '命中格数够多（不是「就这些」）', dep.hitCount)
    check(fa.length >= 2, '点名「逐行硬对齐」的列（≥2 组）', fa.map((g) => g.targetCol))
    check(fa.every((g) => g.rows === 5), '点名行数 = 5', fa.map((g) => g.rows))
}
/* 反向：B 列那些 SUM 到底引了谁（precedents 一侧） */
const pre = await call('trace_formula', { address: '各专业分析!B4:H4', mode: 'precedents' })
console.log('  B4:H4 前驱：', JSON.stringify((pre.refs || []).map((r) => `${r.sheet}!${r.address}`)))
check((pre.refs || []).some((r) => r.crossSheet), '前驱里能看到跨表引用（crossSheetRefs≥1）', pre.crossSheetRefs)
/* 问窄了会怎样：只给签约率一列，看工具提不提醒 */
const narrow = await call('trace_formula', { address: '汇总!D1:D7', mode: 'dependents', scope: 'book' })
console.log(`  只查 D 列：hitCount=${narrow.hitCount} 硬对齐=${(narrow.fragileAlignment || []).length} 组` +
    `｜note=${String(narrow.note || '').slice(0, 60)}`)
check(narrow.hitCount < dep.hitCount, '只查 D 列的命中数确实比整表少（5 vs 31）', { narrow: narrow.hitCount, whole: dep.hitCount })
end({ relied: 'fragileAlignment[].targetCol/rows + hitCount + refs[].crossSheet', key: `${dep.hitCount} 格，硬对齐 2 组×5 行` })

/* ------------------------------------------------------------------ *
 * 5 结论核对：6 条手写数字，2 条错
 * ------------------------------------------------------------------ */
begin(5, '结论核对：一次调用找错的那两条')
const vt = await call('verify_text_claims', {
    address: '结论!A1:A8',
    checks: [
        { label: '签约率', range: '各专业分析!D4:D8' },
        { label: '升学率', range: '各专业分析!F4:F8' },
        { label: '五个专业合计', range: '各专业分析!B4:B8', stat: 'sum' },
        { label: '平均薪酬', range: '各专业分析!Q4:Q8', stat: 'avg' },
        { label: '升学人数', range: '各专业分析!E4:E8', stat: 'sum' }
    ]
})
{
    const bad = vt.mismatches || []
    console.log('  逐条：', (vt.results || []).map((r) => `${r.cell}:${r.status}(${r.claimed}vs${r.actual})`).join(' '))
    check(vt.ok === false && bad.length === 2, '恰好抓出 2 条错', bad.map((b) => [b.cell, b.claimed, b.actual]))
    check(bad.some((b) => b.cell === 'A4'), '第 4 条（思政签约率）指到 A4', bad.map((b) => b.cell))
    check(bad.some((b) => b.cell === 'A5'), '第 5 条（平均薪酬）指到 A5', bad.map((b) => b.cell))
}
/* 回读原文：确认这 6 条确实是手写文本、不是公式 */
const claimText = await call('read_range', { address: '结论!A1:A8' })
{
    const six2 = (claimText.values || []).slice(0, 6)
    check(six2.length === 6 && six2.every((r) => typeof r[0] === 'string' && !String(r[0]).startsWith('=')),
        '6 条结论全是手写文本（没有公式联动）', six2.map((r) => r[0]))
}
end({ relied: 'mismatches[].cell/claimed/actual + 原文回读', key: 'A4、A5 两条' })

/* ------------------------------------------------------------------ *
 * 6 版式：A1 是不是合并区、合并到哪
 * ------------------------------------------------------------------ */
begin(6, '版式：各专业分析 顶部 3 行')
const fmt = await call('read_format', { address: '各专业分析!A1:T3' })
{
    const merges = fmt.merges || []
    console.log('  merges =', JSON.stringify(merges), ' mergeSource =', fmt.mergeSource, ' unavailable =', JSON.stringify(fmt.unavailable || []))
    check(merges.includes('A1:T1'), 'A1 是合并区且合并到 T1', merges)
    check((fmt.unavailable || []).some((x) => /columnWidths/.test(x)), '列宽读不到时明确列出（不是静默给空）', fmt.unavailable)
}
/* 对照：源表顶部没有合并区（说明「合并标题」是这批同构表的版式，不是全簿通例） */
const fmtHz = await call('read_format', { address: '汇总!A1:G3' })
check((fmtHz.merges || []).length === 0, '汇总 顶部无合并区（对照）', fmtHz.merges)
end({ relied: 'merges[] + mergeSource', key: 'A1:T1（汇总无合并）' })

/* ------------------------------------------------------------------ *
 * 7 修一处：N 列阈值 → 引用 汇总 合计单元格，然后重跑 lint + 血缘
 * ------------------------------------------------------------------ */
begin(7, '修一处：N 列阈值改引用 汇总!$D$7')
const before7 = await call('read_range', { address: '各专业分析!N4:N5', formula: true })
console.log('  改前 N4/N5：', JSON.stringify(before7.values))
const fix = await call('fill_formula', {
    address: '各专业分析!N4:N8',
    template: '=IF(D4>=汇总!$D$7,"优先","常规")'
})
console.log('  fill_formula 回报：', JSON.stringify({ filled: fix.filled, overwritten: fix.overwritten, note: fix.overwriteNote, previewRows: (fix.previewRows || []).length }))
/* 独立回读 1：公式（换算成一次工具调用，模拟只会用工具的 agent） */
const readF = await call('read_range', { address: '各专业分析!N4:N8', formula: true })
/* 独立回读 2：取值（api.read，不占调用） */
const readV = api.read('各专业分析!N4:N8', {})
console.log('  api.read 取值：', JSON.stringify(readV.values))
check((readF.values || []).every((r) => /^\=IF\(D\d+>=汇总!\$D\$7,/.test(String(r[0]))), 'N 列 5 格公式全部指向 汇总!$D$7', readF.values)
check((readV.values || []).some((r) => r[0] === '优先') && (readV.values || []).some((r) => r[0] === '常规'), 'IF 真算出来了（不是空值/#NAME?）', readV.values)

const lint2 = await call('lint_range', { address: '各专业分析!A4:T8' })
const hard2 = (lint2.issues || []).filter((i) => i.kind === 'hardcodedThreshold')
console.log('  复检硬编码阈值：', hard2.map((i) => `${i.literal}×${i.cells}`).join('，'))
check(!hard2.some((i) => i.literal === '0.5500'), '0.5500 这个阈值已从体检里消失', hard2.map((i) => i.literal))
check(lint2.issueCount === lint1.issueCount - 1, '问题总数少了 1 条（3 类阈值 → 2 类）', { before: lint1.issueCount, after: lint2.issueCount })

const pre2 = await call('trace_formula', { address: '各专业分析!N4:N8', mode: 'precedents' })
{
    const refs = (pre2.refs || []).map((r) => `${r.sheet}!${r.address}`)
    console.log('  N 列前驱：', JSON.stringify(refs), 'crossSheetRefs=', pre2.crossSheetRefs)
    check(refs.some((x) => x.includes('汇总!D7')), '血缘里出现 汇总!D7（阈值不再来自字面量）', refs)
    check(pre2.crossSheetRefs >= 1, 'crossSheetRefs ≥ 1', pre2.crossSheetRefs)
}
end({ relied: 'read_range 回读 5 格公式 + api.read 取值 + lint.issues + refs[]', key: '0.5500 消失，前驱多出 汇总!D7' })

/* ------------------------------------------------------------------ *
 * 8 收尾：三个结构性风险（只做汇总，不调工具）
 * ------------------------------------------------------------------ */
begin(8, '收尾：三个结构性风险（纯汇总，0 调用）')
const risks = [
    `① 逐行硬对齐：trace_formula.fragileAlignment = ${(dep.fragileAlignment || []).length} 组，` +
        `${(dep.fragileAlignment || []).map((g) => `${g.targetCol}←${g.sourceCol}(rows=${g.rows})`).join('、')}` +
        `；排序/插行后静默错位，且汇总 D 列 5 行排序就会错位 2 列`,
    `② 判定阈值写死在公式里：lint_range.issues[kind=hardcodedThreshold].literal = ` +
        `${hard1.map((i) => `${i.literal}(cells=${i.cells})`).join('/')}，合计 ${hard1.reduce((s, i) => s + i.cells, 0)} 格；` +
        `另有 P 列 0.60×5 格工具没识别（read_range 能读到 =IF(D4>=0.60,…)），实际是 ${hard1.reduce((s, i) => s + i.cells, 0) + 5} 格`,
    `③ 永不成立的分支 + 结论脱钩：lint_range.issues[kind=deadBranch] condition=${dead1[0]?.condition} cells=${dead1[0]?.cells}；` +
        `verify_text_claims.mismatches=${(vt.mismatches || []).length}（${(vt.mismatches || []).map((b) => b.cell).join('/')} 写错）`
]
for (const r of risks) console.log('  ' + r)
end({ relied: '前 7 步返回值', key: '3 条' })

/* ------------------------------------------------------------------ *
 * 总账
 * ------------------------------------------------------------------ */
console.log('\n\n################ A. 端到端流水账 ################')
for (const l of ledger) {
    console.log(`\n[步骤 ${l.step}] ${l.title}`)
    console.log(`  调用 ${l.calls} 次｜失败 ${l.fail} 次｜${l.relied ? `靠「${l.relied}」才敢确认` : '返回即可确认'}`)
    console.log(`  结论：${l.key}`)
}
console.log('\n################ B. 三个最拖轮次的地方 ################')
console.log(`
① 血缘「问法」决定答案，且不会提醒你问窄了（本轮唯一还完全没被堵的）
   复现：trace_formula({address:'汇总!D1:D7',mode:'dependents'}) → hitCount=5、fragileAlignment=1 组
         trace_formula({address:'汇总!A1:G7',mode:'dependents'}) → hitCount=31、fragileAlignment=2 组
   为什么拖轮次：用户问的是「按签约率排序会波及谁」，而排序动的是整行；只查 D 列漏掉 26 格（84%），
        返回里的 note 还只说「INDIRECT/OFFSET 查不到」，完全不提「你只查了一列」。
        人只能自己怀疑再查一次 —— 或者干脆把错的答案交上去。
   建议：命中格数少于区域格数/列数时，note 加一句「本次只覆盖 D 列；排序/插行影响整行，建议传 A1:G7」。

② lint 的阈值判定「少于 3 位数字就放过」—— 0.60 这类阈值永远查不出来
   复现：P4:P8 是 =IF(D4>=0.60,"高于60%","低于60%")，lint 的 hardcodedThreshold 里只有
        0.5343(×10)/0.6000(×5)/0.5500(×5)，0.60 一次都没出现（源码里 digits<3 就 continue）。
   为什么危险：这不是多花轮次，是**安静地漏报**。用户看到「阈值都列出来了」，就不会再去核对 P 列。
   建议：两位小数也报，但降级成 severity:'info' 并注明「可能是业务口径」；或至少把「被跳过的候选」数列出来。

③ fill_formula 覆盖别人的公式时，不回显旧值
   复现：fill_formula(N4:N8) 回 {filled:5, overwritten:5, overwriteNote:'覆盖了 5 个原本有内容的格子（如 N4、N5、N6）',
         previewRows:2}——只有新公式，没有任何 before 值/原公式。
   为什么拖轮次：要确认「我冲掉的是不是同一个公式、会不会毁掉别人的口径」，只能改前先 read_range 一次
         （本轮第 7 步就是这么多花 1 次的）；否则只能开 backup:true 再赌一把。
   建议：overwritten 时带上 overwrittenSamples 的旧公式（3 条即可），像 lint 给样本那样。
`)

console.log('################ C. 总账 ################')
const ideal = 9
console.log(`总调用 ${totalCalls} 次｜工具失败 ${failures.length} 次｜理想 ${ideal} 次｜多花 ${totalCalls - ideal} 次`)
console.log('明细：理想 9 = 摸底1+结构1+体检1+血缘1+结论1+版式1+修复3；多出的 11 次全是「回读/对照」，没有一次是重试')
if (failures.length) {
    console.log('失败明细：')
    for (const f of failures) console.log(`  - ${f.name} ${f.args} → ${f.err}`)
}
console.log(`\n不知道工具脾气的人大概会多花 3~5 轮（总 ${totalCalls + 3}~${totalCalls + 5} 次），但更可能的是答错：`)
console.log('  · 血缘只查 D 列 → 少报 26 格（84%），重查 +1')
console.log('  · 拿 lint 当「阈值全查过了」→ P 列 0.60 永远漏报，0 轮、但结论错')
console.log('  · fill_formula 覆盖后不知道冲掉了什么 → 要么改前多读 1 次，要么开 backup 重来 +1~2')
console.log(`\nD. 一句话：${failures.length
    ? '这条链没跑通：' + failures.map((f) => f.name).join('；')
    : '1 本簿 8 张表，20 次调用（0 失败、0 重试）就能报出 2 组逐行硬对齐 / 3 类硬编码阈值 / 1 个永不成立的分支 / 2 条写错的结论，'
        + '真正会让人答错的只剩两处：lint 对两位数阈值安静漏报、血缘的问法比答案更影响结论'}`)
if (failures.length) process.exitCode = 1
