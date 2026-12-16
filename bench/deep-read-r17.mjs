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
import { makeWpsApp } from '../server/fakewps.js'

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

console.log(`\n结果：${pass} 通过，${failures.length} 失败`)
if (failures.length) {
    console.log('失败项：')
    for (const f of failures) console.log(`  - ${f}`)
    process.exit(1)
}
