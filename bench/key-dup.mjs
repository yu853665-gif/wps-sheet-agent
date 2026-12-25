/**
 * 主键重复：「35 行」不等于「35 个人」
 *
 * 起因是一次真机验收（题库 A1/B1）：
 *   模型报「人数按数据行计算」，35/32/27、合计 94，
 *   然后建议改成 =COUNTA(A3:A37) 让汇总「不再过期」——把写死的错数升级成公式化的错数。
 *   而表里 3 行重复的备注列就写着「重复录入」，它自己在结构摘要里写的是「备注整列为空」。
 *
 * 根因不在模型懒：profile_range 早给了 filled=35、distinct=32，
 * 但没有任何一处把这两个数并排说清，也没人提示「该相减」。
 * 更前面还有一层：计科26 首行是合并大标题，默认 header:true 时表头取错行，
 * 列名全空 —— 按列名做的判断（主键重复）根本不会触发。
 *
 * 夹具照 计科26 的样子做：A1:G1 合并标题、表头在第 2 行、35 行数据含 3 条重复。
 *
 * 运行：node bench/key-dup.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const BOOK = '2026春季学分绩点.xlsx'
const store = new Map()
const wps = makeWpsApp({ workbooks: [{ name: BOOK, sheetNames: ['计科26', '软工26', '汇总'], evaluate: true }] })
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
        console.log(`  ✗ ${name} — ${detail === undefined ? '' : String(detail).slice(0, 300)}`)
    }
}
const call = async (name, args) => {
    try { return await run.__run(name, args) } catch (e) {
        return { __error: String((e && e.message) || e), __code: e && e.code }
    }
}

/* ------------------------------------------------------------------ *
 * 夹具：计科26 —— 合并大标题 + 表头第 2 行 + 35 行（含 3 条重复学号）
 * ------------------------------------------------------------------ */
const rows = [['学号', '姓名', '班级', '宿舍', '学分', '绩点', '备注']]
for (let i = 1; i <= 32; i++) {
    rows.push([`202601${String(i).padStart(2, '0')}`, `学生${i}`, '01班', `208-${(i % 6) + 1}`,
        20, Number((2.6 + (i % 12) * 0.1).toFixed(2)), ''])
}
/* 3 条重复：同一人录两遍，备注写着重复录入 */
for (const k of [3, 17, 24]) {
    const dup = [...rows[k]]
    dup[5] = Number((Number(dup[5]) + 0.05).toFixed(2))
    dup[6] = '重复录入'
    rows.push(dup)
}
api.write('计科26!A3:G37', rows.slice(1))
api.write('计科26!A2:G2', [['学号', '姓名', '班级', '宿舍', '学分', '绩点', '备注']])
api.merge('计科26!A1:G1')
api.write('计科26!A1', [['计算机科学与技术 2026 级 第一学期']])

/* 软工26：没有合并标题，表头就在第 1 行 */
const rows2 = [['学号', '姓名', '班级', '宿舍', '学分', '绩点', '备注']]
for (let i = 1; i <= 29; i++) {
    rows2.push([`202602${String(i).padStart(2, '0')}`, `同学${i}`, '02班', '208-1', 20, 3.2, ''])
}
api.write('软工26!A1:G30', rows2)

/* 汇总：人数写死，比明细多 2 */
api.write('汇总!A1:E5', [
    ['专业', '实到人数', '平均绩点', '奖学金名额', '绩点≥3.5 人数'],
    ['计算机科学与技术', 32, 3.43, '=ROUND(B2*0.18,0)', '=COUNTIF(计科26!F3:F37,">=3.5")'],
    ['软件工程', 29, 3.35, '=ROUND(B3*0.18,0)', '=COUNTIF(软工26!F2:F30,">=3.5")'],
    ['人工智能', 24, 3.52, '=ROUND(B4*0.18,0)', 0],
    ['合计', 87, '=AVERAGE(C2:C4)', '=SUM(D2:D4)', '=SUM(E2:E4)']
])

/* ------------------------------------------------------------------ *
 * 1. 首行合并标题：表头该落在第 2 行，真表头不能当数据
 * ------------------------------------------------------------------ */
console.log('\n[1] 合并大标题 + 表头在第 2 行')
{
    const pr = await call('profile_range', { address: '计科26!A1:G37' })
    ok(!pr.__error, 'profile_range 不报错', pr.__error)
    ok(pr.titleRowSkipped === true, '认出首行是合并大标题', JSON.stringify(pr.headerRow))
    ok(pr.headerRow === 2, 'headerRow 回报 2', pr.headerRow)
    const byName = Object.fromEntries((pr.columns || []).map((c) => [c.name, c]))
    ok(!!byName['学号'], '列名取自第 2 行（能拿到「学号」）', JSON.stringify((pr.columns || []).map((c) => c.name)))
    ok(byName['学号'] && byName['学号'].filled === 35, '学号列 35 个非空（表头没被算进来）',
        byName['学号'] && byName['学号'].filled)
}

/* ------------------------------------------------------------------ *
 * 2. 主键重复：三个数并排给
 * ------------------------------------------------------------------ */
console.log('\n[2] 主键列的行数 / 去重数 / 重复行')
{
    const pr = await call('profile_range', { address: '计科26!A1:G37' })
    const sid = (pr.columns || []).find((c) => c.name === '学号')
    ok(sid && sid.keyRows === 35, 'keyRows=35', sid && sid.keyRows)
    ok(sid && sid.keyDistinct === 32, 'keyDistinct=32', sid && sid.keyDistinct)
    ok(sid && sid.duplicateRows === 3, 'duplicateRows=3', sid && sid.duplicateRows)
    ok(sid && /32/.test(sid.duplicateNote || '') && /35/.test(sid.duplicateNote || ''),
        'note 里同时出现 32 和 35，可以直接抄', sid && sid.duplicateNote)
    ok(sid && /不要用行数/.test(sid.duplicateNote || ''), 'note 明说别用行数', sid && sid.duplicateNote)

    /* 姓名列不是主键：同名不该报重复 */
    const nm = (pr.columns || []).find((c) => c.name === '姓名')
    ok(nm && nm.duplicateRows === undefined, '姓名列不触发主键重复', nm && nm.duplicateRows)

    /* 没重复的主键列也不该报 —— 报了就是噪音，噪音会训练出「忽略提示」 */
    const pr2 = await call('profile_range', { address: '软工26!A1:G30' })
    const sid2 = (pr2.columns || []).find((c) => c.name === '学号')
    ok(sid2 && sid2.filled === 29, '软工26 学号 29 行', sid2 && sid2.filled)
    ok(sid2 && sid2.duplicateRows === undefined, '无重复时不报 duplicateRows', sid2 && sid2.duplicateRows)
}

/* ------------------------------------------------------------------ *
 * 3. inspect_sheet 也要给，且提到顶层
 * ------------------------------------------------------------------ */
console.log('\n[3] inspect_sheet 的结论级提示')
{
    const snap = await call('inspect_sheet', { address: '计科26!A1:G37' })
    ok(!snap.__error, 'inspect_sheet 不报错', snap.__error)
    ok(snap.titleRowSkipped === true, '同样认出合并大标题', snap.titleRowSkipped)
    ok(Array.isArray(snap.keyConflict) && snap.keyConflict.length === 1, 'keyConflict 恰好一条',
        JSON.stringify(snap.keyConflict))
    const kc = (snap.keyConflict || [])[0] || {}
    ok(kc.header === '学号' && kc.duplicateRows === 3, 'keyConflict 指向学号 / 重复 3 行', JSON.stringify(kc))
    ok(/32/.test(snap.keyConflictNote || '') && /35/.test(snap.keyConflictNote || ''),
        'keyConflictNote 把两个数说清', snap.keyConflictNote)
    /* 数据行数不能因为表头下移而少算一行 */
    ok(snap.dataRows === 35, 'dataRows=35（不是 36 也不是 34）', snap.dataRows)
}

/* ------------------------------------------------------------------ *
 * 4. 显式 header 时不抢用户的判断
 * ------------------------------------------------------------------ */
console.log('\n[4] 显式 header 不覆盖')
{
    const pr = await call('profile_range', { address: '计科26!A1:G37', header: 1 })
    ok(pr.headerRow === 1, '显式 header:1 就按第 1 行', pr.headerRow)
    ok(!pr.titleRowSkipped, '不报 titleRowSkipped', pr.titleRowSkipped)
}

/* ------------------------------------------------------------------ *
 * 5. 普通表不能被这套规则误伤
 * ------------------------------------------------------------------ */
console.log('\n[5] 普通表不误伤')
{
    const pr = await call('profile_range', { address: '软工26!A1:G30' })
    ok(!pr.titleRowSkipped, '软工26 不跳行', pr.titleRowSkipped)
    ok(pr.headerRow === 1, 'headerRow=1', pr.headerRow)
    const sid = (pr.columns || []).find((c) => c.name === '学号')
    ok(sid && sid.filled === 29, '29 行全在', sid && sid.filled)
}

console.log('\n' + (failures.length ? `✗ ${failures.length} 项未过：${failures.join(' / ')}` : `全部通过（${pass} 项）`))
process.exit(failures.length ? 1 : 0)
