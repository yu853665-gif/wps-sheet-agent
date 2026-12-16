/**
 * harness-payroll.mjs —— 薪酬场景的多工作簿实测
 *
 * 为什么单开一个 harness：
 *   harness-local 的数据是「一个工作簿 + 三张表」，而薪酬工作的真实形态是
 *   **四本簿互相引用**：工资表（按月分表）、员工花名册、社保参数、个税参数。
 *   跨簿寻址、跨表关联、阶梯查表这些能力，在单簿数据集上根本测不到。
 *
 * 数据是造的，但口径是真的：
 *   · 社保基数有上下限，个人比例 8% / 2%+3 / 0.5% / 12%
 *   · 个税走累计预扣法（累计收入 - 累计减除 - 累计专项 - 累计附加 → 查年度税率表 → 减已缴）
 *   · 故意埋了五类薪酬工作最常见的脏点（见 dataIssues）
 *
 * 用法：
 *   node harness-payroll.mjs "1 月工资表和花名册核对工号差异"
 *   node harness-payroll.mjs --json "…"
 *   node harness-payroll.mjs --expect        # 只打印标准答案，不跑模型
 */

import { makeWpsApp } from './server/fakewps.js'
import { SheetAgent } from './src/core/agent.js'

const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'

const arg = (name, fallback) => {
    const i = process.argv.indexOf(name)
    return i >= 0 && process.argv[i + 1] ? process.argv[i + 1] : fallback
}
const flag = (name) => process.argv.includes(name)
const VALUE_FLAGS = new Set(['--rounds', '--dump'])
const PROMPT = process.argv.slice(2)
    .filter((a, i, arr) => !a.startsWith('--') && !(i > 0 && VALUE_FLAGS.has(arr[i - 1])))
    .join(' ')
    .trim()

/* ------------------------------------------------------------------ *
 * 一、造数据
 * ------------------------------------------------------------------ */

const SURNAME = ['王', '李', '张', '刘', '陈', '杨', '黄', '赵', '吴', '周',
    '徐', '孙', '马', '朱', '胡', '郭', '何', '高', '林', '罗']
const GIVEN = ['伟', '芳', '娜', '秀英', '敏', '静', '丽', '强', '磊', '军',
    '洋', '勇', '艳', '杰', '娟', '涛', '明', '超', '秀兰', '霞']
const DEPTS = ['生产部', '销售部', '技术部', '财务部', '人力资源部']
const POSTS = {
    生产部: ['操作工', '班组长', '工艺员'],
    销售部: ['销售代表', '大客户经理', '区域经理'],
    技术部: ['工程师', '高级工程师', '架构师'],
    财务部: ['会计', '财务主管', '出纳'],
    人力资源部: ['招聘专员', '薪酬专员', 'HRBP']
}

/** 60 名在册员工。 */
const STAFF = Array.from({ length: 60 }, (_, i) => {
    const n = i + 1
    const id = `A${String(n).padStart(3, '0')}`
    const name = SURNAME[i % SURNAME.length] + GIVEN[Math.floor(i / 3) % GIVEN.length] + (i >= 40 ? '' : '')
    const dept = DEPTS[i % DEPTS.length]
    const post = POSTS[dept][i % POSTS[dept].length]
    const base = 6000 + ((i * 733) % 9000)          // 6000~15000
    const extra = i < 3 ? 35000 : 0                  // 前三位是高管，用来跨税率档
    /*
     * 合规员工按「工资 × 98%」核定，但不低于下限 —— 现实中 HR 会把低薪者的基数
     * 拉到下限，否则就是漏缴。把这一步做掉，异常清单里剩下的才是真正埋的雷。
     */
    const rawBase = Math.round((base + extra) * 0.98)
    return {
        id, name, dept, post,
        // 花名册上的部门。工资表和花名册可以不一致（故意埋的脏点），
        // 所以两个名字都留着 —— 只存一个的话，改工资表会顺手改掉花名册，
        // 「部门对不上」这种最典型的脏点就永远造不出来。
        origDept: dept,
        base: base + extra,
        socialBase: Math.max(rawBase, 6821),
        fundBase: Math.max(rawBase, 6821),
        hireDate: `20${18 + (i % 6)}-${String((i % 12) + 1).padStart(2, '0')}-${String((i % 27) + 1).padStart(2, '0')}`,
        idCard: `11010119${80 + (i % 20)}${String((i % 12) + 1).padStart(2, '0')}${String((i % 27) + 1).padStart(2, '0')}${String(1000 + i).slice(1)}`,
        bank: `6222021234${String(5678900 + i).padStart(7, '0')}`,
        bankName: i % 2 ? '中国工商银行' : '中国建设银行',
        // 专项附加扣除（每月合计）：部分人没有
        extraDeduct: i % 5 === 0 ? 0 : (i % 3 === 0 ? 3000 : (i % 7 === 0 ? 1500 : 2000))
    }
})

/*
 * 故意埋的脏点。写成常量而不是散落在生成逻辑里 ——
 * 跑完要能一眼对上「模型应该报出哪几条」。
 */
const INJECT = {
    /** 社保基数低于下限 6821 */
    lowBase: ['A005', 'A012'],
    /** 养老扣款与基数×8% 不符（差 > 1 元） */
    badPension: ['A033', 'A041'],
    /** 公积金基数与社保基数不一致（差 2000） */
    fundMismatch: ['A027'],
    /** 部门与花名册不一致。人选要落在技术部/销售部，否则下面的改名逻辑不生效 */
    deptMismatch: ['A003', 'A002'],
    /** 工资表有、花名册没有（新入职未登记 / 离职仍发薪） */
    onlyInPayroll: ['A061', 'A062', 'A064'],
    /** 花名册在职、工资表没有 */
    onlyInRoster: ['A063'],
    /** 3 月绩效与加班费归零（长期病假 / 离职前最后一个月），用来造环比下降样本 */
    dropInMarch: ['A015', 'A042', 'A055'],
    /** 3 月个税算错（税额与实发同步偏差，和真实发薪的错法一致） */
    taxWrong: ['A008', 'A023', 'A047']
}

// 应用基数异常
for (const id of INJECT.lowBase) {
    const s = STAFF.find((x) => x.id === id)
    if (s) s.socialBase = 6000 + (id === 'A012' ? 500 : 0)   // 6000 / 6500，都低于 6821
}
// 部门不一致：工资表用「研发部」「市场部」，花名册还是老名字
for (const id of INJECT.deptMismatch) {
    const s = STAFF.find((x) => x.id === id)
    if (s) s.dept = s.dept === '技术部' ? '研发部' : (s.dept === '销售部' ? '市场部' : s.dept)
}

/** 社保个人扣款（按基数、按项目）。 */
const RATE = { pension: 0.08, medical: 0.02, unemploy: 0.005, fund: 0.12 }
const BASE_MIN = 6821
const BASE_MAX = 35283

function socialItems(staff) {
    const sb = Math.min(Math.max(staff.socialBase, 0), BASE_MAX)
    let pension = Math.round(sb * RATE.pension * 100) / 100
    const medical = Math.round((sb * RATE.medical + 3) * 100) / 100
    const unemploy = Math.round(sb * RATE.unemploy * 100) / 100
    const fund = Math.round(staff.fundBase * RATE.fund * 100) / 100
    // 养老异常注入：少缴 200 / 多缴 150
    if (INJECT.badPension.includes(staff.id)) {
        const delta = staff.id === 'A033' ? -200 : 150
        pension = Math.round((pension + delta) * 100) / 100
    }
    return { pension, medical, unemploy, fund, total: Math.round((pension + medical + unemploy + fund) * 100) / 100 }
}

/** 个税税率表（年度累计）。 */
const TAX_TABLE = [
    { level: 1, from: 0, to: 36000, rate: 0.03, quick: 0 },
    { level: 2, from: 36000, to: 144000, rate: 0.10, quick: 2520 },
    { level: 3, from: 144000, to: 300000, rate: 0.20, quick: 16920 },
    { level: 4, from: 300000, to: 420000, rate: 0.25, quick: 31920 },
    { level: 5, from: 420000, to: 660000, rate: 0.30, quick: 52920 },
    { level: 6, from: 660000, to: 960000, rate: 0.35, quick: 85920 },
    { level: 7, from: 960000, to: null, rate: 0.45, quick: 181920 }
]

function taxOf(taxable) {
    if (taxable <= 0) return 0
    const row = TAX_TABLE.find((r) => taxable > r.from && (r.to === null || taxable <= r.to))
        || TAX_TABLE[0]
    return Math.max(0, Math.round((taxable * row.rate - row.quick) * 100) / 100)
}

/**
 * 生成 1~3 月工资行，并按累计预扣法算个税。
 *
 * 每月先算「应发」，再按累计口径算本月个税 —— 顺序不能反：
 * 个税依赖当月应发，而实发又依赖个税。
 */
const MONTHS = [1, 2, 3]
const PAYROLL = {}
/** 每人每月：应发、社保各项、个税、实发 */
const LEDGER = new Map()

for (const m of MONTHS) {
    PAYROLL[m] = []
    for (const s of STAFF) {
        // 2 月绩效打折（春节），3 月恢复
        const perfRate = m === 2 ? 0.6 : 1
        const drop = m === 3 && INJECT.dropInMarch.includes(s.id)
        const perf = drop ? 0 : Math.round((((s.base * 0.18) % 3000) + 500) * perfRate)
        const overtime = drop ? 0 : (m === 3 ? (s.base > 12000 ? 0 : 620) : (m === 2 ? 180 : 340))
        const allowance = drop ? 0 : 800 + (s.post.includes('经理') || s.post.includes('架构') ? 700 : 0)
        const gross = s.base + perf + overtime + allowance
        const si = socialItems(s)

        const prev = LEDGER.get(s.id) || { gross: 0, si: 0, tax: 0, months: 0 }
        const cumGross = prev.gross + gross
        const cumDeduct = 5000 * m
        const cumSi = prev.si + si.total
        const cumExtra = s.extraDeduct * m
        const taxable = Math.max(0, cumGross - cumDeduct - cumSi - cumExtra)
        const cumTax = taxOf(taxable)
        const monthTax = Math.max(0, Math.round((cumTax - prev.tax) * 100) / 100)
        const net = Math.round((gross - si.total - monthTax) * 100) / 100

        LEDGER.set(s.id, {
            gross: cumGross, si: cumSi, tax: prev.tax + monthTax, months: m
        })
        PAYROLL[m].push({
            id: s.id, name: s.name, dept: s.dept, post: s.post,
            base: s.base, perf, overtime, allowance, gross,
            pension: si.pension, medical: si.medical, unemploy: si.unemploy, fund: si.fund,
            tax: monthTax, net
        })
    }
}

/** 2 月加两条「花名册里没有」的：新入职 + 已离职仍在发薪。 */
for (const id of ['A061', 'A062', 'A064']) {
    const m = 2
    const base = id === 'A064' ? 7200 : 8000
    PAYROLL[m].push({
        id, name: id === 'A064' ? '已离职甲' : `新员工${id.slice(-1)}`, dept: '生产部', post: '操作工',
        base, perf: 0, overtime: 120, allowance: 800, gross: base + 920,
        pension: 640, medical: 163, unemploy: 40, fund: 960,
        tax: 0, net: base + 920 - 640 - 163 - 40 - 960
    })
}

/* 3 月个税埋错：税额与实发一起偏 50 元 —— 真实发薪里「税算错了钱也照发」就是这个样子 */
for (const id of INJECT.taxWrong) {
    const row = PAYROLL[3].find((r) => r.id === id)
    if (!row) continue
    row.tax = Math.round((row.tax + 50) * 100) / 100
    row.net = Math.round((row.net - 50) * 100) / 100
}

/* ------------------------------------------------------------------ *
 * 二、写进四本工作簿
 * ------------------------------------------------------------------ */

const wps = makeWpsApp({
    workbooks: [
        { name: '2026年工资表.xlsx', sheetNames: MONTHS.map((m) => `${m}月`), evaluate: true },
        { name: '员工花名册.xlsx', sheetNames: ['在职', '离职'], evaluate: true },
        { name: '社保参数.xlsx', sheetNames: ['缴费参数'], evaluate: true },
        { name: '个税参数.xlsx', sheetNames: ['税率表', '专项附加扣除'], evaluate: true }
    ]
})
globalThis.window = wps.window

const app = wps.window.Application
const book = (n) => app.Workbooks.Item(n)

// —— 工资表：A:O 共 15 列 ——
const PAY_HEAD = ['工号', '姓名', '部门', '岗位', '基本工资', '绩效奖金', '加班费', '补贴',
    '应发合计', '养老(个人)', '医疗(个人)', '失业(个人)', '公积金(个人)', '个税', '实发工资']
for (const m of MONTHS) {
    const rows = [PAY_HEAD, ...PAYROLL[m].map((r) => [
        r.id, r.name, r.dept, r.post, r.base, r.perf, r.overtime, r.allowance, r.gross,
        r.pension, r.medical, r.unemploy, r.fund, r.tax, r.net
    ])]
    book('2026年工资表.xlsx').Sheets.Item(`${m}月`).Range(`A1:O${rows.length}`).Value2 = rows
}

// —— 花名册 ——
const ROSTER_HEAD = ['工号', '姓名', '身份证号', '部门', '岗位', '入职日期',
    '社保基数', '公积金基数', '银行卡号', '开户行']
const activeRows = STAFF.map((s) => [
    s.id, s.name, s.idCard, s.origDept, s.post, s.hireDate,
    s.socialBase, s.fundBase, s.bank, s.bankName
])
// 在职多一个 A063（工资表漏了他）
activeRows.push(['A063', '花名册多', '110101199003071234', '财务部', '会计', '2026-02-01',
    7200, 7200, '62220212345678999', '中国银行'])
book('员工花名册.xlsx').Sheets.Item('在职').Range(`A1:J${activeRows.length + 1}`).Value2 = [ROSTER_HEAD, ...activeRows]

const leftRows = [
    ['A064', '已离职甲', '110101198805121111', '生产部', '操作工', '2019-03-01', '2026-02-15',
        7200, 7200, '62220212345678888', '中国银行'],
    ['A065', '已离职乙', '110101199107222222', '销售部', '销售代表', '2020-07-01', '2025-11-30',
        6800, 6800, '62220212345677777', '中国工商银行']
]
book('员工花名册.xlsx').Sheets.Item('离职').Range('A1:K3').Value2 = [
    ['工号', '姓名', '身份证号', '部门', '岗位', '入职日期', '离职日期',
        '社保基数', '公积金基数', '银行卡号', '开户行'],
    ...leftRows
]

// —— 社保参数 ——
book('社保参数.xlsx').Sheets.Item('缴费参数').Range('A1:E5').Value2 = [
    ['项目', '基数下限', '基数上限', '单位比例', '个人比例'],
    ['养老', BASE_MIN, BASE_MAX, 0.16, 0.08],
    ['医疗', BASE_MIN, BASE_MAX, 0.098, 0.02],
    ['失业', BASE_MIN, BASE_MAX, 0.005, 0.005],
    ['公积金', 2420, BASE_MAX, 0.12, 0.12]
]

// —— 个税参数 ——
book('个税参数.xlsx').Sheets.Item('税率表').Range('A1:E8').Value2 = [
    ['级数', '累计应纳税所得额下限', '累计应纳税所得额上限', '税率', '速算扣除数'],
    ...TAX_TABLE.map((r) => [r.level, r.from, r.to === null ? '以上' : r.to, r.rate, r.quick])
]
book('个税参数.xlsx').Sheets.Item('专项附加扣除').Range(`A1:D${STAFF.length + 1}`).Value2 = [
    ['工号', '子女教育', '住房贷款', '赡养老人'],
    ...STAFF.map((s) => {
        // 把每人每月的合计拆成三列展示，合计与 s.extraDeduct 一致
        const total = s.extraDeduct
        if (total === 0) return [s.id, 0, 0, 0]
        if (total === 1500) return [s.id, 0, 1000, 500]
        if (total === 2000) return [s.id, 2000, 0, 0]
        return [s.id, 1000, 1000, 1000]   // 3000
    })
]

/* ------------------------------------------------------------------ *
 * 三、标准答案（用来核对模型结论，而不是靠肉眼）
 * ------------------------------------------------------------------ */

function expectations() {
    const jan = new Map(PAYROLL[1].map((r) => [r.id, r]))
    const feb = new Map(PAYROLL[2].map((r) => [r.id, r]))
    const mar = new Map(PAYROLL[3].map((r) => [r.id, r]))

    // 3 月实发环比降幅 > 20%
    const drops = []
    for (const [id, r3] of mar) {
        const r2 = feb.get(id)
        if (!r2) continue
        const pct = (r3.net - r2.net) / r2.net
        if (pct < -0.2) drops.push({ id, name: r3.name, feb: r2.net, mar: r3.net, pct: +(pct * 100).toFixed(1) })
    }
    drops.sort((a, b) => a.pct - b.pct)

    // 社保异常：基数低于下限 / 养老扣款与基数×8% 差 > 1
    const socialBad = []
    for (const s of STAFF) {
        const r = mar.get(s.id)
        const want = Math.round(Math.min(s.socialBase, BASE_MAX) * 0.08 * 100) / 100
        if (s.socialBase < BASE_MIN) {
            socialBad.push({ id: s.id, kind: '基数低于下限', base: s.socialBase, detail: `下限 ${BASE_MIN}` })
        } else if (r && Math.abs(r.pension - want) > 1) {
            socialBad.push({ id: s.id, kind: '养老扣款不符', got: r.pension, want })
        }
    }

    // 3 月个税核对：按累计预扣重算（1、2 月税额当作已缴，是对的）
    const taxBad = []
    for (const [id, r3] of mar) {
        const s = STAFF.find((x) => x.id === id)
        const r1 = jan.get(id)
        const r2 = feb.get(id)
        if (!s || !r1 || !r2) continue
        const cumGross = r1.gross + r2.gross + r3.gross
        const cumSi = [r1, r2, r3].reduce((a, r) => a + r.pension + r.medical + r.unemploy + r.fund, 0)
        const taxable = Math.max(0, cumGross - 15000 - cumSi - s.extraDeduct * 3)
        const correct = Math.max(0, Math.round((taxOf(taxable) - r1.tax - r2.tax) * 100) / 100)
        if (Math.abs(r3.tax - correct) > 0.01) {
            taxBad.push({ id, name: r3.name, got: r3.tax, want: correct, diff: +(r3.tax - correct).toFixed(2) })
        }
    }

    // 跨簿工号差异
    const payIds = new Set([...jan.keys(), ...feb.keys(), ...mar.keys()])
    const rosterIds = new Set(activeRows.map((r) => r[0]))
    const onlyPay = [...payIds].filter((x) => !rosterIds.has(x)).sort()
    const onlyRoster = [...rosterIds].filter((x) => !payIds.has(x)).sort()

    // 部门对不上（工资表 vs 花名册）
    const deptDiff = STAFF
        .filter((s) => s.dept !== s.origDept)
        .map((s) => ({ id: s.id, name: s.name, 工资表: s.dept, 花名册: s.origDept }))

    // 3 月个税跨档情况
    const bands = new Map()
    for (const r of mar.values()) {
        const s = STAFF.find((x) => x.id === r.id)
        if (!s) continue
        const cum = r.gross + (feb.get(r.id)?.gross || 0) + (jan.get(r.id)?.gross || 0)
        const si = (jan.get(r.id)?.pension || 0) + (jan.get(r.id)?.medical || 0) + (jan.get(r.id)?.unemploy || 0) + (jan.get(r.id)?.fund || 0)
            + (feb.get(r.id)?.pension || 0) + (feb.get(r.id)?.medical || 0) + (feb.get(r.id)?.unemploy || 0) + (feb.get(r.id)?.fund || 0)
            + r.pension + r.medical + r.unemploy + r.fund
        const taxable = Math.max(0, cum - 15000 - si - s.extraDeduct * 3)
        const row = TAX_TABLE.find((t) => taxable > t.from && (t.to === null || taxable <= t.to)) || TAX_TABLE[0]
        bands.set(row.level, (bands.get(row.level) || 0) + 1)
    }

    // 部门季度汇总（三个月合计）
    const deptMap = new Map()
    for (const m of MONTHS) {
        for (const r of PAYROLL[m]) {
            const d = deptMap.get(r.dept) || { 部门: r.dept, 人次: 0, 应发: 0, 实发: 0 }
            d.人次++
            d.应发 += r.gross
            d.实发 += r.net
            deptMap.set(r.dept, d)
        }
    }
    const deptRows = [...deptMap.values()]
        .map((d) => ({ ...d, 应发: Math.round(d.应发 * 100) / 100, 实发: Math.round(d.实发 * 100) / 100 }))
        .sort((a, b) => b.人次 - a.人次 || b.应发 - a.应发)

    return {
        部门季度汇总: deptRows,
        季度应发合计: Math.round(deptRows.reduce((a, d) => a + d.应发, 0) * 100) / 100,
        三月人数: mar.size,
        个税档位分布: Object.fromEntries([...bands.entries()].sort()),
        降幅超20: drops.slice(0, 8),
        降幅超20人数: drops.length,
        个税算错: taxBad,
        社保异常: socialBad,
        工资表有花名册无: onlyPay,
        花名册有工资表无: onlyRoster,
        部门对不上: deptDiff,
        三月个税合计: [...mar.values()].reduce((a, r) => a + r.tax, 0),
        三月实发合计: [...mar.values()].reduce((a, r) => a + r.net, 0)
    }
}

if (flag('--expect')) {
    console.log(JSON.stringify(expectations(), null, 2))
    process.exit(0)
}

if (!PROMPT) {
    console.error('用法：node harness-payroll.mjs "任务描述"')
    process.exit(2)
}

/* ------------------------------------------------------------------ *
 * 四、跑模型
 * ------------------------------------------------------------------ */

const cfgRes = await fetch(`${BASE}/config`).then((r) => r.json())
const llm = cfgRes.result.llm
if (!llm || !llm.apiKey) {
    console.error('拿不到模型配置（服务端 /config 无 apiKey）')
    process.exit(2)
}

const calls = []
const failures = []
const notices = []
let thinkChars = 0
let curTool = null
const t0 = Date.now()

const onEvent = (ev) => {
    if (ev.type === 'thinking') { thinkChars += String(ev.delta || '').length; return }
    if (ev.type === 'notice') { notices.push(String(ev.text || '').slice(0, 160)); return }
    if (ev.type === 'tool_start') {
        curTool = { name: ev.name, args: ev.args || {}, at: Date.now(), round: ev.round }
        return
    }
    if (ev.type === 'tool_end' && curTool) {
        const r = ev.result || {}
        const rec = {
            round: curTool.round, name: curTool.name, args: curTool.args,
            ms: Date.now() - curTool.at, ok: !r.error,
            error: r.error ? String(r.error).slice(0, 300) : '', result: r
        }
        calls.push(rec)
        if (!rec.ok) failures.push(rec)
        curTool = null
        if (!flag('--json')) {
            const mark = rec.ok ? '✓' : '✗'
            console.log(`  ${mark} ${rec.name} ${brief(rec.name, rec.args)}  ${rec.ms}ms` +
                (rec.ok ? '' : `\n      ${rec.error.split('\n')[0]}`))
        }
    }
}

function brief(name, args) {
    const a = args || {}
    const bits = []
    if (a.addresses) bits.push(`${a.addresses.length} 表`)
    if (a.address) bits.push(String(a.address))
    if (a.groupBy) bits.push(`分组:${a.groupBy}`)
    if (Array.isArray(a.aggs)) bits.push(`[${a.aggs.map((g) => `${g.fn || '?'}(${g.column || '?'})`).join(',')}]`)
    if (Array.isArray(a.value)) bits.push(`${a.value.length} 行`)
    if (a.formula) bits.push(String(a.formula).slice(0, 44))
    if (Array.isArray(a.operations)) bits.push(`${a.operations.length} 步`)
    if (a.action) bits.push(a.action)
    return bits.join(' ')
}

const agent = new SheetAgent({
    sheetApi: (await import('./src/core/sheet.js')).default,
    config: {
        baseUrl: llm.baseUrl, apiKey: llm.apiKey, model: llm.model,
        maxTokens: Number(llm.maxTokens) || 16384, planFirst: false
    },
    /*
     * 轮次上限跟面板走，不在这里硬编码。
     *
     * 曾经写死 18：于是个税核对那种「20 列 × 60 行」的任务必然撞上限，
     * 我却读成「模型不会按列填公式」。真实面板读的是 user config（这台机器上是 50），
     * 测试条件不一致，结论就是假的。
     */
    maxRounds: Number(arg('--rounds', cfgRes.result.maxRounds || 24)),
    onEvent
})

if (!flag('--json')) {
    console.log(`\n任务：${PROMPT}`)
    console.log(`数据：工资表 3 个月共 ${MONTHS.reduce((a, m) => a + PAYROLL[m].length, 0)} 行、` +
        `花名册 ${activeRows.length} 在职 + ${leftRows.length} 离职、社保参数 4 项、个税税率 7 级\n`)
}

let out = null
let fatal = ''
try {
    out = await agent.send(PROMPT)
} catch (e) {
    fatal = String(e?.message || e)
}

const dur = Date.now() - t0

/*
 * --dump 表名：跑完把那张表读回来打印。
 *
 * 「模型说它写了什么」和「表里实际是什么」必须分开看 ——
 * 实测里出现过：金额列对、工号列错位，口头汇报完全看不出来。
 */
if (!flag('--json') && arg('--dump')) {
    try {
        const api = (await import('./src/core/sheet.js')).default
        const t = arg('--dump')
        const rows = api.read(`${t}!A1:H30`).values || []
        console.log(`\n── 表「${t}」实际内容 ──`)
        for (const r of rows) {
            if (!r || !r.some((v) => v !== null && v !== '')) continue
            console.log('  ' + r.map((v) => (v === null ? '' : String(v))).join(' | '))
        }
    } catch (e) {
        console.log(`\n  （读表失败：${String(e?.message || e).slice(0, 120)}）`)
    }
}
const summary = {
    prompt: PROMPT,
    model: llm.model,
    durationMs: dur,
    toolCalls: calls.length,
    failures: failures.length,
    thinkChars,
    notices,
    reply: out ? String(out.reply || '') : '',
    fatal,
    usage: out ? out.usage : null,
    calls: calls.map((c) => ({
        round: c.round, name: c.name, ms: c.ms, ok: c.ok, error: c.error,
        args: brief(c.name, c.args),
        resultKeys: Object.keys(c.result || {}).slice(0, 14),
        resultBrief: JSON.stringify(c.result || {}).slice(0, 500)
    }))
}

if (flag('--json')) {
    console.log(JSON.stringify(summary, null, 2))
} else {
    console.log(`\n── 结果 ──`)
    if (fatal) console.log(`  ✗ 异常退出：${fatal.split('\n')[0]}`)
    console.log(`  工具调用 ${calls.length} 次（失败 ${failures.length}），${(dur / 1000).toFixed(1)}s，思考 ${thinkChars} 字`)
    if (out && out.usage) console.log(`  上下文 ${out.usage.total}/${out.usage.limit}`)
    if (notices.length) console.log(`  提示：${notices.join('；')}`)
    console.log(`\n  回答：\n${String(summary.reply || '').split('\n').map((l) => '  ' + l).join('\n')}`)
    if (failures.length) {
        console.log(`\n── 失败明细 ──`)
        for (const f of failures) console.log(`  第${f.round}轮 ${f.name}：${f.error.split('\n')[0]}`)
    }
}
