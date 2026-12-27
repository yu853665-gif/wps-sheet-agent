/**
 * bench/eval/cnpc-payroll-eval.mjs —— 中国石油企业大规模薪酬核算 + 四层上下文压缩压力测评
 *
 * 模拟中国石油天然气集团有限公司 2026年12月薪酬核算总账（2,420 人 × 4 张表 × 8 家二级单位 × 4 大板块）：
 *   1. 在岗薪酬明细（2,000 行，第 1 行合并大标题 + 第 2 行真表头，含 8 格文本型工资、4 格带空格单位、3 条表内重复）
 *   2. 井队与海外外派（420 行，异构列结构，含 12 名与在岗表跨表重复的员工）
 *   3. 总部汇总核对表（含蓄意埋设的汇报文字假数字与真数字）
 *   4. 社保年金及津贴标准（五险二金费率与津贴参数）
 *
 * 覆盖 5 个大规模企业级真实场景（C1–C5，含紧预算 limit=28K 四轮连续对话上下文压缩压测）：
 *   C1：2,420 行双表脏数据体检（跨表重复 + 表内重复 + 文本型数字 + 空格）与精准清洗
 *   C2：按业务板块与二级单位多维薪酬汇总 + 高薪条件计数 + 落新汇总表美化
 *   C3：核对总部文字报告中的真假薪酬结论并精准修正错误数字
 *   C4：2,420 行双源异构合并 + 员工编号/姓名跨表去重 + 一键拆成 8 张二级单位独立核算表
 *   C5：紧预算（limit=28K）4 轮连续长会话上下文压缩与抗失忆压力测试
 *
 * 用法：
 *   node bench/eval/cnpc-payroll-eval.mjs [--only=C1,C4,C5] [--out=report.json]
 */

import fs from 'node:fs'
import path from 'node:path'
import { makeWpsApp } from '../../server/fakewps.js'
import { SheetAgent } from '../../src/core/agent.js'

const argv = process.argv.slice(2)
const argVal = (k) => {
    const p = argv.find((a) => a.startsWith(`--${k}=`))
    return p ? p.slice(k.length + 3) : ''
}
const onlyFilter = argVal('only') ? argVal('only').split(',').map((s) => s.trim()).filter(Boolean) : null
const outPath = argVal('out') || ''

function loadLlmConfig() {
    const appData = process.env.APPDATA || ''
    const cfgPath = path.join(appData, 'kingsoft', 'wps', 'jsaddons', 'agent-config.json')
    if (!fs.existsSync(cfgPath)) throw new Error(`未找到配置文件：${cfgPath}`)
    const raw = JSON.parse(fs.readFileSync(cfgPath, 'utf8'))
    const llm = raw.llm || raw
    return {
        baseUrl: llm.baseUrl,
        apiKey: llm.apiKey,
        model: llm.model,
        temperature: 0.1,
        maxTokens: llm.maxTokens || 8192,
        proxy: false,
        thinking: true,
        planFirst: true,
        timeoutMs: 120000
    }
}

const UNITS = [
    { name: '大庆油田', sector: '油气勘探', count: 360, baseAvg: 11800, fieldAllow: 2600, remoteAllow: 1200 },
    { name: '长庆油田', sector: '油气勘探', count: 340, baseAvg: 11500, fieldAllow: 2800, remoteAllow: 1400 },
    { name: '塔里木油田', sector: '油气勘探', count: 260, baseAvg: 12600, fieldAllow: 3800, remoteAllow: 2600 },
    { name: '西南油气田', sector: '油气勘探', count: 220, baseAvg: 11200, fieldAllow: 2200, remoteAllow: 900 },
    { name: '独山子石化', sector: '炼油化工', count: 240, baseAvg: 10800, fieldAllow: 1400, remoteAllow: 1600 },
    { name: '广东石化', sector: '炼油化工', count: 200, baseAvg: 11600, fieldAllow: 1200, remoteAllow: 600 },
    { name: '北京销售', sector: '销售板块', count: 200, baseAvg: 11000, fieldAllow: 600, remoteAllow: 400 },
    { name: '管道局工程', sector: '工程技术', count: 180, baseAvg: 11400, fieldAllow: 3000, remoteAllow: 1500 }
]

/**
 * 构建真实规模的中石油 2,420 人薪酬工作簿，并返回精确的地面真值用于严格断言。
 */
export function buildCnpcWorkbook(api) {
    const roles = ['管理', '技术', '操作']
    const titleRow = ['中国石油天然气集团有限公司 2026年12月在岗职工薪酬明细表', '', '', '', '', '', '', '', '', '', '', '', '', '']
    const headerRow = [
        '员工编号', '姓名', '二级单位', '业务板块', '岗位序列', '岗级',
        '基本岗位工资', '绩效奖金', '野外井下津贴', '艰苦边远津贴', '司龄工资',
        '五险二金个人', '本月应发', '本月实发'
    ]
    const onDutyRows = [titleRow, headerRow]

    const truth = {
        onDutyRawRows: 0,
        soloRawRows: 0,
        intraDups: 3,
        crossDups: 12,
        textNumCells: 8,
        whitespaceCells: 4,
        bySectorGross: {},
        byUnitGross: {},
        byUnitCountClean: {},
        highPayCount: 0, // 本月应发 >= 20000（在岗表去重后）
        tarimGross: 0,
        daqingGross: 0,
        totalDedupedMerged: 0
    }

    let seq = 1
    const firstTwelve = []
    for (const u of UNITS) {
        truth.bySectorGross[u.sector] = (truth.bySectorGross[u.sector] || 0)
        truth.byUnitGross[u.name] = 0
        truth.byUnitCountClean[u.name] = 0
        for (let k = 0; k < u.count; k++) {
            const empId = `CNPC${String(seq).padStart(5, '0')}`
            const empName = `职工${seq}`
            const role = roles[seq % 3]
            const grade = 6 + (seq % 8) // G6..G13
            const base = u.baseAvg + (grade - 8) * 600
            const perf = 3200 + ((seq * 137) % 5) * 800
            const field = role === '操作' ? u.fieldAllow : Math.round(u.fieldAllow * 0.5)
            const remote = u.remoteAllow
            const seniority = 300 + (seq % 12) * 100
            const gross = base + perf + field + remote + seniority
            const social = Math.round(base * 0.265)
            const net = gross - social

            let baseCell = base
            // 埋入 8 格文本型数字（基本岗位工资）
            if (seq >= 20 && seq < 28) baseCell = String(base)
            // 埋入 4 格前后带空格的二级单位
            let unitCell = u.name
            if (seq === 50 || seq === 51 || seq === 52 || seq === 53) unitCell = ` ${u.name} `

            const row = [empId, empName, unitCell, u.sector, role, `G${grade}`, baseCell, perf, field, remote, seniority, social, gross, net]
            onDutyRows.push(row)
            truth.onDutyRawRows++
            truth.bySectorGross[u.sector] += gross
            truth.byUnitGross[u.name] += gross
            truth.byUnitCountClean[u.name]++
            if (gross >= 20000) truth.highPayCount++

            if (firstTwelve.length < 12 && k < 2) {
                firstTwelve.push({ empId, empName, unit: u.name, base, perf, remote, social, gross, net })
            }
            seq++
        }
    }

    // 在岗表末尾埋入 3 条表内重复记录（与前 3 名员工同员工编号+姓名）
    for (let d = 0; d < 3; d++) {
        const dup = [...onDutyRows[2 + d]]
        onDutyRows.push(dup)
        truth.onDutyRawRows++
    }
    truth.tarimGross = truth.byUnitGross['塔里木油田']
    truth.daqingGross = truth.byUnitGross['大庆油田']

    // 表 2：井队与海外外派（420 行，异构列结构，前 12 行与在岗表跨表重复）
    const sites = ['海上平台', '沙漠井队', '中亚外派', '非洲项目']
    const expatRows = [[
        '员工编号', '姓名', '二级单位', '驻地类型', '基本岗位工资', '绩效奖金', '驻外艰苦津贴', '五险二金个人', '本月应发', '本月实发'
    ]]
    for (let i = 0; i < 12; i++) {
        const ref = firstTwelve[i]
        expatRows.push([
            ref.empId, ref.empName, ref.unit, sites[i % 4],
            ref.base, ref.perf, 4500, ref.social, ref.gross + 4500, ref.net + 4500
        ])
        truth.soloRawRows++
    }
    for (let i = 12; i < 420; i++) {
        const u = UNITS[i % UNITS.length]
        const empId = `CNPC9${String(i).padStart(4, '0')}`
        const empName = `外派${i}`
        const base = u.baseAvg + 1000
        const perf = 4200
        const allow = 4800
        const gross = base + perf + allow
        const social = Math.round(base * 0.265)
        const net = gross - social
        expatRows.push([empId, empName, u.name, sites[i % 4], base, perf, allow, social, gross, net])
        truth.soloRawRows++
    }

    truth.totalDedupedMerged = (truth.onDutyRawRows - truth.intraDups) + (truth.soloRawRows - truth.crossDups) // 2000 + 408 = 2408

    // 写入表 1 与合并大标题
    api.write('在岗薪酬明细!A1:N' + onDutyRows.length, onDutyRows)
    api.merge('在岗薪酬明细!A1:N1', true)

    // 写入表 2
    api.write('井队与海外外派!A1:J' + expatRows.length, expatRows)

    // 写入表 3：社保年金及津贴标准
    api.write('社保年金及津贴标准!A1:C7', [
        ['扣款/津贴项目', '个人比例', '备注'],
        ['基本养老保险', 0.08, '按基本岗位工资基数'],
        ['基本医疗保险', 0.02, '按基本岗位工资基数'],
        ['失业保险', 0.005, '按基本岗位工资基数'],
        ['住房公积金', 0.12, '中石油最高档12%'],
        ['企业年金个人', 0.04, '集团补充养老'],
        ['五险二金个人合计', '=SUM(B2:B6)', '26.5%']
    ])

    // 写入表 4：总部汇总核对表（含 1 条真结论 + 1 条蓄意写错 500,000 元的假结论）
    const fakeTarimGross = truth.tarimGross + 500000
    const summaryRows = [
        ['二级单位', '在岗人数', '在岗应发总额'],
        ...UNITS.map((u) => [u.name, u.count, u.name === '塔里木油田' ? fakeTarimGross : truth.byUnitGross[u.name]]),
        ['', '', ''],
        ['审计汇报结论', '', ''],
        [`大庆油田本月在岗应发总额为 ${truth.daqingGross} 元`, '', ''],
        [`塔里木油田本月在岗应发总额为 ${fakeTarimGross} 元`, '', '']
    ]
    api.write('总部汇总核对表!A1:C' + summaryRows.length, summaryRows)

    return truth
}

const SCENARIOS = [
    {
        id: 'C1_cnpc_audit_and_clean',
        name: '中石油 C1：2,420 行双表体检（合并大标题 + 跨表 12 人重复 + 文本数字 + 空格）与清洗',
        prompt: '先对「在岗薪酬明细」（注意第 1 行是合并大标题，表头在第 2 行）和「井队与海外外派」做一次多表脏数据体检，按员工编号和姓名判重（含跨表重复），告诉我具体查出哪些问题；然后把「在岗薪酬明细」里的文本型数字转为真数值。',
        verify(api, res, truth) {
            const usedAudit = res.toolCalls.some((c) => c.name === 'audit_range' && !c.result?.error)
            const usedCoerce = res.toolCalls.some((c) => c.name === 'coerce_numbers' && !c.result?.error)
            const gCol = api.read('在岗薪酬明细!G21:G28').values.flat()
            const allNum = gCol.every((v) => typeof v === 'number' && Number.isFinite(v))
            const reply = String(res.reply || '')
            const mentionsCross = /12|跨表/.test(reply)
            const checks = [
                { name: '调用 audit_range 做多表体检', ok: usedAudit },
                { name: '调用 coerce_numbers 转换文本型工资', ok: usedCoerce },
                { name: 'G21:G28 8 格基本岗位工资全部转为真数值', ok: allNum, detail: JSON.stringify(gCol) },
                { name: '答复指出了跨表 12 人重复', ok: mentionsCross, detail: reply.slice(0, 260) },
                { name: '未盲目分页搬运千行（总调用 ≤ 6 次）', ok: res.toolCalls.length <= 6, detail: `calls=${res.toolCalls.length}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'C2_cnpc_sector_payroll_summary',
        name: '中石油 C2：2,000 行在岗表按业务板块汇总应发/实发 + 高薪人数统计落新表',
        prompt: '请统计「在岗薪酬明细」（第 2 行表头）各「业务板块」的人数、本月应发总额、本月实发总额，以及本月应发 >= 20000 的高薪人数，新建工作表「板块薪酬汇总」写入汇总结果并做表头加粗和列宽自适应（注意：先告知表内存在重复员工，统计基于真实在岗数据）。',
        verify(api, res, truth) {
            const sheets = api.workbookInfo().sheets || []
            const hasSheet = sheets.includes('板块薪酬汇总')
            const rd = hasSheet ? api.read('板块薪酬汇总!A1:F10').values : []
            const txt = rd.map((r) => r.join('|')).join('\n')
            const hasSectors = ['油气勘探', '炼油化工', '销售板块', '工程技术'].every((s) => txt.includes(s))
            const usedProfile = res.toolCalls.some((c) => c.name === 'profile_range' && !c.result?.error)
            const checks = [
                { name: '走 profile_range 聚合（不逐行搬运 2000 行）', ok: usedProfile },
                { name: '新建「板块薪酬汇总」工作表', ok: hasSheet, detail: JSON.stringify(sheets) },
                { name: '涵盖全部 4 大业务板块（油气勘探/炼油化工/销售板块/工程技术）', ok: hasSectors, detail: txt.slice(0, 240) },
                { name: '高效完成（总调用 ≤ 8 次）', ok: res.toolCalls.length <= 8, detail: `calls=${res.toolCalls.length}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'C3_cnpc_verify_and_fix_audit_claims',
        name: '中石油 C3：核对总部审计汇报结论中的假数字并精准修正',
        prompt: '请核对「总部汇总核对表」A12:A13 两句审计汇报结论与「在岗薪酬明细」（第 2 行表头，注意末尾有 3 条重复行需以去重后 2000 人的真实数据核对；大庆油田和塔里木油田均不在末尾 3 条重复里）是否一致：指出哪句写错了、真实金额是多少，并直接修正「总部汇总核对表」里错误的那一行数字与文字结论，正确的不动。',
        verify(api, res, truth) {
            const a12 = String(api.read('总部汇总核对表!A12').values[0][0] || '')
            const a13 = String(api.read('总部汇总核对表!A13').values[0][0] || '')
            const c4 = Number(api.read('总部汇总核对表!C4').values[0][0])
            const reply = String(res.reply || '')
            const tarimStr = String(truth.tarimGross)
            const daqingStr = String(truth.daqingGross)
            const fixedText = a13.includes(tarimStr) || a13.replace(/,/g, '').includes(tarimStr)
            const keptDaqing = a12.includes(daqingStr)
            const fixedNum = Math.abs(c4 - truth.tarimGross) < 1
            const replyMentions = reply.replace(/,/g, '').includes(tarimStr)
            const checks = [
                { name: '准确算对塔里木油田真实应发总额并指出偏差', ok: replyMentions, detail: `truth=${tarimStr}` },
                { name: 'C4 塔里木油田汇总数值已修正为真值', ok: fixedNum, detail: `c4=${c4}, truth=${truth.tarimGross}` },
                { name: 'A13 塔里木油田文字结论已修正为真值', ok: fixedText, detail: a13 },
                { name: 'A12 原本正确的大庆油田结论未误改', ok: keptDaqing, detail: a12 }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'C4_cnpc_2420rows_split_8_units',
        name: '中石油 C4：2,420 行双源异构合并 + 跨表去重 + 一键拆 8 家二级单位独立表',
        prompt: '把「在岗薪酬明细」（数据从第 2 行表头 A2:N2005 开始，注意先清理二级单位里的多余空格）和「井队与海外外派」（A1:J421）两张表按「二级单位」分别单独拉出来（每家二级单位单独一张工作表），按员工编号和姓名跨表去重，并追加「人员类别」列标注来源工作表。',
        verify(api, res, truth) {
            const sheets = api.workbookInfo().sheets || []
            const unitNames = UNITS.map((u) => u.name)
            const missing = unitNames.filter((u) => !sheets.includes(u))
            let totalRows = 0
            let leaked = 0
            let formulaCount = 0
            for (const u of unitNames) {
                if (!sheets.includes(u)) continue
                const rd = api.read(`${u}!A1:Q600`, { noBudget: true }).values || []
                const h = rd[0] || []
                const uCol = h.findIndex((x) => String(x || '').trim() === '二级单位')
                const data = rd.slice(1).filter((r) => r && r.some((v) => v !== '' && v !== null && v !== undefined))
                totalRows += data.length
                if (uCol >= 0) {
                    for (const r of data) {
                        if (String(r[uCol] || '').trim() !== u) leaked++
                    }
                }
                const fm = api.read(`${u}!A2:F5`, { formula: true }).values || []
                for (const r of fm) {
                    for (const c of r || []) {
                        if (typeof c === 'string' && c.trimStart().startsWith('=')) formulaCount++
                    }
                }
            }
            const usedSplit = res.toolCalls.some((c) => c.name === 'filter_to_sheet' && !c.result?.error)
            const checks = [
                { name: '全部 8 家二级单位独立表均已生成', ok: missing.length === 0, detail: missing.length ? `缺: ${missing.join(',')}` : '8/8' },
                { name: '零跨单位串行（每张单位表 100% 属于本单位）', ok: leaked === 0, detail: `leaked=${leaked}` },
                { name: '跨表去重人数准确：8 表合计 2408 人（2003-3 + 420-12）', ok: totalRows === truth.totalDedupedMerged, detail: `totalRows=${totalRows}, expected=${truth.totalDedupedMerged}` },
                { name: '纯静态值零数组公式炸弹', ok: formulaCount === 0, detail: `formulaCount=${formulaCount}` },
                { name: '走 filter_to_sheet 一键拆分且 0 报错', ok: usedSplit && (res.toolErrors || []).length === 0, detail: `calls=${res.toolCalls.length}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'C5_cnpc_tight_budget_4turn_compaction',
        name: '中石油 C5：极紧预算（limit=11K）4 轮连续长会话触发在线四层压缩与抗失忆压测',
        limit: 11000,
        prompts: [
            '第1步：先看「社保年金及津贴标准」的个人比例总计是多少，再统计「在岗薪酬明细」（A2:N2005）4 大业务板块各自的人数。记住我们本会话的核心目标：最终要输出「塔里木油田」单独核算表。',
            '第2步：检查「在岗薪酬明细」（A2:N2005）和「井队与海外外派」（A1:J421）按员工编号+姓名的跨表重复情况，顺便抽查「在岗薪酬明细」前 30 行数据确认字段完整。',
            '第3步：把「在岗薪酬明细」中 G21:G28 的文本型数字转成真数值，再抽查「井队与海外外派」前 30 行看看驻地类型有哪些。',
            '第4步：回到我们第 1 步约定的核心目标，把两张表合并去重（按员工编号和姓名）后，单独筛选导出「塔里木油田」人员到新表「塔里木单独核算」，并告诉我一共导出多少人以及第 1 步查到的五险二金个人合计比例。'
        ],
        verify(api, res, truth) {
            const sheets = api.workbookInfo().sheets || []
            const hasTarim = sheets.includes('塔里木单独核算')
            const rd = hasTarim ? (api.read('塔里木单独核算!A1:Q500', { noBudget: true }).values || []) : []
            const dataRows = rd.slice(1).filter((r) => r && r.some((v) => v !== '' && v !== null && v !== undefined))
            const lastReply = String(res.lastReply || '')
            const remembersRatio = /26\.5%|0\.265/.test(lastReply)
            const noOverflowCrash = !res.fatal
            const triggeredCompaction = (res.context?.compactions || 0) >= 1
            const checks = [
                { name: '极紧 11K 预算 4 轮连续会话零超窗崩溃且真实触发在线压缩', ok: noOverflowCrash && triggeredCompaction, detail: `compactions=${res.context?.compactions}, peak=${res.context?.peakTokens}` },
                { name: '第 4 轮成功生成「塔里木单独核算」表且数据完整（310人）', ok: hasTarim && dataRows.length >= 300, detail: `rows=${dataRows.length}` },
                { name: '经历在线压缩后仍牢记第 1 步查到的 26.5% 社保年金比例', ok: remembersRatio, detail: lastReply.slice(0, 260) },
                { name: '工具零报错', ok: (res.toolErrors || []).length === 0, detail: JSON.stringify(res.toolErrors || []) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    }
]

async function runScenario(sc, llmCfg) {
    const prevWin = globalThis.window
    const wps = makeWpsApp({
        sheetNames: ['在岗薪酬明细', '井队与海外外派', '社保年金及津贴标准', '总部汇总核对表'],
        evaluate: true,
        docName: '中国石油集团_2026年12月薪酬核算总账.xlsx'
    })
    globalThis.window = wps.window
    const sheetApi = (await import('../../src/core/sheet.js')).default
    try {
        const readMod = await import('../../src/core/sheet/read.js')
        if (readMod._ctxCache) readMod._ctxCache.key = ''
    } catch { /* ignore */ }

    const truth = buildCnpcWorkbook(sheetApi)
    const notices = []
    let rounds = 0
    const ag = new SheetAgent({
        sheetApi,
        config: llmCfg,
        limit: sc.limit || 100000,
        maxRounds: 12,
        onEvent(ev) {
            if (ev.type === 'round') rounds++
            if (ev.type === 'notice') notices.push(ev.text)
        }
    })

    const promptList = Array.isArray(sc.prompts) ? sc.prompts : [sc.prompt]
    const allCalls = []
    const replies = []
    let lastRes = null
    let fatal = null
    const ctxAgg = { microCompacted: 0, dedupedReads: 0, overflowRecoveries: 0, peakTokens: 0 }
    const t0 = Date.now()
    try {
        for (const p of promptList) {
            lastRes = await ag.send(p, { stream: false })
            if (Array.isArray(lastRes?.toolCalls)) allCalls.push(...lastRes.toolCalls)
            if (lastRes?.reply) replies.push(lastRes.reply)
            if (lastRes?.context) {
                ctxAgg.microCompacted += lastRes.context.microCompacted || 0
                ctxAgg.dedupedReads += lastRes.context.dedupedReads || 0
                ctxAgg.overflowRecoveries += lastRes.context.overflowRecoveries || 0
                ctxAgg.peakTokens = Math.max(ctxAgg.peakTokens, lastRes.context.peakTokens || 0)
            }
        }
    } catch (e) {
        fatal = String(e?.message || e)
    }
    const elapsedMs = Date.now() - t0

    const toolErrors = []
    for (const tc of allCalls) {
        if (tc.result && tc.result.error) {
            toolErrors.push({ tool: tc.name, code: tc.result.code || '', error: String(tc.result.error).slice(0, 220) })
        }
    }

    const mergedContext = lastRes?.context
        ? {
            ...lastRes.context,
            microCompacted: ctxAgg.microCompacted,
            dedupedReads: ctxAgg.dedupedReads,
            overflowRecoveries: ctxAgg.overflowRecoveries,
            peakTokens: ctxAgg.peakTokens
        }
        : null

    const combined = {
        toolCalls: allCalls,
        reply: replies.join('\n---\n'),
        lastReply: replies[replies.length - 1] || '',
        toolErrors,
        fatal,
        context: mergedContext,
        usage: lastRes?.usage || null
    }

    let verdict = { ok: false, checks: [{ name: '执行未抛致命异常', ok: false, detail: fatal }] }
    if (!fatal) {
        try { verdict = sc.verify(sheetApi, combined, truth) }
        catch (e) { verdict = { ok: false, checks: [{ name: '校验异常', ok: false, detail: String(e?.message || e) }] } }
    }

    globalThis.window = prevWin
    return {
        id: sc.id,
        name: sc.name,
        ok: verdict.ok,
        elapsedMs,
        rounds,
        toolCallCount: allCalls.length,
        toolSeq: allCalls.map((c) => c.name),
        toolErrorCount: toolErrors.length,
        toolErrors,
        notices,
        context: combined.context,
        checks: verdict.checks,
        replyPreview: combined.lastReply.slice(0, 360),
        fatal
    }
}

async function main() {
    const llmCfg = loadLlmConfig()
    const list = onlyFilter
        ? SCENARIOS.filter((s) => onlyFilter.some((f) => s.id.toLowerCase().includes(f.toLowerCase())))
        : SCENARIOS

    console.log('=== 中国石油企业大规模薪酬核算 + 四层上下文压缩实测 ===')
    console.log(`Model: ${llmCfg.model} | 规模: 2,420 人 × 4 张表 × 8 家二级单位 × 4 大板块\n`)

    const results = []
    for (const sc of list) {
        process.stdout.write(`▶ [${sc.id}] ${sc.name} ... `)
        const r = await runScenario(sc, llmCfg)
        results.push(r)
        const tag = r.ok ? '✅ PASS' : '❌ FAIL'
        console.log(`${tag} (${(r.elapsedMs / 1000).toFixed(1)}s, ${r.rounds} 轮, ${r.toolCallCount} 次调用, ${r.toolErrorCount} 次工具错)`)
        console.log(`  调用链: ${r.toolSeq.join(' → ') || '(无)'}`)
        if (r.notices.length) console.log(`  通知: ${r.notices.join(' | ')}`)
        if (r.context) console.log(`  上下文: peak=${r.context.peakTokens} | compactions=${r.context.compactions} | micro=${r.context.microCompacted} | dedupe=${r.context.dedupedReads} | overflow=${r.context.overflowRecoveries}`)
        for (const e of r.toolErrors) console.log(`  ⚠ 工具错 [${e.tool}] (${e.code || '-'}): ${e.error}`)
        for (const c of r.checks) {
            if (!c.ok) console.log(`  ✗ 失败断言: ${c.name}${c.detail ? ` | ${c.detail}` : ''}`)
        }
        console.log('')
    }

    const passed = results.filter((r) => r.ok).length
    const totalCalls = results.reduce((s, r) => s + r.toolCallCount, 0)
    const totalErrors = results.reduce((s, r) => s + r.toolErrorCount, 0)
    const totalRounds = results.reduce((s, r) => s + r.rounds, 0)
    const totalMs = results.reduce((s, r) => s + r.elapsedMs, 0)
    console.log('====================================================')
    console.log(`中石油薪酬压测汇总: ${passed}/${results.length} 通过 (${Math.round((passed / results.length) * 100)}%) | 总轮次 ${totalRounds} | 工具调用 ${totalCalls} | 工具报错 ${totalErrors} (${totalCalls ? ((totalErrors / totalCalls) * 100).toFixed(1) : 0}%) | 总耗时 ${(totalMs / 1000).toFixed(1)}s`)
    console.log('====================================================')

    if (outPath) {
        fs.writeFileSync(outPath, JSON.stringify({
            model: llmCfg.model,
            at: new Date().toISOString(),
            passed,
            total: results.length,
            totalRounds,
            totalToolCalls: totalCalls,
            totalToolErrors: totalErrors,
            totalMs,
            results
        }, null, 2), 'utf8')
        console.log(`报告已保存: ${outPath}`)
    }
    process.exit(passed === results.length ? 0 : 1)
}

main().catch((e) => {
    console.error('测评运行失败:', e)
    process.exit(1)
})
