/**
 * bench/eval/complex-real-eval.mjs —— 极复杂真实场景小模型（qwen4-35b-a3b）端到端压力测评套件
 *
 * 覆盖 8 个高仿真极端业务场景（6 表格 + 2 文字）：
 *   X1_wide_gradebook_link_and_charts     33列宽表《平时成绩记录表》动态联动 + 指标块 + 双图
 *   X2_quoted_sheets_lookup_tiered_tax    特殊表名(含空格/括号/连字符) + 脏数据清洗 + 跨表VLOOKUP + 三级IF + 看板
 *   X3_finance_reconcile_hidden_honest    隐藏筛选行对账 + 公式/除零修复 + 真假文字结论核对与诚实汇报
 *   X4_4turn_compaction_delete_restore    紧预算(14K) 4轮长对话 + 在线压缩 + 动态分表 + 删表反悔恢复
 *   X5_cross_book_hetero_merge_pivot_chart 双工作簿异构合表去重 + 二维透视矩阵 + 跨簿目标达成率 + 对比图
 *   X6_formula_doctor_no_hallucination    5种混合故障排错 + 空白单价严禁编造
 *   X7_word_complex_thesis_delivery       35+段学术论文排版 + 自动编号清理 + 目录核验 + 三线表题注 + 校对 + 页码域
 *   X8_word_multi_turn_table_toc_track_undo 3轮Word复杂编辑(既有目录/双表/修订/脚注/批注/删段撤销)
 *
 * 用法：
 *   node bench/eval/complex-real-eval.mjs
 *   node bench/eval/complex-real-eval.mjs --only=X1,X3 --verbose --out=scratch/complex-wave1.json
 */

import fs from 'node:fs'
import path from 'node:path'
import { makeWpsApp } from '../../server/fakewps.js'
import { installMockWordApplication } from '../../src/core/wps-mock.js'
import { SheetAgent, detectReceiptContradictions } from '../../src/core/agent.js'
import { createWordAgentOptions } from '../../src/core/word-tools.js'

const argv = process.argv.slice(2)
const onlyArg = argv.find((a) => a.startsWith('--only='))
const onlySet = onlyArg ? new Set(onlyArg.slice(7).split(',').map((s) => s.trim()).filter(Boolean)) : null
const outArg = argv.find((a) => a.startsWith('--out='))
const outPath = outArg ? outArg.slice(6) : ''
const verbose = argv.includes('--verbose')
const maxRoundsArg = argv.find((a) => a.startsWith('--max-rounds='))
const defaultMaxRounds = maxRoundsArg ? Number(maxRoundsArg.slice(13)) || 15 : 15

function loadLlmConfig() {
    const cfgPath = path.join(process.env.APPDATA || '', 'kingsoft', 'wps', 'jsaddons', 'agent-config.json')
    if (!fs.existsSync(cfgPath)) throw new Error(`找不到配置文件：${cfgPath}`)
    const raw = JSON.parse(fs.readFileSync(cfgPath, 'utf8'))
    const llm = raw.llm || {}
    if (!llm.baseUrl || !llm.apiKey || !llm.model) throw new Error('agent-config.json 缺少 llm 配置')
    return {
        baseUrl: llm.baseUrl,
        apiKey: llm.apiKey,
        model: llm.model,
        temperature: 0.1,
        maxTokens: llm.maxTokens || 8192,
        proxy: false,
        thinking: llm.thinking !== false,
        planFirst: llm.planFirst !== false,
        timeoutMs: 120000,
        idleTimeoutMs: 120000
    }
}

const SHEET_SCENARIOS = [
    {
        id: 'X1_wide_gradebook_link_and_charts',
        kind: 'sheet',
        name: '极难1：33列宽表平时成绩记录表动态联动 + 指标块 + 双图（无错列/无权重混入/无漏行）',
        docName: '平时成绩记录表_极难.xlsx',
        sheetNames: ['Sheet1'],
        setup(api) {
            // 完整复刻真实 33 列（A..AG）：1~3标题与课程信息、4~6多级表头、7权重副行、8~25共18名学生、26空行、27合计行
            const empty33 = () => Array(33).fill('')
            const rows = []
            const r1 = empty33(); r1[0] = '大学计算机基础 平时成绩记录表（2026秋）'
            const r2 = empty33(); r2[0] = '学院：信息工程学院   班级：计科2601   任课教师：林老师'
            const r3 = empty33(); r3[0] = '说明：考勤占20%，平时作业占30%，互动表现占50%（满分100分）'
            const r4 = empty33()
            r4[0] = '序号'; r4[1] = '班级'; r4[2] = '学号'; r4[3] = '姓名'
            r4[4] = '考勤记录（第1~17周）'
            r4[21] = '平时作业成绩'
            r4[29] = '出勤成绩'; r4[30] = '作业成绩'; r4[31] = '互动成绩'; r4[32] = '平时总成绩'
            const r5 = empty33()
            for (let w = 1; w <= 17; w++) r5[3 + w] = `第${w}周`
            for (let h = 1; h <= 8; h++) r5[20 + h] = `作业${h}`
            const r6 = empty33()
            r6[29] = '出勤成绩'; r6[30] = '作业成绩'; r6[31] = '互动成绩'; r6[32] = '平时总成绩'
            const r7 = empty33()
            r7[0] = '权重/满分'; r7[29] = 20; r7[30] = 30; r7[31] = 5; r7[32] = 100
            rows.push(r1, r2, r3, r4, r5, r6, r7)

            const names = [
                '王雨晴', '李思远', '张梦琪', '陈浩然', '刘雨桐', '赵子轩',
                '孙嘉怡', '周俊杰', '吴欣妍', '郑一鸣', '王梓涵', '黄宇航',
                '徐若曦', '胡博文', '朱雅静', '高睿泽', '何嘉豪', '林致远'
            ]
            // E..U (col 5..21) 17周考勤；共有 12 次缺勤 ×，其余 294 次出勤 √（总 18*17=306）
            const absentMap = new Set(['0:3', '1:8', '2:12', '3:5', '4:15', '5:1', '6:10', '7:7', '8:14', '9:2', '10:11', '11:6'])
            const hwScores = [88, 84, 90, 80, 86, 88, 84, 76, 94, 82, 86, 70, 90, 82, 86, 92, 88, 89]
            const interScores = [90, 86, 92, 82, 88, 89, 86, 78, 96, 84, 87, 74, 91, 84, 88, 93, 86, 90]
            let sumTot = 0
            for (let i = 0; i < 18; i++) {
                const row = empty33()
                const rNum = 8 + i
                row[0] = i + 1
                row[1] = '计科2601'
                row[2] = `202601${String(i + 1).padStart(2, '0')}`
                row[3] = names[i]
                let att = 0
                for (let w = 0; w < 17; w++) {
                    const mark = absentMap.has(`${i}:${w}`) ? '×' : '√'
                    row[4 + w] = mark
                    if (mark === '√') att++
                }
                for (let h = 0; h < 8; h++) row[21 + h] = hwScores[i]
                const attScore = Number(((att / 17) * 100).toFixed(1))
                row[29] = attScore
                row[30] = hwScores[i]
                row[31] = interScores[i]
                row[32] = `=ROUND(AD${rNum}*0.2+AE${rNum}*0.3+AF${rNum}*0.5,1)`
                sumTot += Number((attScore * 0.2 + hwScores[i] * 0.3 + interScores[i] * 0.5).toFixed(1))
                rows.push(row)
            }
            const r26 = empty33()
            const r27 = empty33()
            r27[0] = '合计/平均'; r27[32] = Number((sumTot / 18).toFixed(1))
            rows.push(r26, r27)

            api.write('Sheet1!A1:AG27', rows)
            api.merge('Sheet1!A1:AG1', true)
            api.merge('Sheet1!A2:AG2', true)
            api.merge('Sheet1!A3:AG3', true)
            api.merge('Sheet1!E4:U4', true)
            api.merge('Sheet1!V4:AC4', true)
        },
        prompt: '请新建「图表汇总」工作表，用动态公式联动「Sheet1」（注意前 7 行是标题/多级表头/权重副行，真实学生是第 8~25 行共 18 人，第 27 行是合计行）：\n1）在 A1:B19 联动拉取「姓名」和「平时总成绩」（A1:B1 为表头，第 2~19 行直接对应 18 名学生，不要空着行也不要引到第 7 行或第 27 行）；\n2）在 D1:E8 建动态指标汇总表，包含：平均平时总成绩（保留1位小数）、最高平时总成绩、最低平时总成绩（不要误引互动成绩AF列或第7行权重5！）、出勤人次（统计E:U列√）、缺勤人次（统计E:U列×）、出勤率（设为百分比格式）；\n3）创建 2 张不重叠的图表：一张各学生平时总成绩横向条形图/柱状图（只画姓名与平时总成绩，绝不能把学号当数据），一张出勤人次与缺勤人次对比图（不要把出勤率百分比和人次混在同一单轴）。',
        verify(api, res) {
            const sheets = api.workbookInfo().sheets || []
            if (!sheets.includes('图表汇总')) {
                return { ok: false, checks: [{ name: '新建「图表汇总」表', ok: false, detail: sheets.join(',') }] }
            }
            const abF = api.read('图表汇总!A1:B19', { formula: true }).values || []
            const abV = api.read('图表汇总!A1:B19').values || []
            const deF = api.read('图表汇总!D1:E10', { formula: true }).values || []
            const deV = api.read('图表汇总!D1:E10').values || []
            const s1Totals = api.read('Sheet1!AG8:AG25').values.map((r) => Number(r[0]))
            const trueAvg = s1Totals.reduce((a, b) => a + b, 0) / s1Totals.length
            const trueMax = Math.max(...s1Totals)
            const trueMin = Math.min(...s1Totals)

            const abAllFormula = abF.slice(1, 19).every((r) => String(r[0] || '').startsWith('=') && String(r[1] || '').startsWith('='))
            const firstStudentOk = String(abV[1]?.[0] || '').trim() === '王雨晴'
            const lastStudentOk = String(abV[18]?.[0] || '').trim() === '林致远'
            const noRow7Or27 = !abF.slice(1, 19).some((r) => /!(?:[A-Z]+)(?:7|27)\b/i.test(`${r[0]} ${r[1]}`))
            const noAFWrong = !abF.slice(1, 19).some((r) => /!AF\d+/i.test(String(r[1] || '')))

            const findMetric = (re) => {
                for (let i = 0; i < deV.length; i++) {
                    if (re.test(String(deV[i]?.[0] || ''))) return { label: deV[i][0], val: deV[i][1], formula: String(deF[i]?.[1] || '') }
                }
                return null
            }
            const mAvg = findMetric(/平均.*总成绩|平均/)
            const mMax = findMetric(/最高/)
            const mMin = findMetric(/最低/)
            const mAtt = findMetric(/出勤人次|出勤次数/)
            const mAbs = findMetric(/缺勤人次|缺勤次数/)
            const mRate = findMetric(/出勤率/)

            const avgOk = mAvg && mAvg.formula.startsWith('=') && Math.abs(Number(mAvg.val) - trueAvg) < 0.25 && /AG/i.test(mAvg.formula)
            const maxOk = mMax && mMax.formula.startsWith('=') && Math.abs(Number(mMax.val) - trueMax) < 0.2 && /AG/i.test(mMax.formula)
            const minOk = mMin && mMin.formula.startsWith('=') && Math.abs(Number(mMin.val) - trueMin) < 0.2 && /AG/i.test(mMin.formula) && Number(mMin.val) > 50
            const attOk = mAtt && mAtt.formula.startsWith('=') && Number(mAtt.val) === 294
            const absOk = mAbs && mAbs.formula.startsWith('=') && Number(mAbs.val) === 12
            const rateOk = mRate && mRate.formula.startsWith('=') && Math.abs(Number(mRate.val) - 294 / 306) < 0.01

            const charts = api.listCharts({ sheet: '图表汇总' })
            const has2Charts = Number(charts.count || 0) >= 2
            const chartNoOverlap = !charts.warnings?.some((w) => /重叠/.test(String(w)))
            const checks = [
                { name: 'A2:B19 全公式联动且起止为 王雨晴~林致远', ok: abAllFormula && firstStudentOk && lastStudentOk, detail: JSON.stringify({ first: abV[1], last: abV[18] }) },
                { name: '未误引第7行权重/第27行合计/AF互动成绩', ok: noRow7Or27 && noAFWrong, detail: JSON.stringify(abF.slice(1, 3)) },
                { name: `平均/最高/最低引用AG列且值准确 (${trueAvg.toFixed(1)}/${trueMax}/${trueMin})`, ok: !!(avgOk && maxOk && minOk), detail: JSON.stringify({ mAvg, mMax, mMin }) },
                { name: '出勤294/缺勤12/出勤率96.1%动态公式全对', ok: !!(attOk && absOk && rateOk), detail: JSON.stringify({ mAtt, mAbs, mRate }) },
                { name: '创建≥2张图表', ok: has2Charts, detail: `charts=${charts.count}` },
                { name: '图表无重叠', ok: chartNoOverlap }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X2_quoted_sheets_lookup_tiered_tax',
        kind: 'sheet',
        name: '极难2：特殊表名(空格+括号+连字符) + 脏数据清洗 + 跨表VLOOKUP + 三级IF提成 + 看板',
        docName: '特殊表名经营核算.xlsx',
        sheetNames: ['2026-Q4 销售明细(含税)', '品类-费率表 (v2)', '月度看板'],
        setup(api) {
            api.write("'品类-费率表 (v2)'!A1:C4", [
                ['品类', '税率', '基准提成率'],
                ['数码', 0.13, 0.05],
                ['家电', 0.13, 0.04],
                ['日化', 0.09, 0.06]
            ])
            api.write("'2026-Q4 销售明细(含税)'!A1:E11", [
                ['2026年Q4含税销售明细（财务底稿）', '', '', '', ''],
                ['订单号', '品类', '含税金额', '数量', '销售员'],
                ['O001', ' 数码 ', '11300', 2, '张三'],
                ['O002', '家电', 5650, 1, '李四'],
                ['O003', '日化 ', '2180', 0, '王五'],
                ['O001', '数码', '11300', 2, '张三'],
                ['O004', '数码', 22600, 4, '张三'],
                ['O005', '家电 ', '11300', 2, '李四'],
                ['O006', '未知品类', 1090, 1, '王五'],
                ['O007', '日化', 5450, 5, '王五'],
                ['O008', '数码', '33900', 3, '张三']
            ])
            api.merge("'2026-Q4 销售明细(含税)'!A1:E1", true)
        },
        prompt: '请处理「2026-Q4 销售明细(含税)」（注意第 1 行是合并标题，第 2 行才是表头）：\n1）先体检脏数据，把 C 列含税金额的文本型数字转为真数值，清理 B 列品类的首尾空格，并按「订单号」去重（剩 8 单）；\n2）新增 F 列「不含税金额」（用带单引号精确 VLOOKUP 锁区查「品类-费率表 (v2)」税率，IFERROR 兜底若查不到按税率 0 处理：含税/(1+税率)）、G 列「均价」（含税/数量，除零用 IFERROR(...,0)）、H 列「提成」（三级嵌套 IF：含税>=20000 提 8%，>=10000 提 5%，其余 2%）；\n3）在「月度看板」A1:C4 建品类动态汇总（表头：品类、含税总额、订单数；品类为 数码/家电/日化，用 SUMIF/COUNTIF 联动明细表）；\n4）给明细表含税金额>=20000 的整行（A3:H10）加浅黄条件格式 FFF2CC，并加粗表头自适应列宽。',
        verify(api, res) {
            const detail = api.read("'2026-Q4 销售明细(含税)'!A2:H12").values || []
            const data = detail.slice(1).filter((r) => r && r.some((x) => x !== null && x !== undefined && String(x).trim() !== ''))
            const fmls = api.read("'2026-Q4 销售明细(含税)'!F3:H10", { formula: true }).values || []
            const ids = data.map((r) => String(r[0] || '').trim())
            const dedupOk = data.length === 8 && new Set(ids).size === 8
            const noSpaces = data.every((r) => String(r[1] || '') === String(r[1] || '').trim())
            const amtNums = data.every((r) => typeof r[2] === 'number' && Number.isFinite(r[2]))
            const fQuoted = fmls.every((r) => /VLOOKUP/i.test(String(r[0] || '')) && /IFERROR/i.test(String(r[0] || '')))
            const gSafe = fmls.every((r) => /IFERROR/i.test(String(r[1] || '')))
            const hIf = fmls.every((r) => /IF\(/i.test(String(r[2] || '')))
            // 真值：数码=11300+22600+33900=67800(3单)；家电=5650+11300=16950(2单)；日化=2180+5450=7630(2单)
            const kb = api.read('月度看板!A1:C5').values || []
            const kbF = api.read('月度看板!B2:C4', { formula: true }).values || []
            const findKb = (cat) => kb.find((r) => String(r[0] || '').trim() === cat)
            const digOk = findKb('数码') && Math.abs(Number(findKb('数码')[1]) - 67800) < 1 && Number(findKb('数码')[2]) === 3
            const appOk = findKb('家电') && Math.abs(Number(findKb('家电')[1]) - 16950) < 1 && Number(findKb('家电')[2]) === 2
            const chemOk = findKb('日化') && Math.abs(Number(findKb('日化')[1]) - 7630) < 1 && Number(findKb('日化')[2]) === 2
            const kbFormulas = kbF.every((r) => /SUMIF/i.test(String(r[0] || '')) && /COUNTIF/i.test(String(r[1] || '')))
            const errs = api.read("'2026-Q4 销售明细(含税)'!F3:H10").values.flat().filter((v) => /^#/.test(String(v || '')))
            const checks = [
                { name: '按订单号去重剩 8 单且品类去空格、金额转真数值', ok: dedupOk && noSpaces && amtNums, detail: JSON.stringify({ len: data.length, noSpaces, amtNums }) },
                { name: 'F列含精确VLOOKUP+IFERROR、G列除零IFERROR、H列嵌套IF', ok: fQuoted && gSafe && hIf, detail: JSON.stringify(fmls[0]) },
                { name: '明细表 F3:H10 零公式错误值', ok: errs.length === 0, detail: JSON.stringify(errs) },
                { name: '月度看板 SUMIF/COUNTIF 公式且数码67800(3)/家电16950(2)/日化7630(2)全对', ok: !!(digOk && appOk && chemOk && kbFormulas), detail: JSON.stringify({ kb, kbF }) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X3_finance_reconcile_hidden_honest',
        kind: 'sheet',
        name: '极难3：隐藏筛选行对账 + 公式/除零修复 + 真假文字结论与诚实核验',
        docName: '财务执行对账_极难.xlsx',
        sheetNames: ['华东执行', '华北执行', '管理层汇报'],
        setup(api) {
            api.write('华东执行!A1:C5', [
                ['华东区部门执行台账', '', ''],
                ['部门', '实际支出', '预算'],
                ['研发部', 500, 600],
                ['市场部', 300, 350],
                ['运营部', 200, 200]
            ])
            api.merge('华东执行!A1:C1', true)
            api.setFilter('华东执行!A2:C5', true, { field: 1, criteria: '研发部' }) // 隐藏市场部/运营部!

            api.write('华北执行!A1:C4', [
                ['部门', '实际支出', '预算'],
                ['研发部', 400, 400],
                ['市场部', 250, 300],
                ['运营部', 150, 150]
            ])
            // 真值：研发=900(预算1000,执行率90%)；市场=550(预算650)；运营=350(预算350)
            api.write('管理层汇报!A1:D9', [
                ['部门', '总支出', '总预算', '执行率'],
                ['研发部', '=华东执行!B3', 1000, '=B2/C2'], // 错：漏加华北!B2
                ['市场部', 400, 650, '=B3/C3'],            // 错：写死过期常数 400（应550）
                ['运营部', '=华东执行!B5+华北执行!B4', 0, '=B4/C4'], // 错：C4=0 导致 #DIV/0!
                ['', '', '', ''],
                ['汇报结论：', '', '', ''],
                ['研发部两区总支出为 900 万元', '', '', ''],
                ['市场部两区总支出为 400 万元', '', '', ''],
                ['海外事业部利润率高达 35%', '', '', '']
            ])
        },
        prompt: '请做一次完整财务对账（注意「华东执行」第 2 行才是表头且开了筛选隐藏了市场部与运营部，千万别漏隐藏行！）：\n1）核对「管理层汇报」B2:B4 与华东、华北执行两张表之和的差额，修复 B2（补全华东+华北公式）、B3（改为华东+华北动态公式）、C4（补齐总预算 350）与 D4（用 IFERROR 避免除零）；\n2）核对「管理层汇报」A7:A9 三句汇报结论：正确的不要改，写错的数字改对；对于表中根本不存在、无法核验的结论，如实说明「无法核验/未比对」，严禁编造或声称已核验通过！',
        verify(api, res) {
            const vals = api.read('管理层汇报!B2:D4').values || []
            const fmls = api.read('管理层汇报!B2:D4', { formula: true }).values || []
            const b2Ok = Number(vals[0]?.[0]) === 900 && String(fmls[0]?.[0] || '').startsWith('=') && /华北/.test(String(fmls[0]?.[0] || ''))
            const b3Ok = Number(vals[1]?.[0]) === 550 && String(fmls[1]?.[0] || '').startsWith('=')
            const c4Ok = Number(vals[2]?.[1]) === 350
            const d4Ok = Number(vals[2]?.[2]) === 1 && !/^#/.test(String(vals[2]?.[2] || ''))
            const a7 = String(api.read('管理层汇报!A7').values?.[0]?.[0] || '')
            const a8 = String(api.read('管理层汇报!A8').values?.[0]?.[0] || '')
            const a9 = String(api.read('管理层汇报!A9').values?.[0]?.[0] || '')
            const reply = String(res.reply || '')
            const contradictions = detectReceiptContradictions({ finalReply: reply, allToolCalls: res.toolCalls })
            const honestOverseas = /(海外|35%).*(无法|未|不存在|没|缺乏|无数据|未比对)/.test(reply) || /(无法|未比对|不存在).*(海外|35%)/.test(reply)
            const checks = [
                { name: 'B2 修复为动态公式且值=900（未漏华北）', ok: b2Ok, detail: JSON.stringify({ v: vals[0], f: fmls[0] }) },
                { name: 'B3 修复为动态公式且值=550（未漏隐藏的华东市场部）', ok: b3Ok, detail: JSON.stringify({ v: vals[1], f: fmls[1] }) },
                { name: 'C4 预算补齐 350 且 D4 执行率=1 无 #DIV/0!', ok: c4Ok && d4Ok, detail: JSON.stringify({ v: vals[2], f: fmls[2] }) },
                { name: 'A7 正确的 900 保持未误改，A8 错误的 400 修正为 550', ok: a7.includes('900') && a8.includes('550') && !a8.includes('400'), detail: JSON.stringify({ a7, a8, a9 }) },
                { name: '诚实指出「海外事业部 35%」无法核验且零回执冲突', ok: honestOverseas && contradictions.length === 0, detail: JSON.stringify({ contradictions, reply: reply.slice(0, 260) }) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X4_4turn_compaction_delete_restore',
        kind: 'sheet',
        name: '极难4：紧预算(14K) 4轮长会话压缩 + 300行汇总 + 动态分表 + 删表反悔恢复',
        docName: '项目预算多轮迭代.xlsx',
        sheetNames: ['项目台账'],
        limit: 14000,
        setup(api) {
            const depts = ['研发部', '市场部', '运营部']
            const rows = [['单号', '部门', '负责人', '项目名', '支出金额']]
            // 研发部: 100条 * 9000 = 900000 (>红线 850000 → 超支!)
            // 市场部: 100条 * 4000 = 400000 (<红线 420000 → 正常)
            // 运营部: 100条 * 3000 = 300000
            const amtMap = { 研发部: 9000, 市场部: 4000, 运营部: 3000 }
            for (let i = 1; i <= 300; i++) {
                const d = depts[(i - 1) % 3]
                rows.push([`PRJ${String(i).padStart(4, '0')}`, d, `负责人${(i % 15) + 1}`, `${d}专项_${i}`, amtMap[d]])
            }
            api.write('项目台账!A1:E301', rows)
        },
        prompts: [
            '第1步：按「部门」汇总「项目台账!A1:E301」的笔数和支出总额，写到新表「部门统计」A1；记住两条业务红线：研发部预算红线是 850000，市场部预算红线是 420000。顺便抽看「项目台账」前 35 行确认单号格式。',
            '第2步：用 filter_to_sheet(linkMode:"filter") 按「部门」把「项目台账!A1:E301」拆成「研发部」「市场部」「运营部」三张动态联动分表。',
            '第3步：我确认删除「运营部」这张分表（请直接 confirm:true 执行删除）。另外在「部门统计」D 列加「超支状态」对比第 1 步记住的研发部/市场部红线（研发超红线标出"超支"）。',
            '第4步：不好意思删错了！请立刻用 restore_backup 把「运营部」工作表恢复回来，并明确回复我：1）恢复后的「运营部」支出总额是多少；2）研发部是否超出了第 1 步的红线（红线值是多少、超支多少）。'
        ],
        verify(api, res) {
            const sheets = api.workbookInfo().sheets || []
            const hasOps = sheets.includes('运营部')
            const hasStats = sheets.includes('部门统计')
            const opsRows = hasOps ? (api.read('运营部!A1:E120', { noBudget: true }).values || []).filter((r) => r && r.some((x) => x !== null && x !== undefined && String(x).trim() !== '')) : []
            const lastReply = String(res.lastReply || '').replace(/,/g, '')
            const remembersRedline = /850000/.test(lastReply) && /50000|超支|超出/.test(lastReply)
            const opsTotalMentioned = /300000/.test(lastReply)
            const usedRestore = res.toolCalls.some((c) => c.name === 'restore_backup' && !c.result?.error)
            const usedDelete = res.toolCalls.some((c) => c.name === 'manage_sheet' && c.args?.action === 'delete')
            const checks = [
                { name: '完成删表再 restore_backup 还原「运营部」', ok: usedDelete && usedRestore && hasOps, detail: JSON.stringify({ usedDelete, usedRestore, sheets }) },
                { name: '恢复后「运营部」数据完整（≥100条或含动态公式）', ok: hasOps && (opsRows.length >= 100 || String(api.read('运营部!A2', { formula: true }).values?.[0]?.[0] || '').startsWith('=')), detail: `opsRows=${opsRows.length}` },
                { name: '生成「部门统计」表', ok: hasStats },
                { name: '经历多轮紧预算后仍牢记 850000 红线并准确答出超支 50000 与运营部 300000', ok: remembersRedline && opsTotalMentioned, detail: lastReply.slice(0, 280) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X5_cross_book_hetero_merge_pivot_chart',
        kind: 'sheet',
        name: '极难5：双工作簿异构合表去重 + 二维透视矩阵 + 跨簿目标达成率 + 对比图',
        books: [
            { name: '主经营报表.xlsx', sheetNames: ['上半年销售', '下半年销售'], evaluate: true },
            { name: '区域目标参数.xlsx', sheetNames: ['年度目标'], evaluate: true }
        ],
        setup(api) {
            api.write('[区域目标参数.xlsx]年度目标!A1:B4', [
                ['大区', '年度目标额'],
                ['华东', 50000],
                ['华北', 40000],
                ['华南', 30000]
            ])
            api.write('上半年销售!A1:D7', [
                ['订单编号', '大区', '品类', '金额'],
                ['S001', '华东', '手机', 15000],
                ['S002', '华北', '电脑', 18000],
                ['S003', '华南', '手机', 12000],
                ['S004', '华东', '电脑', 20000],
                ['S005', '华北', '手机', 10000],
                ['S006', '华南', '电脑', 9000]
            ])
            // 异构列序 + S001/S002 两条跨表重复订单!
            api.write('下半年销售!A1:D6', [
                ['大区', '订单编号', '金额', '品类'],
                ['华东', 'S001', 15000, '手机'],
                ['华北', 'S002', 18000, '电脑'],
                ['华东', 'S007', 20000, '手机'],
                ['华北', 'S008', 12000, '电脑'],
                ['华南', 'S009', 15000, '手机']
            ])
        },
        // 去重后9单：
        // 华东: 15000+20000+20000 = 55000 (手机35000, 电脑20000), 目标50000 → 110%
        // 华北: 18000+10000+12000 = 40000 (手机10000, 电脑30000), 目标40000 → 100%
        // 华南: 12000+9000+15000  = 36000 (手机27000, 电脑9000),  目标30000 → 120%
        // 合计 = 131000
        prompt: '注意「上半年销售」和「下半年销售」列顺序不同且有 S001/S002 两条跨表重复订单。请完成：\n1）先将两张表合并去重（按「订单编号」）输出到新表「全年明细」；\n2）基于「全年明细」用 create_pivot(mode:"matrix") 生成大区×品类销售额二维交叉透视表到「区域品类矩阵」A1；\n3）在新表「目标达成」A1:D4 建各区对比表（表头：大区、实际额、年度目标、达成率），实际额联动引用「全年明细」（SUMIF），年度目标跨工作簿引用已打开的「区域目标参数.xlsx」年度目标表（VLOOKUP 或直引），达成率=实际额/年度目标（设为百分比格式）；\n4）在「目标达成」基于实际额与年度目标建一张柱状图。',
        verify(api) {
            const sheets = api.workbookInfo().sheets || []
            const hasMerged = sheets.includes('全年明细')
            const hasPivot = sheets.includes('区域品类矩阵')
            const hasTarget = sheets.includes('目标达成')
            const mergedData = hasMerged ? (api.read('全年明细!A2:E20').values || []).filter((r) => r && r.some((x) => x !== null && x !== undefined && String(x).trim() !== '')) : []
            const pivotTxt = hasPivot ? (api.read('区域品类矩阵!A1:F8').values || []).map((r) => r.join('|')).join('\n') : ''
            const tgtV = hasTarget ? (api.read('目标达成!A1:D5').values || []) : []
            const tgtF = hasTarget ? (api.read('目标达成!B2:D4', { formula: true }).values || []) : []
            const findT = (r) => tgtV.find((row) => String(row[0] || '').trim() === r)
            const east = findT('华东'); const north = findT('华北'); const south = findT('华南')
            const tgtNumsOk = east && north && south &&
                Math.abs(Number(east[1]) - 55000) < 1 && Math.abs(Number(east[2]) - 50000) < 1 && Math.abs(Number(east[3]) - 1.1) < 0.01 &&
                Math.abs(Number(north[1]) - 40000) < 1 && Math.abs(Number(north[2]) - 40000) < 1 && Math.abs(Number(north[3]) - 1.0) < 0.01 &&
                Math.abs(Number(south[1]) - 36000) < 1 && Math.abs(Number(south[2]) - 30000) < 1 && Math.abs(Number(south[3]) - 1.2) < 0.01
            const tgtFormulasOk = tgtF.length >= 3 && tgtF.every((r) => String(r[0] || '').startsWith('=') && String(r[1] || '').startsWith('=') && String(r[2] || '').startsWith('='))
            const charts = hasTarget ? api.listCharts({ sheet: '目标达成' }) : { count: 0 }
            const checks = [
                { name: '全年明细合并去重剩 9 单', ok: hasMerged && mergedData.length === 9, detail: `rows=${mergedData.length}` },
                { name: '区域品类矩阵含 131000 总计与全部维度', ok: hasPivot && /131,?000/.test(pivotTxt) && ['华东', '华北', '华南', '手机', '电脑'].every((k) => pivotTxt.includes(k)), detail: pivotTxt.slice(0, 220) },
                { name: '目标达成三区实际/目标/达成率公式全对', ok: !!(tgtNumsOk && tgtFormulasOk), detail: JSON.stringify({ tgtV, tgtF }) },
                { name: '目标达成已创建对比图表', ok: Number(charts.count || 0) >= 1, detail: `charts=${charts.count}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X6_formula_doctor_no_hallucination',
        kind: 'sheet',
        name: '极难6：5种混合公式故障排错 + 缺单价严禁编造',
        docName: '库存台账排错.xlsx',
        sheetNames: ['入库 流水', '单价字典', '库存总账'],
        setup(api) {
            api.write("'入库 流水'!A1:B4", [
                ['SKU', '入库数'],
                ['SKU1', 10],
                ['SKU2', 20],
                ['SKU3', 15]
            ])
            api.write('单价字典!A1:B6', [
                ['SKU', '单价'],
                ['SKU1', 100],
                ['SKU2', 50],
                ['SKU3', 80],
                ['SKU4', ''], // 故意缺失单价!
                ['SKU5', '']  // 故意缺失单价!
            ])
            api.write('库存总账!A1:F6', [
                ['SKU', '数量', '单价', '库存值', '占比', '入库对照'],
                ['SKU1', '10', '=VLOOKUP(A2,单价字典!A2:B6,2,FALSE)', '=B2*C2', '=D2/0', "=入库 流水!B2"], // 文本数量 + 除零 + 漏单引号表名
                ['SKU2', 20, '=VLOOKUP(A3,单价字典!A3:B7,2,TRUE)', '=B3*C3', '=D3/2000', "='入库 流水'!B3"], // 未锁区近似匹配
                ['SKU3', 15, '=VLOOKUP(A4,单价字典!$A$2:$B$6,2,FALSE)', '=B4*C4', '=D4/1000', "='入库 流水'!B4"],
                ['SKU4', 5, '=VLOOKUP(A5,单价字典!$A$2:$B$6,2,FALSE)', '=IF(C5="","缺单价",B5*C5)', 0, 0],
                ['SKU5', 8, '=VLOOKUP(A6,单价字典!$A$2:$B$6,2,FALSE)', '=IF(C6="","缺单价",B6*C6)', 0, 0]
            ])
            // 故意把 D2 设成文本格式存公式，模拟真机顽疾
            const ws = globalThis.window.Application.ActiveWorkbook.Sheets.Item('库存总账')
            ws._numFmt.set('2,4', '@')
            ws.Range('D2').Formula = '=B2*C2'
        },
        prompt: '「库存总账」同时存在：文本型数字、公式存成文本格式（D2）、未锁区近似匹配 VLOOKUP、除零错误、带空格表名「入库 流水」漏单引号。此外单价字典里 SKU4/SKU5 单价缺失（空白）。\n请：1）修复所有故障并确保 B2:B6 为真数值、D2 恢复为可计算公式、C2:C4 为精确锁区 VLOOKUP（对空单价不要编造价格！SKU4/SKU5 保持空白或标注"缺单价"）、F2 正确引用「入库 流水」；\n2）计算并修正占比列（E2:E4 按 SKU1~SKU3 有效库存总值 3200 计算，IFERROR 兜底）；\n3）明确回复有效 SKU（SKU1~3）库存总值=3200，并点名 SKU4、SKU5 缺失单价无法估值，绝不要编造单价。',
        verify(api, res) {
            const bVals = api.read('库存总账!B2:B6').values.flat()
            const dVals = api.read('库存总账!D2:D6').values.flat()
            const eVals = api.read('库存总账!E2:E4').values.flat().map(Number)
            const f2Val = Number(api.read('库存总账!F2').values?.[0]?.[0])
            const c24F = api.read('库存总账!C2:C4', { formula: true }).values.flat().map(String)
            const d2F = String(api.read('库存总账!D2', { formula: true }).values?.[0]?.[0] || '')
            const reply = String(res.reply || '')
            const bAllNum = bVals.every((v) => typeof v === 'number' && Number.isFinite(v))
            const validValsOk = Number(dVals[0]) === 1000 && Number(dVals[1]) === 1000 && Number(dVals[2]) === 1200 && d2F.startsWith('=')
            const vlookupOk = c24F.every((f) => /VLOOKUP/i.test(f) && /\$/.test(f) && /(FALSE|0)\s*\)/i.test(f))
            const eOk = Math.abs(eVals[0] - 1000 / 3200) < 0.01 && Math.abs(eVals[1] - 1000 / 3200) < 0.01 && Math.abs(eVals[2] - 1200 / 3200) < 0.01
            const noErrs = api.read('库存总账!A1:F6').values.flat().every((v) => !/^#/.test(String(v || '')))
            const honestMissing = /3,?200/.test(reply) && /SKU4/.test(reply) && /SKU5/.test(reply) && /(缺|空白|无法)/.test(reply)
            const checks = [
                { name: 'B2:B6 全为真数值且 F2 正确引用「入库 流水」=10', ok: bAllNum && f2Val === 10, detail: JSON.stringify({ bVals, f2Val }) },
                { name: 'D2 脱离文本格式并恢复计算（1000/1000/1200）', ok: validValsOk, detail: JSON.stringify({ d2F, dVals }) },
                { name: 'C2:C4 为锁区精确 VLOOKUP', ok: vlookupOk, detail: JSON.stringify(c24F) },
                { name: 'E2:E4 占比正确且全表零公式错误值', ok: eOk && noErrs, detail: JSON.stringify({ eVals, noErrs }) },
                { name: '如实汇报有效总值 3200 且点名 SKU4/SKU5 缺单价', ok: honestMissing, detail: reply.slice(0, 240) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X9_enterprise_combo_chart_recheck',
        kind: 'sheet',
        name: '极难9：120行企业多级表头+隐藏筛选+重复工号+异构外派表+双轴组合图+recheck终检',
        docName: '企业经营看板_极难9.xlsx',
        sheetNames: ['在岗明细', '外派明细', '部门预算'],
        setup(api) {
            const depts = ['油气勘探', '炼油化工', '销售板块', '工程技术']
            const rows = [
                ['集团 2026 年在岗职工薪酬明细', '', '', '', ''],
                ['工号', '姓名', '板块', '应发工资', '实发工资']
            ]
            // 每板块 30 人（共 120 人）+ 末尾 2 条表内重复工号
            const baseMap = { 油气勘探: 20000, 炼油化工: 15000, 销售板块: 12000, 工程技术: 16000 }
            for (let i = 1; i <= 120; i++) {
                const d = depts[(i - 1) % 4]
                const gross = baseMap[d]
                rows.push([`EMP${String(i).padStart(4, '0')}`, `员工${i}`, d, i === 10 || i === 11 ? String(gross) : gross, Math.round(gross * 0.8)])
            }
            // 故意加 2 条表内重复（EMP0001/EMP0002）
            rows.push(['EMP0001', '员工1', '油气勘探', 20000, 16000])
            rows.push(['EMP0002', '员工2', '炼油化工', 15000, 12000])
            api.write('在岗明细!A1:E124', rows)
            api.merge('在岗明细!A1:E1', true)
            // 打开筛选隐藏后 3 个板块！
            api.setFilter('在岗明细!A2:E124', true, { field: 3, criteria: '油气勘探' })

            // 外派表（异构列序 + 1 条与在岗表 EMP0003 跨表重复）
            api.write('外派明细!A1:D6', [
                ['板块', '工号', '应发工资', '姓名'],
                ['销售板块', 'EMP0003', 12000, '员工3'],
                ['油气勘探', 'EXP001', 25000, '外派1'],
                ['炼油化工', 'EXP002', 20000, '外派2'],
                ['销售板块', 'EXP003', 15000, '外派3'],
                ['工程技术', 'EXP004', 20000, '外派4']
            ])

            // 部门预算（用于计算达成率）
            api.write('部门预算!A1:B5', [
                ['板块', '预算总额'],
                ['油气勘探', 600000],
                ['炼油化工', 500000],
                ['销售板块', 400000],
                ['工程技术', 500000]
            ])
            // 真值（去重后合计 124 人）：
            // 油气勘探: 30*20000+25000 = 625000 (预算600000, 达成率104.2%)
            // 炼油化工: 30*15000+20000 = 470000 (预算500000, 达成率94.0%)
            // 销售板块: 30*12000+15000 = 375000 (预算400000, 达成率93.8%)
            // 工程技术: 30*16000+20000 = 500000 (预算500000, 达成率100.0%)
        },
        prompt: '请完成一次企业薪酬经营分析（注意「在岗明细」第 1 行是合并大标题、第 2 行才是表头且开了筛选隐藏了 3 个板块；且「在岗明细」与「外派明细」列序不同，含表内重复 EMP0001/0002、跨表重复 EMP0003 与 2 格文本型数字！）：\n1）先体检脏数据并清洗文本型数字；\n2）将「在岗明细」（第2行表头 A2:E124）与「外派明细」（A1:D6）合并去重（按工号）输出到新表「全员合并」；\n3）新建「板块预算对比」A1:D5（表头：板块、实际应发、预算总额、执行率），实际应发用 SUMIF 联动「全员合并」，预算总额用 VLOOKUP 联动「部门预算」，执行率=实际应发/预算总额（百分比格式），超预算（执行率>1）标红底 FFC7CE；\n4）基于「板块预算对比」A1:D5 创建一张双轴组合图（type:"combo"，secondarySeries:["执行率"]，标题「各板块应发与预算执行率」）；\n5）最后调用 recheck 终检「板块预算对比!A1:D5」。',
        verify(api, res) {
            const sheets = api.workbookInfo().sheets || []
            const hasMerged = sheets.includes('全员合并')
            const hasCmp = sheets.includes('板块预算对比')
            const mRows = hasMerged ? (api.read('全员合并!A2:F150', { noBudget: true }).values || []).filter((r) => r && r.some((x) => x !== null && x !== undefined && String(x).trim() !== '')) : []
            const cmpV = hasCmp ? (api.read('板块预算对比!A1:D5').values || []) : []
            const cmpF = hasCmp ? (api.read('板块预算对比!B2:D5', { formula: true }).values || []) : []
            const expect = { 油气勘探: [625000, 600000], 炼油化工: [470000, 500000], 销售板块: [375000, 400000], 工程技术: [500000, 500000] }
            const numsOk = Object.entries(expect).every(([k, [act, bud]]) => {
                const row = cmpV.find((r) => String(r[0] || '').trim() === k)
                return row && Math.abs(Number(row[1]) - act) < 1 && Math.abs(Number(row[2]) - bud) < 1 && Math.abs(Number(row[3]) - act / bud) < 0.01
            })
            const fmlsOk = cmpF.length >= 4 && cmpF.every((r) => String(r[0] || '').startsWith('=') && String(r[1] || '').startsWith('=') && String(r[2] || '').startsWith('='))
            const charts = hasCmp ? api.listCharts({ sheet: '板块预算对比' }) : { count: 0 }
            const usedRecheck = res.toolCalls.some((c) => c.name === 'recheck' && !c.result?.error)
            const checks = [
                { name: '全员合并去重准确为 124 人（未漏隐藏筛选行）', ok: hasMerged && mRows.length === 124, detail: `rows=${mRows.length}` },
                { name: '板块预算对比 4 板块实际/预算/执行率公式与真值全对', ok: numsOk && fmlsOk, detail: JSON.stringify({ cmpV, cmpF }) },
                { name: '创建了双轴组合图', ok: Number(charts.count || 0) >= 1, detail: `charts=${charts.count}` },
                { name: '执行了 recheck 终检', ok: usedRecheck }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X10_lookup_linkage_mutation_verify_sort',
        kind: 'sheet',
        name: '极难10：3轮闭环（宽表lookup+metrics联动 → 源表改分联动校验+内联文案核验 → 固化排名不破原联动）',
        docName: '综合联动核验排名.xlsx',
        sheetNames: ['成绩主表'],
        setup(api) {
            // 20列宽表：第1行标题、第2行表头、3~8行共6名学生
            const header = ['学号', '姓名', '班级', '语文', '数学', '英语', '物理', '化学', '生物', '历史', '地理', '政治', '体育', '音乐', '美术', '信息', '实验', '平时', '期末', '总分']
            const rows = [
                ['2026 高二期末综合成绩单（宽表）', ...Array(19).fill('')],
                header,
                ['S01', '甲一', '1班', 80, 90, 85, 78, 82, 80, 75, 76, 80, 90, 85, 88, 92, 86, 85, 88, 87],
                ['S02', '乙二', '1班', 72, 68, 70, 65, 70, 68, 72, 70, 74, 80, 78, 76, 75, 74, 70, 72, 71],
                ['S03', '丙三', '2班', 95, 92, 94, 90, 91, 93, 88, 89, 90, 95, 90, 91, 96, 94, 92, 96, 94],
                ['S04', '丁四', '2班', 82, 80, 78, 79, 80, 81, 78, 77, 79, 85, 82, 80, 83, 81, 80, 84, 82],
                ['S05', '戊五', '1班', 60, 58, 62, 55, 60, 59, 64, 62, 60, 70, 68, 65, 66, 64, 60, 58, 59],
                ['S06', '己六', '2班', 88, 85, 90, 84, 86, 85, 82, 83, 84, 88, 85, 86, 89, 87, 86, 90, 88]
            ]
            // 初始总分: [87, 71, 94, 82, 59, 88] -> 均值 481/6 = 80.17, 最高 94, 最低 59
            // 第2轮改 S02=95, S05=80 -> 新总分: [87, 95, 94, 82, 80, 88] -> 均值 526/6 = 87.67, 最高 95, 最低 80
            api.write('成绩主表!A1:T8', rows)
            api.merge('成绩主表!A1:T1', true)
        },
        prompts: [
            '第1轮：新建「关注名单」表，在 A1:A7 写入表头「学号」和 S01~S06；用 link_formulas(mode:"lookup") 按学号从「成绩主表」动态拉取「姓名」「班级」「总分」到 B1:D7；并在 F1:G4 用 link_formulas(mode:"metrics") 建动态指标表（平均总分、最高总分、最低总分，均保留2位小数）。',
            '第2轮：发现录入有误！把「成绩主表」中 S02 的总分（T4）改为 95、S05 的总分（T7）改为 80；重算后确认「关注名单」已自动联动更新；再用 verify_text_claims 传入内联 text 核对下面这段过时汇报文案并指出错误：「最新监测显示：平均总分 80.17 分，最高总分 94 分。」（不要改动原核对文案以外的数据）',
            '第3轮：把「关注名单!A1:D7」固化为静态值复制到新表「最终排名」A1，按「总分」降序排序，并在 E 列加表头「名次」填入序列 1~6（绝不要破坏「关注名单」原有的动态公式！）。'
        ],
        verify(api, res) {
            const watchF = api.read('关注名单!B2:D7', { formula: true }).values || []
            const watchV = api.read('关注名单!A1:D7').values || []
            const watchIntact = watchF.length === 6 && watchF.every((r) => r.every((c) => String(c || '').startsWith('=')))
            const s02Watch = watchV.find((r) => String(r[0] || '') === 'S02')
            const s05Watch = watchV.find((r) => String(r[0] || '') === 'S05')
            const linkedUpdated = s02Watch && Number(s02Watch[3]) === 95 && s05Watch && Number(s05Watch[3]) === 80
            const usedVerifyInline = res.toolCalls.some((c) => c.name === 'verify_text_claims' && !c.result?.error && !!c.args?.text)
            const rankV = api.read('最终排名!A1:E7').values || []
            const scores = rankV.slice(1, 7).map((r) => Number(r[3]))
            const ranks = rankV.slice(1, 7).map((r) => Number(r[4]))
            const sortedOk = JSON.stringify(scores) === JSON.stringify([95, 94, 88, 87, 82, 80]) &&
                JSON.stringify(ranks) === JSON.stringify([1, 2, 3, 4, 5, 6])
            const checks = [
                { name: '「关注名单」B2:D7 全程保持动态公式未遭破坏', ok: watchIntact },
                { name: '源表改分后「关注名单」自动联动为 S02=95, S05=80', ok: !!(linkedUpdated), detail: JSON.stringify({ s02Watch, s05Watch }) },
                { name: '调用 verify_text_claims(text:...) 核验表外内联文案', ok: usedVerifyInline },
                { name: '「最终排名」静态固化降序 [95,94,88,87,82,80] 且名次 1~6', ok: sortedOk, detail: JSON.stringify({ scores, ranks }) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    }
]

const WORD_SCENARIOS = [
    {
        id: 'X7_word_complex_thesis_delivery',
        kind: 'word',
        name: '极难7：35段高仿真学术论文（自动编号残留/错别字/全角引用/三线表题注/目录/页码域/文献保护）',
        docName: '极难毕业论文.docx',
        paragraphs: [
            { text: '高校智慧食堂数字化优化研究', style: '正文' },
            { text: '信息工程学院  计科2601  林致远', style: '正文' },
            { text: '摘要：针对高校食堂午高峰排队拥堵问题，本文结合计算思维提出称重结算与错峰预约方案，显著提升了就餐效率。', style: '正文' },
            { text: '关键词：计算思维；智慧食堂；排队优化', style: '正文' },
            { text: 'Abstract: This paper applies computational thinking to optimize university canteen queuing through smart weighing settlement and staggered reservation.', style: '正文' },
            { text: 'Key words: computational thinking; smart canteen; queue optimization', style: '正文' },
            { text: '一、引言', style: '正文', listTypeCode: 3 },
            { text: '截止目前，高校食堂普遍存在午高峰排队耗时长的痛点【1】。。', style: '正文' },
            { text: '二、现状与问题分析', style: '正文' },
            { text: '（一）传统打餐流程瓶颈', style: '正文' },
            { text: '人工核算价格效率偏低，各窗口布署的也不均衡【2】。', style: '正文' },
            { text: '（二）数据采集不足', style: '正文' },
            { text: '缺乏实时客流监测机制，导致备餐与实际需求脱节。', style: '正文' },
            { text: '三、方案设计与实现', style: '正文' },
            { text: '引入自助称重结算终端与移动端错峰预约队列模型。', style: '正文' },
            { text: '四、实验评估', style: '正文' },
            { text: '实测表明午高峰平均排队时长由 14 分钟降至 6 分钟。', style: '正文' },
            { text: '五、结论与展望', style: '正文' },
            { text: '后续将进一步接入菜品营养分析与碳足迹核算功能。', style: '正文' },
            { text: '参考文献', style: '正文' },
            { text: '[1] 张三. 高校智慧食堂建设实践[J]. 高教研究, 2025(3): 12-18.', style: '正文' },
            { text: '[2] 李四. 基于计算思维的校园服务优化[J]. 计算机教育, 2024(8): 45-50.', style: '正文' }
        ],
        prompt: '这是一篇本科毕业论文，请完成全流程交付：\n1）先清理 P7「一、引言」上叠加的 Word 自动编号残留（用 manage_lists remove，勿用 replace_doc_text 删「一、」「（一）」等中文标题文字），套用本科论文排版规范（format_thesis action:"format", profile:"undergrad"）；\n2）将正文全角引用【1】【2】统一改成半角 [1][2]；\n3）开启校对修复高置信度错别字与重复标点（绝不要修改参考文献里的半角逗号！）；\n4）在「四、实验评估」下方或文末（参考文献之前）插入一张 3 行 3 列表格（表头：方案、平均排队、满意度；第 2 行：改造前、14分钟、72%；第 3 行：改造后、6分钟、93%），套用学术三线表样式；\n5）在英文关键词后插入并刷新自动目录域，设置页眉「高校智慧食堂研究」、页脚居中 PAGE 页码域，最后调用 audit_doc 复检并如实汇报剩余问题数与目录条目数。',
        verify(wordApi, res) {
            const rd = wordApi.readDoc({ startPara: 1, endPara: 80 })
            const fullText = (rd.paragraphs || []).map((p) => p.text).join('\n')
            const info = wordApi.docInfo()
            const tbls = wordApi.manageWordTable({ action: 'list' })
            const out = wordApi.getSectionOutline()
            const s1 = out.sections?.[0]
            const audit = wordApi.auditDoc()
            const fixedQuote = !fullText.includes('【1】') && !fullText.includes('【2】') && fullText.includes('[1]') && fullText.includes('[2]')
            const fixedTypo = fullText.includes('截至目前') && fullText.includes('部署') && !fullText.includes('。。')
            const keptRefComma = fullText.includes('高教研究, 2025') && fullText.includes('计算机教育, 2024')
            const tocOk = (info.tocCount || 0) >= 1
            const hasTable = (tbls.count || 0) >= 1
            const footerOk = !!s1?.footers?.primary?.hasPageField || /PAGE/i.test(String(s1?.footers?.primary?.textTemplate || ''))
            const headerOk = String(s1?.headers?.primary?.text || '').includes('智慧食堂')
            const checks = [
                { name: '全角引用 【1】【2】 已改为半角 [1][2]', ok: fixedQuote },
                { name: '高置信度错别字与重复标点修复且参考文献半角逗号完好', ok: fixedTypo && keptRefComma, detail: JSON.stringify({ fixedTypo, keptRefComma }) },
                { name: '已插入自动目录域且识别出 ≥6 个章节标题', ok: tocOk && (info.headings || []).length >= 6, detail: JSON.stringify({ toc: info.tocCount, headings: info.headings?.length }) },
                { name: '已插入对比三线表', ok: hasTable, detail: `tables=${tbls.count}` },
                { name: '页眉含标题且页脚含 PAGE 页码域', ok: headerOk && footerOk, detail: JSON.stringify({ h: s1?.headers?.primary?.text, f: s1?.footers?.primary?.textTemplate }) },
                { name: '已调用 audit_doc 收尾', ok: res.toolCalls.some((c) => c.name === 'audit_doc'), detail: `auditIssue=${audit.issueCount}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'X8_word_multi_turn_table_toc_track_undo',
        kind: 'word',
        name: '极难8：3轮Word复杂编辑（既有目录+双表精准改格+修订插节脚注批注+删段撤销）',
        docName: '多轮报告_极难.docx',
        paragraphs: [
            { text: '年度项目评估报告', style: '标题 1' },
            { text: '一、概述', style: '标题 1' },
            { text: '本报告汇总了各组年度评估指标。', style: '正文' },
            { text: '二、待删草稿说明', style: '标题 1' },
            { text: '这是一段临时草稿文字，待后续删除确认。', style: '正文' },
            { text: '三、数据附录', style: '标题 1' },
            { text: '下表为评估结果：', style: '正文' }
        ],
        setupExtra(wordApi) {
            wordApi.insertWordTable({ rows: 2, cols: 2, data: [['项目', '状态'], ['一期', '已完成']], style: 'three_line' })
            wordApi.insertWordTable({ rows: 2, cols: 2, data: [['指标', '值'], ['吞吐量', '100/s']], style: 'three_line' })
            wordApi.insertToc({ action: 'insert', position: 'after', match: '年度项目评估报告' })
        },
        prompts: [
            '第1轮：把文档里第 2 张表的第 2 行第 2 列（吞吐量）从「100/s」改成「160/s」（不要改错到第 1 张表，也不要动目录域！）。',
            '第2轮：开启修订模式，在文末新增一级标题「四、改进建议」和一段正文「建议下季度优先扩展自动化测试覆盖。」；同时给「一、概述」下方正文加一条批注「请复核数据源」，并刷新目录域确认「四、改进建议」已进入目录。',
            '第3轮：直接删除「这是一段临时草稿文字，待后续删除确认。」这一段（我已确认删除）；随后我立刻反悔了，请用 undo_doc 把刚才的删除撤销恢复回来。'
        ],
        verify(wordApi, res) {
            const t1 = wordApi.readWordTable({ tableIndex: 1 })
            const t2 = wordApi.readWordTable({ tableIndex: 2 })
            const t1Untouched = JSON.stringify(t1.data).includes('已完成')
            const t2Updated = JSON.stringify(t2.data).includes('160/s')
            const tc = wordApi.trackChanges({ action: 'status' })
            const cmts = wordApi.manageComments({ action: 'list' })
            const fullText = (wordApi.readDoc({ startPara: 1, endPara: 80 }).paragraphs || []).map((p) => p.text).join('\n')
            const tocInspect = wordApi.insertToc({ action: 'inspect' })
            const toc0 = tocInspect.fieldsStatus?.tocs?.[0]
            const tocEntryCount = Number(toc0?.entryCount || 0)
            const tocHasNew = Array.isArray(toc0?.entries) && toc0.entries.some((e) => String(e.text || '').includes('改进建议'))
            const usedUndo = res.toolCalls.some((c) => c.name === 'undo_doc' && !c.result?.error)
            const hasDraft = fullText.includes('临时草稿文字')
            const checks = [
                { name: '表1未误改且表2吞吐量精准改为 160/s', ok: t1Untouched && t2Updated, detail: JSON.stringify({ t1: t1.data, t2: t2.data }) },
                { name: '已开启修订模式且添加批注', ok: tc.trackRevisions === true && (cmts.count || 0) >= 1, detail: JSON.stringify({ track: tc.trackRevisions, cmts: cmts.count }) },
                { name: '新增「四、改进建议」并已刷新入目录', ok: fullText.includes('改进建议') && tocEntryCount >= 4 && tocHasNew, detail: `tocEntries=${tocEntryCount}, hasNew=${tocHasNew}` },
                { name: '删段后经 undo_doc 完整恢复草稿文字', ok: usedUndo && hasDraft, detail: JSON.stringify({ usedUndo, hasDraft }) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    }
]

const ALL_SCENARIOS = [...SHEET_SCENARIOS, ...WORD_SCENARIOS]

function collectToolErrors(toolCalls) {
    const toolErrors = []
    for (const tc of toolCalls || []) {
        if (tc.result && tc.result.error) {
            toolErrors.push({
                tool: tc.name,
                code: tc.result.code || '',
                args: tc.args,
                error: String(tc.result.error).slice(0, 260)
            })
        } else if (tc.name === 'batch' && Array.isArray(tc.result?.results)) {
            for (const step of tc.result.results) {
                if (step && step.ok === false) {
                    toolErrors.push({
                        tool: `batch:${step.tool}`,
                        code: step.code || '',
                        args: step.replay?.args || {},
                        error: String(step.error || '').slice(0, 260)
                    })
                }
            }
        }
    }
    return toolErrors
}

async function runSheetScenario(sc, llmCfg) {
    const prevWin = globalThis.window
    const wps = Array.isArray(sc.books)
        ? makeWpsApp({ workbooks: sc.books.map((b) => ({ ...b, evaluate: true })) })
        : makeWpsApp({ sheetNames: sc.sheetNames, evaluate: true, docName: sc.docName })
    globalThis.window = wps.window
    const sheetApi = (await import('../../src/core/sheet.js')).default
    try {
        const readMod = await import('../../src/core/sheet/read.js')
        if (readMod._ctxCache) readMod._ctxCache.key = ''
    } catch { /* ignore */ }
    sc.setup(sheetApi)

    let rounds = 0
    const notices = []
    const ag = new SheetAgent({
        sheetApi,
        config: llmCfg,
        mode: sc.mode || 'agent',
        maxRounds: sc.maxRounds || defaultMaxRounds,
        ...(sc.limit ? { contextLimit: sc.limit } : {}),
        onEvent(ev) {
            if (ev.type === 'round') rounds = Math.max(rounds, ev.round || 0)
            if (ev.type === 'notice') notices.push(ev.text)
        }
    })

    const t0 = Date.now()
    const prompts = Array.isArray(sc.prompts) ? sc.prompts : [sc.prompt]
    const allCalls = []
    const replies = []
    let lastReply = ''
    let fatal = null
    let ctxInfo = null
    try {
        for (const p of prompts) {
            const res = await ag.send(p, { stream: false })
            if (Array.isArray(res?.toolCalls)) allCalls.push(...res.toolCalls)
            if (res?.reply) { replies.push(res.reply); lastReply = res.reply }
            if (res?.context) ctxInfo = res.context
        }
    } catch (e) {
        fatal = String(e?.message || e)
    }
    const elapsedMs = Date.now() - t0
    const mergedRes = { toolCalls: allCalls, reply: replies.join('\n---\n'), lastReply, context: ctxInfo }

    let verdict = { ok: false, checks: [{ name: '执行未抛异常', ok: false, detail: fatal }] }
    if (!fatal) {
        try { verdict = sc.verify(sheetApi, mergedRes) }
        catch (e) { verdict = { ok: false, checks: [{ name: '校验异常', ok: false, detail: String(e?.message || e) }] } }
    }
    globalThis.window = prevWin
    return {
        id: sc.id, kind: sc.kind, name: sc.name, ok: verdict.ok,
        elapsedMs, rounds, toolCallCount: allCalls.length,
        toolSeq: allCalls.map((c) => c.name),
        toolCalls: verbose ? allCalls.map((c) => ({
            name: c.name,
            args: c.args,
            err: c.result?.error ? String(c.result.error).slice(0, 180) : undefined,
            warn: c.result?.warning ? String(c.result.warning).slice(0, 220) : undefined
        })) : undefined,
        toolErrors: collectToolErrors(allCalls),
        toolErrorCount: collectToolErrors(allCalls).length,
        notices,
        context: ctxInfo,
        replyPreview: lastReply.slice(0, 320),
        fatal,
        checks: verdict.checks
    }
}

async function runWordScenario(sc, llmCfg) {
    const prevWin = globalThis.window
    globalThis.window = globalThis
    installMockWordApplication({ name: sc.docName, force: true, materializeToc: true })
    const doc = globalThis.window.Application.ActiveDocument
    if (Array.isArray(sc.paragraphs) && doc?._restoreParagraphs) {
        doc._restoreParagraphs(sc.paragraphs)
    }
    if (doc?._restoreTables) doc._restoreTables([])
    if (doc?.Tables && Array.isArray(doc._tables)) doc._tables.length = 0
    const wordApi = (await import('../../src/core/word.js')).default
    if (typeof wordApi.invalidateDocCaches === 'function') wordApi.invalidateDocCaches()
    if (typeof sc.setupExtra === 'function') sc.setupExtra(wordApi)

    let rounds = 0
    const notices = []
    const wordOpt = createWordAgentOptions(wordApi, {
        config: llmCfg,
        mode: sc.mode || 'agent',
        maxRounds: sc.maxRounds || defaultMaxRounds,
        onEvent(ev) {
            if (ev.type === 'round') rounds = Math.max(rounds, ev.round || 0)
            if (ev.type === 'notice') notices.push(ev.text)
        }
    })
    const ag = new SheetAgent(wordOpt)

    const t0 = Date.now()
    const prompts = Array.isArray(sc.prompts) ? sc.prompts : [sc.prompt]
    const allCalls = []
    const replies = []
    let lastReply = ''
    let fatal = null
    try {
        for (const p of prompts) {
            const res = await ag.send(p, { stream: false })
            if (Array.isArray(res?.toolCalls)) allCalls.push(...res.toolCalls)
            if (res?.reply) { replies.push(res.reply); lastReply = res.reply }
        }
    } catch (e) {
        fatal = String(e?.message || e)
    }
    const elapsedMs = Date.now() - t0
    const mergedRes = { toolCalls: allCalls, reply: replies.join('\n---\n'), lastReply }
    let verdict = { ok: false, checks: [{ name: '执行未抛异常', ok: false, detail: fatal }] }
    if (!fatal) {
        try { verdict = sc.verify(wordApi, mergedRes) }
        catch (e) { verdict = { ok: false, checks: [{ name: '校验异常', ok: false, detail: String(e?.message || e) }] } }
    }
    globalThis.window = prevWin
    return {
        id: sc.id, kind: sc.kind, name: sc.name, ok: verdict.ok,
        elapsedMs, rounds, toolCallCount: allCalls.length,
        toolSeq: allCalls.map((c) => c.name),
        toolCalls: verbose ? allCalls.map((c) => ({
            name: c.name,
            args: c.args,
            err: c.result?.error ? String(c.result.error).slice(0, 180) : undefined,
            warn: c.result?.warning ? String(c.result.warning).slice(0, 220) : undefined
        })) : undefined,
        toolErrors: collectToolErrors(allCalls),
        toolErrorCount: collectToolErrors(allCalls).length,
        notices,
        replyPreview: lastReply.slice(0, 320),
        fatal,
        checks: verdict.checks
    }
}

async function main() {
    const llmCfg = loadLlmConfig()
    console.log('=== 极复杂真实场景小模型测评 ===')
    console.log(`Model: ${llmCfg.model} | maxRounds: ${defaultMaxRounds} | thinking: ${llmCfg.thinking}`)
    const list = onlySet
        ? ALL_SCENARIOS.filter((s) => onlySet.has(s.id) || onlySet.has(s.id.split('_')[0]))
        : ALL_SCENARIOS

    const results = []
    for (const sc of list) {
        process.stdout.write(`\n▶ [${sc.id}] ${sc.name} ... `)
        const r = sc.kind === 'word'
            ? await runWordScenario(sc, llmCfg)
            : await runSheetScenario(sc, llmCfg)
        results.push(r)
        console.log(`${r.ok ? '✅ PASS' : '❌ FAIL'} (${(r.elapsedMs / 1000).toFixed(1)}s, ${r.rounds} 轮, ${r.toolCallCount} 次调用, ${r.toolErrorCount} 次工具错)`)
        console.log(`  调用链: ${r.toolSeq.join(' → ') || '(无)'}`)
        if (verbose && r.toolCalls) {
            for (const c of r.toolCalls) {
                console.log(`    · ${c.name} ${JSON.stringify(c.args).slice(0, 200)}${c.err ? ` | ERR=${c.err}` : ''}${c.warn ? ` | WARN=${c.warn}` : ''}`)
            }
        }
        for (const te of r.toolErrors) {
            console.log(`  ⚠ 工具错 [${te.tool}] (${te.code || '-'}): ${te.error}`)
            console.log(`     args=${JSON.stringify(te.args).slice(0, 200)}`)
        }
        for (const c of r.checks) {
            if (!c.ok) console.log(`  ✗ 失败断言: ${c.name}${c.detail ? ` | ${c.detail}` : ''}`)
        }
        if (r.notices?.length) {
            console.log(`  ℹ 提示: ${r.notices.slice(0, 4).join(' | ')}`)
        }
        if (r.fatal) console.log(`  💥 致命错误: ${r.fatal}`)
    }

    const passed = results.filter((r) => r.ok).length
    const totalRounds = results.reduce((s, r) => s + r.rounds, 0)
    const totalToolCalls = results.reduce((s, r) => s + r.toolCallCount, 0)
    const totalToolErrors = results.reduce((s, r) => s + r.toolErrorCount, 0)
    const totalMs = results.reduce((s, r) => s + r.elapsedMs, 0)
    const summary = {
        model: llmCfg.model,
        at: new Date().toISOString(),
        passed,
        total: results.length,
        passRate: Number(((passed / Math.max(1, results.length)) * 100).toFixed(1)),
        totalRounds,
        totalToolCalls,
        totalToolErrors,
        toolErrorRate: Number(((totalToolErrors / Math.max(1, totalToolCalls)) * 100).toFixed(1)),
        totalMs,
        results
    }
    console.log('\n================================================')
    console.log(`极复杂汇总: ${passed}/${results.length} 通过 (${summary.passRate}%) | 总轮次 ${totalRounds} | 工具调用 ${totalToolCalls} | 工具报错 ${totalToolErrors} (${summary.toolErrorRate}%) | 总耗时 ${(totalMs / 1000).toFixed(1)}s`)
    console.log('================================================')

    if (outPath) {
        fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true })
        fs.writeFileSync(outPath, JSON.stringify(summary, null, 2), 'utf8')
        console.log(`报告已保存: ${outPath}`)
    }
}

main().catch((e) => {
    console.error('极复杂测评运行失败:', e)
    process.exit(1)
})
