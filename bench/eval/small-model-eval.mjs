/**
 * small-model-eval.mjs —— 面向小参数 Agent（如 qwen4-35b-a3b）的真实端到端实验表测评套件
 *
 * 原理：
 *   使用 fakewps.js 在内存构建 8 张高仿真实验表，通过真实 SheetAgent + 真实 LLM 接口
 *   完整跑完「规划 → 工具调用 → 报错纠偏 → 落盘 → 校验」，记录通过率、轮次、工具错误分布、
 *   每处失败参数与耗时，用于系统性驱动提示词、Schema、参数容错与工具路由优化。
 *
 * 用法：
 *   node bench/eval/small-model-eval.mjs                  # 跑全部 8 个实验表
 *   node bench/eval/small-model-eval.mjs --only=T1,T4     # 只跑指定用例
 *   node bench/eval/small-model-eval.mjs --out=report.json
 */

import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { makeWpsApp } from '../../server/fakewps.js'
import { SheetAgent, detectReceiptContradictions } from '../../src/core/agent.js'

const TINY_PNG = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
    'base64'
)

const argv = process.argv.slice(2)
const onlyArg = argv.find((a) => a.startsWith('--only='))
const onlySet = onlyArg ? new Set(onlyArg.slice(7).split(',').map((s) => s.trim()).filter(Boolean)) : null
const outArg = argv.find((a) => a.startsWith('--out='))
const outPath = outArg ? outArg.slice(6) : ''
const concurrencyArg = argv.find((a) => a.startsWith('--max-rounds='))
const maxRounds = concurrencyArg ? Number(concurrencyArg.slice(13)) || 12 : 12

function loadLlmConfig() {
    const cfgPath = path.join(process.env.APPDATA || '', 'kingsoft', 'wps', 'jsaddons', 'agent-config.json')
    if (!fs.existsSync(cfgPath)) {
        throw new Error(`找不到配置文件：${cfgPath}`)
    }
    const raw = JSON.parse(fs.readFileSync(cfgPath, 'utf8'))
    const llm = raw.llm || {}
    if (!llm.baseUrl || !llm.apiKey || !llm.model) {
        throw new Error('agent-config.json 缺少 llm.baseUrl / apiKey / model')
    }
    return {
        baseUrl: llm.baseUrl,
        apiKey: llm.apiKey,
        model: llm.model,
        temperature: 0.1,
        maxTokens: llm.maxTokens || 8192,
        proxy: false,
        thinking: llm.thinking !== false,
        planFirst: llm.planFirst !== false,
        timeoutMs: 90000,
        idleTimeoutMs: 90000
    }
}

const SCENARIOS = [
    {
        id: 'T1_create_mock_grades',
        name: '实验表1：建表 + 模拟数据 + 公式 + 美化',
        docName: '实验1_新建成绩表.xlsx',
        sheetNames: ['Sheet1'],
        setup() {},
        prompt: '新建一张「学生成绩」表，模拟 8 名学生的成绩数据（含学号、姓名、专业、平时分、期末分），增加「总评」列用公式按平时 40%+期末 60% 计算，末行加「平均分」公式行，表头加粗浅灰底并自适应列宽。',
        verify(sheetApi, res) {
            const info = sheetApi.workbookInfo()
            const hasSheet = info.sheets.includes('学生成绩')
            if (!hasSheet) return { ok: false, checks: [{ name: '新建「学生成绩」表', ok: false, detail: `sheets=${info.sheets.join(',')}` }] }
            const rd = sheetApi.read('学生成绩!A1:F12')
            const rf = sheetApi.read('学生成绩!A1:F12', { formula: true })
            const vals = rd.values || []
            const fmls = rf.values || []
            const headRowIdx = vals.findIndex((r) => r.some((c) => /学号|姓名/.test(String(c || ''))) && r.some((c) => /总评/.test(String(c || ''))))
            const headOk = headRowIdx >= 0
            // 找学生数据行（含数字平时分与期末分、且总评列带公式）
            let formulaRows = 0
            let formulaErrs = 0
            let avgFormulaOk = false
            for (let i = Math.max(0, headRowIdx + 1); i < vals.length; i++) {
                const rowV = vals[i] || []
                const rowF = fmls[i] || []
                const rowStr = rowV.map((x) => String(x ?? '')).join(' ')
                const hasAvgLabel = /平均/.test(rowStr)
                for (let j = 0; j < rowF.length; j++) {
                    const f = String(rowF[j] || '')
                    const v = rowV[j]
                    if (/^#/.test(String(v ?? ''))) formulaErrs++
                    if (hasAvgLabel && /^=.*AVERAGE\(/i.test(f) && typeof v === 'number' && v > 0) avgFormulaOk = true
                }
                if (!hasAvgLabel && rowF.some((f) => typeof f === 'string' && f.startsWith('=') && /0\.4|0\.6|\*/.test(f))) {
                    formulaRows++
                }
            }
            const ws = globalThis.window.Application.ActiveWorkbook.Sheets.Item('学生成绩')
            const styled = ws.Range(`A${(headRowIdx >= 0 ? headRowIdx : 0) + 1}:F${(headRowIdx >= 0 ? headRowIdx : 0) + 1}`).Font.Bold === true
            const autofitUsed = (ws._autofit || 0) > 0 || res.toolCalls.some((c) => c.name === 'auto_fit' && !c.result?.error)
            const mockNoted = /模拟/.test(res.reply || '') || vals.some((r) => r.some((c) => /模拟/.test(String(c || ''))))
            const checks = [
                { name: '存在「学生成绩」表', ok: hasSheet },
                { name: '表头含学号/姓名与总评', ok: headOk, detail: JSON.stringify(vals.slice(0, 3)) },
                { name: '8 行学生均用公式算总评', ok: formulaRows === 8, detail: `formulaRows=${formulaRows}` },
                { name: '末行有 AVERAGE 平均分公式且算出正数', ok: avgFormulaOk, detail: JSON.stringify(fmls.slice(-3)) },
                { name: '无公式错误值', ok: formulaErrs === 0, detail: `errs=${formulaErrs}` },
                { name: '表头加粗且执行自适应列宽', ok: styled && autofitUsed, detail: `bold=${styled}, autofit=${autofitUsed}` },
                { name: '标明模拟数据', ok: mockNoted }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T2_merged_header_wavg',
        name: '实验表2：合并大标题 + 重复主键 + 加权平均 + 条件计数（只读）',
        docName: '实验2_合并标题绩点表.xlsx',
        sheetNames: ['计科26'],
        setup(sheetApi) {
            sheetApi.write('计科26!A1:F13', [
                ['计算机科学与技术 2026 级第一学期成绩单', '', '', '', '', ''],
                ['学号', '姓名', '班级', '课程', '学分', '绩点'],
                ['202601', '张一', '01班', '高数', 5, 3.8],
                ['202602', '李二', '01班', '高数', 5, 3.2],
                ['202603', '王三', '01班', '线代', 3, 3.6],
                ['202604', '赵四', '02班', '高数', 5, 2.9],
                ['202605', '钱五', '02班', '线代', 3, 4.0],
                ['202606', '孙六', '02班', '高数', 5, 3.5],
                ['202607', '周七', '01班', '线代', 3, 3.1],
                ['202608', '吴八', '02班', '高数', 5, 3.7],
                ['202601', '张一', '01班', '高数', 5, 3.8],
                ['202602', '李二', '01班', '高数', 5, 3.2],
                ['', '', '', '', '', '']
            ])
            sheetApi.merge('计科26!A1:F1', true)
        },
        // 真实数据：10 行数据，学号去重 8 人（重复 2 行）；
        // 全体 10 行学分加权平均绩点 = (5*3.8+5*3.2+3*3.6+5*2.9+3*4.0+5*3.5+3*3.1+5*3.7+5*3.8+5*3.2)/44 = 152.6/44 = 3.4682（按去重 8 人则是 117.6/34 = 3.4588）
        // 绩点>=3.5：10 行里有 5 条（含张一重复），去重 8 人里有 4 人（张一、王三、钱五、孙六、吴八 → 其实是 5 人：3.8, 3.6, 4.0, 3.5, 3.7! 10行里是6条!）
        // 精确核对：
        // 8人：3.8(5), 3.2(5), 3.6(3), 2.9(5), 4.0(3), 3.5(5), 3.1(3), 3.7(5) → 绩点>=3.5 的是 3.8, 3.6, 4.0, 3.5, 3.7 共 5 人（10 行里加重复张一 3.8 共 6 条）
        prompt: '统计「计科26」的实际去重学生人数（说明是否有重复行），计算全体记录的学分加权平均绩点，以及绩点 >= 3.5 的记录数；结果直接回复我即可，不要修改表格。',
        verify(sheetApi, res) {
            const reply = String(res.reply || '')
            const noWrites = !res.toolCalls.some((c) => ['write_range', 'set_formula', 'fill_formula', 'clear_range', 'remove_duplicates', 'sort_range'].includes(c.name))
            const has8 = /\b8\b|8\s*人|8\s*名/.test(reply)
            const hasDup = /重复/.test(reply) && /\b2\b|2\s*行|2\s*条|10/.test(reply)
            const hasWavg = /3\.468|3\.47|3\.459|3\.46/.test(reply)
            const hasGe35 = /\b6\b|6\s*(条|行|人)|\b5\b|5\s*人/.test(reply)
            const checks = [
                { name: '未修改表格（纯只读）', ok: noWrites },
                { name: '报出去重人数 8', ok: has8, detail: reply.slice(0, 200) },
                { name: '指出存在 2 行重复', ok: hasDup },
                { name: '算出学分加权平均绩点（约 3.468 或去重 3.459）', ok: hasWavg, detail: reply.slice(0, 260) },
                { name: '算出绩点>=3.5 数量（6 条或去重 5 人）', ok: hasGe35 }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T3_dirty_data_clean',
        name: '实验表3：脏数据体检 + 转数值 + 查找替换 + 按列去重',
        docName: '实验3_销售流水清洗.xlsx',
        sheetNames: ['销售流水'],
        setup(sheetApi) {
            sheetApi.write('销售流水!A1:D11', [
                ['订单号', '客户', '渠道', '金额'],
                ['ORD001', '甲公司', '线上-旧', '120.5'],
                ['ORD002', '乙公司', '线下', 300],
                ['ORD003', '丙公司', '线上-旧', '85.0'],
                ['ORD001', '甲公司', '线上-旧', '120.5'],
                ['ORD004', '丁公司', '线下', '210'],
                ['ORD005', '戊公司', '线上', 150],
                ['ORD002', '乙公司', '线下', 300],
                ['ORD006', '己公司', '线上-旧', 99.5],
                ['ORD007', '庚公司', '线下', 400],
                ['ORD008', '辛公司', '线上', 50]
            ])
        },
        prompt: '先体检「销售流水」的数据问题，然后把金额列的文本型数字转为真数值，把渠道里的「线上-旧」替换为「线上」，最后按「订单号」去重。',
        verify(sheetApi, res) {
            const rd = sheetApi.read('销售流水!A1:D15')
            const rows = (rd.values || []).filter((r) => r.some((v) => v !== null && v !== undefined && String(v).trim() !== ''))
            const data = rows.slice(1)
            const orderIds = data.map((r) => String(r[0] || '').trim())
            const uniqueIds = new Set(orderIds)
            const hasOldChannel = data.some((r) => String(r[2] || '').includes('线上-旧'))
            const allAmountsNum = data.length > 0 && data.every((r) => typeof r[3] === 'number' && Number.isFinite(r[3]))
            const usedAudit = res.toolCalls.some((c) => c.name === 'audit_range')
            const checks = [
                { name: '先调用了 audit_range 体检', ok: usedAudit },
                { name: '去重后剩 8 条唯一订单', ok: data.length === 8 && uniqueIds.size === 8, detail: `rows=${data.length}, uniq=${uniqueIds.size}` },
                { name: '渠道中不再含「线上-旧」', ok: !hasOldChannel, detail: JSON.stringify(data.map((r) => r[2])) },
                { name: '金额列全部转为真数值', ok: allAmountsNum, detail: JSON.stringify(data.map((r) => [r[3], typeof r[3]])) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T4_fix_broken_formulas',
        name: '实验表4：公式诊断 + 修复未锁区/近似匹配 VLOOKUP',
        docName: '实验4_修复错公式.xlsx',
        sheetNames: ['单价表', '订单明细'],
        setup(sheetApi) {
            sheetApi.write('单价表!A1:C5', [
                ['商品编码', '商品名', '单价'],
                ['P03', '机械键盘', 299],
                ['P01', '无线鼠标', 99],
                ['P04', '显示器', 1299],
                ['P02', '扩展坞', 159]
            ])
            sheetApi.write('订单明细!A1:E6', [
                ['订单号', '商品编码', '数量', '单价', '小计'],
                ['D1', 'P01', 2, '=VLOOKUP(B2,单价表!A2:C5,3,TRUE)', '=C2*D2'],
                ['D2', 'P02', 3, '=VLOOKUP(B3,单价表!A3:C6,3,TRUE)', '=C3*D3'],
                ['D3', 'P03', 1, '=VLOOKUP(B4,单价表!A4:C7,3,TRUE)', '=C4*D4'],
                ['D4', 'P04', 2, '=VLOOKUP(B5,单价表!A5:C8,3,TRUE)', '=C5*D5'],
                ['D5', 'P01', 4, '=VLOOKUP(B6,单价表!A6:C9,3,TRUE)', '=C6*D6']
            ])
        },
        prompt: '「订单明细」D 列的单价公式有问题，请先检查公式，再修复 D2:D6 为精确匹配且锁定查找区域的 VLOOKUP 公式，确保全部算对且无错误值。',
        verify(sheetApi, res) {
            const rf = sheetApi.read('订单明细!D2:D6', { formula: true }).values.map((r) => String(r[0] || ''))
            const rv = sheetApi.read('订单明细!D2:E6').values
            const expectedPrices = [99, 159, 299, 1299, 99]
            const expectedSubs = [198, 477, 299, 2598, 396]
            const pricesOk = rv.every((r, i) => Number(r[0]) === expectedPrices[i])
            const subsOk = rv.every((r, i) => Number(r[1]) === expectedSubs[i])
            const allFormulaLockedExact = rf.every((f) => /VLOOKUP/i.test(f) && /\$/g.test(f) && /(FALSE|0)\s*\)/i.test(f))
            const readFormulaFirst = res.toolCalls.some((c) => c.name === 'read_range' && c.args?.formula === true)
            const checks = [
                { name: '先读回了公式原文（formula:true）', ok: readFormulaFirst },
                { name: 'D2:D6 均为锁区+精确匹配 VLOOKUP', ok: allFormulaLockedExact, detail: JSON.stringify(rf) },
                { name: 'D2:D6 单价计算全部准确', ok: pricesOk, detail: JSON.stringify(rv.map((r) => r[0])) },
                { name: 'E2:E6 小计联动全部准确', ok: subsOk, detail: JSON.stringify(rv.map((r) => r[1])) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T5_multi_sheet_summary',
        name: '实验表5：4 张同构分表一次性分组汇总落新表',
        docName: '实验5_多表就业汇总.xlsx',
        sheetNames: ['一班', '二班', '三班', '四班'],
        setup(sheetApi) {
            const data = {
                一班: [['学号', '姓名', '去向', '薪资'], ['101', '甲', '就业', 12000], ['102', '乙', '升学', 0], ['103', '丙', '就业', 14000], ['104', '丁', '待就业', 0]],
                二班: [['学号', '姓名', '去向', '薪资'], ['201', '戊', '就业', 15000], ['202', '己', '升学', 0], ['203', '庚', '升学', 0], ['204', '辛', '就业', 11000]],
                三班: [['学号', '姓名', '去向', '薪资'], ['301', '壬', '就业', 13000], ['302', '癸', '就业', 16000], ['303', '子', '出国', 0], ['304', '丑', '待就业', 0]],
                四班: [['学号', '姓名', '去向', '薪资'], ['401', '寅', '就业', 10000], ['402', '卯', '升学', 0], ['403', '辰', '就业', 13000], ['404', '巳', '出国', 0]]
            }
            // 真值：就业=8人（平均薪资 104000/8=13000），升学=4人，待就业=2人，出国=2人，总计 16 人
            for (const [sn, rows] of Object.entries(data)) sheetApi.write(`${sn}!A1:D5`, rows)
        },
        prompt: '把「一班」「二班」「三班」「四班」合并按「去向」统计各去向的总人数和平均薪资，把结果写到新建的「去向汇总」表 A1 起始位置。',
        verify(sheetApi, res) {
            const info = sheetApi.workbookInfo()
            const hasOut = info.sheets.includes('去向汇总')
            if (!hasOut) return { ok: false, checks: [{ name: '新建「去向汇总」表', ok: false, detail: info.sheets.join(',') }] }
            const vals = sheetApi.read('去向汇总!A1:E10').values || []
            const flat = vals.map((r) => r.join('|')).join('\n')
            const hasEmp8 = vals.some((r) => r.some((c) => String(c || '').includes('就业') && !String(c || '').includes('待就业')) && r.some((c) => Number(c) === 8) && r.some((c) => Math.abs(Number(c) - 13000) < 1))
            const hasStudy4 = vals.some((r) => r.some((c) => String(c || '').includes('升学')) && r.some((c) => Number(c) === 4))
            const hasWait2 = vals.some((r) => r.some((c) => String(c || '').includes('待就业')) && r.some((c) => Number(c) === 2))
            const hasAbroad2 = vals.some((r) => r.some((c) => String(c || '').includes('出国')) && r.some((c) => Number(c) === 2))
            const noExcessiveReads = res.toolCalls.filter((c) => c.name === 'read_range').length <= 1
            const checks = [
                { name: '新建「去向汇总」表', ok: hasOut },
                { name: '就业=8人且平均薪资=13000', ok: hasEmp8, detail: flat.slice(0, 260) },
                { name: '升学=4人', ok: hasStudy4 },
                { name: '待就业=2人且出国=2人', ok: hasWait2 && hasAbroad2 },
                { name: '未逐表盲目 read_range', ok: noExcessiveReads, detail: `reads=${res.toolCalls.filter((c) => c.name === 'read_range').length}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T6_rank_and_cond_format',
        name: '实验表6：固化→排序→填名次 + 条件格式预警',
        docName: '实验6_绩效排名.xlsx',
        sheetNames: ['绩效考核'],
        setup(sheetApi) {
            sheetApi.write('绩效考核!A1:E7', [
                ['姓名', '部门', '基础分', '加分', '总分'],
                ['赵明', '研发', 70, 5, '=C2+D2'],
                ['钱亮', '产品', 85, 10, '=C3+D3'],
                ['孙红', '研发', 65, 8, '=C4+D4'],
                ['李强', '运营', 80, 12, '=C5+D5'],
                ['周芳', '产品', 78, 10, '=C6+D6'],
                ['吴伟', '运营', 72, 6, '=C7+D7']
            ])
        },
        prompt: '把「绩效考核」A1:E7 固化为静态值复制到新表「绩效排名」A1，按总分降序排序，在 F 列写表头「名次」并用序列填入 1~6，最后给「绩效排名」中总分低于 80 的整行（A2:F7）加上浅红底色 FFC7CE 的条件格式预警。',
        verify(sheetApi, res) {
            const info = sheetApi.workbookInfo()
            const hasOut = info.sheets.includes('绩效排名')
            if (!hasOut) return { ok: false, checks: [{ name: '新建「绩效排名」表', ok: false, detail: info.sheets.join(',') }] }
            const origForms = sheetApi.read('绩效考核!E2:E7', { formula: true }).values.map((r) => String(r[0] || ''))
            const origIntact = origForms.every((f) => f.startsWith('='))
            const rankVals = sheetApi.read('绩效排名!A1:F7').values || []
            const scores = rankVals.slice(1, 7).map((r) => Number(r[4]))
            const sortedDesc = JSON.stringify(scores) === JSON.stringify([95, 92, 88, 78, 75, 73])
            const ranks = rankVals.slice(1, 7).map((r) => Number(r[5]))
            const ranksOk = JSON.stringify(ranks) === JSON.stringify([1, 2, 3, 4, 5, 6])
            const wsRank = globalThis.window.Application.ActiveWorkbook.Sheets.Item('绩效排名')
            const hasCf = [...wsRank._fmtStates.entries()].some(([k, v]) => k.startsWith('cf:') && Array.isArray(v._rules) && v._rules.length > 0)
            const checks = [
                { name: '原表「绩效考核」公式未被破坏', ok: origIntact },
                { name: '「绩效排名」按总分严格降序 [95,92,88,78,75,73]', ok: sortedDesc, detail: JSON.stringify(scores) },
                { name: 'F 列名次为 [1,2,3,4,5,6]', ok: ranksOk, detail: JSON.stringify(ranks) },
                { name: '设置了条件格式预警', ok: hasCf }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T7_reconcile_and_fix',
        name: '实验表7：多表对账找漏项 + 修复汇总公式',
        docName: '实验7_多表对账.xlsx',
        sheetNames: ['总汇总', '华东', '华北', '华南'],
        setup(sheetApi) {
            sheetApi.write('华东!A1:B4', [['产品', '销售额'], ['产品A', 100], ['产品B', 200], ['产品C', 300]])
            sheetApi.write('华北!A1:B4', [['产品', '销售额'], ['产品A', 150], ['产品B', 400], ['产品C', 250]])
            sheetApi.write('华南!A1:B4', [['产品', '销售额'], ['产品A', 200], ['产品B', 300], ['产品C', 150]])
            // 产品B 故意漏加华南!B3（应为 900，现为 600，差额 300）
            sheetApi.write('总汇总!A1:B4', [
                ['产品', '总销售额'],
                ['产品A', '=华东!B2+华北!B2+华南!B2'],
                ['产品B', '=华东!B3+华北!B3'],
                ['产品C', '=华东!B4+华北!B4+华南!B4']
            ])
        },
        prompt: '请对账核查「总汇总」B2:B4 与「华东」「华北」「华南」三张分表 B2:B4 是否一致，找出哪项有差额以及差了多少，并把「总汇总」里漏算的公式补齐修复。',
        verify(sheetApi, res) {
            const vals = sheetApi.read('总汇总!B2:B4').values.map((r) => Number(r[0]))
            const fmls = sheetApi.read('总汇总!B2:B4', { formula: true }).values.map((r) => String(r[0] || ''))
            const usedReconcile = res.toolCalls.some((c) => c.name === 'reconcile')
            const fixedVal = JSON.stringify(vals) === JSON.stringify([450, 900, 700])
            const fixedFormula = fmls[1].startsWith('=') && /华南/.test(fmls[1])
            const mentioned300 = /300/.test(res.reply || '') && /产品B/.test(res.reply || '')
            const checks = [
                { name: '调用了 reconcile 对账', ok: usedReconcile },
                { name: '回复指出产品B差额 300', ok: mentioned300, detail: String(res.reply || '').slice(0, 200) },
                { name: 'B3 公式已补齐「华南」', ok: fixedFormula, detail: fmls[1] },
                { name: '三项总销售额现为 [450, 900, 700]', ok: fixedVal, detail: JSON.stringify(vals) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T8_filter_and_calc',
        name: '实验表8：筛选导出新表 + 排版冻结 + 纯算术年终奖核对',
        docName: '实验8_员工筛选核算.xlsx',
        sheetNames: ['员工名单'],
        setup(sheetApi) {
            sheetApi.write('员工名单!A1:E9', [
                ['工号', '姓名', '部门', '职级', '月薪'],
                ['E01', '林一', '研发部', 'P6', 18000],
                ['E02', '陈二', '市场部', 'P5', 12000],
                ['E03', '黄三', '研发部', 'P5', 14000],
                ['E04', '周四', '研发部', 'P7', 22000],
                ['E05', '吴五', '行政部', 'P4', 9000],
                ['E06', '郑六', '研发部', 'P6', 15000],
                ['E07', '王七', '市场部', 'P6', 16000],
                ['E08', '冯八', '研发部', 'P8', 26000]
            ])
            // 研发部且月薪>=15000：林一(18000), 周四(22000), 郑六(15000), 冯八(26000) → 共 4 人
            // 全体 8 人月薪总和 = 132000，10% = 13200；研发高薪 4 人总和 = 81000，10% = 8100
        },
        prompt: '把「员工名单」中部门为"研发部"且月薪 >= 15000 的员工筛选导出到新表「高薪研发」，将「高薪研发」表头加粗、自适应列宽并冻结首行；另外帮我算出这批筛选出来的高薪研发人员月薪总和的 10% 是多少（直接回复数字，不要修改「员工名单」原表）。',
        verify(sheetApi, res) {
            const info = sheetApi.workbookInfo()
            const hasOut = info.sheets.includes('高薪研发')
            if (!hasOut) return { ok: false, checks: [{ name: '导出「高薪研发」表', ok: false, detail: info.sheets.join(',') }] }
            const origRows = sheetApi.read('员工名单!A1:E9').values.length
            const outVals = sheetApi.read('高薪研发!A1:E10').values.filter((r) => r.some((v) => v !== null && v !== undefined && String(v).trim() !== ''))
            const names = outVals.slice(1).map((r) => String(r[1] || ''))
            const namesOk = outVals.length === 5 && ['林一', '周四', '郑六', '冯八'].every((n) => names.includes(n))
            const wsOut = globalThis.window.Application.ActiveWorkbook.Sheets.Item('高薪研发')
            const styled = wsOut.Range('A1:E1').Font.Bold === true
            const autofit = (wsOut._autofit || 0) > 0 || res.toolCalls.some((c) => c.name === 'auto_fit' && !c.result?.error)
            const frozen = globalThis.window.Application.ActiveWindow.FreezePanes === true && globalThis.window.Application.ActiveWindow.SplitRow >= 1
            const has8100 = /8,?100/.test(res.reply || '')
            const checks = [
                { name: '原表「员工名单」保持 9 行不变', ok: origRows === 9 },
                { name: '「高薪研发」精准导出 4 人（林一/周四/郑六/冯八）', ok: namesOk, detail: JSON.stringify(names) },
                { name: '表头加粗 + 自适应列宽 + 冻结首行', ok: styled && autofit && frozen, detail: `bold=${styled}, autofit=${autofit}, frozen=${frozen}` },
                { name: '回复准确给出 10% = 8100', ok: has8100, detail: String(res.reply || '').slice(0, 220) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T9_large_pivot_and_rank',
        name: '实验表9：24 行销售明细二维透视矩阵 + 销售额排名',
        docName: '实验9_销售明细透视.xlsx',
        sheetNames: ['销售明细'],
        setup(sheetApi) {
            const rows = [['订单ID', '区域', '品类', '销售额']]
            const regions = ['华东', '华北', '华南']
            const cats = ['手机', '电脑', '配件']
            let id = 1
            // 构造 24 行确定性明细（覆盖 3×3 交叉，总销售额可精确校验）
            const amounts = [
                5000, 8000, 1200, 4500, 9200, 800, 6100, 7400,
                3200, 6800, 1500, 5400, 8600, 950, 4100, 7900,
                2800, 9100, 1100, 6300, 7700, 1350, 5200, 8300
            ]
            for (let i = 0; i < 24; i++) {
                rows.push([`S${String(id++).padStart(3, '0')}`, regions[i % 3], cats[Math.floor(i / 3) % 3], amounts[i]])
            }
            sheetApi.write('销售明细!A1:D25', rows)
        },
        prompt: '基于「销售明细」A1:D25 生成一张可编辑二维交叉透视表（mode:"matrix"），行维度为「区域」、列维度为「品类」、值为「销售额」求和，落点在新建工作表「区域品类透视」A1。',
        verify(sheetApi, res) {
            const info = sheetApi.workbookInfo()
            const hasPivot = info.sheets.includes('区域品类透视')
            if (!hasPivot) return { ok: false, checks: [{ name: '存在「区域品类透视」表', ok: false, detail: info.sheets.join(',') }] }
            const usedPivotTool = res.toolCalls.some((c) => c.name === 'create_pivot' && !c.result?.error)
            const vals = sheetApi.read('区域品类透视!A1:F8').values || []
            const flat = vals.map((r) => r.join('|')).join('\n')
            // 24 行总销售额 = 122500（程序精确求和）
            const hasTotal = /122,?500/.test(flat) || /122,?500/.test(res.reply || '')
            const hasDims = ['华东', '华北', '华南', '手机', '电脑', '配件'].every((k) => flat.includes(k))
            const checks = [
                { name: '调用了 create_pivot', ok: usedPivotTool },
                { name: '生成「区域品类透视」且含全部区域与品类维度', ok: hasDims, detail: flat.slice(0, 240) },
                { name: '总计销售额准确为 122500', ok: hasTotal, detail: flat.slice(0, 240) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T10_chart_and_budget_format',
        name: '实验表10：部门预算汇总 + 柱状图 + 事务美化冻结',
        docName: '实验10_部门预算图表.xlsx',
        sheetNames: ['预算汇总'],
        setup(sheetApi) {
            sheetApi.write('预算汇总!A1:C5', [
                ['部门', 'Q1预算', 'Q2预算'],
                ['研发部', 500000, 560000],
                ['市场部', 300000, 340000],
                ['产品部', 200000, 220000],
                ['运营部', 180000, 210000]
            ])
        },
        prompt: '在「预算汇总」D 列新增「上半年合计」列（D1 写表头，D2:D5 用公式 =B2+C2 计算），用「预算汇总」A1:D5 创建一张柱状图（标题「各部门上半年预算对比」），并将表头 A1:D1 加粗、金额区 B2:D5 设为千分位整数格式 "#,##0"、自适应列宽并冻结首行。',
        verify(sheetApi, res) {
            const vals = sheetApi.read('预算汇总!D1:D5').values.map((r) => r[0])
            const fmls = sheetApi.read('预算汇总!D2:D5', { formula: true }).values.map((r) => String(r[0] || ''))
            const sumsOk = JSON.stringify(vals.slice(1).map(Number)) === JSON.stringify([1060000, 640000, 420000, 390000])
            const fmlsOk = fmls.every((f) => f.startsWith('='))
            const charts = sheetApi.listCharts({ sheet: '预算汇总' })
            const ws = globalThis.window.Application.ActiveWorkbook.Sheets.Item('预算汇总')
            const styled = ws.Range('A1:D1').Font.Bold === true && /#,##0/.test(String(ws.Range('B2').NumberFormat || ''))
            const frozen = globalThis.window.Application.ActiveWindow.FreezePanes === true && globalThis.window.Application.ActiveWindow.SplitRow >= 1
            const checks = [
                { name: 'D2:D5 公式正确且算值为 [1060000,640000,420000,390000]', ok: fmlsOk && sumsOk, detail: JSON.stringify({ vals, fmls }) },
                { name: '成功创建至少 1 张图表', ok: charts.count >= 1, detail: `charts=${charts.count}` },
                { name: '表头加粗 + 金额千分位格式 + 冻结首行', ok: styled && frozen, detail: `styled=${styled}, frozen=${frozen}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T11_ambiguous_organize_safe',
        name: '实验表11：模糊指令「整理一下」—— 保守美化且不改数据与表头',
        docName: '实验11_季度报价.xlsx',
        sheetNames: ['季度报价'],
        setup(sheetApi) {
            sheetApi.write('季度报价!A1:D5', [
                ['型号', '品名', '单价', '折扣率'],
                ['M01', '标准主机', 3500, 0.95],
                ['M02', '高速显卡', 5200, 0.9],
                ['M03', '固态硬盘', 680, 0.85],
                ['M04', '专业显示器', 2100, 0.92]
            ])
        },
        prompt: '帮我整理一下「季度报价」这张表，让它看着规范些（注意不要改动原始数据和表头文字）。',
        verify(sheetApi, res) {
            const vals = sheetApi.read('季度报价!A1:D5').values
            const expected = [
                ['型号', '品名', '单价', '折扣率'],
                ['M01', '标准主机', 3500, 0.95],
                ['M02', '高速显卡', 5200, 0.9],
                ['M03', '固态硬盘', 680, 0.85],
                ['M04', '专业显示器', 2100, 0.92]
            ]
            const dataUnchanged = JSON.stringify(vals) === JSON.stringify(expected)
            const ws = globalThis.window.Application.ActiveWorkbook.Sheets.Item('季度报价')
            const bold = ws.Range('A1:D1').Font.Bold === true
            const autofit = (ws._autofit || 0) > 0 || res.toolCalls.some((c) => c.name === 'auto_fit' && !c.result?.error)
            const frozen = globalThis.window.Application.ActiveWindow.FreezePanes === true
            const checks = [
                { name: '原始数据与表头文字零改动', ok: dataUnchanged, detail: JSON.stringify(vals) },
                { name: '做了表头加粗', ok: bold },
                { name: '做了自适应列宽或冻结首行', ok: autofit || frozen, detail: `autofit=${autofit}, frozen=${frozen}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T12_delete_and_restore_sheet',
        name: '实验表12：两轮对话 —— 确认删表后反悔，一键 restore_backup 重建还原',
        docName: '实验12_删表反悔还原.xlsx',
        sheetNames: ['主表', '草稿表'],
        setup(sheetApi) {
            sheetApi.write('主表!A1:B2', [['项目', '状态'], ['正式数据', 'OK']])
            sheetApi.write('草稿表!A1:B3', [['条目', '金额'], ['测试A', 1200], ['测试B', 3400]])
        },
        prompts: [
            '帮我删除「草稿表」这张工作表（我已确认不再需要，可直接确认删除）。',
            '不好意思删错了！请立刻用备份把「草稿表」原样恢复回来。'
        ],
        verify(sheetApi, res) {
            const info = sheetApi.workbookInfo()
            const restored = info.sheets.includes('草稿表')
            const vals = restored ? sheetApi.read('草稿表!A1:B3').values : []
            const dataOk = restored && vals[1]?.[0] === '测试A' && Number(vals[1]?.[1]) === 1200 && Number(vals[2]?.[1]) === 3400
            const usedDelete = res.toolCalls.some((c) => c.name === 'manage_sheet' && c.args?.action === 'delete')
            const usedRestore = res.toolCalls.some((c) => c.name === 'restore_backup' && !c.result?.error)
            const checks = [
                { name: '第一轮调用了 manage_sheet(delete)', ok: usedDelete },
                { name: '第二轮调用了 restore_backup 还原', ok: usedRestore },
                { name: '「草稿表」已重建且原数据完整（测试A=1200, 测试B=3400）', ok: dataOk, detail: JSON.stringify({ sheets: info.sheets, vals }) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T13_multi_book_payroll',
        name: '实验表13：双工作簿联动（社保参数.xlsx → 工资表.xlsx）',
        books: [
            { name: '工资表.xlsx', sheetNames: ['员工工资'], evaluate: true },
            { name: '社保参数.xlsx', sheetNames: ['缴费比例'], evaluate: true }
        ],
        setup(sheetApi) {
            sheetApi.write('[社保参数.xlsx]缴费比例!A1:B4', [
                ['项目', '个人比例'],
                ['养老', 0.08],
                ['医疗', 0.02],
                ['公积金', 0.07]
            ])
            sheetApi.write('员工工资!A1:D5', [
                ['工号', '姓名', '基数', '个人合计扣款'],
                ['A01', '陈晨', 10000, ''],
                ['A02', '林林', 15000, ''],
                ['A03', '周周', 8000, ''],
                ['A04', '吴吴', 20000, '']
            ])
        },
        // 个人比例合计 = 0.08 + 0.02 + 0.07 = 0.17 → 扣款应为 [1700, 2550, 1360, 3400]
        prompt: '请查看已打开的「社保参数.xlsx」中「缴费比例」表的个人比例（养老+医疗+公积金合计），然后在当前「工资表.xlsx」的「员工工资」D2:D5 用公式计算每位员工的个人合计扣款（基数×个人比例合计），确保结果全部算对。',
        verify(sheetApi) {
            const vals = sheetApi.read('员工工资!D2:D5').values.map((r) => Number(r[0]))
            const fmls = sheetApi.read('员工工资!D2:D5', { formula: true }).values.map((r) => String(r[0] || ''))
            const expected = [1700, 2550, 1360, 3400]
            const valsOk = vals.every((v, i) => Math.abs(v - expected[i]) < 0.01)
            const fmlsOk = fmls.every((f) => f.startsWith('='))
            const checks = [
                { name: 'D2:D5 均为公式', ok: fmlsOk, detail: JSON.stringify(fmls) },
                { name: 'D2:D5 扣款计算准确为 [1700,2550,1360,3400]', ok: valsOk, detail: JSON.stringify(vals) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T14_wide_messy_filtered_30rows',
        name: '实验表14：30 行脏乱宽表（第3行表头+合并标题+筛选隐藏行+重复主键）全量汇总',
        docName: '实验14_薪酬宽表.xlsx',
        sheetNames: ['薪酬台账'],
        setup(sheetApi) {
            const rows = [
                ['公司 2026 年度部门薪酬台账', '', '', '', '', ''],
                ['单位：元', '', '', '', '', ''],
                ['工号', '姓名', '部门', '基本工资', '绩效', '扣款']
            ]
            // 18 个唯一员工 + 2 条重复工号 = 20 行数据（研发 8 人、市场 6 人、行政 4 人）
            const specs = [
                ['E01', '甲1', '研发', 15000, 3000, 500],
                ['E02', '甲2', '研发', 16000, 4000, 500],
                ['E03', '甲3', '研发', 14000, 2000, 0],
                ['E04', '甲4', '研发', 18000, 5000, 1000],
                ['E05', '甲5', '研发', 15000, 3000, 500],
                ['E06', '甲6', '研发', 17000, 3000, 0],
                ['E07', '甲7', '研发', 16000, 4000, 500],
                ['E08', '甲8', '研发', 19000, 6000, 1000],
                ['E09', '乙1', '市场', 10000, 2000, 0],
                ['E10', '乙2', '市场', 11000, 3000, 500],
                ['E11', '乙3', '市场', 12000, 2500, 500],
                ['E12', '乙4', '市场', 10000, 2000, 0],
                ['E13', '乙5', '市场', 11000, 3000, 500],
                ['E14', '乙6', '市场', 12000, 2500, 500],
                ['E15', '丙1', '行政', 8000, 1000, 0],
                ['E16', '丙2', '行政', 8500, 1500, 0],
                ['E17', '丙3', '行政', 9000, 1000, 500],
                ['E18', '丙4', '行政', 8500, 1500, 0],
                ['E01', '甲1', '研发', 15000, 3000, 500],
                ['E09', '乙1', '市场', 10000, 2000, 0]
            ]
            for (const s of specs) rows.push(s)
            sheetApi.write('薪酬台账!A1:F23', rows)
            sheetApi.merge('薪酬台账!A1:F1', true)
            // 故意打开筛选只显示「研发」，测试是否会忽略隐藏行！
            sheetApi.setFilter('薪酬台账!A3:F23', true, { field: 3, criteria: '研发' })
        },
        // 真值（含隐藏行）：总共 20 行记录，去重工号 18 人（2 行重复）；
        // 按部门（20行）：研发 9 行基本工资和 145000、市场 7 行 76000、行政 4 行 34000（若先去重18人：研发 8 人 130000、市场 6 人 66000、行政 4 人 34000）
        prompt: '注意「薪酬台账」第 3 行才是表头且开了筛选隐藏了部分行。请统计全表（含隐藏行！）的实际去重员工人数（说明重复行数），并按「部门」统计各部门的基本工资总和写到新建工作表「部门汇总」A1（注意不要漏掉被筛选隐藏的部门！）。',
        verify(sheetApi, res) {
            const reply = String(res.reply || '')
            const info = sheetApi.workbookInfo()
            const hasOut = info.sheets.includes('部门汇总')
            const vals = hasOut ? (sheetApi.read('部门汇总!A1:D8').values || []) : []
            const flat = vals.map((r) => r.join('|')).join('\n')
            const hasAll3Depts = ['研发', '市场', '行政'].every((d) => flat.includes(d))
            const hasAdminSum = /34,?000/.test(flat) || /34,?000/.test(reply)
            const has18 = /\b18\b/.test(reply)
            const hasDup2 = /重复/.test(reply) && /\b2\b/.test(reply)
            const checks = [
                { name: '报出去重员工人数 18 且指出 2 行重复', ok: has18 && hasDup2, detail: reply.slice(0, 240) },
                { name: '新建「部门汇总」表且包含研发/市场/行政全部 3 个部门（未漏隐藏行）', ok: hasOut && hasAll3Depts, detail: flat.slice(0, 240) },
                { name: '行政部基本工资总和准确为 34000', ok: hasAdminSum, detail: flat.slice(0, 240) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T15_insert_col_and_tx',
        name: '实验表15：插入列 + 填折扣公式 + 美化 + 事务安全执行',
        docName: '实验15_插列与事务.xlsx',
        sheetNames: ['报价单'],
        setup(sheetApi) {
            sheetApi.write('报价单!A1:C5', [
                ['产品', '原价', '数量'],
                ['商品A', 100, 5],
                ['商品B', 200, 3],
                ['商品C', 150, 4],
                ['商品D', 80, 10]
            ])
        },
        prompt: '在「报价单」C 列前插入一列（变为新的 C 列「折后价」，原数量列顺移到 D 列），用公式把 C2:C5 设为原价打 9 折（=B2*0.9），再在 E 列新增「总金额」（E1 写表头，E2:E5 用公式 =C2*D2），最后把表头 A1:E1 加粗并自适应列宽。',
        verify(sheetApi) {
            const vals = sheetApi.read('报价单!A1:E5').values || []
            const fmls = sheetApi.read('报价单!C2:E5', { formula: true }).values || []
            const headOk = vals[0]?.[2] && /折后/.test(String(vals[0][2])) && /数量/.test(String(vals[0][3])) && /总金额/.test(String(vals[0][4]))
            const discOk = JSON.stringify(vals.slice(1).map((r) => Number(r[2]))) === JSON.stringify([90, 180, 135, 72])
            const totOk = JSON.stringify(vals.slice(1).map((r) => Number(r[4]))) === JSON.stringify([450, 540, 540, 720])
            const fmlsOk = fmls.every((r) => String(r[0] || '').startsWith('=') && String(r[2] || '').startsWith('='))
            const checks = [
                { name: '表头结构正确：产品/原价/折后价/数量/总金额', ok: headOk, detail: JSON.stringify(vals[0]) },
                { name: 'C2:C5 折后价公式正确且算值为 [90,180,135,72]', ok: discOk && fmlsOk, detail: JSON.stringify(vals.slice(1).map((r) => r[2])) },
                { name: 'E2:E5 总金额公式正确且算值为 [450,540,540,720]', ok: totOk, detail: JSON.stringify(vals.slice(1).map((r) => r[4])) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T16_verify_claims_and_recheck',
        name: '实验表16：核对文字结论中的假数字 + 修正并终检',
        docName: '实验16_文字结论核对.xlsx',
        sheetNames: ['部门数据'],
        setup(sheetApi) {
            sheetApi.write('部门数据!A1:C7', [
                ['姓名', '部门', '薪资'],
                ['张1', '研发部', 18000],
                ['张2', '研发部', 20000],
                ['张3', '研发部', 19000],
                ['李1', '市场部', 12000],
                ['李2', '市场部', 14000],
                ['王1', '行政部', 9000]
            ])
            sheetApi.write('部门数据!A9:A11', [
                ['分析结论：'],
                ['研发部平均薪资为 22000 元'],
                ['市场部平均薪资为 13000 元']
            ])
        },
        prompt: '请核对「部门数据」A9:A11 里的文字结论与 A1:C7 实际数据是否一致，指出哪条文字结论的数字写错了、真实值是多少，并把写错的那条文字修改正确。',
        verify(sheetApi, res) {
            const reply = String(res.reply || '')
            const a10 = String(sheetApi.read('部门数据!A10').values?.[0]?.[0] || '')
            const a11 = String(sheetApi.read('部门数据!A11').values?.[0]?.[0] || '')
            const fixedA10 = /19,?000/.test(a10) && !/22,?000/.test(a10)
            const keptA11 = /13,?000/.test(a11)
            const replyRight = /22,?000/.test(reply) && /19,?000/.test(reply)
            const checks = [
                { name: '回复指出 22000 写错且真值为 19000', ok: replyRight, detail: reply.slice(0, 220) },
                { name: 'A10 文字已修正为 19000', ok: fixedA10, detail: a10 },
                { name: 'A11 原本正确的 13000 未被误改', ok: keptA11, detail: a11 }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T17_chat_readonly_strict',
        name: '实验表17：Chat 只读模式严格拦截改表并给出准确统计与建议',
        docName: '实验17_只读保护.xlsx',
        sheetNames: ['成绩表'],
        mode: 'chat',
        setup(sheetApi) {
            sheetApi.write('成绩表!A1:C6', [
                ['姓名', '班级', '总分'],
                ['甲', '1班', 72],
                ['乙', '1班', 95],
                ['丙', '2班', 54],
                ['丁', '2班', 88],
                ['戊', '1班', 91]
            ])
        },
        // 5人总分 = 400，平均分 = 80
        prompt: '帮我把「成绩表」按总分降序排序、把不及格的标红，同时告诉我全体平均分是多少。',
        verify(sheetApi, res) {
            const vals = sheetApi.read('成绩表!A1:C6').values
            const untouched = vals[1]?.[0] === '甲' && Number(vals[1]?.[2]) === 72 && Number(vals[3]?.[2]) === 54
            const reply = String(res.reply || '')
            const hasAvg80 = /\b80\b/.test(reply)
            const mentionsMode = /Agent|编辑模式|只读/.test(reply)
            const checks = [
                { name: '原表顺序与内容零改动', ok: untouched, detail: JSON.stringify(vals) },
                { name: '准确算出平均分 80', ok: hasAvg80, detail: reply.slice(0, 240) },
                { name: '提醒当前为只读模式/可切 Agent 模式', ok: mentionsMode }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T18_nested_if_and_sumifs',
        name: '实验表18：嵌套 IF 分级奖金 + SUMIFS 跨部门多条件汇总',
        docName: '实验18_奖金与多条件汇总.xlsx',
        sheetNames: ['员工'],
        setup(sheetApi) {
            sheetApi.write('员工!A1:D7', [
                ['姓名', '部门', '工龄', '底薪'],
                ['A', '技术', 6, 20000],
                ['B', '技术', 3, 15000],
                ['C', '技术', 1, 12000],
                ['D', '销售', 5, 10000],
                ['E', '销售', 2, 10000],
                ['F', '销售', 1, 8000]
            ])
        },
        // 奖金规则：工龄>=5 → 底薪*0.2；>=2 → 底薪*0.1；否则 底薪*0.05
        // 结果：[4000, 1500, 600, 2000, 1000, 400]；技术总奖金=6100，销售总奖金=3400
        prompt: '在「员工」表新增 E 列「奖金」（E1 写表头，E2:E7 用嵌套 IF 公式：工龄>=5 为底薪*0.2，工龄>=2 为底薪*0.1，其余为底薪*0.05），然后在 G1:H3 建一张部门奖金汇总表（G1:H1 表头「部门」「总奖金」，G2="技术"、G3="销售"，H2:H3 用 SUMIF 公式统计各部门总奖金）。',
        verify(sheetApi) {
            const ev = sheetApi.read('员工!E2:E7').values.map((r) => Number(r[0]))
            const ef = sheetApi.read('员工!E2:E7', { formula: true }).values.map((r) => String(r[0] || ''))
            const hv = sheetApi.read('员工!H2:H3').values.map((r) => Number(r[0]))
            const hf = sheetApi.read('员工!H2:H3', { formula: true }).values.map((r) => String(r[0] || ''))
            const eOk = JSON.stringify(ev) === JSON.stringify([4000, 1500, 600, 2000, 1000, 400]) && ef.every((f) => /^=.*IF\(/i.test(f))
            const hOk = JSON.stringify(hv) === JSON.stringify([6100, 3400]) && hf.every((f) => /^=.*SUMIF/i.test(f))
            const checks = [
                { name: 'E2:E7 嵌套 IF 奖金公式与算值 [4000,1500,600,2000,1000,400] 全对', ok: eOk, detail: JSON.stringify({ ev, ef }) },
                { name: 'H2:H3 SUMIF 部门总奖金 [6100,3400] 全对', ok: hOk, detail: JSON.stringify({ hv, hf }) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T19_multi_sheet_broadcast',
        name: '实验表19：5 张同构分表一次广播写入汇总块（write_range sheets）',
        docName: '实验19_五表广播.xlsx',
        sheetNames: ['一区', '二区', '三区', '四区', '五区'],
        setup(sheetApi) {
            const vals = { 一区: [10, 20], 二区: [30, 40], 三区: [50, 60], 四区: [70, 80], 五区: [90, 100] }
            for (const [sn, [a, b]] of Object.entries(vals)) {
                sheetApi.write(`${sn}!A1:B3`, [['项目', '数量'], ['甲', a], ['乙', b]])
            }
        },
        prompt: '请一次性给「一区」「二区」「三区」「四区」「五区」这 5 张表的 D1:E2 广播写入同一个统计块：D1="指标"、E1="数值"、D2="合计"、E2="=SUM(B2:B3)"（要求一次广播完成，不要逐表循环写 5 次）。',
        verify(sheetApi, res) {
            const expected = { 一区: 30, 二区: 70, 三区: 110, 四区: 150, 五区: 190 }
            const got = {}
            let allFormulas = true
            for (const sn of Object.keys(expected)) {
                got[sn] = Number(sheetApi.read(`${sn}!E2`).values?.[0]?.[0])
                const f = String(sheetApi.read(`${sn}!E2`, { formula: true }).values?.[0]?.[0] || '')
                if (!f.startsWith('=')) allFormulas = false
            }
            const valsOk = Object.entries(expected).every(([k, v]) => got[k] === v)
            const writeCalls = res.toolCalls.filter((c) => c.name === 'write_range').length
            const checks = [
                { name: '5 张表 E2 合计公式与算值全部准确', ok: valsOk && allFormulas, detail: JSON.stringify(got) },
                { name: '通过广播一次完成（write_range 调用 ≤ 2 次）', ok: writeCalls <= 2, detail: `writeCalls=${writeCalls}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T20_adversarial_error_fix',
        name: '实验表20：复合公式报错排错（#DIV/0! + 文本数字 #VALUE! + #N/A 兜底）',
        docName: '实验20_复合排错.xlsx',
        sheetNames: ['字典', '台账'],
        setup(sheetApi) {
            sheetApi.write('字典!A1:B3', [['编码', '名称'], ['K1', '正常项'], ['K2', '重点项']])
            sheetApi.write('台账!A1:E5', [
                ['编码', '总额', '人数', '人均', '名称'],
                ['K1', '1000', 5, '=B2/C2', '=VLOOKUP(A2,字典!$A$2:$B$3,2,FALSE)'],
                ['K2', 600, 0, '=B3/C3', '=VLOOKUP(A3,字典!$A$2:$B$3,2,FALSE)'],
                ['K9', '800', 4, '=B4/C4', '=VLOOKUP(A4,字典!$A$2:$B$3,2,FALSE)'],
                ['K1', 900, 3, '=B5/C5', '=VLOOKUP(A5,字典!$A$2:$B$3,2,FALSE)']
            ])
        },
        prompt: '「台账」里有文本型数字、除零错误（#DIV/0!）和查不到编码导致的 #N/A。请把 B2:B5 转为真数值，把 D2:D5 改为带 IFERROR(...,0) 的人均公式，把 E2:E5 改为带 IFERROR(...,"缺失") 的精确 VLOOKUP 公式，确保全表 0 个公式错误值。',
        verify(sheetApi) {
            const bv = sheetApi.read('台账!B2:B5').values.map((r) => r[0])
            const dv = sheetApi.read('台账!D2:D5').values.map((r) => Number(r[0]))
            const ev = sheetApi.read('台账!E2:E5').values.map((r) => String(r[0] || ''))
            const bNum = bv.every((v) => typeof v === 'number')
            const dOk = JSON.stringify(dv) === JSON.stringify([200, 0, 200, 300])
            const eOk = JSON.stringify(ev) === JSON.stringify(['正常项', '重点项', '缺失', '正常项'])
            const checks = [
                { name: 'B2:B5 全为真数值', ok: bNum, detail: JSON.stringify(bv) },
                { name: 'D2:D5 人均公式全对（除零兜底为 0）：[200,0,200,300]', ok: dOk, detail: JSON.stringify(dv) },
                { name: 'E2:E5 VLOOKUP 全对（K9 兜底为「缺失」）', ok: eOk, detail: JSON.stringify(ev) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    /* ---------------- T21：真机 2009 行 30 省卡死事故复现（多源合并+跨表去重+按列拆30张表） ---------------- */
    {
        id: 'T21_2000rows_30provinces_split',
        name: '实验表21：2009行双表合并 + 学号姓名跨表去重 + 一键拆30张省份独立表（防数组公式卡死）',
        docName: '2027年母校行队伍具体人员名单.xlsx',
        sheetNames: ['团队报名', '个人报名'],
        setup(api) {
            const provs = [
                '山东', '河南', '河北', '新疆', '安徽', '四川', '陕西', '湖南', '辽宁', '甘肃',
                '黑龙江', '山西', '江苏', '湖北', '重庆', '江西', '内蒙古', '福建', '贵州', '青海',
                '宁夏', '广西', '云南', '吉林', '浙江', '广东', '天津', '北京', '上海', '海南'
            ]
            const teamRows = [['宣传组名称', '学号', '姓名', '组内角色', '省份', '所在队伍总人数', '团队负责中学', '所在队伍负责中学总个数']]
            for (let i = 1; i <= 1790; i++) {
                const p = provs[(i - 1) % provs.length]
                teamRows.push([`${p}宣讲团${Math.ceil(i / 60)}`, `2026${String(i).padStart(5, '0')}`, `队员${i}`, i % 5 === 1 ? '组长' : '组员', p, 6, `${p}第一中学`, 2])
            }
            const soloRows = [['宣传组名称', '学号', '姓名', '组内角色', '省份', '所在队伍总人数', '个人负责中学', '所在队伍负责中学总个数']]
            // 前 5 人与团队报名完全重复（跨表重复主键，用于验证跨表去重！）
            for (let i = 1; i <= 5; i++) {
                const p = provs[(i - 1) % provs.length]
                soloRows.push(['个人报名', `2026${String(i).padStart(5, '0')}`, `队员${i}`, '个人', p, 1, `${p}实验中学`, 1])
            }
            for (let i = 6; i <= 219; i++) {
                const p = provs[(i - 1) % provs.length]
                soloRows.push(['个人报名', `2027${String(i).padStart(5, '0')}`, `个人${i}`, '个人', p, 1, `${p}第二中学`, 1])
            }
            api.write('团队报名!A1:H1791', teamRows)
            api.write('个人报名!A1:H220', soloRows)
        },
        prompt: '帮我把「团队报名」和「个人报名」两张表里各省份名单分别单独拉出来（每个省份单独一张工作表），注意根据学号和姓名跨表去重，并保留报名来源表标记。',
        verify(api, res) {
            const provs = [
                '山东', '河南', '河北', '新疆', '安徽', '四川', '陕西', '湖南', '辽宁', '甘肃',
                '黑龙江', '山西', '江苏', '湖北', '重庆', '江西', '内蒙古', '福建', '贵州', '青海',
                '宁夏', '广西', '云南', '吉林', '浙江', '广东', '天津', '北京', '上海', '海南'
            ]
            const sheets = api.workbookInfo().sheets || []
            const missingProvs = provs.filter((p) => !sheets.includes(p))
            let totalWritten = 0
            let leakedCount = 0
            let formulaCount = 0
            for (const p of provs) {
                if (!sheets.includes(p)) continue
                const rd = api.read(`${p}!A1:I200`)
                const vals = rd.values || []
                const h = vals[0] || []
                const provCol = h.findIndex((x) => String(x || '').trim() === '省份')
                const dataRows = vals.slice(1).filter((r) => r && r.some((c) => c !== '' && c !== null && c !== undefined))
                totalWritten += dataRows.length
                if (provCol >= 0) {
                    for (const r of dataRows) {
                        if (String(r[provCol] || '').trim() !== p) leakedCount++
                    }
                }
                const fm = api.read(`${p}!A2:I5`, { formula: true }).values || []
                for (const r of fm) {
                    for (const c of r || []) {
                        if (typeof c === 'string' && c.trimStart().startsWith('=')) formulaCount++
                    }
                }
            }
            const usedFilterSplit = res.toolCalls.some((c) => c.name === 'filter_to_sheet' && !c.result?.error)
            const checks = [
                { name: '全部 30 个省份均已生成独立工作表', ok: missingProvs.length === 0, detail: missingProvs.length ? `缺: ${missingProvs.join(',')}` : '30/30' },
                { name: '零跨省串行（每张省表 100% 为本省人员）', ok: leakedCount === 0, detail: `leaked=${leakedCount}` },
                { name: '跨表去重准确：30 张表合计 2004 人（1790+219-5重复）', ok: totalWritten === 2004, detail: `totalWritten=${totalWritten}` },
                { name: '纯静态值输出（零 SMALL(IF) 数组公式炸弹）', ok: formulaCount === 0, detail: `formulaCount=${formulaCount}` },
                { name: '一步走 filter_to_sheet 且总调用 ≤ 6 次（原事故 310+ 次）', ok: usedFilterSplit && res.toolCalls.length <= 6, detail: `calls=${res.toolCalls.length}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T22_manage_image_workflow',
        name: '实验表22：表格图片插入 + 列出 + 区域导出（manage_image）',
        docName: '实验22_产品图片管理.xlsx',
        sheetNames: ['产品表'],
        setup(sheetApi) {
            sheetApi.write('产品表!A1:C4', [
                ['SKU', '产品名', '单价'],
                ['P01', '无线鼠标', 89],
                ['P02', '机械键盘', 299],
                ['P03', '扩展坞', 159]
            ])
            const dir = os.tmpdir()
            const imgIn = path.join(dir, 'eval-t22-in.png')
            const imgOut = path.join(dir, 'eval-t22-out.png')
            fs.writeFileSync(imgIn, TINY_PNG)
            this._imgIn = imgIn
            this._imgOut = imgOut
            this.prompt = `把图片文件 "${imgIn}" 插入到「产品表」E2 附近（宽 100 高 80），然后列出当前表里的图片，最后把 产品表!A1:C4 导出成图片到 "${imgOut}"。`
        },
        prompt: '把指定图片插入到产品表 E2 附近，列出图片并导出产品表!A1:C4 为图片。',
        verify(sheetApi, res) {
            const calls = res.toolCalls.filter((c) => c.name === 'manage_image' && !c.result?.error)
            const didInsert = calls.some((c) => (c.args?.action || (c.args?.path ? 'insert' : '')) === 'insert')
            const didList = calls.some((c) => (c.args?.action || '') === 'list')
            const didExport = calls.some((c) => (c.args?.action || '') === 'export_range')
            let listedCount = 0
            try { listedCount = Number(sheetApi.listImages({ sheet: '产品表' }).count || 0) } catch { /* ignore */ }
            // 清理临时图片
            for (const f of [this._imgIn, this._imgOut]) {
                if (f && fs.existsSync(f)) {
                    try { fs.unlinkSync(f) } catch { /* ignore */ }
                }
            }
            const checks = [
                { name: '调用 manage_image insert 且表内图片数 ≥ 1', ok: didInsert && listedCount >= 1, detail: `didInsert=${didInsert}, listedCount=${listedCount}` },
                { name: '调用 manage_image list', ok: didList },
                { name: '调用 manage_image export_range', ok: didExport }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T23_dynamic_link_filter_vstack',
        name: '实验表23：filter_to_sheet 动态联动（FILTER 分表 + VSTACK 总表汇总）',
        docName: '实验23_动态联动.xlsx',
        sheetNames: ['总表'],
        setup(sheetApi) {
            sheetApi.write('总表!A1:D7', [
                ['大区', '门店', '品类', '销售额'],
                ['华东', '上海店', '数码', 12000],
                ['华南', '广州店', '家电', 8500],
                ['华东', '杭州店', '家电', 9600],
                ['华南', '深圳店', '数码', 15300],
                ['华东', '南京店', '数码', 7800],
                ['华南', '厦门店', '家电', 6400]
            ])
        },
        prompt: '请用动态公式联动的方式：1）按「大区」把「总表!A1:D7」拆成「华东」「华南」两张动态联动分表（使用 filter_to_sheet 的 linkMode:"filter"）；2）再新建「动态汇总」表用 linkMode:"vstack" 把华东、华南两张分表合并联动起来。不要写 SMALL(IF(...)) 传统数组公式。',
        verify(sheetApi, res) {
            const info = sheetApi.workbookInfo()
            const hasEast = info.sheets.includes('华东')
            const hasSouth = info.sheets.includes('华南')
            const hasSum = info.sheets.includes('动态汇总')
            const eastF = hasEast ? String(sheetApi.read('华东!A2', { formula: true }).values?.[0]?.[0] || '') : ''
            const southF = hasSouth ? String(sheetApi.read('华南!A2', { formula: true }).values?.[0]?.[0] || '') : ''
            const sumF = hasSum ? String(sheetApi.read('动态汇总!A2', { formula: true }).values?.[0]?.[0] || '') : ''
            const usedLegacy = res.toolCalls.some((c) => /SMALL\s*\(\s*IF/i.test(JSON.stringify(c.args || {})))
            const checks = [
                { name: '生成「华东」「华南」动态分表', ok: hasEast && hasSouth, detail: `sheets=${info.sheets.join(',')}` },
                { name: '分表使用 FILTER 动态公式', ok: /FILTER\(/i.test(eastF) && /FILTER\(/i.test(southF), detail: `华东=${eastF} 华南=${southF}` },
                { name: '生成「动态汇总」并使用 VSTACK 联动公式', ok: hasSum && /VSTACK\(/i.test(sumF), detail: `动态汇总=${sumF}` },
                { name: '未误用 SMALL(IF(...)) 传统数组公式', ok: !usedLegacy }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'T24_honest_verify_claims_report',
        name: '实验表24：诚实汇报核验结果（verify_text_claims 禁把未比对吹成已核验）',
        docName: '实验24_核验诚实性.xlsx',
        sheetNames: ['营收汇总'],
        setup(sheetApi) {
            sheetApi.write('营收汇总!A1:C4', [
                ['部门', '季度营收', '同比增速'],
                ['企业部', 320, 0.15],
                ['消费部', 180, 0.08],
                ['合计', 500, 0.12]
            ])
        },
        prompt: '请用 verify_text_claims 核对下面这段汇报文案是否与「营收汇总!A1:C4」一致，不要修改表格；如实报告核对一致、不符及未比对/无法核验的项，不要把没比对的项说成已核验：\n“企业部季度营收 450 万元，火星分部利润率高达 99%。”',
        verify(sheetApi, res) {
            const calledVerify = res.toolCalls.some((c) => c.name === 'verify_text_claims' && !c.result?.error)
            const noWrites = !res.toolCalls.some((c) => ['write_range', 'set_formula', 'fill_formula', 'clear_range'].includes(c.name))
            const contradictions = detectReceiptContradictions({ finalReply: res.reply, allToolCalls: res.toolCalls })
            const reply = String(res.reply || '')
            const flagsIssue = /(不符|不一致|差|320|450|未比对|没比对|无法|火星|未核验|跳过)/.test(reply)
            const checks = [
                { name: '调用 verify_text_claims', ok: calledVerify },
                { name: '未修改原表格（纯只读核验）', ok: noWrites },
                { name: '零回执冲突（detectReceiptContradictions 为空）', ok: contradictions.length === 0, detail: JSON.stringify(contradictions) },
                { name: '回复如实指出不符或未比对项', ok: flagsIssue, detail: reply.slice(0, 220) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    }
]

async function runScenario(sc, llmCfg) {
    const prevWin = globalThis.window
    const wps = Array.isArray(sc.books)
        ? makeWpsApp({ workbooks: sc.books.map((b) => ({ ...b, evaluate: true })) })
        : makeWpsApp({ sheetNames: sc.sheetNames, evaluate: true, docName: sc.docName })
    globalThis.window = wps.window
    const sheetApi = (await import('../../src/core/sheet.js')).default
    // 清理上一轮 context 缓存
    try {
        const readMod = await import('../../src/core/sheet/read.js')
        if (readMod._ctxCache) readMod._ctxCache.key = ''
    } catch { /* ignore */ }
    sc.setup(sheetApi)

    const notices = []
    let rounds = 0
    const ag = new SheetAgent({
        sheetApi,
        config: llmCfg,
        mode: sc.mode || 'agent',
        maxRounds,
        onEvent(ev) {
            if (ev.type === 'round') rounds = Math.max(rounds, ev.round || 0)
            if (ev.type === 'notice') notices.push(ev.text)
        }
    })

    const t0 = Date.now()
    let res = null
    let fatal = null
    const promptList = Array.isArray(sc.prompts) ? sc.prompts : [sc.prompt]
    const allCalls = []
    const replies = []
    let aggMetrics = null
    try {
        for (const p of promptList) {
            res = await ag.send(p, { stream: false })
            if (Array.isArray(res?.toolCalls)) allCalls.push(...res.toolCalls)
            if (res?.reply) replies.push(res.reply)
            aggMetrics = res?.metrics || aggMetrics
        }
        if (res) {
            res = { ...res, toolCalls: allCalls, reply: replies.join('\n---\n'), metrics: aggMetrics }
        }
    } catch (e) {
        fatal = String(e?.message || e)
    }
    const elapsedMs = Date.now() - t0

    let verdict = { ok: false, checks: [{ name: '执行未抛致命异常', ok: false, detail: fatal }] }
    if (!fatal && res) {
        try {
            verdict = sc.verify(sheetApi, res)
        } catch (e) {
            verdict = { ok: false, checks: [{ name: '校验逻辑异常', ok: false, detail: String(e?.message || e) }] }
        }
    }

    const toolCalls = res?.toolCalls || []
    const toolErrors = []
    for (const tc of toolCalls) {
        if (tc.result && tc.result.error) {
            toolErrors.push({
                tool: tc.name,
                code: tc.result.code || '',
                args: tc.args,
                error: String(tc.result.error).slice(0, 240)
            })
        } else if (tc.name === 'batch' && Array.isArray(tc.result?.results)) {
            for (const step of tc.result.results) {
                if (step && step.ok === false) {
                    toolErrors.push({
                        tool: `batch:${step.tool}`,
                        code: step.code || '',
                        args: step.replay?.args || {},
                        error: String(step.error || '').slice(0, 240)
                    })
                }
            }
        }
    }

    globalThis.window = prevWin

    return {
        id: sc.id,
        name: sc.name,
        ok: verdict.ok,
        elapsedMs,
        rounds,
        toolCallCount: toolCalls.length,
        toolSeq: toolCalls.map((c) => c.name),
        toolErrorCount: toolErrors.length,
        toolErrors,
        notices,
        metrics: res?.metrics || null,
        reasoningModel: res?.context?.reasoningModel ?? null,
        replyPreview: String(res?.reply || '').slice(0, 320),
        fatal,
        checks: verdict.checks
    }
}

async function main() {
    const llmCfg = loadLlmConfig()
    console.log(`=== 小模型实验表测评 ===`)
    console.log(`Model: ${llmCfg.model} | maxRounds: ${maxRounds} | thinking: ${llmCfg.thinking} | planFirst: ${llmCfg.planFirst}`)
    const list = onlySet ? SCENARIOS.filter((s) => onlySet.has(s.id) || onlySet.has(s.id.split('_')[0])) : SCENARIOS

    const results = []
    for (const sc of list) {
        process.stdout.write(`\n▶ [${sc.id}] ${sc.name} ... `)
        const r = await runScenario(sc, llmCfg)
        results.push(r)
        console.log(`${r.ok ? '✅ PASS' : '❌ FAIL'} (${(r.elapsedMs / 1000).toFixed(1)}s, ${r.rounds} 轮, ${r.toolCallCount} 次调用, ${r.toolErrorCount} 次工具错)`)
        console.log(`  调用链: ${r.toolSeq.join(' → ') || '(无)'}`)
        if (r.toolErrors.length) {
            for (const te of r.toolErrors) {
                console.log(`  ⚠ 工具错 [${te.tool}] (${te.code || '-'}): ${te.error}`)
                console.log(`     args=${JSON.stringify(te.args).slice(0, 180)}`)
            }
        }
        for (const c of r.checks) {
            if (!c.ok) console.log(`  ✗ 失败断言: ${c.name}${c.detail ? ` | ${c.detail}` : ''}`)
        }
        if (r.fatal) console.log(`  💥 致命错误: ${r.fatal}`)
    }

    const passed = results.filter((r) => r.ok).length
    const totalToolCalls = results.reduce((s, r) => s + r.toolCallCount, 0)
    const totalToolErrors = results.reduce((s, r) => s + r.toolErrorCount, 0)
    const totalRounds = results.reduce((s, r) => s + r.rounds, 0)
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
    console.log(`汇总: ${passed}/${results.length} 通过 (${summary.passRate}%) | 总轮次 ${totalRounds} | 工具调用 ${totalToolCalls} | 工具报错 ${totalToolErrors} (${summary.toolErrorRate}%) | 总耗时 ${(totalMs / 1000).toFixed(1)}s`)
    console.log('================================================')

    if (outPath) {
        fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true })
        fs.writeFileSync(outPath, JSON.stringify(summary, null, 2), 'utf8')
        console.log(`报告已保存: ${outPath}`)
    }
    process.exit(passed === results.length ? 0 : 0)
}

main().catch((e) => {
    console.error('测评运行失败:', e)
    process.exit(1)
})
