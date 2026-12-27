/**
 * bench/word-real-sim.mjs —— WPS 文字（Word）真实环境模拟、破坏性/边界压测与全链路自测套件
 *
 * 模拟真实环境中单元测试容易遗漏的 7 大维度：
 *   [A] 真实学术长文档（200+ 段、混排中英文、网页残留样式、假目录、双向文献引用、合并单元格表格、脚注/题注/分节页眉页脚）
 *   [B] 党政机关公文（GB/T 9704）一键排版与正式文体校对
 *   [C] 合同/申报书模板智能填槽（混合占位符、全半角下划线、冒号后、表格右/下邻格、书签重建、导出 PDF）
 *   [D] 修订模式（Track Changes）+ 校对自动修复 + 批注协作 + 重叠匹配 + 多步撤销
 *   [E] 恶劣/旧版 WPS Writer COM 宿主模拟（Style 为对象、直接写 para.Range.Text 会合并段、缺 Replies.Add/Bookmarks.Exists/SaveAs2/AcceptAllRevisions、Font.NameFarEast/LineNumbering 抛错、Selection 带 \r\u0007、空文档等）
 *   [F] 真实 server/server.js + 双端 WebSocket（ET 表格 + WPS 文字）+ REST API 全端点 + 跨应用 pull_sheet_data
 *   [G] 真实 SheetAgent 多轮流式循环（SSE、工具路由单调扩展、dedupeReads、Chat 全 36 工具零写入硬拦截、高危确认、batch 事务回滚、参数容错与对抗输入）
 */

import http from 'node:http'
import { spawn } from 'node:child_process'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = resolve(__dirname, '..')
const require = createRequire(import.meta.url)

// Node 24 has global WebSocket; fall back to 'ws' if needed
if (typeof globalThis.WebSocket === 'undefined') {
    globalThis.WebSocket = require('ws')
}
globalThis.window = globalThis

const { installMockWordApplication, installMockApplication, createMockWordDocument } = await import('../src/core/wps-mock.js')
const wordApi = (await import('../src/core/word.js')).default
const sheetApi = (await import('../src/core/sheet.js')).default
const {
    WORD_TOOL_SCHEMAS, WORD_TOOL_NAMES, createWordAgentOptions, createWordToolRunner,
    isWordReadOnlyTool, isWordDestructiveCall, selectWordTools
} = await import('../src/core/word-tools.js')
const { SheetAgent, dedupeReads } = await import('../src/core/agent.js')
const { BridgeClient } = await import('../src/core/bridge.js')

let pass = 0
let fail = 0
const failures = []

function ck(name, cond, detail = '') {
    if (cond) {
        pass++
        console.log(`  ✓ ${name}`)
    } else {
        fail++
        const msg = detail ? `${name} — ${detail}` : name
        failures.push(msg)
        console.log(`  ✗ ${msg}`)
    }
}

async function ckThrows(name, fn, expectedCode) {
    try {
        await fn()
        ck(name, false, `expected throw(${expectedCode || 'any'}) but succeeded`)
    } catch (e) {
        if (!expectedCode || e?.code === expectedCode) {
            ck(name, true)
        } else {
            ck(name, false, `expected code=${expectedCode}, got code=${e?.code} msg=${e?.message}`)
        }
    }
}

/* ============================================================================
 * [A] 真实学术长文档全流程压测（200+ 段）
 * ============================================================================ */
console.log('\n[A] 学术长文档全流程压测（200+ 段）')
{
    const mock = installMockWordApplication({ force: true })
    const doc = mock.app.ActiveDocument
    const thesisSeed = [
        ['面向高校食堂场景的多模态排队预测系统研究', '普通(网站)', 0],
        ['目  录', '普通(网站)', 0],
        ['1  绪论', '正文', 0],
        ['1.1  研究背景', '正文', 0],
        ['2  系统设计', '正文', 0],
        ['3  实验与结论', '正文', 0],
        ['1 绪论', '普通(网站)', 0],
        ['1.1 研究背景', '普通(网站)', 0],
        ['近年来，高校食堂高峰期排队拥堵问题日益突出[1]，传统人工巡检效率偏低，难以满足精细化运营需求。本文围绕这一实际问题展开研究，并在多个校区进行了实证分析[2][4]。', '普通(网站)', 0],
        ['2 系统设计', '正文', 0],
        ['2.1 数据采集模块', '正文', 0]
    ]
    for (let i = 1; i <= 185; i++) {
        thesisSeed.push([`第${i}条实验观测记录：在上午 11:${String(i % 60).padStart(2, '0')} 时段，窗口 ${i % 8 + 1} 的平均排队人数为 ${10 + (i % 15)} 人，吞吐率为 ${(1.2 + (i % 5) * 0.1).toFixed(1)} 人/分钟。`, '普通(网站)', 0])
        if (i % 45 === 0) thesisSeed.push(['', '正文', 0], ['', '正文', 0])
    }
    thesisSeed.push(
        ['3 实验与结论', '正文', 0],
        ['综合上述 185 组实测数据（均值约为 17.3 人），模型在高峰期预测误差控制在 8% 以内[3]。', '正文', 0],
        ['参考文献', '正文', 0],
        ['[1] 张明. 高校后勤信息化研究[J]. 现代教育技术, 2024.', '正文', 0],
        ['[2] 李华. 计算机视觉在客流统计中的应用[J]. 自动化学报, 2025.', '正文', 0],
        ['[3] Smith J. Queue Modeling in Smart Campus[C]. IEEE, 2025.', '正文', 0],
        ['[5] 王五. 未被引用的孤立文献条目[M]. 清华大学出版社, 2023.', '正文', 0]
    )
    doc._restoreParagraphs(thesisSeed.map(([text, style, level]) => ({ text, style, level })))

    const aud0 = wordApi.auditDoc()
    ck('A1 体检检出网页残留样式(dirtyStyles)', (aud0.issues.dirtyStyles || []).length >= 5, `count=${aud0.issues.dirtyStyles?.length}`)
    ck('A2 体检检出伪文本目录(fakeTocParagraphs)', (aud0.issues.fakeTocParagraphs || []).length >= 3, JSON.stringify(aud0.issues.fakeTocParagraphs))
    ck('A3 体检检出悬空引用[4]与未引文献[5]',
        (aud0.issues.danglingCitations || []).includes(4) && (aud0.issues.uncitedReferences || []).includes(5),
        JSON.stringify({ d: aud0.issues.danglingCitations, u: aud0.issues.uncitedReferences }))
    ck('A4 体检检出多处连续空行', (aud0.issues.consecutiveEmptyParagraphs || []).length >= 3)

    // 分页读完 200+ 段
    let cursor = 1
    let pages = 0
    let seenCount = 0
    while (pages < 10) {
        const pg = wordApi.readDoc({ startPara: cursor, maxChars: 6000 })
        pages++
        seenCount += pg.paragraphs.length
        if (!pg.hasMore) break
        cursor = pg.nextStartPara
    }
    ck('A5 长文档分页读取完整不重不漏', pages >= 2 && seenCount === wordApi.docInfo().paragraphs, `pages=${pages} seen=${seenCount} total=${wordApi.docInfo().paragraphs}`)

    // 原位提升标题并清洗网页样式（不增删段）
    const origParas = wordApi.docInfo().paragraphs
    wordApi.formatParagraphs({ match: '1 绪论', headingLevel: 1 })
    wordApi.formatParagraphs({ match: '1.1 研究背景', headingLevel: 2 })
    wordApi.formatParagraphs({ match: '2 系统设计', headingLevel: 1 })
    wordApi.formatParagraphs({ match: '2.1 数据采集模块', headingLevel: 2 })
    wordApi.formatParagraphs({ match: '3 实验与结论', headingLevel: 1 })
    wordApi.formatParagraphs({ match: '参考文献', headingLevel: 1 })
    // 清洗正文网页样式
    wordApi.formatParagraphs({ section: '1.1 研究背景', scope: 'body', style: '正文' })
    wordApi.formatParagraphs({ section: '2.1 数据采集模块', scope: 'body', style: '正文' })
    wordApi.formatParagraphs({ match: '面向高校食堂场景的多模态排队预测系统研究', style: '正文' })
    wordApi.formatParagraphs({ match: '目  录', headingLevel: 1 })
    ck('A6 原位升级标题+清洗网页样式未增删段落', wordApi.docInfo().paragraphs === origParas)

    // 插入分节符 + 独立页眉页脚 + 目录域 + 三线表 + 脚注 + 套用 thesis 预设
    wordApi.insertBreak({ type: 'section_next', position: 'before', match: '1 绪论' })
    wordApi.manageHeaderFooter({ action: 'set', target: 'header', section: 2, text: '高校食堂多模态排队预测系统研究', align: 'center', borderBottom: true })
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 2, pageNumberFormat: 'page_of_total', startNumber: 1 })
    const tocR = wordApi.insertToc({ action: 'insert', position: 'after', match: '目  录', upperLevel: 1, lowerLevel: 3, rightAlignPageNumbers: true, tabLeader: 'dots' })
    const tblR = wordApi.insertWordTable({
        headers: ['模型', 'MAE', 'RMSE', 'R²'],
        data: [['ARIMA', '3.42', '4.18', '0.84'], ['LSTM', '1.85', '2.31', '0.93'], ['Multimodal-Net', '1.12', '1.46', '0.97']],
        stylePreset: 'three_line',
        caption: '不同预测模型对比实验结果',
        colWidths: [4.5, 3, 3, 3],
        widthUnit: 'cm'
    })
    wordApi.manageNotes({ action: 'add', type: 'footnote', text: '实验数据采集周期为 2026 年春季学期。', match: '综合上述 185 组实测数据' })
    const thesisPre = wordApi.applyDocPreset({ preset: 'thesis' })
    ck('A7 论文完整排版链（分节/页眉页脚/目录/三线表/脚注/thesis预设）',
        tocR.tocCount === 1 && tblR.stylePreset === 'three_line' && thesisPre.preset === 'thesis' &&
        wordApi.docInfo().sectionsCount === 2 && wordApi.docInfo().footnotesCount === 1)

    // 检查：参考文献条目的悬挂缩进 + 补齐[4]后悬空归零
    wordApi.formatParagraphs({ section: '参考文献', scope: 'body', hangingIndent: 21 })
    wordApi.insertText({ text: '[4] 陈强. 智慧校园服务架构[J]. 计算机应用, 2025.', position: 'end' })
    const aud1 = wordApi.auditDoc()
    ck('A8 补齐[4]与清洗网页样式后 dirtyStyles 与 danglingCitations 均归零',
        (aud1.issues.dirtyStyles || []).length === 0 && (aud1.issues.danglingCitations || []).length === 0,
        JSON.stringify({ dirty: aud1.issues.dirtyStyles?.length, dangling: aud1.issues.danglingCitations }))
}

/* ============================================================================
 * [B] 党政机关公文（GB/T 9704）与正式文体校对
 * ============================================================================ */
console.log('\n[B] 党政机关公文（GB/T 9704）与正式文体校对')
{
    const mock = installMockWordApplication({ force: true })
    const doc = mock.app.ActiveDocument
    doc._restoreParagraphs([
        { text: '关于开展2026年信息化专项检查的通知', style: '标题 1', level: 1 },
        { text: '各部门、各单位：', style: '正文', level: 0 },
        { text: '一、工作目标', style: '标题 2', level: 2 },
        { text: '截止目前，各单位系统布署做的很好，但是还存在登陆系统异常等问题。。目的是为了在次压实责任，请大家尽快搞定整改！', style: '正文', level: 0 },
        { text: '二、工作要求', style: '标题 2', level: 2 },
        { text: '谢谢各部门配合，请认真做好检查工作，确保人人参与、处处落实、稳稳收官。', style: '正文', level: 0 }
    ])
    const pre = wordApi.applyDocPreset({ preset: 'official' })
    const ps = wordApi.setPageSetup({ getOnly: true }).pageSetup
    ck('B1 公文 GB/T 9704 页面边距准确（上3.7/下3.5/左2.8/右2.6 cm）',
        pre.preset === 'official' &&
        Math.abs(ps.marginTopCm - 3.7) < 0.05 &&
        Math.abs(ps.marginBottomCm - 3.5) < 0.05 &&
        Math.abs(ps.marginLeftCm - 2.8) < 0.05 &&
        Math.abs(ps.marginRightCm - 2.6) < 0.05,
        JSON.stringify(ps))
    ck('B2 公文正文字体仿宋_GB2312 / 16pt / 固定值28pt / 首行缩进32pt',
        doc.Paragraphs.Item(4).Range.Font.NameFarEast === '仿宋_GB2312' &&
        doc.Paragraphs.Item(4).Range.Font.Size === 16 &&
        doc.Paragraphs.Item(4).Format.LineSpacing === 28 &&
        doc.Paragraphs.Item(4).Format.FirstLineIndent === 32)
    ck('B3 公文页脚自动设为 — {PAGE} — 居中',
        doc.Sections.Item(1).Footers(1).Range.Text.includes('—'))

    const pr = wordApi.proofreadDoc({ mode: 'formal' })
    const p6Issues = pr.issues.filter((i) => i.paraIndex === 6)
    const p4Types = new Set(pr.issues.filter((i) => i.paraIndex === 4).map((i) => i.type))
    const validZaiLai = wordApi.proofreadDoc({ text: '他在来信中表示，正在来华期间调研，并在来回奔波中完成了报告。' })
    ck('B4 正式校对精准命中全部问题且对合法叠词与「在来信中/在来华/在来回」零误报',
        p6Issues.length === 0 && validZaiLai.issueCount === 0 && p4Types.has('易混词') && p4Types.has('错别字') && p4Types.has('的得混淆') && p4Types.has('重复标点') && p4Types.has('句式冗余') && p4Types.has('口语化'),
        JSON.stringify({ p6Issues, validZaiLai: validZaiLai.issues, p4Types: [...p4Types] }))

    // 开启修订后自动修复，检查修后高置信问题大幅下降且未损坏段落数
    const pc0 = wordApi.docInfo().paragraphs
    wordApi.trackChanges({ action: 'enable' })
    const fx = wordApi.proofreadDoc({ autoFix: true, mode: 'formal' })
    const afterPr = wordApi.proofreadDoc({ mode: 'standard' })
    const afterHigh = afterPr.issues.filter((i) => i.confidence === 'high').length
    ck('B5 修订模式下 autoFix 清零高置信错误且保持段落完整',
        fx.fixedCount >= 5 && afterHigh === 0 && wordApi.docInfo().paragraphs === pc0 && wordApi.trackChanges({ action: 'list' }).count >= 5,
        JSON.stringify({ fixed: fx.fixedCount, afterHigh, left: afterPr.issues }))
}

/* ============================================================================
 * [C] 合同/申报书模板智能填槽 + 书签 + 导出 PDF
 * ============================================================================ */
console.log('\n[C] 合同/申报书模板智能填槽 + 书签 + 导出 PDF')
{
    const mock = installMockWordApplication({ force: true })
    const doc = mock.app.ActiveDocument
    doc._restoreParagraphs([
        { text: '技术开发合同（编号：【contract_no】）', style: '标题 1', level: 1 },
        { text: '甲方（委托方）：{{party_a}}', style: '正文', level: 0 },
        { text: '乙方（受托方）：______________', style: '正文', level: 0 },
        { text: '签约日期：', style: '正文', level: 0 },
        { text: '项目总金额人民币大写壹拾万元整', style: '正文', level: 0 },
        { text: '重复占位符测试：{city} 与 {city} 两地同步交付。', style: '正文', level: 0 },
        { text: '全角下划线测试：法人代表＿ ＿ ＿ 签字', style: '正文', level: 0 }
    ])
    doc._restoreTables([{
        rows: 3, cols: 2,
        data: [['联系人', ''], ['联系电话', ''], ['项目周期', '']]
    }])
    // 先试运行 dryRun 验证零副作用
    const snap0 = doc.Content.Text
    const dryFill = wordApi.smartFillField({
        dryRun: true,
        fields: [
            { keyword: 'contract_no', value: 'HT-2026-1001' },
            { keyword: 'party_a', value: '北京星河科技有限公司' },
            { keyword: '乙方（受托方）', value: '上海智算研究院' },
            { keyword: '签约日期', value: '2026年12月19日' },
            { keyword: 'city', value: '北京', occurrence: 'all' },
            { keyword: '联系人', value: '赵敏' },
            { keyword: '联系电话', value: '13900001234' },
            { keyword: '项目周期', value: '6个月' }
        ]
    })
    ck('C1 smart_fill_field dryRun 零写入且命中 8 项', dryFill.dryRun && dryFill.filled === 8 && doc.Content.Text === snap0, JSON.stringify(dryFill.results))

    const realFill = wordApi.smartFillField({
        highlightFilled: 7,
        fields: [
            { keyword: 'contract_no', value: 'HT-2026-1001' },
            { keyword: 'party_a', value: '北京星河科技有限公司' },
            { keyword: '乙方（受托方）', value: '上海智算研究院' },
            { keyword: '签约日期', value: '2026年12月19日' },
            { keyword: 'city', value: '北京', occurrence: 'all' },
            { keyword: '法人代表', value: '钱伟', fillMode: 'underline' },
            { keyword: '联系人', value: '赵敏' },
            { keyword: '联系电话', value: '13900001234' },
            { keyword: '项目周期', value: '6个月' }
        ]
    })
    const cityHits = wordApi.findPositions({ findText: '北京' }).count
    ck('C2 smart_fill_field 批量填槽全部成功（含全角下划线、重复占位符、表格右邻格）',
        realFill.filled === 9 && realFill.missed === 0 &&
        cityHits >= 3 && // 北京星河 + 2个北京
        wordApi.findPositions({ findText: 'HT-2026-1001' }).count === 1 &&
        wordApi.findPositions({ findText: '钱伟' }).count === 1 &&
        wordApi.readWordTable({ tableIndex: 1 }).data[1][1] === '13900001234',
        JSON.stringify(realFill.results))

    // 关键标签不被误删检查
    ck('C3 smart_fill_field 完整保留字段标签（乙方/签约日期/甲方）',
        wordApi.findPositions({ findText: '乙方（受托方）：上海智算研究院' }).count === 1 &&
        wordApi.findPositions({ findText: '签约日期：2026年12月19日' }).count === 1)

    // C3b: 冒号后“待填写/XXX”自动替换 + 表格内非正则替换含 $100/$& 不被 JS replace 误解析 + 全角￥排序
    wordApi.insertText({ text: '验收地点：待填写\n报价占位：OLD_PRICE' })
    wordApi.smartFillField({ keyword: '验收地点', value: '北京海淀' })
    wordApi.insertWordTable({ headers: ['方案', '报价'], data: [['A', 'OLD_PRICE'], ['B', '￥3,200'], ['C', '￥12,500']] })
    wordApi.replaceDocText({ find: 'OLD_PRICE', replace: '$100 $&', scope: 'tables' })
    wordApi.manageWordTable({ action: 'sort', tableIndex: 2, column: '报价', order: 'desc' })
    const t2d = wordApi.readWordTable({ tableIndex: 2 }).data
    ck('C3b 待填写自动替换 + 表内非正则 $100/$& 保留字面 + ￥金额数值排序',
        wordApi.findPositions({ findText: '验收地点：北京海淀' }).count === 1 &&
        wordApi.findPositions({ findText: '待填写' }).count === 0 &&
        t2d.some((r) => r[1] === '$100 $&') &&
        t2d[1][1] === '￥12,500',
        JSON.stringify(t2d))

    // 书签：连续替换两次仍不丢失
    wordApi.manageBookmarks({ action: 'add', name: 'total_amount', match: '项目总金额' })
    wordApi.manageBookmarks({ action: 'replace', name: 'total_amount', text: '项目总金额人民币大写贰拾万元整' })
    wordApi.manageBookmarks({ action: 'replace', name: 'total_amount', text: '项目总金额人民币大写叁拾万元整' })
    ck('C4 书签连续替换两次后仍完整存在并读回最新内容',
        wordApi.manageBookmarks({ action: 'read', name: 'total_amount' }).text === '项目总金额人民币大写叁拾万元整')

    // 导出 PDF + 另存
    const exp = wordApi.manageDoc({ action: 'export_pdf', filePath: 'D:/contracts/HT-2026-1001.pdf' })
    ck('C5 导出 PDF 成功记录', exp.exported === true && doc._exports.length === 1)
}

/* ============================================================================
 * [D] 修订模式复杂交互 + 重叠校对 + 批注锚点 + 多步撤销
 * ============================================================================ */
console.log('\n[D] 修订模式复杂交互 + 重叠校对 + 批注 + 多步撤销')
{
    const mock = installMockWordApplication({ force: true })
    const doc = mock.app.ActiveDocument
    // 测试同段内两个重叠规则触发（如 截止目前 + 的得混淆 + 重复标点 + 括号未配对）
    doc._restoreParagraphs([
        { text: '第一段：截止目前做的很好非常非常不错，，测试“未闭合引号。', style: '正文', level: 0 },
        { text: '第二段：原始重要数据 1000 万元，不可丢失。', style: '正文', level: 0 }
    ])
    wordApi.trackChanges({ action: 'enable' })
    const pr = wordApi.proofreadDoc({ autoFix: true })
    ck('D1 同段多处自动修复不互相踩偏移（原段落结构完整）',
        pr.fixedCount >= 3 && doc.Paragraphs.Item(1).Range.Text.includes('截至目前') && doc.Paragraphs.Item(1).Range.Text.includes('做得很好'))

    const hits = wordApi.findPositions({ findText: '1000' })
    wordApi.replaceRange({ start: hits.results[0].start, end: hits.results[0].end, text: '9999' })
    const revBefore = wordApi.trackChanges({ action: 'list' })
    const lastRev = revBefore.revisions[revBefore.revisions.length - 1]
    wordApi.trackChanges({ action: 'reject', index: lastRev.index })
    ck('D2 拒绝最后一条修订正确还原 1000 万元',
        wordApi.findPositions({ findText: '1000' }).count === 1 && wordApi.findPositions({ findText: '9999' }).count === 0,
        JSON.stringify(doc.Paragraphs.Item(2).Range.Text))

    // 表格单元格内 smart_fill 遇到 below 方向
    doc._restoreTables([{ rows: 2, cols: 2, data: [['姓名', '部门'], ['', '']] }])
    wordApi.smartFillField({ keyword: '姓名', value: '孙七', fillMode: 'tableCell', direction: 'below' })
    ck('D3 tableCell direction="below" 填写正下方单元格', wordApi.readWordTable({ tableIndex: 1 }).data[1][0] === '孙七')

    // 重复调用 undoDoc 越界应报 ENOENT 而不是崩溃
    const uCount = wordApi.listUndo().count
    wordApi.undoDoc({ steps: uCount })
    await ckThrows('D4 撤销栈清空后再 undoDoc 抛 ENOENT', () => wordApi.undoDoc(), 'ENOENT')
}

/* ============================================================================
 * [E] 恶劣/旧版 WPS Writer COM 宿主模拟（抓真实兼容 Bug！）
 * ============================================================================ */
console.log('\n[E] 恶劣/旧版 WPS Writer COM 宿主模拟')
{
    const prevWin = globalThis.window
    const makeHostileWpsApp = () => {
        const paras = [
            { text: '旧版WPS标题', styleLocal: '标题 1', styleEn: 'Heading 1', level: 1, font: { Name: '宋体', Size: 18, Bold: true } },
            { text: '旧版WPS正文第一段，包含待替换词ABC。', styleLocal: '正文', styleEn: 'Normal', level: 0, font: { Name: '宋体', Size: 12, Bold: false } },
            { text: '旧版WPS正文第二段，保持独立不合并。', styleLocal: '正文', styleEn: 'Normal', level: 0, font: { Name: '宋体', Size: 12, Bold: false } }
        ]
        const recompute = () => {
            let cur = 0
            for (const p of paras) { p.s = cur; cur += p.text.length + 1; p.e = cur }
        }
        recompute()
        const bms = []
        const cms = []
        const revs = []
        const tocs = []
        let mergedTriggered = false
        let saveAsLegacyCalled = false

        const makeP = (obj) => {
            if (!obj.font) obj.font = { Name: '宋体', Size: 12, Bold: false }
            const fontProxy = {
                get Name() { return obj.font.Name },
                set Name(v) { obj.font.Name = v },
                get Size() { return obj.font.Size },
                set Size(v) { obj.font.Size = v },
                get Bold() { return obj.font.Bold },
                set Bold(v) { obj.font.Bold = v },
                get Italic() { return !!obj.font.Italic },
                set Italic(v) { obj.font.Italic = v },
                get Color() { return obj.font.Color || 0 },
                set Color(v) { obj.font.Color = v },
                // NameFarEast / NameAscii / Underline 抛 COM 异常！
                get NameFarEast() { throw new Error('COM E_NOTIMPL NameFarEast') },
                set NameFarEast(_v) { throw new Error('COM E_NOTIMPL NameFarEast') },
                get NameAscii() { throw new Error('COM E_NOTIMPL NameAscii') },
                set NameAscii(_v) { throw new Error('COM E_NOTIMPL NameAscii') },
                get Underline() { throw new Error('COM E_NOTIMPL Underline') },
                set Underline(_v) { throw new Error('COM E_NOTIMPL Underline') }
            }
            return {
                // Style 返回对象而非字符串！
                get Style() { return { NameLocal: obj.styleLocal, Name: obj.styleEn } },
                set Style(v) {
                    if (v && typeof v === 'object') { obj.styleLocal = v.NameLocal; obj.styleEn = v.Name }
                    else { obj.styleLocal = String(v); obj.styleEn = String(v) }
                    const m = /(?:标题|Heading)\s*([1-9])/i.exec(obj.styleLocal)
                    obj.level = m ? Number(m[1]) : 0
                },
                Format: {
                    Alignment: 0,
                    get OutlineLevel() { return obj.level > 0 ? obj.level : 10 },
                    set OutlineLevel(v) { obj.level = v >= 1 && v <= 9 ? v : 0 },
                    LineSpacing: 20
                },
                Range: {
                    Start: obj.s,
                    End: obj.e,
                    Font: fontProxy,
                    get Text() { return `${obj.text}\r` },
                    set Text(v) {
                        const idx = paras.indexOf(obj)
                        if (idx >= 0 && idx < paras.length - 1 && !String(v).endsWith('\r')) {
                            obj.text = String(v) + paras[idx + 1].text
                            paras.splice(idx + 1, 1)
                            mergedTriggered = true
                            recompute()
                        } else {
                            obj.text = String(v).replace(/\r$/, '')
                            recompute()
                        }
                    }
                }
            }
        }

        const doc = {
            Name: '旧版兼容测试.doc',
            FullName: 'C:\\docs\\旧版兼容测试.doc',
            Saved: true,
            ReadOnly: false,
            TrackRevisions: false,
            Paragraphs: {
                get Count() { return paras.length },
                Item: (i) => paras[i - 1] ? makeP(paras[i - 1]) : undefined
            },
            Tables: { Count: 0, Item: () => undefined },
            TablesOfContents: {
                get Count() { return tocs.length },
                Item: (i) => tocs[i - 1],
                Add(...args) {
                    // 模拟老版 WPS：5 参数签名抛错，仅支持 1 参数 Add(rng)
                    if (args.length > 1) throw new Error('COM DISP_E_BADPARAMCOUNT')
                    const t = { Range: args[0], Update() {}, Delete() { const i = tocs.indexOf(t); if (i >= 0) tocs.splice(i, 1) } }
                    tocs.push(t)
                    return t
                }
            },
            Content: { get Start() { return 0 }, get End() { return paras.length ? paras[paras.length - 1].e : 0 } },
            Range(s, e) {
                return {
                    Start: s, End: e,
                    get Text() {
                        const full = paras.map((p) => `${p.text}\r`).join('')
                        return full.slice(s, e)
                    },
                    set Text(v) {
                        const full = paras.map((p) => `${p.text}\r`).join('')
                        const next = full.slice(0, s) + String(v) + full.slice(e)
                        const parts = next.replace(/\r$/, '').split('\r')
                        paras.length = 0
                        for (const t of parts) paras.push({ text: t, styleLocal: '正文', styleEn: 'Normal', level: 0, font: { Name: '宋体', Size: 12, Bold: false } })
                        recompute()
                        if (doc.TrackRevisions) revs.push({ Type: 1, Author: 'WPS', Date: '', Range: { Start: s, End: s + String(v).length, Text: String(v) }, Accept() { const i = revs.indexOf(this); if (i >= 0) revs.splice(i, 1) }, Reject() {} })
                    },
                    Collapse() {},
                    InsertBreak() { throw new Error('COM InsertBreak unsupported') }
                }
            },
            Bookmarks: {
                get Count() { return bms.length },
                Item(k) { return typeof k === 'number' ? bms[k - 1] : bms.find((b) => b.Name === k) },
                Add(nm, rng) {
                    const idx = bms.findIndex((b) => b.Name === nm)
                    const b = { Name: nm, Start: rng.Start, End: rng.End, get Range() { return doc.Range(b.Start, b.End) }, Delete() { const i = bms.indexOf(b); if (i >= 0) bms.splice(i, 1) } }
                    if (idx >= 0) bms[idx] = b; else bms.push(b)
                }
            },
            Comments: {
                get Count() { return cms.length },
                Item: (i) => cms[i - 1],
                Add(_rng, text) {
                    const c = { Author: '老版WPS', Date: '', Done: false, Range: { Text: text }, Scope: { Text: '片段' }, Delete() { const i = cms.indexOf(c); if (i >= 0) cms.splice(i, 1) } }
                    cms.push(c)
                    return c
                }
            },
            Revisions: { get Count() { return revs.length }, Item: (i) => revs[i - 1] },
            SaveAs(_fp) { saveAsLegacyCalled = true; doc.Saved = true },
            PageSetup: { Orientation: 0, PageWidth: 595, PageHeight: 842, TopMargin: 72, BottomMargin: 72, LeftMargin: 90, RightMargin: 90 },
            _wasMerged: () => mergedTriggered,
            _saveAsLegacyCalled: () => saveAsLegacyCalled
        }

        const app = {
            __isMock: true,
            __hostType: 'wps',
            ActiveDocument: doc,
            Documents: { Count: 1, Item: () => doc },
            Selection: { Text: '待替换词ABC\r\u0007', Start: 18, End: 25 }
        }
        return { app, doc }
    }

    const { app, doc } = makeHostileWpsApp()
    globalThis.window = { Application: app }

    // E1: replaceParagraph 绝不能触发段落合并！
    const beforeP = doc.Paragraphs.Count
    wordApi.replaceParagraph({ index: 2, text: '安全替换第二段ABC，绝不吞并第三段。' })
    ck('E1 恶劣宿主下 replaceParagraph 排除 \\r，绝不合并下一段',
        !doc._wasMerged() && doc.Paragraphs.Count === beforeP,
        `merged=${doc._wasMerged()} count=${doc.Paragraphs.Count}`)

    // E2: Style 对象 + Font.NameFarEast 抛 COM 异常时不崩
    let fmtOk = false
    try {
        wordApi.formatParagraphs({ startPara: 2, endPara: 2, fontName: '黑体', fontNameEastAsia: '仿宋', underline: 'single', size: 14 })
        fmtOk = doc.Paragraphs.Item(2).Range.Font.Name === '黑体' && doc.Paragraphs.Item(2).Range.Font.Size === 14
    } catch (e) { fmtOk = false }
    ck('E2 Font.NameFarEast/Underline 抛 COM 异常时优雅降级不崩溃', fmtOk)

    // E3: 无 Bookmarks.Exists 时 add/read/replace/delete 全部正常
    wordApi.manageBookmarks({ action: 'add', name: 'old_bm', match: '旧版WPS标题' })
    wordApi.manageBookmarks({ action: 'replace', name: 'old_bm', text: '旧版WPS标题新' })
    ck('E3 无 Bookmarks.Exists 接口时书签读写替换仍正常',
        wordApi.manageBookmarks({ action: 'read', name: 'old_bm' }).text === '旧版WPS标题新')

    // E4: 无 Replies 属性时 manage_comments(reply) 优雅回退为追加文本
    wordApi.manageComments({ action: 'add', text: '初评意见', match: '旧版WPS标题新' })
    wordApi.manageComments({ action: 'reply', index: 1, text: '已修正' })
    ck('E4 无 Replies 接口时批注回复优雅回退为 [回复] 追加',
        wordApi.manageComments({ action: 'list' }).comments[0].text.includes('[回复] 已修正'))

    // E5: 无 AcceptAllRevisions 时 track_changes(accept_all) 自动逐条倒序接受
    wordApi.trackChanges({ action: 'enable' })
    const hE = wordApi.findPositions({ findText: 'ABC' }).results[0]
    wordApi.replaceRange({ start: hE.start, end: hE.end, text: 'XYZ' })
    wordApi.trackChanges({ action: 'accept_all' })
    ck('E5 无 AcceptAllRevisions 时 accept_all 回退逐条清空修订', wordApi.trackChanges({ action: 'list' }).count === 0)

    // E6: 无 SaveAs2 时自动回退老版 SaveAs
    wordApi.manageDoc({ action: 'save_as', filePath: 'C:\\docs\\legacy_out.doc' })
    ck('E6 无 SaveAs2 时 manage_doc(save_as) 回退调用 SaveAs', doc._saveAsLegacyCalled())

    // E7: Selection.Text 带 \r\u0007 控制符被清洗
    const selE = wordApi.selectionSnapshot()
    ck('E7 Selection.Text 带 \\r\\u0007 控制符时清洗干净', !!selE && !/[\r\u0007]/.test(selE.text), JSON.stringify(selE))

    // E8: 无 Sections 时 setPageSetup 仍能安全读/写 doc.PageSetup
    const psE = wordApi.setPageSetup({ orientation: 'landscape', marginTop: 2, unit: 'cm' })
    ck('E8 无 Sections 集合时 setPageSetup 自动回退 doc.PageSetup', psE.pageSetup.orientation === 'landscape')

    // E9: 无 Sections 时 manageHeaderFooter 报友好 EUNSUPPORTED 而非 TypeError
    await ckThrows('E9 无 Sections 时 manageHeaderFooter 报 EUNSUPPORTED', () => wordApi.manageHeaderFooter({ action: 'set', text: 'x' }), 'EUNSUPPORTED')

    // E10: 无 Tables.Item 时 docInfo/auditDoc 不崩；5参 TablesOfContents.Add 抛错回退1参
    const tocLegacy = wordApi.insertToc({ action: 'insert' })
    const audE = wordApi.auditDoc()
    ck('E10 精简老版宿主下 insertToc(5参回退1参) 与 auditDoc 完整执行',
        tocLegacy.tocCount === 1 && typeof audE.issueCount === 'number')

    // E11: 空文档 (Paragraphs.Count === 0) 边界测试
    doc.Paragraphs = { Count: 0, Item: () => undefined }
    doc.Content = { Start: 0, End: 0 }
    const emptyInfo = wordApi.docInfo()
    const emptyRead = wordApi.readDoc({})
    ck('E11 空文档 docInfo/readDoc 不崩溃', emptyInfo.open === true && emptyInfo.paragraphs === 0 && emptyRead.paragraphs.length === 0)

    // E12: 文档关闭 (ActiveDocument === null) 时报 ENODOC
    app.ActiveDocument = null
    await ckThrows('E12 无打开文档时 readDoc 报 ENODOC', () => wordApi.readDoc({}), 'ENODOC')

    globalThis.window = prevWin
}

/* ============================================================================
 * [F] 真实 server/server.js + 双端 WebSocket (ET + WPS) + REST + 跨应用拉数
 * ============================================================================ */
console.log('\n[F] 真实 server/server.js + 双端 WebSocket + REST + 跨应用拉数')
{
    const prevWin = globalThis.window
    // 用独立的临时端口启动真实 server/server.js
    const simToken = 'sim-tok-123'
    const srvPort = 18787 + Math.floor(Math.random() * 500)
    const srvProc = spawn(process.execPath, [resolve(ROOT, 'server/server.js'), '--port', String(srvPort), '--token', simToken], {
        cwd: ROOT,
        stdio: ['ignore', 'pipe', 'pipe']
    })
    let srvOut = ''
    srvProc.stdout.on('data', (d) => { srvOut += d.toString() })
    srvProc.stderr.on('data', (d) => { srvOut += d.toString() })

    const waitReady = async () => {
        const deadline = Date.now() + 8000
        while (Date.now() < deadline) {
            try {
                const r = await fetch(`http://127.0.0.1:${srvPort}/api/version`, {
                    headers: { Authorization: `Bearer ${simToken}` }
                })
                if (r.ok || r.status === 401) return true
            } catch { /* wait */ }
            await new Promise((r) => setTimeout(r, 120))
        }
        return false
    }

    const ready = await waitReady()
    ck('F1 真实 server/server.js 启动并响应 /api/version', ready, srvOut.slice(0, 200))

    if (ready) {
        // 读取服务端实际生效的 token（server.js 会优先使用 agent-config.json 中的 token）
        let activeTok = simToken
        try {
            const cfgRes = await fetch(`http://127.0.0.1:${srvPort}/api/config`)
            const cfgJson = await cfgRes.json()
            if (cfgJson?.config?.token) activeTok = cfgJson.config.token
            else if (cfgJson?.token) activeTok = cfgJson.token
        } catch { /* ignore */ }

        const etWin = {}
        globalThis.window = etWin
        installMockApplication({ force: true })
        const etBridge = new BridgeClient({ url: `ws://127.0.0.1:${srvPort}/bridge`, appType: 'et', token: activeTok })
        etBridge.registerSheetOps()
        etBridge.connect()

        const wpsWin = {}
        globalThis.window = wpsWin
        installMockWordApplication({ force: true })
        const wpsBridge = new BridgeClient({ url: `ws://127.0.0.1:${srvPort}/bridge`, appType: 'wps', wordApi, token: activeTok })
        wpsBridge.registerWordOps(wordApi)
        wpsBridge.connect()

        await new Promise((r) => setTimeout(r, 600))

        const api = async (method, path, body) => {
            const res = await fetch(`http://127.0.0.1:${srvPort}${path}`, {
                method,
                headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${activeTok}` },
                ...(body !== undefined ? { body: JSON.stringify(body) } : {})
            })
            return { status: res.status, json: await res.json().catch(() => ({})) }
        }

        // 测试全部核心 WPS REST 端点连通
        globalThis.window = wpsWin
        const rInfo = await api('GET', '/api/word/info')
        const rRead = await api('POST', '/api/word/read', { startPara: 1, endPara: 3 })
        const rReadRange = await api('POST', '/api/word/read-range', { start: 0, end: 20 })
        const rSearch = await api('POST', '/api/word/search', { query: '华北区' })
        const rDocStats = await api('POST', '/api/word/doc', { action: 'stats' })
        const rFind = await api('POST', '/api/word/find', { findText: '华北区' })
        const rInsert = await api('POST', '/api/word/insert', { text: '字段：{{k1}}\nREST新增测试段。' })
        const rFill = await api('POST', '/api/word/smart-fill', { keyword: 'k1', value: 'V1' })
        const rTblList = await api('POST', '/api/word/table-manage', { action: 'list' })
        const rTblRead = await api('POST', '/api/word/table-read', { tableIndex: 1 })
        const rBm = await api('POST', '/api/word/bookmarks', { action: 'add', name: 'r_bm', match: '一、总体销售表现概述' })
        const rImg = await api('POST', '/api/word/image', { path: 'C:/sim/a.png', width: 8, unit: 'cm' })
        const rHl = await api('POST', '/api/word/hyperlinks', { action: 'add', url: 'https://example.com', text: '链接' })
        const rNote = await api('POST', '/api/word/notes', { action: 'add', type: 'footnote', text: '注1', match: '二、分区域业务对比' })
        const rCap = await api('POST', '/api/word/captions', { action: 'add', label: '图', text: '示意' })
        const rList = await api('POST', '/api/word/lists', { action: 'apply', listType: 'bullet', paragraphs: [3] })
        const rFmtTxt = await api('POST', '/api/word/format-text', { find: '华东', bold: true })
        const rCopyFmt = await api('POST', '/api/word/copy-format', { fromPara: 3, paragraphs: [5] })
        const rPage = await api('POST', '/api/word/page-setup', { paperSize: 'A4', marginTop: 2.5, unit: 'cm' })
        const rHf = await api('POST', '/api/word/header-footer', { action: 'set', target: 'header', text: 'REST 页眉测试' })
        const rBreak = await api('POST', '/api/word/break', { type: 'page' })
        const rToc = await api('POST', '/api/word/toc', { action: 'insert' })
        const rUpdF = await api('POST', '/api/word/update-fields')
        const rPr = await api('POST', '/api/word/proofread', { text: '截止目前布署做的很好，，' })
        const rTc = await api('POST', '/api/word/track-changes', { action: 'enable' })
        const rCm = await api('POST', '/api/word/comments', { action: 'add', text: 'REST 批注', match: '一、总体销售表现概述' })
        const rUndoList = await api('GET', '/api/word/undo')
        const rAudit = await api('POST', '/api/word/audit')
        const rPre = await api('POST', '/api/word/preset', { preset: 'business', dryRun: true })
        const rUndo = await api('POST', '/api/word/undo', { steps: 1 })

        const allRest = {
            rInfo, rRead, rReadRange, rSearch, rDocStats, rFind, rInsert, rFill,
            rTblList, rTblRead, rBm, rImg, rHl, rNote, rCap, rList, rFmtTxt,
            rCopyFmt, rPage, rHf, rBreak, rToc, rUpdF, rPr, rTc, rCm, rUndoList,
            rAudit, rPre, rUndo
        }
        const badRest = Object.entries(allRest).filter(([, v]) => !v.json.ok).map(([k, v]) => `${k}:${v.status}:${v.json.error || ''}`)
        ck(`F2 全部 ${Object.keys(allRest).length} 条 REST /api/word/* 端点经真实 WS Bridge 调用成功`,
            badRest.length === 0, JSON.stringify(badRest))

        // 跨应用 pull_sheet_data：Word Agent -> HTTP /api/group-summary -> WS ET Bridge -> 返回真实汇总 -> 写进 Word 表！
        const runner = createWordToolRunner(wordApi, { serviceBase: `http://127.0.0.1:${srvPort}`, token: activeTok })
        // 切换桥接执行时的 window 上下文（Node 单线程模拟双窗口需在 ET op 时切回 etWin）
        const origEtHandlers = new Map(etBridge.handlers)
        for (const [op, fn] of origEtHandlers) {
            etBridge.on(op, (p) => {
                const save = globalThis.window
                globalThis.window = etWin
                try { return fn(p) } finally { globalThis.window = save }
            })
        }
        const sheetsRes = await runner.__run('pull_sheet_data', { action: 'sheets' }, { readOnly: true })
        const grpRes = await runner.__run('pull_sheet_data', {
            action: 'profile',
            address: '销售明细!A1:F6',
            groupBy: '部门',
            aggs: [{ column: '销售额', fn: 'sum' }]
        }, { readOnly: true })
        ck('F3 跨应用 pull_sheet_data 经真实 server.js + ET Bridge 拉取汇总成功',
            Array.isArray(sheetsRes.sheets) && sheetsRes.sheets.includes('销售明细') && (grpRes.rows || grpRes.table || grpRes.groups),
            JSON.stringify({ sheetsRes, grpRes }).slice(0, 260))

        // 把拉回的汇总写进 Word 文档
        const rows = grpRes.rows || (grpRes.table ? grpRes.table.slice(1) : [['华东区', 25600]])
        const insTbl = await runner.__run('insert_word_table', {
            headers: ['部门', '汇总销售额'],
            data: rows.map((r) => Array.isArray(r) ? r.slice(0, 2) : [r['部门'] || '', r['销售额_sum'] || r.sum || '']),
            stylePreset: 'modern',
            title: '四、跨应用实时汇总'
        })
        ck('F4 跨应用数据成功写入 Word 原生表格（tables 1→2）', insTbl.created === true && wordApi.docInfo().tables === 2)

        etBridge.disconnect()
        wpsBridge.disconnect()
    }
    srvProc.kill()
    globalThis.window = prevWin
}

/* ============================================================================
 * [G] 真实 SheetAgent 多轮流式循环 + Chat 全 36 工具硬拦截 + 边界对抗测试
 * ============================================================================ */
console.log('\n[G] 真实 SheetAgent 多轮流式循环 + 全 36 工具安全/对抗测试')
{
    const mock = installMockWordApplication({ force: true })
    const wOpts = createWordAgentOptions(wordApi)
    const runner = wOpts.runner

    // G1: Chat 只读模式对全部写工具逐一拦截（零漏网）
    const mustBlock = [
        ['insert_text', { text: 'x' }],
        ['replace_paragraph', { index: 1, text: 'x' }],
        ['replace_range', { start: 0, end: 1, text: 'x' }],
        ['replace_doc_text', { find: 'a', replace: 'b' }],
        ['delete_paragraphs', { startPara: 1 }],
        ['insert_heading', { text: 'h' }],
        ['smart_fill_field', { keyword: 'a', value: 'b' }],
        ['manage_lists', { action: 'apply', paragraphs: [3] }],
        ['format_paragraphs', { bold: true }],
        ['format_text_range', { find: '华东', bold: true }],
        ['copy_format', { fromPara: 1, paragraphs: [3] }],
        ['apply_doc_preset', { preset: 'official' }],
        ['set_page_setup', { orientation: 'landscape' }],
        ['manage_header_footer', { action: 'set', text: 'x' }],
        ['insert_break', { type: 'page' }],
        ['insert_toc', { action: 'insert' }],
        ['insert_word_table', { data: [['a']] }],
        ['manage_word_table', { action: 'write_cell', tableIndex: 1, row: 1, col: 1, value: 'x' }],
        ['manage_word_table', { action: 'delete', tableIndex: 1 }],
        ['manage_bookmarks', { action: 'add', name: 'x', start: 0, end: 1 }],
        ['insert_image', { path: 'x.png' }],
        ['manage_hyperlinks', { action: 'add', url: 'https://x.com' }],
        ['manage_notes', { action: 'add', text: 'n' }],
        ['manage_captions', { action: 'add', label: '图', text: 'c' }],
        ['proofread_doc', { autoFix: true }],
        ['proofread_doc', { annotateAsComments: true }],
        ['track_changes', { action: 'enable' }],
        ['manage_comments', { action: 'add', text: 'c' }],
        ['manage_doc', { action: 'save' }],
        ['manage_doc', { action: 'new' }],
        ['undo_doc', {}]
    ]
    const leaked = []
    for (const [tn, args] of mustBlock) {
        try {
            await runner.__run(tn, args, { readOnly: true })
            leaked.push(tn)
        } catch (e) {
            if (e?.code !== 'EREADONLY') leaked.push(`${tn}(wrong code:${e?.code})`)
        }
    }
    ck('G1 Chat 只读模式拦截全部 31 项写操作零漏网', leaked.length === 0, JSON.stringify(leaked))

    // G2: 真实 SheetAgent 多轮 SSE 流式调用（Round1: find_positions + track_changes(enable) -> Round2: replace_range -> 回复）
    let llmCallIdx = 0
    const fakeLlm = http.createServer((req, res) => {
        let body = ''
        req.on('data', (c) => { body += c })
        req.on('end', () => {
            llmCallIdx++
            res.writeHead(200, { 'Content-Type': 'text/event-stream' })
            const sendChunk = (obj) => res.write(`data: ${JSON.stringify(obj)}\n\n`)
            if (llmCallIdx === 1) {
                sendChunk({ choices: [{ delta: { tool_calls: [{ index: 0, id: 'tc1', type: 'function', function: { name: 'track_changes', arguments: '{"action":"enable"}' } }] } }] })
                sendChunk({ choices: [{ delta: { tool_calls: [{ index: 1, id: 'tc2', type: 'function', function: { name: 'find_positions', arguments: '{"findText":"华北区"}' } }] } }] })
                sendChunk({ choices: [{ delta: {}, finish_reason: 'tool_calls' }] })
            } else if (llmCallIdx === 2) {
                const parsed = JSON.parse(body)
                const fpMsg = parsed.messages.find((m) => m.role === 'tool' && m.name === 'find_positions')
                const fpData = JSON.parse(fpMsg.content)
                const hit = fpData.results[0]
                sendChunk({ choices: [{ delta: { tool_calls: [{ index: 0, id: 'tc3', type: 'function', function: { name: 'replace_range', arguments: JSON.stringify({ start: hit.start, end: hit.end, text: '华北核心区' }) } }] } }] })
                sendChunk({ choices: [{ delta: {}, finish_reason: 'tool_calls' }] })
            } else {
                sendChunk({ choices: [{ delta: { content: '已开启修订模式并将「华北区」修改为「华北核心区」。' } }] })
                sendChunk({ choices: [{ delta: {}, finish_reason: 'stop' }] })
            }
            res.write('data: [DONE]\n\n')
            res.end()
        })
    })
    await new Promise((r) => fakeLlm.listen(0, '127.0.0.1', r))
    const llmPort = fakeLlm.address().port

    const events = []
    const agent = new SheetAgent(createWordAgentOptions(wordApi, {
        config: { baseUrl: `http://127.0.0.1:${llmPort}/v1`, apiKey: 'sk-test', model: 'mock-word', thinking: false, stream: true },
        onEvent: (ev) => events.push(ev)
    }))
    const turn = await agent.send('开启修订模式，把华北区改成华北核心区', { stream: true })
    ck('G2 真实 SheetAgent 多轮 SSE 驱动 Word 修订替换链路成功',
        /华北核心区/.test(turn.reply || '') &&
        wordApi.findPositions({ findText: '华北核心区' }).count >= 1 &&
        wordApi.trackChanges({ action: 'list' }).count >= 1 &&
        events.some((e) => e.type === 'tool_end' && e.name === 'replace_range'))

    // G2b: 高危确认拦截（confirmDestructive: true -> onConfirmAction 拒绝 delete_table / accept_all）
    let confirmCalls = 0
    let confirmCallIdx = 0
    const fakeConfirmLlm = http.createServer((req, res) => {
        let body = ''
        req.on('data', (c) => { body += c })
        req.on('end', () => {
            confirmCallIdx++
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (confirmCallIdx === 1) {
                res.end(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant',
                            content: null,
                            tool_calls: [{ id: 'd1', type: 'function', function: { name: 'manage_word_table', arguments: '{"action":"delete","tableIndex":1}' } }]
                        }
                    }]
                }))
            } else {
                res.end(JSON.stringify({ choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已按您取消操作，表格未被删除。' } }] }))
            }
        })
    })
    await new Promise((r) => fakeConfirmLlm.listen(0, '127.0.0.1', r))
    const cPort = fakeConfirmLlm.address().port
    const cAgent = new SheetAgent(createWordAgentOptions(wordApi, {
        config: { baseUrl: `http://127.0.0.1:${cPort}/v1`, apiKey: 'sk-test', model: 'mock-confirm', thinking: false, stream: false, confirmDestructive: true },
        onConfirmAction: async () => { confirmCalls++; return false }
    }))
    await cAgent.send('删掉第 1 个表格')
    ck('G2b confirmDestructive 拒绝高危删表，表格安然无恙', confirmCalls === 1 && wordApi.manageWordTable({ action: 'list' }).count === 1)
    await new Promise((r) => fakeConfirmLlm.close(r))

    await new Promise((r) => fakeLlm.close(r))

    // G3: dedupeReads 对新增只读工具（read_range / find_positions / proofread_doc）精准去重且不误删不同参数
    const mList = [
        { role: 'tool', name: 'find_positions', _args: { findText: '营收' }, _result: { doc: 'a.docx' }, content: 'old' },
        { role: 'tool', name: 'find_positions', _args: { findText: '利润' }, _result: { doc: 'a.docx' }, content: 'other' },
        { role: 'tool', name: 'find_positions', _args: { findText: '营收' }, _result: { doc: 'a.docx' }, content: 'new' }
    ]
    const ded = dedupeReads(mList, new Set(['find_positions', 'read_range', 'proofread_doc']))
    ck('G3 dedupeReads 仅去重同参数 find_positions，不误删不同搜索词',
        ded === 1 && mList[0]._deduped === true && !mList[1]._deduped && !mList[2]._deduped)

    // G4: 别名与对抗参数测试（regex 元字符、越界坐标、负数偏移、start>end、非法枚举）
    const metaHit = wordApi.replaceDocText({ find: 'A(1)+[2]', replace: 'ok', regex: false, dryRun: true })
    ck('G4 非正则模式正确转义正则元字符不抛错', metaHit.dryRun === true && metaHit.replaced === 0)
    await ckThrows('G5 replaceRange start>end 报 EARGS', () => wordApi.replaceRange({ start: 10, end: 5, text: 'x' }), 'EARGS')
    await ckThrows('G6 replaceRange 负数偏移报 EARGS', () => wordApi.replaceRange({ start: -1, end: 2, text: 'x' }), 'EARGS')
    await ckThrows('G7 manageWordTable write_cell 越界报 EARGS', () => wordApi.manageWordTable({ action: 'write_cell', tableIndex: 1, row: 99, col: 99, value: 'x' }), 'EARGS')
    await ckThrows('G8 manageWordTable delete_row 越界报 EARGS', () => wordApi.manageWordTable({ action: 'delete_row', tableIndex: 1, rowIndex: 99 }), 'EARGS')
    await ckThrows('G9 manageBookmarks 读取不存在书签报 ENOENT', () => wordApi.manageBookmarks({ action: 'read', name: 'no_such_bm' }), 'ENOENT')
    await ckThrows('G10 manageHyperlinks 无 url/bookmark 报 EARGS', () => wordApi.manageHyperlinks({ action: 'add' }), 'EARGS')
    await ckThrows('G11 trackChanges 越界 accept 报 EARGS', () => wordApi.trackChanges({ action: 'accept', index: 999 }), 'EARGS')
    await ckThrows('G12 manageDoc 关闭未保存文档未确认报 ECONFIRM_REQUIRED', () => {
        mock.app.ActiveDocument.Saved = false
        wordApi.manageDoc({ action: 'close' })
    }, 'ECONFIRM_REQUIRED')

    // G13: Batch 包含新工具（smart_fill_field + insert_image + fail）完整原子回滚！
    mock.app.ActiveDocument.Saved = true
    const beforeBatch = wordApi.docInfo()
    const btRes = await runner.batch({
        operations: [
            { tool: 'insert_text', args: { text: '批处理临时段落ABC' } },
            { tool: 'smart_fill_field', args: { keyword: '肯定不存在的字段zzz', value: 'v' } }
        ]
    })
    ck('G13 batch 中途 smart_fill_field 失败触发完整原子回滚',
        btRes.stopped === true && btRes.rolledBack === true && wordApi.docInfo().paragraphs === beforeBatch.paragraphs)

    // G14: selectWordTools 在多轮会话中覆盖全部场景且不遗漏关键工具
    const sTable = selectWordTools('帮我把这个表格排序并转成三线表导出CSV')
    const sProof = selectWordTools('开启修订模式校对文档错别字并加批注')
    const sFill = selectWordTools('填一下这个合同模板里的下划线和书签')
    const sObj = selectWordTools('插入图片、超链接、脚注和题注')
    ck('G14 意图路由覆盖所有专业工具组',
        sTable.some((t) => t.function.name === 'manage_word_table') &&
        sProof.some((t) => t.function.name === 'proofread_doc') &&
        sFill.some((t) => t.function.name === 'smart_fill_field') &&
        sObj.some((t) => t.function.name === 'insert_image') &&
        sObj.some((t) => t.function.name === 'manage_hyperlinks') &&
        sObj.some((t) => t.function.name === 'manage_notes'))
}

/* ============================================================================
 * [H] 严格参数校验一致性与防静默失败回归（正则/越界/枚举/颜色/单位/撤销步数）
 * ============================================================================ */
console.log('\n[H] 严格参数校验一致性与防静默失败回归')
{
    installMockWordApplication({ force: true })
    const badCases = [
        ['H01 search_doc 非法正则报 EARGS', () => wordApi.searchDoc({ query: '[abc', regex: true }), 'EARGS'],
        ['H02 find_positions 非法正则报 EARGS', () => wordApi.findPositions({ findText: '[abc', regex: true }), 'EARGS'],
        ['H03 replace_doc_text 非法正则报 EARGS', () => wordApi.replaceDocText({ find: '[abc', replace: 'x', regex: true }), 'EARGS'],
        ['H04 replace_doc_text(dryRun) 非法正则报 EARGS', () => wordApi.replaceDocText({ find: '[abc', replace: 'x', regex: true, dryRun: true }), 'EARGS'],
        ['H05 format_text_range 非法正则报 EARGS', () => wordApi.formatTextRange({ find: '[abc', regex: true, bold: true }), 'EARGS'],
        ['H06 replace_doc_text 非法 scope 报 EARGS', () => wordApi.replaceDocText({ find: '华', replace: 'X', scope: 'bogus' }), 'EARGS'],
        ['H07 read_doc startPara=-5 报 EARGS', () => wordApi.readDoc({ startPara: -5 }), 'EARGS'],
        ['H08 read_doc endPara<startPara 报 EARGS', () => wordApi.readDoc({ startPara: 5, endPara: 2 }), 'EARGS'],
        ['H09 read_range 越界/负数/倒挂报 EARGS', () => wordApi.readRange({ start: 0, end: 99999 }), 'EARGS'],
        ['H10 replace_range end 越界防止误删全文报 EARGS', () => wordApi.replaceRange({ start: 0, end: 99999, text: 'x' }), 'EARGS'],
        ['H11 format_paragraphs 非法 align/color/size/headingLevel 报 EARGS', () => wordApi.formatParagraphs({ startPara: 1, align: 'bogus' }), 'EARGS'],
        ['H12 format_paragraphs 非法 color 报 EARGS', () => wordApi.formatParagraphs({ startPara: 1, color: 'not-a-color' }), 'EARGS'],
        ['H13 format_paragraphs headingLevel=99 报 EARGS', () => wordApi.formatParagraphs({ startPara: 1, headingLevel: 99 }), 'EARGS'],
        ['H14 format_text_range 越界偏移报 EARGS', () => wordApi.formatTextRange({ start: 0, end: 99999, bold: true }), 'EARGS'],
        ['H15 set_page_setup 非法 section/orientation/unit/columns 报 EARGS', () => wordApi.setPageSetup({ section: 99, marginTop: 2 }), 'EARGS'],
        ['H16 set_page_setup 负页边距报 EARGS', () => wordApi.setPageSetup({ marginTop: -5 }), 'EARGS'],
        ['H17 manage_header_footer 非法 section/headerType/pageNumberFormat 报 EARGS', () => wordApi.manageHeaderFooter({ action: 'add_page_number', pageNumberFormat: 'bogus' }), 'EARGS'],
        ['H18 insert_break 非法 position 报 EARGS', () => wordApi.insertBreak({ type: 'page', position: 'bogus' }), 'EARGS'],
        ['H19 insert_toc upper>lower 报 EARGS', () => wordApi.insertToc({ action: 'insert', upperLevel: 5, lowerLevel: 2 }), 'EARGS'],
        ['H20 manage_word_table write_data 越界报 EARGS', () => wordApi.manageWordTable({ action: 'write_data', tableIndex: 1, startRow: 99, startCol: 99, data: [['x']] }), 'EARGS'],
        ['H21 manage_word_table split_cell 越界报 EARGS', () => wordApi.manageWordTable({ action: 'split_cell', tableIndex: 1, row: 99, col: 99 }), 'EARGS'],
        ['H22 manage_word_table sort 越界列/非法顺序报 EARGS', () => wordApi.manageWordTable({ action: 'sort', tableIndex: 1, column: 99 }), 'EARGS'],
        ['H23 manage_word_table set_widths 负列宽报 EARGS', () => wordApi.manageWordTable({ action: 'set_widths', tableIndex: 1, colWidths: [-3] }), 'EARGS'],
        ['H24 smart_fill_field 非法 fillMode 报 EARGS', () => wordApi.smartFillField({ keyword: '华', value: 'x', fillMode: 'bogus' }), 'EARGS'],
        ['H25 manage_lists 非法 listType 报 EARGS', () => wordApi.manageLists({ action: 'apply', listType: 'bogus', paragraphs: [3] }), 'EARGS'],
        ['H26 manage_captions 非法 action 报 EARGS', () => wordApi.manageCaptions({ action: 'bogus' }), 'EARGS'],
        ['H27 insert_image 负宽度报 EARGS', () => wordApi.insertImage({ path: 'x.png', width: -5 }), 'EARGS'],
        ['H28 insert_text position="after" 缺锚点报 EARGS', () => wordApi.insertText({ text: 'hi', position: 'after' }), 'EARGS'],
        ['H29 proofread_doc 非法 mode 报 EARGS', () => wordApi.proofreadDoc({ mode: 'bogus' }), 'EARGS'],
        ['H30 undo_doc steps=0 / 越界步数报 EARGS', () => {
            wordApi.insertText({ text: '快照测试' })
            wordApi.formatParagraphs({ startPara: 1, bold: true })
            wordApi.undoDoc({ steps: 999 })
        }, 'EARGS']
    ]
    for (const [label, fn, code] of badCases) {
        await ckThrows(label, fn, code)
    }
}

/* ============================================================================
 * [I] 真机 WPS 反馈四大缺陷专项回归（方向二次互换 / 假目录漏报 / 非破坏与全对象撤销 / 撤销栈深度）
 * ============================================================================ */
console.log('\n[I] 真机 WPS 反馈四大缺陷专项回归')
{
    const prevWin = globalThis.window
    const makeRealLikeWps = () => {
        const paras = [
            { text: '报告标题', style: '标题 1', level: 1 },
            { text: '目录', style: '目录标题', level: 0 },
            { text: '一、引言', style: '标题 1', level: 1 },
            { text: '北京现有案例分析背景与目标说明正文内容。', style: '正文', level: 0 },
            { text: '1.1 现状概述', style: '标题 2', level: 2 },
            { text: '这里有官方网站以及相关说明文本。', style: '正文', level: 0 },
            { text: '二、技术路线', style: '标题 1', level: 1 },
            { text: '技术路线正文包含第一参考、第二参考、第三参考、第四参考、第五参考、第六参考、第七参考、第八参考。', style: '正文', level: 0 },
            { text: '三、结论', style: '标题 1', level: 1 },
            { text: '结论段落与书签锚点一、书签锚点二、书签锚点三、书签锚点四、书签锚点五、书签锚点六、书签锚点七、书签锚点八。', style: '正文', level: 0 },
            { text: '参考文献', style: '标题 1', level: 1 },
            { text: '1. 示例文献条目。', style: '正文', level: 0 }
        ]
        const recompute = () => {
            let cur = 0
            for (const p of paras) { p.s = cur; cur += p.text.length + 1; p.e = cur }
        }
        recompute()

        const tocs = []
        const bms = []
        const hls = []
        const shapes = []
        let contentNukedCount = 0

        const makeHf = (kind, type) => {
            const hf = {
                _text: '',
                _fields: [],
                LinkToPrevious: type !== 1,
                Range: null
            }
            const makeDup = (pos, endPos = pos) => {
                const dup = {
                    _pos: pos,
                    _end: endPos,
                    SetRange(s, e) { dup._pos = Math.max(0, Number(s) || 0); dup._end = Math.max(dup._pos, Number(e) || dup._pos) },
                    Collapse(dir) { dup._pos = Number(dir) === 0 ? dup._end : dup._pos; dup._end = dup._pos },
                    InsertAfter(s) {
                        hf._text = hf._text.slice(0, dup._end) + String(s) + hf._text.slice(dup._end)
                        dup._end += String(s).length
                    },
                    get Text() { return hf._text.slice(dup._pos, dup._end) },
                    set Text(v) {
                        const s = String(v ?? '')
                        hf._text = hf._text.slice(0, dup._pos) + s + hf._text.slice(dup._end)
                        dup._end = dup._pos + s.length
                    },
                    Fields: {
                        Add(_r, fType) {
                            const t = Number(fType) || 33
                            const res = t === 33 ? '3' : (t === 26 ? '7' : '')
                            hf._text = hf._text.slice(0, dup._pos) + res + hf._text.slice(dup._end)
                            dup._end = dup._pos + res.length
                            hf._fields.push({ Type: t, Code: { Text: t === 33 ? ' PAGE ' : ' NUMPAGES ' }, Result: { Text: res }, Delete() { const i = hf._fields.indexOf(this); if (i >= 0) hf._fields.splice(i, 1) } })
                        }
                    }
                }
                return dup
            }
            hf.Range = {
                Start: 0,
                Font: { Name: '宋体', Size: 9, Color: 0, Bold: false },
                ParagraphFormat: { Alignment: 1, Borders: { Item: () => ({ LineStyle: 0, LineWidth: 0, Color: 0 }) } },
                get Duplicate() { return makeDup(0, hf._text.length) },
                get Text() { return hf._text },
                set Text(v) {
                    const next = String(v ?? '')
                    if (!next) hf._fields.length = 0
                    hf._text = next
                },
                Fields: {
                    get Count() { return hf._fields.length },
                    Item: (i) => hf._fields[i - 1],
                    // 模拟真机 WPS：直接传未 Collapse 的 Range 调用 Fields.Add 会覆盖整段文字！
                    Add(_r, fType) {
                        const t = Number(fType) || 33
                        const res = t === 33 ? '3' : (t === 26 ? '7' : '')
                        hf._text = res
                        hf._fields.length = 0
                        hf._fields.push({ Type: t, Code: { Text: t === 33 ? ' PAGE ' : ' NUMPAGES ' }, Result: { Text: res }, Delete() { const i = hf._fields.indexOf(this); if (i >= 0) hf._fields.splice(i, 1) } })
                    }
                }
            }
            return hf
        }

        // 模拟真机 WPS COM：设置 Orientation 时自动互换 PageWidth 与 PageHeight！
        const psObj = {
            _ori: 0,
            _w: 21.0 * 28.3464567,
            _h: 29.7 * 28.3464567,
            get Orientation() { return psObj._ori },
            set Orientation(v) {
                const next = Number(v) === 1 ? 1 : 0
                if (next !== psObj._ori) {
                    const tmp = psObj._w
                    psObj._w = psObj._h
                    psObj._h = tmp
                    psObj._ori = next
                }
            },
            get PageWidth() { return psObj._w },
            set PageWidth(v) { psObj._w = Number(v) },
            get PageHeight() { return psObj._h },
            set PageHeight(v) { psObj._h = Number(v) },
            TopMargin: 3.7 * 28.3464567,
            BottomMargin: 3.5 * 28.3464567,
            LeftMargin: 2.8 * 28.3464567,
            RightMargin: 2.6 * 28.3464567,
            Gutter: 0,
            HeaderDistance: 42.5,
            FooterDistance: 49.6,
            DifferentFirstPageHeaderFooter: 0,
            OddAndEvenPagesHeaderFooter: 0,
            MirrorMargins: 0,
            TextColumns: { _c: 1, Spacing: 21.25, LineBetween: 0, get Count() { return this._c }, SetCount(n) { this._c = n } },
            LineNumbering: { Active: 0, StartingNumber: 1, CountBy: 1 }
        }
        const headers = { 1: makeHf('header', 1), 2: makeHf('header', 2), 3: makeHf('header', 3) }
        const footers = { 1: makeHf('footer', 1), 2: makeHf('footer', 2), 3: makeHf('footer', 3) }
        const sec1 = { Index: 1, PageSetup: psObj, Headers: (t) => headers[t], Footers: (t) => footers[t] }

        const makeRange = (s, e) => ({
            Start: s,
            End: e,
            get Text() { return paras.map((p) => `${p.text}\r`).join('').slice(s, e) },
            set Text(v) {
                const full = paras.map((p) => `${p.text}\r`).join('')
                const next = full.slice(0, s) + String(v) + full.slice(e)
                const lines = next.replace(/\r$/, '').split('\r')
                paras.length = 0
                for (const l of lines) paras.push({ text: l, style: '正文', level: 0 })
                recompute()
            },
            Collapse() {},
            InsertAfter(chunk) {
                const lines = String(chunk || '').replace(/\r+$/, '').split(/\r?\n|\r/)
                if (paras.length === 1 && paras[0].text === '') paras.length = 0
                for (const l of lines) paras.push({ text: l, style: '正文', level: 0 })
                recompute()
            },
            InsertBefore(chunk) {
                const lines = String(chunk || '').replace(/\r+$/, '').split(/\r?\n|\r/)
                paras.unshift(...lines.map((l) => ({ text: l, style: '正文', level: 0 })))
                recompute()
            }
        })

        const doc = {
            Name: '真机反馈模拟.docx',
            FullName: 'C:\\docs\\真机反馈模拟.docx',
            Saved: true,
            ReadOnly: false,
            TrackRevisions: false,
            _getNukes: () => contentNukedCount,
            _resetNukes: () => { contentNukedCount = 0 },
            _setParas(arr) {
                paras.length = 0
                for (const x of arr) paras.push({ ...x })
                recompute()
            },
            Sections: { Count: 1, Item: (i) => i === 1 ? sec1 : undefined },
            PageSetup: psObj,
            Paragraphs: {
                get Count() { return paras.length },
                Item(i) {
                    const obj = paras[i - 1]
                    if (!obj) return undefined
                    return {
                        get Style() { return obj.style },
                        set Style(v) {
                            obj.style = typeof v === 'object' ? (v.NameLocal || v.Name) : String(v)
                            const m = /(?:标题|Heading)\s*([1-9])/i.exec(obj.style)
                            obj.level = m ? Number(m[1]) : 0
                        },
                        Format: {
                            get OutlineLevel() { return obj.level > 0 ? obj.level : 10 },
                            set OutlineLevel(v) { obj.level = v >= 1 && v <= 9 ? v : 0 },
                            Alignment: 0
                        },
                        Range: {
                            Start: obj.s,
                            End: obj.e,
                            get Text() { return `${obj.text}\r` },
                            set Text(v) { obj.text = String(v).replace(/\r$/, ''); recompute() }
                        }
                    }
                }
            },
            Tables: { Count: 0, Item: () => undefined },
            TablesOfContents: {
                get Count() { return tocs.length },
                Item: (i) => tocs[i - 1],
                Add(rng, useH = true, u = 1, l = 3, useF = true) {
                    const t = {
                        Range: rng, UseHeadingStyles: !!useH, UpperHeadingLevel: u, LowerHeadingLevel: l, UseFields: !!useF,
                        IncludePageNumbers: true, RightAlignPageNumbers: true, UseHyperlinks: true, TabLeader: 1,
                        Update() {},
                        Delete() { const i = tocs.indexOf(t); if (i >= 0) tocs.splice(i, 1) }
                    }
                    tocs.push(t)
                    return t
                }
            },
            Bookmarks: {
                get Count() { return bms.length },
                Exists: (nm) => bms.some((b) => b.Name === nm),
                Item: (k) => typeof k === 'number' ? bms[k - 1] : bms.find((b) => b.Name === k),
                Add(nm, rng) {
                    const b = { Name: nm, Start: rng.Start, End: rng.End, get Range() { return makeRange(b.Start, b.End) }, Delete() { const i = bms.indexOf(b); if (i >= 0) bms.splice(i, 1) } }
                    const idx = bms.findIndex((x) => x.Name === nm)
                    if (idx >= 0) bms[idx] = b; else bms.push(b)
                    return b
                }
            },
            Hyperlinks: {
                get Count() { return hls.length },
                Item: (i) => hls[i - 1],
                Add(anchor, address = '', subAddress = '', screenTip = '', textToDisplay = '') {
                    if (anchor && textToDisplay) anchor.Text = textToDisplay
                    const h = {
                        Address: address, SubAddress: subAddress, ScreenTip: screenTip, TextToDisplay: textToDisplay,
                        Range: anchor,
                        Delete() { const i = hls.indexOf(h); if (i >= 0) hls.splice(i, 1) }
                    }
                    hls.push(h)
                    return h
                }
            },
            InlineShapes: {
                get Count() { return shapes.length },
                Item: (i) => shapes[i - 1],
                AddPicture(p) { const s = { _p: p }; shapes.push(s); return s }
            },
            Footnotes: { Count: 0, Item: () => undefined },
            Endnotes: { Count: 0, Item: () => undefined },
            Comments: { Count: 0, Item: () => undefined },
            Revisions: { Count: 0, Item: () => undefined },
            Content: {
                get Start() { return 0 },
                get End() { return paras.length ? paras[paras.length - 1].e : 0 },
                get Text() { return paras.map((p) => p.text).join('\r') },
                set Text(v) {
                    // 模拟真机 WPS：清空 Content.Text 会连带抹掉所有目录域、书签与超链接！
                    if (String(v ?? '') === '') {
                        contentNukedCount++
                        tocs.length = 0
                        bms.length = 0
                        hls.length = 0
                        paras.length = 0
                        paras.push({ text: '', style: '正文', level: 0 })
                        recompute()
                    }
                }
            },
            Range: makeRange,
            ComputeStatistics: (t) => t === 2 ? 2 : paras.reduce((s, p) => s + p.text.replace(/\s+/g, '').length, 0)
        }
        return { doc, app: { __isMock: true, __hostType: 'wps', ActiveDocument: doc, Documents: { Count: 1, Item: () => doc } } }
    }

    const { doc, app } = makeRealLikeWps()
    globalThis.window = { Application: app }

    // 预置 1 个真目录域 + 8 个书签 + 9 个超链接（完全复现真机测试前状态）
    wordApi.insertToc({ action: 'insert', match: '目录', position: 'after' })
    for (let i = 1; i <= 8; i++) {
        const label = `书签锚点${'一二三四五六七八'[i - 1]}`
        const pos = wordApi.findPositions({ findText: label }).results[0]
        wordApi.manageBookmarks({ action: 'add', name: `bm_${i}`, start: pos.start, end: pos.end })
    }
    const hlLabels = ['官方网站', '第一参考', '第二参考', '第三参考', '第四参考', '第五参考', '第六参考', '第七参考', '第八参考']
    for (let i = 0; i < hlLabels.length; i++) {
        const pos = wordApi.findPositions({ findText: hlLabels[i] }).results[0]
        wordApi.manageHyperlinks({ action: 'add', start: pos.start, end: pos.end, url: `https://example.com/${i + 1}`, text: hlLabels[i] })
    }

    // I1 & I2: 自动互换宽高的真机 COM 下设置 landscape 必须真正得到 29.7×21，切回 portrait 得到 21×29.7
    const cpInit = wordApi.captureDocCheckpoint({ label: '真机基线' })
    const landRes = wordApi.setPageSetup({ orientation: 'landscape', marginTop: 2.5, marginBottom: 2.5, marginLeft: 2, marginRight: 2, columns: 2, unit: 'cm' })
    ck('I1 自动互换宽高的真机 COM 设置 landscape 得到 29.7×21（无二次互换）',
        landRes.pageSetup.orientation === 'landscape' && Math.abs(landRes.pageSetup.pageWidthCm - 29.7) < 0.2 && Math.abs(landRes.pageSetup.pageHeightCm - 21) < 0.2,
        JSON.stringify(landRes.pageSetup))
    const landPaperRes = wordApi.setPageSetup({ paperSize: 'A4', orientation: 'portrait', unit: 'cm' })
    ck('I2 paperSize+orientation 切回 portrait 得到 21×29.7',
        landPaperRes.pageSetup.orientation === 'portrait' && Math.abs(landPaperRes.pageSetup.pageWidthCm - 21) < 0.2 && Math.abs(landPaperRes.pageSetup.pageHeightCm - 29.7) < 0.2,
        JSON.stringify(landPaperRes.pageSetup))

    // I3: 页脚添加页码域使用 Duplicate+Collapse，不再产生残缺 "3 —"
    const pnI3 = wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', pageNumberFormat: 'dash' })
    const ftTxt = wordApi.manageHeaderFooter({ action: 'get', target: 'footer' }).text
    ck('I3 真机 COM 行为下 add_page_number(dash) 生成完整 "— 3 —" 而非 "3 —"',
        pnI3.preview === '— {PAGE} —' && ftTxt === '— 3 —', `got="${ftTxt}"`)

    // I6: 非破坏撤销（仅改页面设置与页眉页脚后还原，不得清空 doc.Content，TOC/书签/超链接完好无损！）
    doc._resetNukes()
    wordApi.setPageSetup({ orientation: 'landscape', marginTop: 2.5, marginBottom: 2.5, marginLeft: 2, marginRight: 2, columns: 2, unit: 'cm' })
    wordApi.manageHeaderFooter({ action: 'set', target: 'header', text: 'HARNESS 页眉测试' })
    const diffI = wordApi.diffDocCheckpoint(cpInit)
    ck('I9 diffDocCheckpoint 检出 pageSetupChanged 与 headersFootersChanged',
        diffI.pageSetupChanged === true && diffI.headersFootersChanged === true, JSON.stringify(diffI))
    const resNonDestr = wordApi.restoreDocCheckpoint(cpInit)
    const psAfterRestore = wordApi.setPageSetup({ getOnly: true }).pageSetup
    ck('I6 段落未变时 restoreDocCheckpoint 不触碰 doc.Content，恢复页面/页眉页脚并完整保留 TOC/8书签/9超链接',
        doc._getNukes() === 0 &&
        resNonDestr.paragraphsRewritten === false &&
        psAfterRestore.orientation === 'portrait' &&
        Math.abs(psAfterRestore.marginTopCm - 3.7) < 0.1 &&
        psAfterRestore.columns === 1 &&
        wordApi.manageHeaderFooter({ action: 'get', target: 'header' }).text === '' &&
        wordApi.manageHeaderFooter({ action: 'get', target: 'footer' }).text === '' &&
        wordApi.docInfo().tocCount === 1 &&
        wordApi.docInfo().bookmarksCount === 8 &&
        wordApi.docInfo().hyperlinksCount === 9,
        JSON.stringify({ nukes: doc._getNukes(), ps: psAfterRestore, info: wordApi.docInfo() }))

    // I7: 真机 COM 全文重写（增删段落 + 改布局 + 改页眉页脚 + 模拟 Content.Text='' 清空所有域/书签/链接）后仍完整重建！
    doc._resetNukes()
    wordApi.insertHeading({ text: 'HARNESS 测试小标题', level: 2 })
    wordApi.insertText({ text: 'HARNESS 测试正文一段\nHARNESS 测试正文二段' })
    wordApi.setPageSetup({ orientation: 'landscape', columns: 2 })
    wordApi.manageHeaderFooter({ action: 'set', target: 'header', text: 'HARNESS 页眉测试' })
    const resFull = wordApi.restoreDocCheckpoint(cpInit)
    const infoFull = wordApi.docInfo()
    const bmNames = wordApi.manageBookmarks({ action: 'list' }).bookmarks.map((b) => b.text)
    const hlPara = wordApi.readDoc({ startPara: 6, endPara: 6 }).paragraphs[0].text
    ck('I7 增删段落触发全文重写后仍完整恢复 1 目录域 + 8 书签 + 9 超链接（无重复文本）+ 页面与页眉页脚',
        resFull.fullTextRewrite === true &&
        infoFull.paragraphs === cpInit.paragraphs &&
        infoFull.tocCount === 1 &&
        infoFull.bookmarksCount === 8 &&
        infoFull.hyperlinksCount === 9 &&
        bmNames.includes('书签锚点一') && bmNames.includes('书签锚点八') &&
        hlPara === '这里有官方网站以及相关说明文本。' &&
        wordApi.manageHeaderFooter({ action: 'get', target: 'header' }).text === '' &&
        wordApi.setPageSetup({ getOnly: true }).pageSetup.orientation === 'portrait',
        JSON.stringify({ info: infoFull, hlPara, bmCount: bmNames.length }))

    // I10: 存在内嵌图片时执行 fullTextRewrite 必须给出明确警告
    doc.InlineShapes.AddPicture('C:/tmp/pic.png')
    const cpWithImg = wordApi.captureDocCheckpoint({ label: '含图快照' })
    wordApi.insertText({ text: '临时增段触发重写' })
    const imgUndo = wordApi.restoreDocCheckpoint(cpWithImg)
    ck('I10 含内嵌图片触发全文重写时诚实返回 warnings 提示',
        Array.isArray(imgUndo.warnings) && imgUndo.warnings.some((w) => w.includes('图片')),
        JSON.stringify(imgUndo.warnings))

    // I4 & I5: 静态假目录漏报修复（无目录域 + 样式 "目录 1"/"目录 2" + 过期页码 + >15 条长目录）
    const fakeApp = makeRealLikeWps()
    globalThis.window = { Application: fakeApp.app }
    fakeApp.doc._setParas([
        { text: '论文标题', style: '标题 1', level: 1 },
        { text: '引言\t3', style: '目录 1', level: 0 },
        { text: '北京现有案例分析\t3', style: '目录 1', level: 0 },
        { text: '技术路线\t5', style: '目录 2', level: 0 },
        { text: '参考文献\t7', style: '目录 1', level: 0 },
        { text: '正文内容较短，仅约一页。', style: '正文', level: 0 }
    ])
    const audFake1 = wordApi.auditDoc()
    ck('I4 auditDoc 检出无“目录”标题的静态“目录 1/2”假目录及过期页码（issueCount > 0）',
        audFake1.issueCount >= 2 &&
        (audFake1.issues.fakeTocParagraphs || []).length === 4 &&
        (audFake1.issues.staleTocPageNumbers || []).length === 4,
        JSON.stringify({ count: audFake1.issueCount, issues: audFake1.issues }))

    const longFake = [{ text: '目  录', style: '正文', level: 0 }]
    for (let k = 1; k <= 20; k++) {
        longFake.push({ text: `第${k}节 主题说明……${k}`, style: '正文', level: 0 })
    }
    longFake.push({ text: '正文只有很短一段。', style: '正文', level: 0 })
    fakeApp.doc._setParas(longFake)
    const audFake2 = wordApi.auditDoc()
    ck('I5 auditDoc 检出超过 15 行的静态点线伪目录及过期页码',
        (audFake2.issues.fakeTocParagraphs || []).length === 20 &&
        (audFake2.issues.staleTocPageNumbers || []).length >= 18,
        JSON.stringify({ fakeLen: (audFake2.issues.fakeTocParagraphs || []).length, staleLen: (audFake2.issues.staleTocPageNumbers || []).length }))

    // I8: 撤销栈深度提升至 50，且所有写操作均入栈，溢出时明确报告 droppedCount 与 warning
    const { _wordUndoStack, _wordUndoMeta } = await import('../src/core/word/base.js')
    const mockI8 = installMockWordApplication({ force: true })
    _wordUndoStack.length = 0
    _wordUndoMeta.dropped = 0
    for (let i = 1; i <= 35; i++) {
        if (i % 5 === 0) wordApi.setPageSetup({ marginTop: 2 + (i % 3) * 0.1, unit: 'cm' })
        else if (i % 5 === 1) wordApi.insertText({ text: `压测段落 ${i}` })
        else if (i % 5 === 2) wordApi.manageHeaderFooter({ action: 'set', target: 'header', text: `头${i}` })
        else if (i % 5 === 3) wordApi.manageBookmarks({ action: 'add', name: `bm_s_${i}`, start: 0, end: 2 })
        else wordApi.manageWordTable({ action: 'write_cell', tableIndex: 1, row: 2, col: 2, value: String(i) })
    }
    const ul35 = wordApi.listUndo()
    for (let i = 36; i <= 55; i++) wordApi.insertText({ text: `溢出测试 ${i}` })
    const ul55 = wordApi.listUndo()
    ck('I8 35 次混合写操作全部入栈且不淘汰，超过 50 条后上限截断并报 droppedCount 与 warning',
        ul35.maxDepth === 50 && ul35.count === 35 && ul35.droppedCount === 0 &&
        ul55.count === 50 && ul55.droppedCount === 5 && !!ul55.warning &&
        !!mockI8.app.ActiveDocument,
        JSON.stringify({ ul35: { c: ul35.count, d: ul35.droppedCount }, ul55: { c: ul55.count, d: ul55.droppedCount, w: !!ul55.warning } }))

    // I11: 真机文档 5 条重复字误报清零（迟迟/不同同学/无感感知/一个个）
    const fpCheck = wordApi.proofreadDoc({ text: '预定后同学迟迟不来取餐，满足饭量不同同学的需求，采取无感感知等先进技术，只需要厨师一个个把菜盛到餐盘中，一个个的装盘打包。' })
    ck('I11 真机文档 5 条校对误报（迟迟/不同同学/无感感知/一个个）全部清零', fpCheck.issueCount === 0, JSON.stringify(fpCheck.issues))

    globalThis.window = prevWin
}

/* ============================================================================
 * [J] 学术论文专项排版与 GB/T 7713 / 7714 合规分析
 * ============================================================================ */
console.log('\n[J] 学术论文专项排版与 GB/T 7713 / 7714 合规分析')
{
    const mockJ = installMockWordApplication({ force: true })
    const docJ = mockJ.app.ActiveDocument
    // 清空演示段落，注入一篇完整结构 + 多项合规隐患的论文
    docJ._restoreParagraphs([
        { text: '基于计算思维的智能系统优化研究', style: '正文', level: 0 },
        { text: '——以高校智慧食堂为例', style: '正文', level: 0 },
        { text: '学院：人工智能学院', style: '正文', level: 0 },
        { text: '作者：张三', style: '正文', level: 0 },
        { text: '摘要', style: '正文', level: 0 },
        { text: '本文研究高校智慧食堂结算流程优化方案，提出基于视觉识别的动态称重机制。', style: '正文', level: 0 },
        { text: '关键词：计算思维，智慧食堂，视觉识别', style: '正文', level: 0 },
        { text: 'Abstract', style: '正文', level: 0 },
        { text: 'This paper studies intelligent campus dining optimization.', style: '正文', level: 0 },
        { text: '目录', style: '目录标题', level: 0 },
        { text: '1 绪论\t1', style: '目录 1', level: 0 },
        { text: '1 绪论', style: '正文', level: 0 },
        { text: '随着人工智能的发展，智慧食堂正逐步普及，详见文献[1]与[9]。', style: '正文', level: 0 },
        { text: '1.1 研究背景', style: '正文', level: 0 },
        { text: '校园就餐高峰期常出现排队拥堵问题。', style: '正文', level: 0 },
        { text: '表 1 典型方案性能对比', style: '正文', level: 0 },
        { text: '图 1 系统总体架构图', style: '正文', level: 0 },
        { text: '图 3 数据流转示意图', style: '正文', level: 0 },
        { text: '3 结论', style: '正文', level: 0 },
        { text: '本研究有效提升了结算效率并降低排队时间。', style: '正文', level: 0 },
        { text: '参考文献', style: '正文', level: 0 },
        { text: '[1] 王明. 计算思维导论[M]. 北京: 高等教育出版社, 2024.', style: '正文', level: 0 },
        { text: '[3] 李华. 智慧食堂研究综述. 计算机应用, 2025', style: '正文', level: 0 },
        { text: '[3] 赵刚. 重复编号文献[J]. 软件学报, 2025.', style: '正文', level: 0 },
        { text: '[2] 陈敏. 乱序未引用文献[J]. 自动化学报, 2023.', style: '正文', level: 0 },
        { text: '致谢', style: '正文', level: 0 },
        { text: '感谢导师在研究过程中给予的悉心指导。', style: '正文', level: 0 }
    ])

    // J1 & J2: analyzeThesisStructure 分区与 GB/T 合规检查
    const jAna = wordApi.formatThesis({ action: 'analyze', profile: 'general' })
    ck('J1 analyzeThesisStructure 准确识别封面/摘要/关键词/目录/未套样式标题/题注/参考文献/致谢',
        jAna.structure.title === 1 &&
        jAna.structure.subtitle === 2 &&
        jAna.structure.coverMetaCount === 2 &&
        jAna.structure.hasAbstractZh === true &&
        jAna.structure.hasKeywordsZh === true &&
        jAna.structure.hasAbstractEn === true &&
        jAna.structure.hasKeywordsEn === false &&
        jAna.structure.tocEntriesCount === 1 &&
        jAna.structure.promoteCandidates.length >= 4 &&
        jAna.structure.tableCaptionsCount === 1 &&
        jAna.structure.figureCaptionsCount === 2 &&
        jAna.structure.referencesCount === 4 &&
        jAna.structure.hasAcknowledgements === true,
        JSON.stringify(jAna.structure))
    ck('J2 GB/T 7713/7714 合规检查检出关键词逗号/缺英文关键词/缺文献标识/缺句点/重号/乱序/图题断档/章号跳号/悬空引用',
        jAna.compliance.keywordIssues.length >= 1 &&
        jAna.compliance.missingAbstractOrKeywords.length >= 1 &&
        jAna.compliance.referenceIssues.some((r) => r.issue === 'missing_type_tag') &&
        jAna.compliance.referenceIssues.some((r) => r.issue === 'missing_period') &&
        jAna.compliance.referenceIssues.some((r) => r.issue === 'duplicate_number') &&
        jAna.compliance.referenceIssues.some((r) => r.issue === 'out_of_order') &&
        jAna.compliance.captionSequenceGaps.length === 1 &&
        jAna.compliance.headingNumberGaps.length === 1 &&
        jAna.compliance.danglingCitations.includes(9) &&
        jAna.compliance.uncitedReferences.includes(2),
        JSON.stringify(jAna.compliance))

    // J3: dryRun 零写入
    const jDry = wordApi.formatThesis({ action: 'format', profile: 'general', dryRun: true })
    ck('J3 formatThesis dryRun 零写入且跳过目录与封面信息',
        jDry.dryRun === true && jDry.affectedCounts.skippedToc === 2 && jDry.affectedCounts.skippedCoverMeta === 2 &&
        docJ.Paragraphs.Item(12).Format.OutlineLevel === 10)

    // J4: general 专项排版执行（提升标题、字体分离、悬挂缩进、三线表、表题 keepWithNext、保护目录与封面）
    const jRun = wordApi.formatThesis({ action: 'format', profile: 'general' })
    const pBody = docJ.Paragraphs.Item(13)
    const pCapTbl = docJ.Paragraphs.Item(16)
    const pRef1 = docJ.Paragraphs.Item(22)
    const pTocEntry = docJ.Paragraphs.Item(11)
    const tbl1 = docJ.Tables.Item(1)
    ck('J4 formatThesis(general) 提升标题+宋体/Times New Roman+参考文献悬挂缩进+表题keepWithNext+三线表+保护目录',
        jRun.applied === true &&
        jRun.promotedHeadings >= 4 &&
        jRun.tablesStyled === 1 &&
        docJ.Paragraphs.Item(12).Format.OutlineLevel === 1 &&
        docJ.Paragraphs.Item(14).Format.OutlineLevel === 2 &&
        pBody.Range.Font.NameFarEast === '宋体' &&
        pBody.Range.Font.NameAscii === 'Times New Roman' &&
        pBody.Format.FirstLineIndent === 24 &&
        pCapTbl.Format.KeepWithNext === -1 &&
        pRef1.Format.FirstLineIndent === -21 &&
        pRef1.Range.Font.Size === 10.5 &&
        pTocEntry.Style === '目录 1' &&
        tbl1.Borders.Item(-1).LineWidth === 12 &&
        tbl1.Borders.Item(-3).LineWidth === 12 &&
        tbl1.Rows.Item(1).HeadingFormat === -1 &&
        tbl1.Rows.Item(2).HeadingFormat === 0,
        JSON.stringify({ promoted: jRun.promotedHeadings, refIndent: pRef1.Format.FirstLineIndent, refSize: pRef1.Range.Font.Size, tocStyle: pTocEntry.Style }))

    // J7: 单步 undo_doc 完整回退
    const uJ = wordApi.undoDoc()
    ck('J7 formatThesis 单步 undo_doc 完整回退排版前状态', uJ.undone === true && docJ.Paragraphs.Item(12).Format.OutlineLevel === 10)

    // J5: master 硕博双面装订（3 节 + 装订线 0.5cm + 首页/奇偶页不同 + 前置罗马页码 + 正文阿拉伯页码从 1 开始）
    const jMaster = wordApi.formatThesis({ action: 'format', profile: 'master' })
    const s2Foot = docJ.Sections.Item(2).Footers(1)
    const s3Foot = docJ.Sections.Item(3).Footers(1)
    ck('J5 formatThesis(master) 自动三分节（封面空/摘要目录小写罗马/正文阿拉伯从1起）+装订线0.5cm',
        jMaster.sectionsCount >= 3 && jMaster.sectionedForNumbering === true &&
        s2Foot.PageNumbers.NumberStyle === 2 &&
        s3Foot.PageNumbers.NumberStyle === 0 &&
        s3Foot.PageNumbers.StartingNumber === 1 &&
        docJ.Sections.Item(1).PageSetup.DifferentFirstPageHeaderFooter === -1 &&
        docJ.Sections.Item(1).PageSetup.OddAndEvenPagesHeaderFooter === -1,
        JSON.stringify({ secs: jMaster.sectionsCount, s2Style: s2Foot.PageNumbers.NumberStyle, s3Style: s3Foot.PageNumbers.NumberStyle }))

    // J6: journal 期刊紧凑版 + 正文双栏
    const jJournal = wordApi.formatThesis({ action: 'format', profile: 'journal', bodyColumns: 2 })
    const lastSec = docJ.Sections.Item(jJournal.sectionsCount)
    ck('J6 formatThesis(journal, bodyColumns=2) 五号紧凑正文+正文节双栏',
        jJournal.applied === true && lastSec.PageSetup.TextColumns.Count === 2 && docJ.Paragraphs.Item(13).Range.Font.Size === 10.5)

    // J8: format_paragraphs 接受 paraIndex 单段参数（不再静默落回全文 defaultAll！）
    const p1SizeBefore = docJ.Paragraphs.Item(1).Range.Font.Size
    const fmtSingle = wordApi.formatParagraphs({ paraIndex: 15, bold: true, size: 13 })
    ck('J8 format_paragraphs 支持 paraIndex 单段定向格式化，不误伤全文',
        fmtSingle.formatted === 1 && docJ.Paragraphs.Item(1).Range.Font.Size === p1SizeBefore)

    // J9: Chat 只读模式放行 analyze/dryRun，拦截 format
    const wRunnerJ = createWordToolRunner(wordApi)
    const jRoOk = await wRunnerJ.__run('format_thesis', { action: 'analyze' }, { readOnly: true })
    let jRoBlocked = false
    try { await wRunnerJ.__run('format_thesis', { action: 'format', profile: 'general' }, { readOnly: true }) } catch (e) { jRoBlocked = e.code === 'EREADONLY' }
    ck('J9 Chat 只读模式放行 format_thesis(analyze) 并拦截 format_thesis(format)',
        jRoOk.action === 'analyze' && jRoBlocked)

    // J10: 非法参数报 EARGS
    await ckThrows('J10 format_thesis 非法 profile 报 EARGS', () => wordApi.formatThesis({ profile: 'bogus' }), 'EARGS')
    await ckThrows('J10b format_thesis 非法 action 报 EARGS', () => wordApi.formatThesis({ action: 'bogus' }), 'EARGS')
}

/* ============================================================================
 * [K] Harness 8 项缺陷专项回归（目录幂等与原子保护 / 域结果可见 / 偏移增量 / 命中清单 / 论文冲突预检 / 分节大纲 / 体检防漏报 / batch 回滚状态）
 * ============================================================================ */
console.log('\n[K] Harness 8 项缺陷专项回归')
{
    const mockK = installMockWordApplication({ force: true })
    const docK = mockK.app.ActiveDocument
    const kRunner = createWordToolRunner(wordApi)

    // 先准备干净的带标题/正文/页脚文档
    wordApi.insertText({ text: '第一章 引言', position: 'end', style: '标题 1', level: 1 })
    wordApi.insertText({ text: '这里是第一章的正文内容，用于测试目录域与段落漂移信息。', position: 'end' })
    wordApi.insertText({ text: '1.1 研究背景', position: 'end', style: '标题 2', level: 2 })
    wordApi.insertText({ text: '这里是背景说明正文。', position: 'end' })
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page' })

    // K1: insert_toc 同参数连续调用幂等（不叠不删）
    const toc1 = wordApi.insertToc({ action: 'insert' })
    const toc2 = wordApi.insertToc({ action: 'insert' })
    const toc3 = wordApi.insertToc({ action: 'insert' })
    ck('K1 insert_toc 同参数连续 3 次调用幂等保持 tocCount=1（updated_existing）',
        toc1.tocCount === 1 && toc2.tocCount === 1 && toc3.tocCount === 1 &&
        toc2.mode === 'updated_existing' && toc2.idempotent === true &&
        toc3.mode === 'updated_existing' && docK.TablesOfContents.Count === 1,
        JSON.stringify({ t1: toc1.mode, t2: toc2.mode, t3: toc3.mode, cnt: docK.TablesOfContents.Count }))

    // K2: insert_toc 替换重建时若 Add 瞬态失败（5参+1参回退均抛错），自动回滚恢复旧目录并报 ETOC_FAILED
    const origAdd = docK.TablesOfContents.Add
    let addCalls = 0
    let tocFailErr = null
    docK.TablesOfContents.Add = function (...args) {
        addCalls++
        if (addCalls <= 2) throw new Error('模拟 WPS Add 瞬态异常')
        return origAdd.apply(this, args)
    }
    try {
        wordApi.insertToc({ action: 'insert', position: 'start' })
    } catch (e) {
        tocFailErr = e
    } finally {
        docK.TablesOfContents.Add = origAdd
    }
    ck('K2 insert_toc 失败时原子回滚保留旧目录并抛出 ETOC_FAILED',
        tocFailErr && tocFailErr.code === 'ETOC_FAILED' &&
        tocFailErr.restoredPreviousToc === true &&
        docK.TablesOfContents.Count === 1,
        JSON.stringify({ code: tocFailErr && tocFailErr.code, restored: tocFailErr && tocFailErr.restoredPreviousToc, cnt: docK.TablesOfContents.Count, addCalls }))

    // K3: insert_toc(inspect) 只读可见 fieldsStatus + update_fields 返回 fieldsStatus
    const inspRes = await kRunner.__run('insert_toc', { action: 'inspect' }, { readOnly: true })
    const updRes = wordApi.insertToc({ action: 'update_fields' })
    ck('K3 insert_toc(inspect) 只读放行并返回 fieldsStatus；update_fields 返回刷新明细',
        inspRes.action === 'inspect' &&
        inspRes.fieldsStatus && Array.isArray(inspRes.fieldsStatus.tocs) &&
        Array.isArray(inspRes.fieldsStatus.footerPreviews) &&
        updRes.fieldsStatus && typeof updRes.fieldsStatus.fieldsTotal === 'number' &&
        updRes.tocCount === 1,
        JSON.stringify({ insp: inspRes.fieldsStatus, upd: updRes.fieldsCount }))

    // K4: insert_text / delete_paragraphs 返回 insertedRange / shiftDelta / shiftedAfterPara / insertedPreview / neighbors
    const insDelta = wordApi.insertText({ text: '临时插入甲\n临时插入乙', position: 'after', paraIndex: 2 })
    const delDelta = wordApi.deleteParagraphs({ paragraphs: [insDelta.insertedRange.startPara, insDelta.insertedRange.endPara] })
    ck('K4 insert_text 与 delete_paragraphs 返回段号区间、漂移量与相邻段预览',
        insDelta.insertedRange && insDelta.insertedRange.startPara === 3 && insDelta.insertedRange.endPara === 4 &&
        insDelta.shiftDelta === 2 && insDelta.shiftedAfterPara === 3 &&
        Array.isArray(insDelta.insertedPreview) && insDelta.insertedPreview.length === 2 &&
        delDelta.shiftDelta === -2 && delDelta.shiftedAfterPara === 3 &&
        delDelta.neighbors && delDelta.neighbors.before && delDelta.neighbors.before.index === 2,
        JSON.stringify({ insDelta: insDelta.insertedRange, shift: insDelta.shiftDelta, delShift: delDelta.shiftDelta, nb: delDelta.neighbors }))

    // K5: format_paragraphs / copy_format 返回 affected / skipped / headings
    const fmtRes = wordApi.formatParagraphs({ paragraphs: [1, 2], bold: true })
    const cpRes = wordApi.copyFormat({ fromPara: 1, startPara: 1, endPara: 3 })
    ck('K5 format_paragraphs 与 copy_format 返回 affected、skipped 与 headings 清单',
        Array.isArray(fmtRes.affected) && fmtRes.affected.length === 2 &&
        Array.isArray(fmtRes.headings) &&
        Array.isArray(cpRes.affected) && cpRes.affected.length === 2 &&
        Array.isArray(cpRes.skipped) && cpRes.skipped.some((s) => s.index === 1 && s.reason === 'excluded_source_para'),
        JSON.stringify({ fmtAffected: fmtRes.affected, cpSkipped: cpRes.skipped }))

    // K6: format_thesis 返回 conflicts + planDetails，且 preserveExistingPageSetup 保留原页面设置（即使 P3 已被 copyFormat 标成 H1 也不中途崩溃）
    wordApi.setPageSetup({ marginTop: 3.7, marginBottom: 3.5, marginLeft: 2.8, marginRight: 2.6, unit: 'cm' })
    const thDry = wordApi.formatThesis({ action: 'format', profile: 'general', dryRun: true })
    const thPres = wordApi.formatThesis({ action: 'format', profile: 'general', preserveExistingPageSetup: true, preserveExistingHeaderFooter: true })
    const curPs = wordApi.setPageSetup({ getOnly: true }).pageSetup
    ck('K6 format_thesis 返回 planDetails 与 conflicts；preserveExistingPageSetup 保留原页边距',
        thDry.planDetails && Array.isArray(thDry.planDetails.h1) && Array.isArray(thDry.planDetails.body) &&
        Array.isArray(thDry.conflicts) && thDry.conflicts.some((c) => c.type === 'page_setup_override') &&
        thDry.conflicts.some((c) => c.type === 'header_footer_override') &&
        thPres.preservedPageSetup === true && thPres.preservedHeaderFooter === true &&
        Math.abs(curPs.marginTopCm - 3.7) <= 0.1,
        JSON.stringify({ conflicts: thDry.conflicts.map((c) => c.type), topCm: curPs.marginTopCm }))

    // K7: get_section_outline（独立工具 + set_page_setup/manage_header_footer action:"outline" + Chat 只读放行）
    const out1 = await kRunner.__run('get_section_outline', {}, { readOnly: true })
    const out2 = wordApi.setPageSetup({ action: 'outline' })
    const out3 = wordApi.manageHeaderFooter({ action: 'outline' })
    ck('K7 get_section_outline 一次只读返回分节/页面/页眉页脚/页码样式/目录概况',
        out1.sectionsCount >= 1 && Array.isArray(out1.sections) &&
        out1.sections[0].pageSetup && out1.sections[0].headers && out1.sections[0].footers &&
        out1.sections[0].footers.primary && typeof out1.sections[0].footers.primary.numberStyle === 'string' &&
        out2.sectionsCount === out1.sectionsCount && out3.sectionsCount === out1.sectionsCount,
        JSON.stringify({ secs: out1.sectionsCount, footer: out1.sections[0].footers.primary }))

    // K8: audit_doc 检出目录域残余空段、域错误、孤立静态目录行与未刷新 0 页码域
    const mockBad = installMockWordApplication({ force: true })
    const docBad = mockBad.app.ActiveDocument
    wordApi.insertText({ text: '第一章 测试', position: 'end', style: '标题 1', level: 1 })
    wordApi.insertText({ text: '错误！未找到目录项。', position: 'end' })
    // 插入真实 TOC + 域外孤立静态「目录 1」行 + 残余「目录 1」空段 + 未更新页码 0
    docBad._insertParagraphs(['', '孤立静态目录\t5'], { position: 'end', style: '目录 1', level: 0 })
    docBad.TablesOfContents.Add(docBad.Range(0, 0), true, 1, 3, true)
    const f1 = docBad.Sections.Item(1).Footers(1)
    if (f1.Range.Fields && typeof f1.Range.Fields.Add === 'function') f1.Range.Fields.Add(f1.Range, 33)
    f1.Range.Text = '0'
    const badAudit = wordApi.auditDoc()
    ck('K8 audit_doc 检出残余目录空段、域错误、孤立静态目录行与未刷新 0 页码域',
        badAudit.issueCount > 0 &&
        Array.isArray(badAudit.issuesSummary) && badAudit.issuesSummary.length >= 4 &&
        Array.isArray(badAudit.issues.tocResidualEmptyParagraphs) && badAudit.issues.tocResidualEmptyParagraphs.length >= 1 &&
        Array.isArray(badAudit.issues.tocFieldErrors) && badAudit.issues.tocFieldErrors.length >= 1 &&
        Array.isArray(badAudit.issues.orphanFakeTocParagraphs) && badAudit.issues.orphanFakeTocParagraphs.length >= 1 &&
        Array.isArray(badAudit.issues.unupdatedPageFields) && badAudit.issues.unupdatedPageFields.length >= 1,
        JSON.stringify({ summary: badAudit.issuesSummary, keys: Object.keys(badAudit.issues) }))

    // K9: batch 预检 [EARGS] 与运行时失败都返回回滚/未改动/当前状态 + read_doc 返回 docVersion
    const kRunner2 = createWordToolRunner(wordApi)
    const rVer = await kRunner2.__run('read_doc', { startPara: 1, endPara: 2 }, { readOnly: true })
    let preErr = null
    try {
        await kRunner2.batch({
            operations: [
                { tool: 'insert_text', args: { text: '预检拦截不该写入' } },
                { tool: 'format_paragraphs', args: { startPara: 1, bold: true } }
            ]
        })
    } catch (e) {
        preErr = e
    }
    const rtFail = await kRunner2.batch({
        operations: [
            { tool: 'insert_text', args: { text: '运行时回滚测试段落XYZ' } },
            { tool: 'smart_fill_field', args: { keyword: '绝对不存在的占位符999', value: 'v' } }
        ]
    })
    ck('K9 batch 预检与运行时失败均明确返回 appliedSteps/rolledBack/docUnchanged/currentState，read_doc 含 docVersion',
        typeof rVer.docVersion === 'number' &&
        preErr && preErr.code === 'EARGS' &&
        preErr.appliedSteps === 0 && preErr.totalSteps === 2 && preErr.failedAtStep === 2 &&
        preErr.rolledBack === false && preErr.docUnchanged === true && preErr.currentState &&
        rtFail.appliedSteps === 1 && rtFail.stoppedAtStep === 2 &&
        rtFail.rolledBack === true && rtFail.docUnchanged === true && rtFail.currentState && !!rtFail.failedError,
        JSON.stringify({ pre: preErr && { code: preErr.code, applied: preErr.appliedSteps, unchanged: preErr.docUnchanged }, rt: { applied: rtFail.appliedSteps, stopped: rtFail.stoppedAtStep, rb: rtFail.rolledBack, unchanged: rtFail.docUnchanged } }))

    // K10: codedError 必须把 [CODE] 与 → hint 拼进 message 并标 retryable:false；assertKnownWordArgs 拦截未知参数
    let unkErr = null
    try { await kRunner2.__run('format_paragraphs', { startPara: 1, heading_level: 1 }) } catch (e) { unkErr = e }
    let bmMissErr = null
    try { wordApi.manageBookmarks({ action: 'add', name: 'existing_bm', start: 0, end: 2 }); wordApi.manageBookmarks({ action: 'read', name: 'missing_bm' }) } catch (e) { bmMissErr = e }
    ck('K10 assertKnownWordArgs 拦截未知参数 + codedError 将 [CODE] 与 → hint 写入 message 并设 retryable:false',
        unkErr && unkErr.code === 'EARGS' && unkErr.retryable === false && /heading_level/.test(unkErr.message) && /可用参数/.test(unkErr.message) &&
        bmMissErr && bmMissErr.code === 'ENOENT' && bmMissErr.retryable === false && /\[ENOENT\]/.test(bmMissErr.message) && /→/.test(bmMissErr.message) && /existing_bm/.test(bmMissErr.message),
        JSON.stringify({ unk: unkErr && unkErr.message, bm: bmMissErr && bmMissErr.message }))

    // K11: batch 自动包裹单对象 / JSON 字符串 + 失败项携带 replay + 空参数回显实际值
    const wrapRes = await kRunner2.batch({ tool: 'get_section_outline', args: {} })
    const repRes = await kRunner2.batch({ operations: [{ tool: 'manage_bookmarks', args: { action: 'read', name: 'nope_bm' } }] })
    let emptyBatchErr = null
    try { await kRunner2.batch({}) } catch (e) { emptyBatchErr = e }
    ck('K11 batch 支持根级单步 autoWrapped、失败步骤携带 replay、空参回显实际值',
        wrapRes.autoWrapped === true && wrapRes.ok === 1 &&
        repRes.results[0] && repRes.results[0].replay && repRes.results[0].replay.tool === 'manage_bookmarks' &&
        emptyBatchErr && /undefined/.test(emptyBatchErr.message) && /正确写法/.test(emptyBatchErr.message),
        JSON.stringify({ wrapped: wrapRes.autoWrapped, replay: repRes.results[0] && repRes.results[0].replay, empty: emptyBatchErr && emptyBatchErr.message }))
}

/* ============================================================================
 * [L] 三轮体验优化专项回归（常驻分节大纲 / 章节 hasMore / 空文档提示 / dedupeReads / 跳过格统计 / 论文 warnings / 未保存提示 / 切文档提示）
 * ============================================================================ */
console.log('\n[L] 三轮体验优化专项回归')
{
    const mockL = installMockWordApplication({ force: true })
    const docL = mockL.app.ActiveDocument

    // L1: 常驻 get_section_outline —— 即使只说「论文排版」也必须命中
    const sThesis = selectWordTools('帮我排版一下这篇毕业论文')
    ck('L1 毕业论文排版意图默认携带 get_section_outline 与 format_thesis',
        sThesis.some((t) => t.function.name === 'get_section_outline') &&
        sThesis.some((t) => t.function.name === 'format_thesis'))

    // L2: read_doc({ section }) 读完本章时 hasMore=false 且 docHasMoreAfterSection=true
    const secRd = wordApi.readDoc({ section: '一、总体销售表现概述' })
    ck('L2 read_doc 按 section 读取完整章节时 hasMore=false 且标出 docHasMoreAfterSection',
        secRd.hasMore === false && secRd.truncated === false && secRd.docHasMoreAfterSection === true,
        JSON.stringify({ hasMore: secRd.hasMore, trunc: secRd.truncated, after: secRd.docHasMoreAfterSection }))

    // L3: 空文档 read_doc 返回 empty:true + emptyNote（区别于读取失败）
    const origCnt = docL.Paragraphs.Count
    for (let i = origCnt; i >= 1; i--) {
        try { docL.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    const emptyRd = wordApi.readDoc({})
    ck('L3 空文档 read_doc 返回 empty:true 与 emptyNote',
        emptyRd.empty === true && !!emptyRd.emptyNote && Array.isArray(emptyRd.paragraphs) && emptyRd.paragraphs.length === 0,
        JSON.stringify(emptyRd))

    // 恢复一份正常文档测 L4–L8
    const mockL2 = installMockWordApplication({ force: true })
    const docL2 = mockL2.app.ActiveDocument

    // L4: dedupeReads 区分 read_doc 不同 section、includeOffsets 以及 find_positions 不同 regex/matchCase
    const mWord = [
        { role: 'tool', name: 'read_doc', _args: { section: '一、总体销售表现概述' }, _result: { doc: 'a.docx', startPara: 2, endPara: 3 }, content: 'secA' },
        { role: 'tool', name: 'read_doc', _args: { section: '二、分区域业务对比' }, _result: { doc: 'a.docx', startPara: 2, endPara: 3 }, content: 'secB' },
        { role: 'tool', name: 'read_doc', _args: { startPara: 1, endPara: 3 }, _result: { doc: 'a.docx', startPara: 1, endPara: 3 }, content: 'noOff' },
        { role: 'tool', name: 'read_doc', _args: { startPara: 1, endPara: 3, includeOffsets: true }, _result: { doc: 'a.docx', startPara: 1, endPara: 3 }, content: 'withOff' },
        { role: 'tool', name: 'find_positions', _args: { findText: 'a.b', regex: false }, _result: { doc: 'a.docx' }, content: 'lit' },
        { role: 'tool', name: 'find_positions', _args: { findText: 'a.b', regex: true }, _result: { doc: 'a.docx' }, content: 'rx' }
    ]
    const dedW = dedupeReads(mWord, new Set(['read_doc', 'find_positions']))
    ck('L4 dedupeReads 精准区分 Word 的 section / includeOffsets / regex，零误删',
        dedW === 0 && mWord.every((m) => !m._deduped), `deduped=${dedW}`)

    // L5: manageWordTable write_data 越界溢出报 skippedCells + sort 缺列名提示真实表头
    const wdRes = wordApi.manageWordTable({ action: 'write_data', tableIndex: 1, startRow: 1, startCol: 1, data: [['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'h7', 'h8', 'overflow']] })
    let sortErr = null
    try { wordApi.manageWordTable({ action: 'sort', tableIndex: 1, column: '不存在的列名zzz' }) } catch (e) { sortErr = e }
    ck('L5 manageWordTable write_data 回报 skippedCells，sort 缺列名提示真实表头',
        wdRes.skippedCells >= 1 && sortErr && sortErr.code === 'ENOENT' && /可用列名/.test(sortErr.message),
        JSON.stringify({ skipped: wdRes.skippedCells, sortMsg: sortErr && sortErr.message }))

    // L6: formatThesis 在页面设置抛错时回报 warnings（不静默吞错）
    const origSecGetter = Object.getOwnPropertyDescriptor(docL2, 'PageSetup')
    const savedSec1 = docL2.Sections.Item(1)
    const savedPs = savedSec1.PageSetup
    savedSec1.PageSetup = null
    Object.defineProperty(docL2, 'PageSetup', { value: null, configurable: true })
    let thWarn = null
    try {
        thWarn = wordApi.formatThesis({ action: 'format', profile: 'general' })
    } finally {
        savedSec1.PageSetup = savedPs
        if (origSecGetter) Object.defineProperty(docL2, 'PageSetup', origSecGetter)
    }
    ck('L6 formatThesis 页面布局不可用时明确返回 warnings 而非静默成功',
        Array.isArray(thWarn.warnings) && thWarn.warnings.some((w) => /页面布局未生效/.test(w)),
        JSON.stringify({ warnings: thWarn.warnings }))

    // L7: context() 对未保存磁盘的新建文档直接提示 save_as
    const origFull = docL2.FullName
    docL2.FullName = '文字文稿1'
    const ctxUnsaved = wordApi.context()
    docL2.FullName = origFull
    ck('L7 context() 对未落盘文档主动提醒「保存须用 save_as」', /save_as/.test(ctxUnsaved), ctxUnsaved)

    // L8: manage_doc(switch) 找不到目标时在 → hint 列出已打开文档
    let swErr = null
    try { wordApi.manageDoc({ action: 'switch', name: '绝不存在的文档xyz.docx' }) } catch (e) { swErr = e }
    ck('L8 manage_doc(switch) ENOENT 列出当前已打开文档名',
        swErr && swErr.code === 'ENOENT' && /→/.test(swErr.message) && /当前已打开/.test(swErr.message),
        swErr && swErr.message)
}

/* ============================================================================
 * [M] 真机第二波反馈 7 项专项回归（repeat-call 提示 / _Toc 书签泄漏清理 / 0字空段不误拦 / read_range 自动 clamp / paraRef 稳定引用 / budget 不砍 audit 明细）
 * ============================================================================ */
console.log('\n[M] 真机第二波反馈 7 项专项回归')
{
    const mockM = installMockWordApplication({ force: true })
    const docM = mockM.app.ActiveDocument

    // M1: 连续 3 次相同 insert_toc({ action: "insert" }) 被拦截时，明确报告前序已生效步骤并引导改调 inspect
    let mLlmRound = 0
    const mFakeLlm = http.createServer((req, res) => {
        req.on('data', () => {})
        req.on('end', () => {
            mLlmRound++
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (mLlmRound <= 3) {
                res.end(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant',
                            content: null,
                            tool_calls: [{ id: `mtc${mLlmRound}`, type: 'function', function: { name: 'insert_toc', arguments: '{"action":"insert"}' } }]
                        }
                    }]
                }))
            } else {
                res.end(JSON.stringify({ choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: 'done' } }] }))
            }
        })
    })
    await new Promise((r) => mFakeLlm.listen(0, '127.0.0.1', r))
    const mAgent = new SheetAgent(createWordAgentOptions(wordApi, {
        config: { baseUrl: `http://127.0.0.1:${mFakeLlm.address().port}/v1`, apiKey: 'sk-test', model: 'mock-m', thinking: false, stream: false }
    }))
    const mTurn = await mAgent.send('重复插入目录试试')
    await new Promise((r) => mFakeLlm.close(r))
    ck('M1 重复调用 insert_toc 被拦时明确列出前序已生效步骤并指引 action:"inspect"',
        /本轮前序已执行生效/.test(mTurn.reply || '') && /inspect/.test(mTurn.reply || ''),
        mTurn.reply)

    // M2: _Toc\d+ 内部书签拆分计数、默认隐藏并自动清理孤立 _Toc（绝不误删用户书签）
    wordApi.manageBookmarks({ action: 'add', name: 'user_keep_bm', start: 0, end: 2 })
    docM.Bookmarks.Add('_Toc11111', docM.Range(0, 2))
    docM.Bookmarks.Add('_Toc22222', docM.Range(0, 2))
    docM.Bookmarks.Add('_Toc33333', docM.Range(0, 2))
    docM.Hyperlinks.Add(docM.Range(0, 1), '', '_Toc33333', '', 'TOC项')
    const infoBm = wordApi.docInfo()
    const listUserOnly = wordApi.manageBookmarks({ action: 'list' })
    const listWithInt = wordApi.manageBookmarks({ action: 'list', includeInternal: true })
    const pruneRes = wordApi.manageBookmarks({ action: 'prune_toc' })
    ck('M2 拆分用户/_Toc 书签并自动清理孤立 _Toc，保留活跃与用户书签',
        infoBm.bookmarksCount === 1 && infoBm.internalTocBookmarksCount === 3 &&
        listUserOnly.count === 1 && listWithInt.count === 4 &&
        pruneRes.pruned === 2 && pruneRes.userBookmarksCount === 1 && pruneRes.internalTocBookmarksCount === 1,
        JSON.stringify({ infoBm: [infoBm.bookmarksCount, infoBm.internalTocBookmarksCount], list: [listUserOnly.count, listWithInt.count], pruneRes }))

    // M3: 删除 0 字空段（即使贴着目录域 Range）不被 ECONFIRM_REQUIRED 拦截
    const mockM3 = installMockWordApplication({ force: true })
    const docM3 = mockM3.app.ActiveDocument
    docM3._insertParagraphs([''], { position: 'start', style: '目录 1', level: 0 })
    const tocM3 = docM3.TablesOfContents.Add(docM3.Range(0, 2), true, 1, 3, true)
    // 确保模拟 TOC 范围覆盖第 1 段空段
    Object.defineProperty(tocM3, 'Range', { value: { Start: 0, End: Math.max(5, Number(docM3.Paragraphs.Item(1).Range.End) + 1) }, configurable: true })
    const dryEmpty = wordApi.deleteParagraphs({ paraIndex: 1, dryRun: true })
    const delEmpty = wordApi.deleteParagraphs({ paraIndex: 1 })
    ck('M3 删除 0 字空段（紧邻/重叠目录域）不触发 ECONFIRM_REQUIRED 且提示清晰',
        dryEmpty.tocEmptyAdjacent === true && dryEmpty.tocContentAffected === false && delEmpty.deleted === 1,
        JSON.stringify({ dry: { adj: dryEmpty.tocEmptyAdjacent, content: dryEmpty.tocContentAffected }, del: delEmpty.deleted }))

    // M4: docInfo/context/readDoc 暴露 totalChars，read_range 小幅越界自动 clamp 到文末
    const mockM4 = installMockWordApplication({ force: true })
    const docM4 = mockM4.app.ActiveDocument
    const totalLen = Number(docM4.Content.End)
    const infoLen = wordApi.docInfo().totalChars
    const ctxLen = wordApi.context()
    const rdClamp = wordApi.readRange({ start: Math.max(0, totalLen - 20), end: totalLen + 30 })
    ck('M4 totalChars 随 docInfo/context 暴露且 read_range 小幅越界自动 clamp 返回 actualEnd',
        infoLen === totalLen && ctxLen.includes(`总字符 ${totalLen}`) &&
        rdClamp.clamped === true && rdClamp.end === totalLen && rdClamp.requestedEnd === totalLen + 30,
        JSON.stringify({ infoLen, totalLen, clamped: rdClamp.clamped, end: rdClamp.end }))

    // M5: 稳定段落引用 paraRef —— 在前面插入 2 段导致段号漂移后，仍能用 paraRef 精确改写原段
    const rdInit = wordApi.readDoc({ startPara: 1, endPara: 4 })
    const targetEntry = rdInit.paragraphs[2] // 原 P3
    wordApi.insertText({ text: '前置插入1\n前置插入2', position: 'start' })
    const repByRef = wordApi.replaceParagraph({ match: targetEntry.paraRef, text: '已通过 paraRef 精准改写' })
    ck('M5 paraRef 在增删段号漂移后仍精准定位原段落（P3 -> P5）',
        /^p_[0-9a-f]{8}/.test(targetEntry.paraRef) && repByRef.replaced === true && repByRef.index === 5,
        JSON.stringify({ ref: targetEntry.paraRef, newIndex: repByRef.index }))

    // M6: audit_doc 置顶 issueCount/issuesSummary/issues 并声明 _maxChars:8000，经 truncateToolResult 不丢定位明细
    const { truncateToolResult } = await import('../src/core/budget.js')
    const aud = wordApi.auditDoc()
    const serialized = truncateToolResult(aud, { maxChars: 3000 })
    const parsedAud = JSON.parse(serialized)
    const keysOrder = Object.keys(aud)
    ck('M6 audit_doc 置顶 issuesSummary/issues 且经 truncateToolResult(3000) 仍保留完整问题明细',
        aud._maxChars === 8000 &&
        keysOrder.indexOf('issueCount') < keysOrder.indexOf('stylesSummary') &&
        keysOrder.indexOf('issuesSummary') < keysOrder.indexOf('stylesSummary') &&
        keysOrder.indexOf('issues') < keysOrder.indexOf('stylesSummary') &&
        Array.isArray(parsedAud.issuesSummary) &&
        parsedAud.issues && typeof parsedAud.issueCount === 'number',
        JSON.stringify({ topKeys: keysOrder.slice(0, 5), maxChars: aud._maxChars, issueCount: aud.issueCount }))
}

/* ============================================================================
 * [N] 真机第三波反馈专项回归（format_paragraphs 禁默认全文 / 禁插入目录域内部 / read_doc force / 自动编号双重目录诊断 / 参考文献：冒号 / GB/T 7714 半角标点）
 * ============================================================================ */
console.log('\n[N] 真机第三波反馈专项回归')
{
    const mockN = installMockWordApplication({ force: true })
    const docN = mockN.app.ActiveDocument
    const nRunner = createWordToolRunner(wordApi)

    // N1: format_paragraphs 漏传目标段落不再静默格式化全文；显式传 all:true 才放行
    let missTargetErr = null
    try { wordApi.formatParagraphs({ align: 'center', fontName: '楷体' }) } catch (e) { missTargetErr = e }
    const fmtAllOk = wordApi.formatParagraphs({ all: true, align: 'left' })
    ck('N1 format_paragraphs 漏传定位参数报 EARGS 防误改全文，显式 all:true 放行',
        missTargetErr && missTargetErr.code === 'EARGS' && fmtAllOk.formatted >= 1,
        JSON.stringify({ err: missTargetErr && missTargetErr.code, allCount: fmtAllOk.formatted }))

    // N2: insert_text 锚点落入自动目录域内部时拦截并报 insideToc:true
    docN._insertParagraphs(['一、引言\t1'], { position: 'start', style: '目录 1', level: 0 })
    const tocN = docN.TablesOfContents.Add(docN.Range(0, 2), true, 1, 3, true)
    Object.defineProperty(tocN, 'Range', { value: { Start: 0, End: Math.max(5, Number(docN.Paragraphs.Item(1).Range.End) + 1) }, configurable: true })
    let insideTocErr = null
    try { wordApi.insertText({ text: 'Abstract: test', position: 'before', paraIndex: 1 }) } catch (e) { insideTocErr = e }
    ck('N2 insert_text 锚点落入目录域内时拦截并报 EARGS (insideToc:true)',
        insideTocErr && insideTocErr.code === 'EARGS' && insideTocErr.insideToc === true,
        JSON.stringify({ code: insideTocErr && insideTocErr.code, insideToc: insideTocErr && insideTocErr.insideToc }))

    // N3: read_doc 裸读第二次返回 alreadyInContext，但 force:true 和显式 startPara/endPara 返回真实段落
    const rn1 = await nRunner.__run('read_doc', {})
    const rn2 = await nRunner.__run('read_doc', {})
    const rnForce = await nRunner.__run('read_doc', { force: true })
    const rnRange = await nRunner.__run('read_doc', { startPara: 1, endPara: 2 })
    ck('N3 read_doc 裸读去重提示 force:true；force:true 与显式区间均返回正文',
        Array.isArray(rn1.paragraphs) && rn2.alreadyInContext === true && /force/.test(rn2.message || '') &&
        Array.isArray(rnForce.paragraphs) && rnForce.paragraphs.length >= 1 &&
        Array.isArray(rnRange.paragraphs) && rnRange.paragraphs.length === 2)

    // N4: 自动编号标题（ListFormat.ListType=3）导致目录双重编号时精准诊断并指引 manage_lists remove
    const mockN4 = installMockWordApplication({ force: true })
    const docN4 = mockN4.app.ActiveDocument
    // 清空默认段重建干净场景：P1 目录条目（带双重编号）、P2 残余空段、P3 带自动编号标题
    for (let i = docN4.Paragraphs.Count; i >= 1; i--) {
        try { docN4.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docN4._insertParagraphs(['三． 一、引言\t1'], { position: 'end', style: '目录 1', level: 0 })
    docN4._insertParagraphs([''], { position: 'end', style: '目录 1', level: 0 })
    docN4._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docN4.Paragraphs.Item(3).Range.ListFormat.ApplyNumberDefault()
    const tocN4 = docN4.TablesOfContents.Add(docN4.Range(0, 2), true, 1, 3, true)
    const p2End = Number(docN4.Paragraphs.Item(2).Range.End)
    Object.defineProperty(tocN4, 'Range', { value: { Start: 0, End: p2End }, configurable: true })
    const audN4 = wordApi.auditDoc()
    ck('N4/N7 精准检出自动编号标题导致的目录双重编号并给出残余空段清理提示',
        Array.isArray(audN4.issues.autoNumberedHeadings) && audN4.issues.autoNumberedHeadings.length === 1 &&
        Array.isArray(audN4.issues.tocStaleEntries) && audN4.issues.tocStaleEntries.some((x) => x.reason === 'auto_numbered_heading_duplicate') &&
        /delete_paragraphs/.test(audN4.issues.tocResidualCleanupHint || ''),
        JSON.stringify({ auto: audN4.issues.autoNumberedHeadings, stale: audN4.issues.tocStaleEntries, hint: audN4.issues.tocResidualCleanupHint }))

    // N5 & N6: 「参考文献：」带冒号 + 正文【1】不误报悬空；参考文献内 GB/T 7714 半角逗号零误报，正文半角逗号仍检出
    const mockN5 = installMockWordApplication({ force: true })
    const docN5 = mockN5.app.ActiveDocument
    for (let i = docN5.Paragraphs.Count; i >= 1; i--) {
        try { docN5.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docN5._insertParagraphs([
        '正文引用了文献【1】并故意包含混用标点, 用于对照校验。',
        '参考文献：',
        '[1] 张三. 高校食堂数字化转型报道[N]. 北京晚报, 2026-11-06.'
    ], { position: 'end', style: '正文', level: 0 })
    const audN5 = wordApi.auditDoc()
    const prN5 = wordApi.proofreadDoc({ mode: 'standard' })
    const mixIssues = prN5.issues.filter((it) => it.type === '中英标点混用')
    ck('N5 「参考文献：」带冒号时【1】零悬空且不误报 missingRefSection',
        Array.isArray(audN5.issues.danglingCitations) && audN5.issues.danglingCitations.length === 0 &&
        Array.isArray(audN5.issues.missingRefSection) && audN5.issues.missingRefSection.length === 0,
        JSON.stringify({ dangling: audN5.issues.danglingCitations, missing: audN5.issues.missingRefSection }))
    ck('N6 proofread_doc 跳过参考文献区 GB/T 7714 半角标点（北京晚报, 2026），正文半角逗号仍报',
        mixIssues.length === 1 && mixIssues[0].paraIndex === 1,
        JSON.stringify(mixIssues))
}

/* ============================================================================
 * [O] 第四波真机验收 5 项修复回归（read_doc _maxChars/includeAll / audit_doc 参考文献半角标点 / toc.Range.End 越界标题排除 / checkedSummary / insert_toc 自动编号预警告）
 * ============================================================================ */
console.log('\n[O] 第四波真机验收 5 项修复回归')
{
    const { truncateToolResult } = await import('../src/core/budget.js')
    // O1: read_doc (直调 & runner) 保留 _maxChars，25 段经过 truncateToolResult(maxChars:3000) 不再省略为 4 项
    const mockO1 = installMockWordApplication({ force: true })
    const docO1 = mockO1.app.ActiveDocument
    for (let i = docO1.Paragraphs.Count; i >= 1; i--) {
        try { docO1.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    const longLines = []
    for (let i = 1; i <= 25; i++) {
        longLines.push(`第 ${i} 段正文内容，用于验证 read_doc 声明 _maxChars 后不会被外层 budget.js 的 3000 字符上限裁成 4 项省略。`)
    }
    docO1._insertParagraphs(longLines, { position: 'end', style: '正文', level: 0 })
    const o1Runner = createWordToolRunner(wordApi)
    const o1Res = await o1Runner.__run('read_doc', { startPara: 1, endPara: 25 })
    const o1Json = truncateToolResult(o1Res, { maxChars: 3000 })
    const o1Parsed = JSON.parse(o1Json)
    const o1All = await o1Runner.__run('read_doc', { includeAll: true })
    ck('O1 read_doc 经 runner 保留 _maxChars >= 12000，25 段在 truncateToolResult(3000) 下完整保留且支持 includeAll',
        o1Res._maxChars >= 12000 &&
        Array.isArray(o1Parsed.paragraphs) && o1Parsed.paragraphs.length === 25 &&
        !/已省略/.test(o1Json) &&
        Array.isArray(o1All.paragraphs) && o1All.paragraphs.length === 25,
        JSON.stringify({ maxChars: o1Res._maxChars, kept: o1Parsed.paragraphs && o1Parsed.paragraphs.length, allLen: o1All.paragraphs && o1All.paragraphs.length }))

    // O2 & O4: audit_doc 跳过参考文献区 GB/T 7714 半角标点误报，并输出 checkedSummary 覆盖统计
    const mockO2 = installMockWordApplication({ force: true })
    const docO2 = mockO2.app.ActiveDocument
    for (let i = docO2.Paragraphs.Count; i >= 1; i--) {
        try { docO2.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docO2._insertParagraphs([
        '一、引言',
        '正文引用了文献【1】，此处无半角混用。',
        '参考文献：',
        '[1] 张三. 高校食堂数字化转型报道[N]. 北京晚报, 2026-11-06.',
        '[2] 李四. 校园餐饮数据化实践[N]. 光明日报, 2026-11-07.'
    ], { position: 'end', style: '正文', level: 0 })
    docO2.Paragraphs.Item(1).Format.OutlineLevel = 1
    docO2.Paragraphs.Item(3).Format.OutlineLevel = 1
    const audO2 = wordApi.auditDoc()
    ck('O2 audit_doc 对参考文献区 GB/T 7714 半角逗号零误报（proofreadHighConfidenceCount=0）',
        audO2.proofreadHighConfidenceCount === 0,
        JSON.stringify({ cnt: audO2.proofreadHighConfidenceCount, samples: audO2.proofreadSamples }))
    ck('O4 audit_doc 返回 checkedSummary 覆盖计数（段落/标题/引用/文献/节/排除数）',
        audO2.checkedSummary &&
        audO2.checkedSummary.paragraphsScanned === 5 &&
        audO2.checkedSummary.headingsChecked === 2 &&
        audO2.checkedSummary.citationsChecked === 1 &&
        audO2.checkedSummary.referencesChecked === 2 &&
        audO2.checkedSummary.sectionsChecked >= 1 &&
        audO2.checkedSummary.proofreadParagraphsScanned === 5 &&
        audO2.checkedSummary.proofreadTocParagraphsSkipped === 0 &&
        audO2.checkedSummary.proofreadEmptyParagraphsSkipped === 0 &&
        audO2.checkedSummary.proofreadOtherExcludedParagraphs === 0 &&
        audO2.checkedSummary.punctCheckExcludedReferences === 2 &&
        audO2.proofreadMode === 'standard' &&
        audO2.proofreadMinConfidence === 'high',
        JSON.stringify(audO2.checkedSummary))

    // O3 & O5: toc.Range.End 略微覆盖紧随的「标题 1」时排除非目录样式标题；insert_toc 遇自动编号标题直接附带 warning 与 autoNumberedHeadings
    const mockO3 = installMockWordApplication({ force: true })
    const docO3 = mockO3.app.ActiveDocument
    for (let i = docO3.Paragraphs.Count; i >= 1; i--) {
        try { docO3.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docO3._insertParagraphs(['一、引言\t1'], { position: 'end', style: '目录 1', level: 0 })
    docO3._insertParagraphs(['（一）背景\t1'], { position: 'end', style: '目录 2', level: 0 })
    docO3._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docO3._insertParagraphs(['（一）背景'], { position: 'end', style: '标题 2', level: 2 })
    const tocO3 = docO3.TablesOfContents.Add(docO3.Range(0, 2), true, 1, 3, true)
    // 模拟真实 WPS：toc.Range.End 略微越界覆盖到 P3（标题 1 一、引言）
    const p3Start = Number(docO3.Paragraphs.Item(3).Range.Start)
    Object.defineProperty(tocO3, 'Range', { value: { Start: 0, End: p3Start + 2 }, configurable: true })
    const inspO3 = wordApi.insertToc({ action: 'inspect' })
    const t0 = inspO3.fieldsStatus.tocs[0]
    ck('O3 readTocAndFieldDetails 排除 toc.Range.End 越界覆盖的「标题 1」非目录段（entryCount=2）',
        t0 && t0.entryCount === 2 && t0.entries.every((e) => !/标题/.test(e.style || '')),
        JSON.stringify(t0))

    // 给 P3 加上 Word 自动编号后执行 insert_toc({ action: 'insert' })，验证当场给出非阻塞警告
    docO3.Paragraphs.Item(3).Range.ListFormat.ApplyNumberDefault()
    const insWarnO5 = wordApi.insertToc({ action: 'insert' })
    ck('O5 insert_toc(insert) 遇到自动编号标题时返回 autoNumberedHeadings 与 manage_lists 建议 warning',
        insWarnO5.tocCount === 1 &&
        Array.isArray(insWarnO5.autoNumberedHeadings) && insWarnO5.autoNumberedHeadings.length === 1 &&
        /manage_lists/.test(insWarnO5.warning || ''),
        JSON.stringify({ auto: insWarnO5.autoNumberedHeadings, warning: insWarnO5.warning }))
}

/* ============================================================================
 * [P] 第五波真机反馈回归（briefCallArgs 禁压 batch.operations / 省略标记参数拦截 / 穿插写操作放宽防误拦 / stuck 回执含未回滚+currentState+docDelta / 失败调用不写省略标记）
 * ============================================================================ */
console.log('\n[P] 第五波真机反馈回归')
{
    const { briefCallArgs } = await import('../src/core/agent.js')

    // P1: briefCallArgs 对超过 600 字的 6 步 batch 必须保留 operations 为对象数组，仅压缩单步内部大数据字段
    const sixOps = {
        operations: [
            { tool: 'manage_lists', args: { action: 'remove', paragraphs: [1, 2] } },
            { tool: 'insert_toc', args: { action: 'update_fields' } },
            { tool: 'audit_doc', args: {} },
            { tool: 'insert_text', args: { position: 'end', text: '甲'.repeat(500) } },
            { tool: 'format_paragraphs', args: { paragraphs: [1, 2], bold: true } },
            { tool: 'find_positions', args: { query: '引言' } }
        ]
    }
    const briefBatch = briefCallArgs(sixOps)
    const parsedBatch = briefBatch ? JSON.parse(briefBatch.json) : null
    ck('P1 briefCallArgs 保留 batch.operations 为真实对象数组（不压成省略标记字符串），仅压缩内层超长字段',
        !!parsedBatch &&
        Array.isArray(parsedBatch.operations) &&
        parsedBatch.operations.length === 6 &&
        parsedBatch.operations.every((o) => o && typeof o === 'object' && o.tool) &&
        /原长 500 字符/.test(parsedBatch.operations[3].args.text),
        briefBatch ? briefBatch.json.slice(0, 220) : 'null')

    // P2: batch 和普通工具收到历史省略标记字符串时明确报 EARGS 并点出「省略标记」
    const mockP = installMockWordApplication({ force: true })
    const docP = mockP.app.ActiveDocument
    const pRunner = createWordToolRunner(wordApi)
    const stubStr = '[6 项对象数据，共 592 字符；该次调用已执行完毕，此参数为省略标记，不要当作待写入的数据]'
    let batchStubErr = null
    try { await pRunner.__run('batch', { operations: stubStr }) } catch (e) { batchStubErr = e }
    let singleStubErr = null
    try { await pRunner.__run('insert_text', { text: stubStr, position: 'end' }) } catch (e) { singleStubErr = e }
    ck('P2 batch 与单步工具收到历史省略标记时明确报 EARGS 并提示勿照抄省略标记',
        batchStubErr && batchStubErr.code === 'EARGS' && /省略标记/.test(batchStubErr.message) &&
        singleStubErr && singleStubErr.code === 'EARGS' && /省略标记/.test(singleStubErr.message),
        JSON.stringify({ b: batchStubErr && batchStubErr.message, s: singleStubErr && singleStubErr.message }))

    // P3: 正常穿插写操作（apply → remove → update_fields → apply → remove → update_fields → remove）不被误拦
    // 准备一个干净文档含 1 个标题 + 目录域
    for (let i = docP.Paragraphs.Count; i >= 1; i--) {
        try { docP.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docP._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docP._insertParagraphs(['正文段落内容。'], { position: 'end', style: '正文', level: 0 })
    wordApi.insertToc({ action: 'insert' })
    const seqCalls = [
        { name: 'manage_lists', args: { action: 'apply', listType: 'number', paragraphs: [1] } },
        { name: 'manage_lists', args: { action: 'remove', paragraphs: [1] } },
        { name: 'insert_toc', args: { action: 'update_fields' } },
        { name: 'manage_lists', args: { action: 'apply', listType: 'number', paragraphs: [1] } },
        { name: 'manage_lists', args: { action: 'remove', paragraphs: [1] } },
        { name: 'insert_toc', args: { action: 'update_fields' } },
        { name: 'manage_lists', args: { action: 'remove', paragraphs: [1] } }
    ]
    let p3Round = 0
    const p3Llm = http.createServer((req, res) => {
        req.on('data', () => {})
        req.on('end', () => {
            p3Round++
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (p3Round <= seqCalls.length) {
                const c = seqCalls[p3Round - 1]
                res.end(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: { role: 'assistant', content: null, tool_calls: [{ id: `p3_${p3Round}`, type: 'function', function: { name: c.name, arguments: JSON.stringify(c.args) } }] }
                    }]
                }))
            } else {
                res.end(JSON.stringify({ choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: 'workflow_ok' } }] }))
            }
        })
    })
    await new Promise((r) => p3Llm.listen(0, '127.0.0.1', r))
    const p3Agent = new SheetAgent(createWordAgentOptions(wordApi, {
        config: { baseUrl: `http://127.0.0.1:${p3Llm.address().port}/v1`, apiKey: 'sk-test', model: 'mock-p3', thinking: false, stream: false }
    }))
    const p3Turn = await p3Agent.send('执行多步编号清理与域刷新流程')
    await new Promise((r) => p3Llm.close(r))
    ck('P3 穿插不同写操作时第 3 次 manage_lists(remove) 不再被误判为死循环',
        p3Turn.reply === 'workflow_ok',
        p3Turn.reply)

    // P4: 连续同参触发拦截时（含前序只读 + apply + remove），回执写明「未回滚」、分离只读、带细粒度标签与 docDelta 和 currentState
    const p4Calls = [
        { name: 'audit_doc', args: {} },
        { name: 'manage_lists', args: { action: 'apply', listType: 'number', paragraphs: [1] } },
        { name: 'manage_lists', args: { action: 'remove', paragraphs: [1] } },
        { name: 'manage_lists', args: { action: 'remove', paragraphs: [1] } },
        { name: 'manage_lists', args: { action: 'remove', paragraphs: [1] } }
    ]
    let p4Round = 0
    const p4Llm = http.createServer((req, res) => {
        req.on('data', () => {})
        req.on('end', () => {
            p4Round++
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (p4Round <= p4Calls.length) {
                const c = p4Calls[p4Round - 1]
                res.end(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: { role: 'assistant', content: null, tool_calls: [{ id: `p4_${p4Round}`, type: 'function', function: { name: c.name, arguments: JSON.stringify(c.args) } }] }
                    }]
                }))
            } else {
                res.end(JSON.stringify({ choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: 'done' } }] }))
            }
        })
    })
    await new Promise((r) => p4Llm.listen(0, '127.0.0.1', r))
    const p4Agent = new SheetAgent(createWordAgentOptions(wordApi, {
        config: { baseUrl: `http://127.0.0.1:${p4Llm.address().port}/v1`, apiKey: 'sk-test', model: 'mock-p4', thinking: false, stream: false }
    }))
    const p4Turn = await p4Agent.send('连续 remove 触发拦截')
    await new Promise((r) => p4Llm.close(r))
    const r4 = p4Turn.reply || ''
    ck('P4 连续第 3 次同参 remove 仍拦下，并回报「未回滚」/只读分离/应用·移除标签/docDelta/当前文档状态',
        /第 3 次被拦下/.test(r4) &&
        /未回滚/.test(r4) &&
        /另 1 步只读/.test(r4) &&
        /应用自动编号/.test(r4) &&
        /移除自动编号/.test(r4) &&
        /\[段\d+→\d+\/标题/.test(r4) &&
        /当前文档状态（未回滚）：\d+ 段/.test(r4),
        r4)

    // P5: 失败的调用不写入「该次调用已执行完毕，此参数为省略标记」
    const seenToolArgsHistory = []
    let p5Round = 0
    const badBigArgs = { operations: Array.from({ length: 6 }, (_, i) => ({ tool: 'insert_toc', args: { paragraphs: [i + 1] } })) }
    const p5Llm = http.createServer((req, res) => {
        let body = ''
        req.on('data', (d) => { body += d })
        req.on('end', () => {
            p5Round++
            try {
                const parsed = JSON.parse(body)
                for (const m of parsed.messages || []) {
                    if (m.role === 'assistant' && Array.isArray(m.tool_calls)) {
                        for (const tc of m.tool_calls) seenToolArgsHistory.push(tc.function.arguments || '')
                    }
                }
            } catch { /* ignore */ }
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (p5Round === 1) {
                res.end(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: { role: 'assistant', content: null, tool_calls: [{ id: 'p5_1', type: 'function', function: { name: 'batch', arguments: JSON.stringify(badBigArgs) } }] }
                    }]
                }))
            } else {
                res.end(JSON.stringify({ choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: 'p5_ok' } }] }))
            }
        })
    })
    await new Promise((r) => p5Llm.listen(0, '127.0.0.1', r))
    const p5Agent = new SheetAgent(createWordAgentOptions(wordApi, {
        config: { baseUrl: `http://127.0.0.1:${p5Llm.address().port}/v1`, apiKey: 'sk-test', model: 'mock-p5', thinking: false, stream: false }
    }))
    await p5Agent.send('测试失败参数不被压成省略标记')
    await new Promise((r) => p5Llm.close(r))
    ck('P5 失败的大参数 batch 调用历史不被替换成「省略标记」文本',
        seenToolArgsHistory.length >= 1 && seenToolArgsHistory.every((s) => !/此参数为省略标记/.test(s)),
        seenToolArgsHistory.join(' | ').slice(0, 200))
}

/* ============================================================================
 * [Q] 第六波真机验收细化回归（userBookmarksCount / 用户与目录超链接拆分 / footerPreviews 域类型明细 / 只读 inspect 连续核验不误拦）
 * ============================================================================ */
console.log('\n[Q] 第六波真机验收细化回归')
{
    const mockQ = installMockWordApplication({ force: true })
    const docQ = mockQ.app.ActiveDocument
    for (let i = docQ.Paragraphs.Count; i >= 1; i--) {
        try { docQ.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docQ._insertParagraphs(['一、引言', '参见官网示例正文。'], { position: 'end', style: '正文', level: 0 })
    docQ.Paragraphs.Item(1).Format.OutlineLevel = 1
    docQ.Bookmarks.Add('_Toc12345', docQ.Range(0, 2))
    docQ.Bookmarks.Add('_Toc67890', docQ.Range(0, 2))
    docQ.Hyperlinks.Add(docQ.Range(0, 2), '', '_Toc12345', '', '目录跳1')
    docQ.Hyperlinks.Add(docQ.Range(0, 2), '', '_Toc67890', '', '目录跳2')
    docQ.Hyperlinks.Add(docQ.Range(5, 7), 'https://example.com', '', '', '官网')
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page' })

    const infoQ = wordApi.docInfo()
    const audQ = wordApi.auditDoc()
    const ctxQ = wordApi.context()
    const hlAllQ = wordApi.manageHyperlinks({ action: 'list' })
    const hlUserQ = wordApi.manageHyperlinks({ action: 'list', includeInternal: false })

    // Q1: userBookmarksCount 与 internalTocBookmarksCount / totalBookmarksCount 口径统一
    ck('Q1 docInfo/auditDoc/context 统一暴露 userBookmarksCount 并明确标注目录内部书签',
        infoQ.userBookmarksCount === 0 && infoQ.bookmarksCount === 0 &&
        infoQ.internalTocBookmarksCount === 2 && infoQ.totalBookmarksCount === 2 &&
        audQ.userBookmarksCount === 0 && audQ.internalTocBookmarksCount === 2 &&
        ctxQ.includes('2 目录内部书签') && !ctxQ.includes('0 书签'),
        JSON.stringify({ info: [infoQ.userBookmarksCount, infoQ.internalTocBookmarksCount, infoQ.totalBookmarksCount], ctxQ }))

    // Q2: 拆分用户正文超链接与 _Toc* 目录内部超链接
    ck('Q2 拆分 userHyperlinksCount(1) 与 internalTocHyperlinksCount(2)，manage_hyperlinks 支持 includeInternal:false',
        infoQ.userHyperlinksCount === 1 && infoQ.hyperlinksCount === 1 &&
        infoQ.internalTocHyperlinksCount === 2 && infoQ.totalHyperlinksCount === 3 &&
        audQ.userHyperlinksCount === 1 && audQ.internalTocHyperlinksCount === 2 &&
        hlAllQ.count === 3 && hlAllQ.hyperlinks.filter((h) => h.isTocInternal).length === 2 &&
        hlUserQ.count === 1 && hlUserQ.hyperlinks[0].address === 'https://example.com',
        JSON.stringify({ infoHl: [infoQ.userHyperlinksCount, infoQ.internalTocHyperlinksCount, infoQ.totalHyperlinksCount], all: hlAllQ.count, user: hlUserQ.count }))

    // Q3: footerPreviews 输出 fieldTypes / hasPageField / hasNumPagesField
    const fp0 = audQ.fieldsStatus.footerPreviews && audQ.fieldsStatus.footerPreviews[0]
    ck('Q3 footerPreviews 标注 fieldTypes=[PAGE] / hasPageField=true / hasNumPagesField=false',
        !!fp0 && fp0.hasPageField === true && fp0.hasNumPagesField === false &&
        Array.isArray(fp0.fieldTypes) && fp0.fieldTypes.includes('PAGE'),
        JSON.stringify(fp0))

    // Q4: 纯只读 insert_toc(inspect) 连续 4 次核验不再在第 3 次被当成死循环拦下
    let q4Round = 0
    const q4Llm = http.createServer((req, res) => {
        req.on('data', () => {})
        req.on('end', () => {
            q4Round++
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (q4Round <= 4) {
                res.end(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: { role: 'assistant', content: null, tool_calls: [{ id: `q4_${q4Round}`, type: 'function', function: { name: 'insert_toc', arguments: '{"action":"inspect"}' } }] }
                    }]
                }))
            } else {
                res.end(JSON.stringify({ choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: 'inspect_4_ok' } }] }))
            }
        })
    })
    await new Promise((r) => q4Llm.listen(0, '127.0.0.1', r))
    const q4Agent = new SheetAgent(createWordAgentOptions(wordApi, {
        config: { baseUrl: `http://127.0.0.1:${q4Llm.address().port}/v1`, apiKey: 'sk-test', model: 'mock-q4', thinking: false, stream: false }
    }))
    const q4Turn = await q4Agent.send('连续只读核验目录 4 次')
    await new Promise((r) => q4Llm.close(r))
    ck('Q4 只读 insert_toc(inspect) 连续核验 4 次正常完成，不再误触「第 3 次被拦下」',
        q4Turn.reply === 'inspect_4_ok',
        q4Turn.reply)
}

/* ============================================================================
 * [R] 第七波真机细化回归（超链接域代码分离 / 页脚动态域元数据与双工具一致口径 / getSectionOutline 清理域控制符）
 * ============================================================================ */
console.log('\n[R] 第七波真机细化回归')
{
    const mockR = installMockWordApplication({ force: true })
    const docR = mockR.app.ActiveDocument
    for (let i = docR.Paragraphs.Count; i >= 1; i--) {
        try { docR.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docR._insertParagraphs(['一、引言', '官网链接文本。'], { position: 'end', style: '正文', level: 0 })
    docR.Paragraphs.Item(1).Format.OutlineLevel = 1
    docR.Hyperlinks.Add(docR.Range(0, 2), '', '_Toc7777', '', '一、引言\t\u0013 PAGEREF _Toc7777 \\h \u00141\u0015')
    docR.Hyperlinks.Add(docR.Range(3, 5), 'https://example.org', '', '', '官网链接')
    const hlListR = wordApi.manageHyperlinks({ action: 'list' })
    const tocHl = hlListR.hyperlinks.find((h) => h.isTocInternal)
    const extHl = hlListR.hyperlinks.find((h) => !h.isTocInternal)
    ck('R1 manage_hyperlinks(list) 剥离域控制符，返回 text/page/fieldCode 且不影响普通外链',
        !!tocHl &&
        tocHl.text === '一、引言' &&
        tocHl.page === 1 &&
        tocHl.fieldCode === 'PAGEREF _Toc7777 \\h' &&
        !/[\u0013\u0014\u0015]/.test(tocHl.text) &&
        !!extHl && extHl.text === '官网链接' && !extHl.fieldCode,
        JSON.stringify(hlListR.hyperlinks))

    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page' })
    const footR = docR.Sections.Item(1).Footers(1)
    footR.Range.Text = '\u0013 PAGE \u00141\u0015'
    const audR = wordApi.auditDoc()
    const inspR = wordApi.insertToc({ action: 'inspect' })
    const afp = audR.fieldsStatus.footerPreviews[0]
    const ifp = inspR.fieldsStatus.footerPreviews[0]
    const secR = wordApi.getSectionOutline()
    const secFootText = secR.sections[0] && secR.sections[0].footers && secR.sections[0].footers.primary && secR.sections[0].footers.primary.text
    ck('R2/R3 audit_doc 与 insert_toc(inspect) 页脚预览同源一致（剥离控制符、输出 textTemplate={PAGE} 与 isDynamicPageField）',
        !!afp && !!ifp &&
        afp.text === '1' && ifp.text === '1' &&
        afp.textTemplate === '{PAGE}' && ifp.textTemplate === '{PAGE}' &&
        afp.isDynamicPageField === true && ifp.isDynamicPageField === true &&
        Array.isArray(afp.fieldResults) && afp.fieldResults.length === 1 &&
        /estimatedPages/.test(afp.previewNote || '') &&
        secFootText === '1' && !/[\u0013\u0014\u0015]/.test(secFootText),
        JSON.stringify({ afp, ifp, secFootText }))
}

/* ============================================================================
 * [S] 第八波全工具口径统一回归（4 入口页脚同源 / estimatedPages / fieldsBreakdown / totalChars·words·书签·超链接跨工具一致 / 书签文档序+paraRef / 空撤销栈说明 / 分页符删除预警 / notes 尾注数 / docVersion 说明）
 * ============================================================================ */
console.log('\n[S] 第八波全工具口径统一回归')
{
    const mockS = installMockWordApplication({ force: true })
    const docS = mockS.app.ActiveDocument
    for (let t = docS.Tables.Count; t >= 1; t--) {
        try { docS.Tables.Item(t).Delete() } catch { /* ignore */ }
    }
    for (let i = docS.Paragraphs.Count; i >= 1; i--) {
        try { docS.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docS._insertParagraphs([
        '一、引言',
        '正文包含 English words 和 123 数字，用于校验字数与字符数统一口径。',
        '参考文献：',
        '[1] 测试文献条目。'
    ], { position: 'end', style: '正文', level: 0 })
    docS.Paragraphs.Item(1).Format.OutlineLevel = 1
    docS.Paragraphs.Item(3).Format.OutlineLevel = 1
    // 故意按字典序错位插入 _Toc 书签：_Toc15566 在前、_Toc7777 在更靠前的位置
    const p1Start = Number(docS.Paragraphs.Item(1).Range.Start)
    const p3Start = Number(docS.Paragraphs.Item(3).Range.Start)
    docS.Bookmarks.Add('_Toc15566', docS.Range(p3Start, p3Start + 4))
    docS.Bookmarks.Add('_Toc7777', docS.Range(p1Start, p1Start + 4))
    docS.Hyperlinks.Add(docS.Range(p1Start, p1Start + 2), '', '_Toc7777', '', '一、引言\t\u0013 PAGEREF _Toc7777 \\h \u00141\u0015')
    docS.Hyperlinks.Add(docS.Range(p3Start, p3Start + 2), '', '_Toc15566', '', '参考文献\t\u0013 PAGEREF _Toc15566 \\h \u00142\u0015')
    // 插入 1 个目录域以生成正文 TOC 域记录
    wordApi.insertToc({ action: 'insert' })

    // S1: 模拟真实 WPS：页脚 Range.Text 漂移成 "5\r"，而 Field.Result.Text 稳定为 "1"
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page' })
    const footS = docS.Sections.Item(1).Footers(1)
    footS.Range.Text = '5\r'
    const fColS = footS.Range.Fields
    if (fColS && fColS.Count >= 1) {
        const fItem = fColS.Item(1)
        fItem.Result = { Text: '1' }
    } else if (Array.isArray(footS._fields) && footS._fields[0]) {
        footS._fields[0].Result = { Text: '1' }
    }
    const audS = wordApi.auditDoc()
    const inspS = wordApi.insertToc({ action: 'inspect' })
    const outS = wordApi.getSectionOutline()
    const hfGetS = wordApi.manageHeaderFooter({ action: 'get', target: 'footer', section: 1 })
    const s1Aud = audS.fieldsStatus.footerPreviews[0]
    const s1Insp = inspS.fieldsStatus.footerPreviews[0]
    const s1Out = outS.sections[0].footers.primary
    const s1Hdr = outS.sections[0].headers.primary
    ck('S1 四个页脚入口统一优先取 Field.Result.Text="1"（无 \\r、附 rawRangeTextCached="5"），空页眉与有域页脚同构且隐藏未启用空槽',
        s1Aud.text === '1' && s1Insp.text === '1' && s1Out.text === '1' && hfGetS.text === '1' &&
        s1Aud.rawRangeTextCached === '5' && s1Out.rawRangeTextCached === '5' &&
        Number.isFinite(outS.estimatedPages) && outS.estimatedPages >= 1 &&
        s1Out.textTemplate === '{PAGE}' && hfGetS.textTemplate === '{PAGE}' &&
        Array.isArray(s1Hdr.fieldTypes) && Array.isArray(s1Hdr.fieldResults) &&
        s1Hdr.textTemplate === '' && s1Hdr.isDynamicPageField === false &&
        !('first_page' in outS.sections[0].footers) && !('even_pages' in outS.sections[0].footers),
        JSON.stringify({ aud: s1Aud, out: s1Out, hdr: s1Hdr, get: hfGetS }))

    // S2: audit_doc 补齐 estimatedPages / fieldsBreakdown / checkedSummary 域（拆 bodyFieldsChecked + footerFieldsChecked）·书签·超链接计数
    ck('S2 audit_doc 暴露 estimatedPages、fieldsBreakdown 与扩展 checkedSummary（body+footer=fieldsChecked/bookmarks/hyperlinks）',
        Number.isFinite(audS.estimatedPages) && audS.estimatedPages >= 1 &&
        audS.fieldsStatus.fieldsBreakdown && typeof audS.fieldsStatus.fieldsBreakdown === 'object' &&
        /HYPERLINK/.test(audS.fieldsStatus.fieldsBreakdownNote || '') &&
        audS.checkedSummary.bodyFieldsChecked === audS.fieldsStatus.fieldsTotal &&
        audS.checkedSummary.footerFieldsChecked === 1 &&
        audS.checkedSummary.fieldsChecked === audS.checkedSummary.bodyFieldsChecked + audS.checkedSummary.footerFieldsChecked &&
        audS.checkedSummary.bookmarksChecked === audS.totalBookmarksCount &&
        audS.checkedSummary.hyperlinksChecked === audS.totalHyperlinksCount &&
        /无表格/.test(audS.checkedSummary.tablesBlankCheckNote || ''),
        JSON.stringify({ est: audS.estimatedPages, brk: audS.fieldsStatus.fieldsBreakdown, note: audS.fieldsStatus.fieldsBreakdownNote, cs: audS.checkedSummary }))

    // S3: read_doc / docInfo / audit_doc / manage_doc(stats) 四处指标完全自洽（stats 不再暴露歧义裸 bookmarks/hyperlinks）
    const sRunner = createWordToolRunner(wordApi)
    const rdS = await sRunner.__run('read_doc', { force: true })
    const infoS = wordApi.docInfo()
    const statsS = wordApi.manageDoc({ action: 'stats' })
    ck('S3 totalChars/words/wordCount/书签/超链接口径一致且 manage_doc(stats) 移除歧义裸 bookmarks/hyperlinks',
        rdS.totalChars === infoS.totalChars && infoS.totalChars === statsS.totalChars &&
        infoS.words === audS.words && audS.words === statsS.words && statsS.words === statsS.nonSpaceChars &&
        audS.wordCount === statsS.wordCount &&
        !('bookmarks' in statsS) && !('bookmarksCount' in statsS) &&
        !('hyperlinks' in statsS) && !('hyperlinksCount' in statsS) &&
        statsS.userBookmarksCount === 0 && statsS.internalTocBookmarksCount === 2 && statsS.totalBookmarksCount === 2 &&
        statsS.userHyperlinksCount === 0 && statsS.internalTocHyperlinksCount === 2 && statsS.totalHyperlinksCount === 2 &&
        rdS.docVersion === 0 && /内存态/.test(rdS.docVersionNote || ''),
        JSON.stringify({ rdTc: rdS.totalChars, stTc: statsS.totalChars, words: [infoS.words, audS.words, statsS.words], wc: [audS.wordCount, statsS.wordCount], keys: Object.keys(statsS), dvNote: rdS.docVersionNote }))

    // S4: manage_bookmarks(list, includeInternal:true) 按文档偏移升序排列并带 paraIndex / paraRef
    const bmListS = wordApi.manageBookmarks({ action: 'list', includeInternal: true })
    const bmNamesOrder = bmListS.bookmarks.map((b) => b.name)
    ck('S4 manage_bookmarks 按文档字符偏移升序排序（_Toc7777 在 _Toc15566 前）并附 paraIndex 与 paraRef',
        bmListS.inDocumentOrder === true &&
        bmNamesOrder.indexOf('_Toc7777') < bmNamesOrder.indexOf('_Toc15566') &&
        bmListS.bookmarks.every((b) => Number.isFinite(b.paraIndex) && /^p_[0-9a-f]{8}/.test(b.paraRef || '')),
        JSON.stringify(bmListS.bookmarks))

    // S5 & S6: 空撤销栈给出 historyClearedReason；删含分页符段落给出 pageBreaksAffected 与预警；manage_notes 返回尾注数
    const { _wordUndoStack, _wordUndoMeta } = await import('../src/core/word/base.js')
    const savedUndo = _wordUndoStack.splice(0, _wordUndoStack.length)
    const savedDropped = _wordUndoMeta.dropped
    const savedByDoc = _wordUndoMeta.byDoc ? { ..._wordUndoMeta.byDoc } : undefined
    _wordUndoMeta.dropped = 0
    _wordUndoMeta.byDoc = {}
    const emptyUndo = wordApi.undoDoc({ action: 'list' })
    _wordUndoStack.push(...savedUndo)
    _wordUndoMeta.dropped = savedDropped
    _wordUndoMeta.byDoc = savedByDoc
    docS._insertParagraphs(['\f'], { position: 'end', style: '正文', level: 0 })
    const lastIdx = docS.Paragraphs.Count
    const delPbDry = wordApi.deleteParagraphs({ paragraphs: [lastIdx], dryRun: true })
    const notesList = wordApi.manageNotes({ action: 'list' })
    ck('S5/S6 空撤销栈解释原因且不重复输出 note、删分页符段给出 pageBreaksAffected 预警、manage_notes(list) 带尾注计数',
        emptyUndo.count === 0 && /内存/.test(emptyUndo.historyClearedReason || '') && !('note' in emptyUndo) &&
        Array.isArray(delPbDry.pageBreaksAffected) && delPbDry.pageBreaksAffected.includes(lastIdx) &&
        delPbDry.warnings.some((w) => /分页符/.test(w)) &&
        typeof notesList.footnotesCount === 'number' && typeof notesList.endnotesCount === 'number',
        JSON.stringify({ emptyUndo, delPbDry, notesList }))
}

/* ============================================================================
 * [T] 五轮全面自提升专项回归（表 add_row/add_col skippedCells / 批注回复清理 \r / EARGS 100% hint / dedupeReads includeInternal / Sheet batch 省略标记拦截 / summarizeToolResult Word batch / format_thesis 自动编号冲突+页脚同源）
 * ============================================================================ */
console.log('\n[T] 五轮全面自提升专项回归')
{
    const mockT = installMockWordApplication({ force: true })
    const docT = mockT.app.ActiveDocument

    // T1: add_row / add_col 回报 skippedCells + EARGS hint 补齐
    const origTblItem = docT.Tables.Item.bind(docT.Tables)
    const targetNewRow = Number(origTblItem(1).Rows.Count) + 1
    docT.Tables.Item = function (ti) {
        const tbl = origTblItem(ti)
        const origCell = tbl.Cell.bind(tbl)
        return new Proxy(tbl, {
            get(target, prop) {
                if (prop === 'Cell') {
                    return (r, c) => {
                        if (r === targetNewRow && c === 1) throw new Error('模拟合并单元格写入异常')
                        return origCell(r, c)
                    }
                }
                const val = target[prop]
                return typeof val === 'function' ? val.bind(target) : val
            }
        })
    }
    const arRes = wordApi.manageWordTable({ action: 'add_row', tableIndex: 1, values: ['A', 'B'] })
    docT.Tables.Item = origTblItem
    let szHint = '', brkHint = '', spHint = '', imgHint = ''
    try { wordApi.formatParagraphs({ all: true, size: -5 }) } catch (e) { szHint = e.message }
    try { wordApi.insertBreak({ breakType: 'page', position: 'after' }) } catch (e) { brkHint = e.message }
    try { wordApi.manageWordTable({ action: 'split_cell', tableIndex: 1, row: 1, col: 1, numRows: 0, numCols: 2 }) } catch (e) { spHint = e.message }
    try { wordApi.insertImage({ path: 'C:/tmp/a.png', width: -1 }) } catch (e) { imgHint = e.message }
    ck('T1 add_row 遇单元格写入失败回报 skippedCells，且 layout/objects 的 EARGS 均附带可执行 → hint',
        arRes.skippedCells === 1 &&
        /→/.test(szHint) && /→/.test(brkHint) && /→/.test(spHint) && /→/.test(imgHint),
        JSON.stringify({ skipped: arRes.skippedCells, szHint, brkHint, spHint, imgHint }))

    // T1b: manage_comments(list) 清理回复尾部 \r / \u0007
    const cAdd = wordApi.manageComments({ action: 'add', paraIndex: 1, text: '主批注' })
    const cObj = docT.Comments.Item(cAdd.index || 1)
    cObj.Replies = { Count: 1, Item: () => ({ Author: '审校', Range: { Text: '回复内容\r\u0007' } }) }
    const cList = wordApi.manageComments({ action: 'list' })
    const firstReply = cList.comments[0] && cList.comments[0].replies && cList.comments[0].replies[0]
    ck('T1b manage_comments(list) 清洗回复 Range.Text 尾部 \\r 与控制符',
        !!firstReply && firstReply.text === '回复内容',
        JSON.stringify(firstReply))

    // T2: dedupeReads 区分 includeInternal: true / false + summarizeToolResult 支持 Word batch 字段
    const { dedupeReads, summarizeToolResult } = await import('../src/core/agent.js')
    const { WORD_READ_ONLY_TOOLS, isWordReadOnlyTool } = await import('../src/core/word-tools.js')
    const roSet = new Set([...WORD_READ_ONLY_TOOLS, 'manage_bookmarks', 'manage_hyperlinks'])
    const bmHistory = [
        { role: 'tool', tool_call_id: 'b1', name: 'manage_bookmarks', _args: { action: 'list', includeInternal: false }, _result: { doc: 'a.docx', count: 0 }, content: '{"count":0}' },
        { role: 'tool', tool_call_id: 'b2', name: 'manage_bookmarks', _args: { action: 'list', includeInternal: true }, _result: { doc: 'a.docx', count: 8 }, content: '{"count":8}' }
    ]
    const deduped = dedupeReads(bmHistory, roSet)
    const wbSum = summarizeToolResult('batch', {
        total: 3, ok: 1, rolledBack: true, stoppedAtStep: 2,
        results: [{ step: 1, tool: 'insert_text', ok: true }, { step: 2, tool: 'format_paragraphs', ok: false, error: 'bad' }]
    })
    ck('T2/T3 dedupeReads 区分 includeInternal 不误删，summarizeToolResult 展示 Word batch 回滚与停步位置',
        deduped === 0 && /已回滚/.test(wbSum) && /停在第 2 步/.test(wbSum) && isWordReadOnlyTool('undo_doc', { action: 'list' }) === true,
        JSON.stringify({ deduped, wbSum }))

    // T3b: Sheet tools.js batch 同样拦截历史省略标记占位符
    const { createToolRunner } = await import('../src/core/tools.js')
    const sheetRunner = createToolRunner({})
    let sheetStubErr = null
    try {
        await sheetRunner.batch({ operations: '[6 项对象数据，共 592 字符；该次调用已执行完毕，此参数为省略标记，不要当作待写入的数据]' })
    } catch (e) { sheetStubErr = e }
    ck('T3b Sheet batch 与 Word 对齐，拦截历史省略标记占位符并报 EARGS',
        sheetStubErr && sheetStubErr.code === 'EARGS' && /省略标记/.test(sheetStubErr.message),
        sheetStubErr ? sheetStubErr.message : 'no error')

    // T4: format_thesis(dryRun) 检出 auto_numbered_headings 冲突，且复用 readHeaderFooterSlot 清洁读取页脚
    for (let i = docT.Paragraphs.Count; i >= 1; i--) {
        try { docT.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docT._insertParagraphs(['毕业论文标题', '一、引言', '这里是引言正文内容。'], { position: 'end', style: '正文', level: 0 })
    docT.Paragraphs.Item(2).Format.OutlineLevel = 1
    docT.Paragraphs.Item(2).Range.ListFormat.ApplyNumberDefault()
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page' })
    const ftT = docT.Sections.Item(1).Footers(1)
    ftT.Range.Text = '\u0013 PAGE \u00145\u0015'
    if (ftT.Range.Fields && ftT.Range.Fields.Count >= 1) ftT.Range.Fields.Item(1).Result = { Text: '1' }
    const thT = wordApi.formatThesis({ action: 'format', profile: 'general', dryRun: true })
    const autoConflict = thT.conflicts.find((c) => c.type === 'auto_numbered_headings')
    const hfConflict = thT.conflicts.find((c) => c.type === 'header_footer_override')
    ck('T4 format_thesis(dryRun) 预警自动编号标题冲突，且页脚冲突预览无域控制符并优先取 Result.Text',
        !!autoConflict && /manage_lists/.test(autoConflict.message) &&
        !!hfConflict && hfConflict.existingFooter === '1' && !/[\u0013\u0014\u0015]/.test(hfConflict.existingFooter),
        JSON.stringify({ autoConflict, hfConflict }))
}

/* ============================================================================
 * [U] 第十波真机验收 5 项新问题回归（issues 全量显式键 / hyperlinkFieldBreakdown / 超链接 paraIndex+paraRef / rawRangeTextCached / nonSpaceChars 精确恒等式 / manage_lists 覆盖计数）
 * ============================================================================ */
console.log('\n[U] 第十波真机验收回归')
{
    const mockU = installMockWordApplication({ force: true })
    const docU = mockU.app.ActiveDocument
    for (let i = docU.Paragraphs.Count; i >= 1; i--) {
        try { docU.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docU._insertParagraphs([
        '一、引言',
        '正文含 English words 与 2026 数字，以及符号@#。'
    ], { position: 'end', style: '正文', level: 0 })
    docU.Paragraphs.Item(1).Format.OutlineLevel = 1
    const p1S = Number(docU.Paragraphs.Item(1).Range.Start)
    const p2S = Number(docU.Paragraphs.Item(2).Range.Start)
    docU.Hyperlinks.Add(docU.Range(p1S, p1S + 2), '', '_Toc7777', '', '一、引言\t\u0013 PAGEREF _Toc7777 \\h \u00141\u0015')
    docU.Hyperlinks.Add(docU.Range(p2S, p2S + 2), 'https://example.com', '', '', '官网')
    Object.defineProperty(docU, 'Fields', {
        value: { Count: 1, Item: () => ({ Type: 88, Code: { Text: 'HYPERLINK \\l "_Toc7777"' } }) },
        configurable: true
    })

    // U1 & U2: audit_doc 显式列出全部检查分类（即使为空数组）并输出 hyperlinkFieldBreakdown
    const audU = wordApi.auditDoc()
    const requiredIssueKeys = [
        'consecutiveEmptyParagraphs', 'headingLevelSkips', 'dirtyStyles', 'overlongHeadings',
        'emptyHeadings', 'fakeTocParagraphs', 'staleTocPageNumbers', 'tocResidualEmptyParagraphs',
        'orphanFakeTocParagraphs', 'autoNumberedHeadings', 'tocFieldErrors', 'tocEmptyEntries',
        'tocStaleEntries', 'unupdatedPageFields', 'danglingCitations', 'uncitedReferences',
        'missingRefSection', 'strayWhitespace', 'tableBlankCells'
    ]
    const allKeysPresent = requiredIssueKeys.every((k) => k in audU.issues)
    const hlBrkU = audU.fieldsStatus.hyperlinkFieldBreakdown
    ck('U1/U2 audit_doc 显式输出全部 19 类 issues 键（均为数组，0 值不再隐身）并拆分 hyperlinkFieldBreakdown',
        allKeysPresent && requiredIssueKeys.every((k) => Array.isArray(audU.issues[k])) &&
        audU.issues.missingRefSection.length === 0 &&
        !!hlBrkU && hlBrkU.internalTocHyperlinkFields === 1 && hlBrkU.userHyperlinkFields === 0,
        JSON.stringify({ missing: requiredIssueKeys.filter((k) => !(k in audU.issues)), hlBrkU }))

    // U3: manage_hyperlinks(list) 携带 paraIndex / paraRef（与书签对称）
    const hlU = wordApi.manageHyperlinks({ action: 'list' })
    ck('U3 manage_hyperlinks(list) 每项附带 paraIndex 与 paraRef',
        hlU.hyperlinks.length === 2 &&
        hlU.hyperlinks.every((h) => Number.isFinite(h.paraIndex) && /^p_[0-9a-f]{8}/.test(h.paraRef || '')),
        JSON.stringify(hlU.hyperlinks))

    // U4 & U5: manage_doc(stats) 字符分类之和严格等于 nonSpaceChars；manage_lists(list) 返回覆盖计数
    const stU = wordApi.manageDoc({ action: 'stats' })
    const sumU = stU.cjkChars + stU.latinChars + stU.digitChars + stU.punctuation + stU.otherNonSpaceChars
    const lsU = wordApi.manageLists({ action: 'list' })
    ck('U4/U5 manage_doc(stats) 字符细分之和严格等于 nonSpaceChars，manage_lists(list) 报 paragraphsScanned/listParagraphsCount',
        sumU === stU.nonSpaceChars && stU.latinChars >= 12 && stU.digitChars >= 4 &&
        lsU.paragraphsScanned === 2 && lsU.listParagraphsCount === 0,
        JSON.stringify({ sumU, nonSpace: stU.nonSpaceChars, latinChars: stU.latinChars, digitChars: stU.digitChars, lsU }))
}

/* ============================================================================
 * [V] 修订/脚注/批注覆盖统计 + 表格字符口径说明 + 目录内选区预警回归
 * ============================================================================ */
console.log('\n[V] 修订/批注/脚注覆盖统计与目录选区预警回归')
{
    const mockV = installMockWordApplication({ force: true })
    const docV = mockV.app.ActiveDocument
    docV.TrackRevisions = true
    wordApi.manageComments({ action: 'add', paraIndex: 1, text: '测试批注' })
    const audV = wordApi.auditDoc()
    const { buildWordSelectionBlock } = await import('../src/core/word-tools.js')
    const selWarn = buildWordSelectionBlock({
        text: '六、Harness 写入测试章节\t4',
        chars: 18,
        paraIndex: 16,
        paraStyle: '目录 1'
    })
    ck('V1 audit_doc 覆盖批注/修订/脚注/尾注且附 tableChars 与 revisionsNote；目录内选区注入污染警示',
        audV.checkedSummary.commentsChecked === 1 &&
        typeof audV.checkedSummary.revisionsChecked === 'number' &&
        typeof audV.checkedSummary.footnotesChecked === 'number' &&
        typeof audV.checkedSummary.endnotesChecked === 'number' &&
        typeof audV.tableChars === 'number' &&
        /tableChars/.test(audV.wordCountNote || '') &&
        /trackRevisions=true/.test(audV.revisionsNote || '') &&
        /位于目录域条目内/.test(selWarn),
        JSON.stringify({ cs: audV.checkedSummary, tableChars: audV.tableChars, revNote: audV.revisionsNote, selWarn }))
}

/* ============================================================================
 * [W] 第十二波彻底统一回归（headers+footers 全同构与 pageNumbers / 去 audit_doc 遗留裸别名 / fieldsCheckedBreakdown / imagesChecked+listsChecked / 校对跳过目录条目防重报 / inspect 顶层 estimatedPages）
 * ============================================================================ */
console.log('\n[W] 第十二波彻底统一回归')
{
    const mockW = installMockWordApplication({ force: true })
    const docW = mockW.app.ActiveDocument
    for (let i = docW.Paragraphs.Count; i >= 1; i--) {
        try { docW.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    // 故意在标题和对应目录条目都放半角逗号，验证校对跳过目录条目后只报正文那 1 处（不双报）
    docW._insertParagraphs(['一、引言, 测试\t1'], { position: 'end', style: '目录 1', level: 0 })
    docW._insertParagraphs(['一、引言, 测试'], { position: 'end', style: '标题 1', level: 1 })
    docW._insertParagraphs(['列表条目甲'], { position: 'end', style: '正文', level: 0 })
    docW.Paragraphs.Item(3).Range.ListFormat.ApplyBulletDefault()
    docW.InlineShapes.AddPicture('C:/tmp/w.png')
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page', numberStyle: 'roman_lower', startNumber: 1 })
    const audW = wordApi.auditDoc()
    const inspW = wordApi.insertToc({ action: 'inspect' })
    const outW = wordApi.getSectionOutline()
    const prW = wordApi.proofreadDoc({ mode: 'standard' })
    const hdrW = outW.sections[0].headers.primary
    const ftrOutW = outW.sections[0].footers.primary
    const ftrAudW = audW.fieldsStatus.footerPreviews[0]
    const ftrInspW = inspW.fieldsStatus.footerPreviews[0]

    ck('W1 headers/footers/footerPreviews 全 11 键同构（含 previewNote 与 estimatedPages=），且 footerPreviews 携带页码格式',
        typeof hdrW.previewNote === 'string' && hdrW.previewNote.length > 0 &&
        'rawRangeTextCached' in hdrW &&
        ftrAudW.numberStyle === 'roman_lower' && ftrInspW.numberStyle === 'roman_lower' && ftrOutW.numberStyle === 'roman_lower' &&
        ftrAudW.startingNumber === 1 && typeof ftrAudW.restartNumbering === 'boolean' &&
        /estimatedPages=/.test(ftrAudW.previewNote || ''),
        JSON.stringify({ hdrW, ftrAudW, ftrOutW }))

    ck('W2/W4 audit_doc 移除矛盾裸 bookmarksCount/hyperlinksCount，补 fieldsCheckedBreakdown/imagesChecked/listsChecked，inspect 顶层暴露 estimatedPages',
        !('bookmarksCount' in audW) && !('hyperlinksCount' in audW) &&
        audW.checkedSummary.fieldsCheckedBreakdown &&
        audW.checkedSummary.fieldsCheckedBreakdown.body === audW.fieldsStatus.fieldsTotal &&
        audW.checkedSummary.fieldsCheckedBreakdown.footer === 1 &&
        audW.checkedSummary.fieldsChecked === audW.checkedSummary.fieldsCheckedBreakdown.body + audW.checkedSummary.fieldsCheckedBreakdown.footer &&
        audW.checkedSummary.imagesChecked === 1 &&
        audW.checkedSummary.listsChecked === 1 &&
        Number.isFinite(inspW.estimatedPages) && inspW.estimatedPages === audW.estimatedPages &&
        inspW.estimatedPages === outW.estimatedPages,
        JSON.stringify({ keys: Object.keys(audW), cs: audW.checkedSummary, est: [audW.estimatedPages, inspW.estimatedPages, outW.estimatedPages] }))

    const mixPrW = prW.issues.filter((x) => x.type === '中英标点混用')
    ck('W3 audit_doc 与 proofread_doc 均跳过「目录 1」条目，标题标点混用仅报 1 次且记录跳过数',
        audW.checkedSummary.proofreadTocParagraphsSkipped === 1 &&
        audW.checkedSummary.proofreadEmptyParagraphsSkipped === 0 &&
        audW.checkedSummary.proofreadOtherExcludedParagraphs === 0 &&
        prW.tocParagraphsSkipped === 1 &&
        prW.paragraphsScanned === 2 &&
        prW.emptyParagraphsSkipped === 0 &&
        prW.otherExcludedParagraphs === 0 &&
        prW.punctCheckExcludedReferences === 0 &&
        !('skippedTocParagraphs' in prW) &&
        mixPrW.length === 1 && mixPrW[0].paraIndex === 2 &&
        audW.proofreadHighConfidenceCount === 1,
        JSON.stringify({ cs: audW.checkedSummary, prCount: audW.proofreadHighConfidenceCount, prW, mixPrW }))
}

/* ============================================================================
 * [X] 第十三波彻底同构与覆盖对账回归（14键全槽位含 linkToPrevious+null 页码占位 / proofread_doc 自证覆盖与参考文献排除 / 消除 proofreadExcluded 语义重叠 / 同轮缓存波动提示 / inspect 去重复 estimatedPages / audit_doc 分页符覆盖 / stats numbers 定义）
 * ============================================================================ */
console.log('\n[X] 第十三波彻底同构与覆盖对账回归')
{
    const mockX = installMockWordApplication({ force: true })
    const docX = mockX.app.ActiveDocument
    for (let i = docX.Paragraphs.Count; i >= 1; i--) {
        try { docX.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docX._insertParagraphs(['一、引言, 测试\t1'], { position: 'end', style: '目录 1', level: 0 })
    docX._insertParagraphs(['一、引言, 测试'], { position: 'end', style: '标题 1', level: 1 })
    docX._insertParagraphs(['   '], { position: 'end', style: '正文', level: 0 })
    docX._insertParagraphs(['参考文献'], { position: 'end', style: '标题 1', level: 1 })
    docX._insertParagraphs(['[1] 北京晚报, 2026-11-06.'], { position: 'end', style: '正文', level: 0 })
    wordApi.insertBreak({ type: 'section_next' })
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page', numberStyle: 'arabic', startNumber: 1 })
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 2, linkToPrevious: false, pageNumberFormat: 'page', numberStyle: 'roman_lower', startNumber: 1 })
    const audX = wordApi.auditDoc()
    const inspX = wordApi.insertToc({ action: 'inspect' })
    const updX = wordApi.updateFields({ skipUndo: true })
    const outX = wordApi.getSectionOutline()
    const hfGetX = wordApi.manageHeaderFooter({ action: 'get', target: 'header', section: 1 })
    const prX = wordApi.proofreadDoc({ mode: 'standard' })
    const statsX = wordApi.manageDoc({ action: 'stats' })

    const sortKeys = (o) => Object.keys(o).sort().join(',')
    const hdrKeys = sortKeys(outX.sections[0].headers.primary)
    const ftrKeys = sortKeys(outX.sections[0].footers.primary)
    const fp1 = audX.fieldsStatus.footerPreviews[0]
    const fp2 = audX.fieldsStatus.footerPreviews[1]
    const fp1NoSec = { ...fp1 }; delete fp1NoSec.section
    const inspFp2NoSec = { ...inspX.fieldsStatus.footerPreviews[1] }; delete inspFp2NoSec.section
    const hfGetKeys = sortKeys(Object.fromEntries(Object.entries(hfGetX).filter(([k]) => !['doc', 'section', 'target', 'headerType', 'estimatedPages'].includes(k))))

    ck('X1 页眉/页脚/footerPreviews/manage_header_footer 全 14 键严格同构（含 linkToPrevious 与页眉 null 占位）',
        hdrKeys === ftrKeys &&
        hdrKeys === sortKeys(fp1NoSec) &&
        hdrKeys === sortKeys(inspFp2NoSec) &&
        hdrKeys === hfGetKeys &&
        Number.isFinite(hfGetX.estimatedPages) &&
        outX.sections[0].headers.primary.numberStyle === null &&
        outX.sections[0].headers.primary.restartNumbering === null &&
        outX.sections[0].headers.primary.startingNumber === null &&
        fp2.linkToPrevious === false && fp2.numberStyle === 'roman_lower' &&
        /不同 COM 路径\/工具读取的缓存快照/.test(fp1.previewNote || ''),
        JSON.stringify({ hdrKeys, ftrKeys, fp2, hfGetKeys }))

    ck('X2 proofread_doc 自证扫描覆盖与参考文献排除，且与 audit_doc 语义完全对齐无重叠',
        prX.paragraphsScanned === 3 &&
        prX.tocParagraphsSkipped === 1 &&
        prX.emptyParagraphsSkipped === 1 &&
        prX.otherExcludedParagraphs === 0 &&
        prX.punctCheckExcludedReferences === 1 &&
        audX.checkedSummary.proofreadParagraphsScanned === prX.paragraphsScanned &&
        audX.checkedSummary.proofreadTocParagraphsSkipped === prX.tocParagraphsSkipped &&
        audX.checkedSummary.proofreadEmptyParagraphsSkipped === prX.emptyParagraphsSkipped &&
        audX.checkedSummary.proofreadOtherExcludedParagraphs === 0 &&
        audX.checkedSummary.punctCheckExcludedReferences === prX.punctCheckExcludedReferences &&
        !('proofreadExcludedParagraphs' in audX.checkedSummary) &&
        (prX.paragraphsScanned + prX.tocParagraphsSkipped + prX.emptyParagraphsSkipped + prX.otherExcludedParagraphs) === audX.paragraphs,
        JSON.stringify({ prX: { s: prX.paragraphsScanned, t: prX.tocParagraphsSkipped, e: prX.emptyParagraphsSkipped, o: prX.otherExcludedParagraphs, r: prX.punctCheckExcludedReferences }, cs: audX.checkedSummary, p: audX.paragraphs }))

    ck('X3 inspect/update_fields 去 fieldsStatus.estimatedPages 重复；audit_doc 补分页符覆盖；stats note 定义 numbers',
        Number.isFinite(inspX.estimatedPages) && !('estimatedPages' in inspX.fieldsStatus) &&
        Number.isFinite(updX.estimatedPages) && !('estimatedPages' in updX.fieldsStatus) &&
        !('estimatedPages' in audX.fieldsStatus) &&
        audX.checkedSummary.pageBreakScanParagraphs === audX.paragraphs &&
        !('pageBreaksChecked' in audX.checkedSummary) &&
        audX.manualPageBreaksCount === outX.manualPageBreaksCount &&
        Array.isArray(audX.manualBreakParagraphs) &&
        /numbers.*数字串个数/.test(statsX.wordCountNote || '') &&
        /digitChars/.test(statsX.wordCountNote || '') &&
        /latinWords.*英文词/.test(statsX.wordCountNote || ''),
        JSON.stringify({ inspEst: inspX.estimatedPages, fsHas: 'estimatedPages' in inspX.fieldsStatus, updFsHas: 'estimatedPages' in updX.fieldsStatus, pb: [audX.checkedSummary.pageBreakScanParagraphs, audX.manualPageBreaksCount, outX.manualPageBreaksCount], note: statsX.wordCountNote }))
}

/* ============================================================================
 * [Y] 第十四波彻底统一回归（pageBreakScanParagraphs / manage_header_footer(get) estimatedPages / checkedSummary 书签与超链接拆分 / wordCountNote 同源常量 / 空 issuesSummary 省略 / listRuns 去别名 / 列表族 5 工具覆盖统计统一）
 * ============================================================================ */
console.log('\n[Y] 第十四波彻底统一回归')
{
    const mockY = installMockWordApplication({ force: true })
    const docY = mockY.app.ActiveDocument
    for (let i = docY.Paragraphs.Count; i >= 1; i--) {
        try { docY.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docY._insertParagraphs(['一、总论'], { position: 'end', style: '标题 1', level: 1 })
    docY._insertParagraphs(['正文内容包含 2026 和 3.14 以及 WPS-Agent。'], { position: 'end', style: '正文', level: 0 })
    wordApi.insertToc({ action: 'insert', position: 'start' })
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page', numberStyle: 'arabic', startNumber: 1 })

    const audY = wordApi.auditDoc()
    const statsY = wordApi.manageDoc({ action: 'stats' })
    const hfFtrY = wordApi.manageHeaderFooter({ action: 'get', target: 'footer', section: 1 })
    const listsY = wordApi.manageLists({ action: 'list' })
    const capsY = wordApi.manageCaptions({ action: 'list' })
    const notesY = wordApi.manageNotes({ action: 'list' })
    const bmsY = wordApi.manageBookmarks({ action: 'list', includeInternal: true })
    const hlsY = wordApi.manageHyperlinks({ action: 'list', includeInternal: true })

    ck('Y1 pageBreakScanParagraphs 替换歧义 pageBreaksChecked，manage_header_footer(get) 自带 estimatedPages 且与 note 一致',
        audY.checkedSummary.pageBreakScanParagraphs === audY.paragraphs &&
        !('pageBreaksChecked' in audY.checkedSummary) &&
        Number.isFinite(hfFtrY.estimatedPages) &&
        hfFtrY.estimatedPages === audY.estimatedPages &&
        (hfFtrY.previewNote || '').includes(`estimatedPages=${hfFtrY.estimatedPages}`),
        JSON.stringify({ pb: audY.checkedSummary.pageBreakScanParagraphs, est: hfFtrY.estimatedPages, note: hfFtrY.previewNote }))

    const bmBrkY = audY.checkedSummary.bookmarksCheckedBreakdown
    const hlBrkY = audY.checkedSummary.hyperlinksCheckedBreakdown
    ck('Y2 checkedSummary 书签/超链接拆 user+internalToc；wordCountNote 同源完全相等；issuesSummary 恒定输出数组',
        bmBrkY && (bmBrkY.user + bmBrkY.internalToc + (bmBrkY.otherInternal || 0)) === audY.checkedSummary.bookmarksChecked &&
        hlBrkY && (hlBrkY.user + hlBrkY.internalToc) === audY.checkedSummary.hyperlinksChecked &&
        bmBrkY.user === audY.userBookmarksCount &&
        hlBrkY.user === audY.userHyperlinksCount &&
        audY.wordCountNote === statsY.wordCountNote &&
        Array.isArray(audY.issuesSummary) &&
        (audY.issueCount === 0 ? audY.issuesSummary.length === 0 : audY.issuesSummary.length > 0),
        JSON.stringify({ bmBrkY, hlBrkY, sameNote: audY.wordCountNote === statsY.wordCountNote, issueCount: audY.issueCount, summary: audY.issuesSummary }))

    ck('Y3 列表族 5 工具统一回报覆盖统计，且 manage_lists(list) 移除冗余 listRuns 别名',
        !('listRuns' in listsY) && Array.isArray(listsY.runs) && listsY.paragraphsScanned === audY.paragraphs && listsY.scannedSource === 'doc.Paragraphs.ListFormat' &&
        capsY.paragraphsScanned === audY.paragraphs && capsY.scannedSource === 'doc.Paragraphs' && capsY.totalCaptionsCount === capsY.count &&
        notesY.scannedSource === 'doc.Footnotes' && notesY.paragraphsScanned === null && notesY.totalNotesCount === (notesY.footnotesCount + notesY.endnotesCount) &&
        bmsY.paragraphsScanned === audY.paragraphs && bmsY.scannedSource === 'doc.Bookmarks' &&
        hlsY.paragraphsScanned === audY.paragraphs && hlsY.scannedSource === 'doc.Hyperlinks',
        JSON.stringify({ lists: Object.keys(listsY), caps: Object.keys(capsY), notes: Object.keys(notesY), bms: Object.keys(bmsY), hls: Object.keys(hlsY) }))
}

/* ============================================================================
 * [Z] 第十五波稳定 Schema 与自洽性回归（previewNote 不受区间约束 / 列表族 5 工具三键齐备 / pageSetupSummary 11 键与 get_section_outline 同构 / issuesSummary 恒定数组 / citationCheckNote / manage_notes 脚注尾注对称与 countType / stats 分页符 + proofread_doc estimatedPages）
 * ============================================================================ */
console.log('\n[Z] 第十五波稳定 Schema 与自洽性回归')
{
    const mockZ = installMockWordApplication({ force: true })
    const docZ = mockZ.app.ActiveDocument
    for (let i = docZ.Paragraphs.Count; i >= 1; i--) {
        try { docZ.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docZ._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docZ._insertParagraphs(['如文献[1]所示。'], { position: 'end', style: '正文', level: 0 })
    docZ._insertParagraphs(['参考文献'], { position: 'end', style: '标题 1', level: 1 })
    docZ._insertParagraphs(['[1] 示例文献, 2026.'], { position: 'end', style: '正文', level: 0 })
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', section: 1, pageNumberFormat: 'page', numberStyle: 'arabic', startNumber: 1 })

    const audZ = wordApi.auditDoc()
    const outZ = wordApi.getSectionOutline()
    const statsZ = wordApi.manageDoc({ action: 'stats' })
    const prZ = wordApi.proofreadDoc({ mode: 'standard', dryRun: true })
    const hfZ = wordApi.manageHeaderFooter({ action: 'get', target: 'footer', section: 1 })
    const fnZ = wordApi.manageNotes({ action: 'list', type: 'footnote' })
    const enZ = wordApi.manageNotes({ action: 'list', type: 'endnote' })
    const capsZ = wordApi.manageCaptions({ action: 'list' })
    const listsZ = wordApi.manageLists({ action: 'list' })

    const sortKeys = (o) => Object.keys(o).sort().join(',')
    ck('Z1 previewNote 明示「不受 1~estimatedPages=N 约束」且不含自相矛盾的「参考区间」',
        /不受 1~estimatedPages=\d+ 约束/.test(hfZ.previewNote || '') &&
        !/参考区间/.test(hfZ.previewNote || '') &&
        /未结算视图缓存/.test(hfZ.previewNote || ''),
        hfZ.previewNote || '')

    ck('Z2 audit_doc.pageSetupSummary 与 get_section_outline.pageSetup 11 键严格同构，并含 citationCheckNote 与恒定数组 issuesSummary',
        sortKeys(audZ.pageSetupSummary) === sortKeys(outZ.sections[0].pageSetup) &&
        Number.isFinite(audZ.pageSetupSummary.pageWidthCm) &&
        Number.isFinite(audZ.pageSetupSummary.pageHeightCm) &&
        typeof audZ.pageSetupSummary.differentFirstPage === 'boolean' &&
        typeof audZ.pageSetupSummary.differentOddAndEven === 'boolean' &&
        Array.isArray(audZ.issuesSummary) &&
        /citationsChecked/.test(audZ.citationCheckNote || '') &&
        /referencesChecked/.test(audZ.citationCheckNote || ''),
        JSON.stringify({ psKeys: sortKeys(audZ.pageSetupSummary), note: audZ.citationCheckNote }))

    ck('Z3 manage_notes 脚注/尾注分支严格同构含 countType；列表族三键齐备；stats 补 manualPageBreaksCount；proofread_doc 补 estimatedPages',
        sortKeys(fnZ) === sortKeys(enZ) &&
        fnZ.countType === 'footnote' && enZ.countType === 'endnote' &&
        fnZ.paragraphsScanned === null && enZ.paragraphsScanned === null &&
        typeof fnZ.note === 'string' && typeof enZ.note === 'string' &&
        listsZ.scannedSource === 'doc.Paragraphs.ListFormat' &&
        capsZ.scannedSource === 'doc.Paragraphs' && capsZ.totalCaptionsCount === 0 &&
        Number.isFinite(statsZ.manualPageBreaksCount) && Array.isArray(statsZ.manualBreakParagraphs) &&
        Number.isFinite(prZ.estimatedPages) && prZ.estimatedPages === audZ.estimatedPages,
        JSON.stringify({ fnKeys: sortKeys(fnZ), enKeys: sortKeys(enZ), pb: statsZ.manualPageBreaksCount, prEst: prZ.estimatedPages, audEst: audZ.estimatedPages }))
}

/* ============================================================================
 * [AA] 第十六波写路径根因修复回归（撤销暂停修订+先删TOC+自校验 / 段内分页符 \f 计数 / insert_heading 跳级告警 / insert_text+heading 返回 neighbors / proofread_doc modeNote+minConfidence+固定 byType 13 键 / stats 补列表与题注 / manage_lists 补 count）
 * ============================================================================ */
console.log('\n[AA] 第十六波写路径根因修复回归')
{
    const mockAA = installMockWordApplication({ force: true })
    const docAA = mockAA.app.ActiveDocument
    for (let i = docAA.Paragraphs.Count; i >= 1; i--) {
        try { docAA.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docAA._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docAA._insertParagraphs(['正文第一段。'], { position: 'end', style: '正文', level: 0 })
    wordApi.insertToc({ action: 'insert', position: 'start' })
    const cpBeforeAA = wordApi.captureDocCheckpoint({ label: '基线' })

    // AA1: 模拟真实 WPS 写路径（无 _restoreParagraphs）且开启修订模式 + 写入新段；
    // 撤销时必须先暂停 TrackRevisions 并先删除旧 TOC，绝不翻倍目录/正文或丢标题样式
    let clearedWhileTracking = false
    let tocStillPresentOnClear = false
    const origRestore = docAA._restoreParagraphs
    docAA._restoreParagraphs = undefined
    const origContent = docAA.Content
    const contentProxy = new Proxy(origContent, {
        set(t, prop, val) {
            if (prop === 'Text' && val === '') {
                if (docAA.TrackRevisions) clearedWhileTracking = true
                if (Number(docAA.TablesOfContents && docAA.TablesOfContents.Count) > 0) tocStillPresentOnClear = true
            }
            t[prop] = val
            return true
        }
    })
    Object.defineProperty(docAA, 'Content', { get: () => contentProxy, configurable: true })

    wordApi.trackChanges({ action: 'enable' })
    const insTextAA = wordApi.insertText({ text: '新增测试正文', position: 'end' })
    const insHeadAA = wordApi.insertHeading({ text: '（一）H3 跳级测试', level: 3, position: 'end' })
    const undoAA = wordApi.undoDoc({ steps: 2 })
    // 恢复 mock 属性以便继续后续校验
    docAA._restoreParagraphs = origRestore
    Object.defineProperty(docAA, 'Content', { get: () => origContent, configurable: true })

    ck('AA1 undo_doc（真实写路径+修订模式）回滚期间暂停 TrackRevisions 并先删旧目录，回滚后自检 toc/headings/trackRevisions 正确',
        !clearedWhileTracking && !tocStillPresentOnClear &&
        undoAA.pausedTrackChangesDuringRestore === true &&
        undoAA.actualTrackRevisions === true &&
        undoAA.actualTocCount === cpBeforeAA.tocCount &&
        undoAA.actualHeadingsCount === 1 &&
        undoAA.actualParagraphs === cpBeforeAA.paragraphs,
        JSON.stringify({ clearedWhileTracking, tocStillPresentOnClear, undoAA }))

    ck('AA2 insert_text 与 insert_heading 返回 insertedRange + neighbors；H1 后直插 H3 立即返回 headingSkipWarning',
        insTextAA.insertedRange && insTextAA.neighbors && insTextAA.neighbors.before &&
        insHeadAA.insertedRange && insHeadAA.neighbors && insHeadAA.neighbors.before &&
        insHeadAA.previousHeadingLevel === 1 &&
        /跳级标题警告/.test(insHeadAA.headingSkipWarning || ''),
        JSON.stringify({ tNbr: insTextAA.neighbors, hNbr: insHeadAA.neighbors, prev: insHeadAA.previousHeadingLevel, warn: insHeadAA.headingSkipWarning }))

    // AA3: 段内 \f（非独立整段）分页符在 audit_doc / get_section_outline / stats / insert_break 均准确计为 1
    const mockPB = installMockWordApplication({ force: true })
    const docPB = mockPB.app.ActiveDocument
    for (let i = docPB.Paragraphs.Count; i >= 1; i--) {
        try { docPB.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docPB._insertParagraphs(['前文内容\f后文内容'], { position: 'end', style: '正文', level: 0 })
    docPB._insertParagraphs(['列表项一'], { position: 'end', style: '正文', level: 0 })
    docPB.Paragraphs.Item(2).Range.ListFormat.ApplyBulletDefault()
    docPB._insertParagraphs(['图 1 示例图'], { position: 'end', style: '题注', level: 0 })

    const audPB = wordApi.auditDoc()
    const outPB = wordApi.getSectionOutline()
    const statsPB = wordApi.manageDoc({ action: 'stats' })
    const listsPB = wordApi.manageLists({ action: 'list' })
    const prPB = wordApi.proofreadDoc({ mode: 'standard', dryRun: true })
    const brkPB = wordApi.insertBreak({ type: 'page', position: 'end' })

    ck('AA3 段内分页符 \\f 准确检出（非 0）；insert_break(page) 返回 manualPageBreaksCount；stats 补列表/题注',
        audPB.manualPageBreaksCount === 1 && audPB.manualBreakParagraphs[0] === 1 &&
        outPB.manualPageBreaksCount === 1 &&
        statsPB.manualPageBreaksCount === 1 &&
        statsPB.listParagraphsCount === 1 &&
        statsPB.totalCaptionsCount === 1 &&
        listsPB.count === 1 && listsPB.countType === 'list_paragraph' &&
        brkPB.sectionsCount === 1 && Number.isFinite(brkPB.manualPageBreaksCount) && brkPB.manualPageBreaksCount >= 1,
        JSON.stringify({ aud: audPB.manualPageBreaksCount, out: outPB.manualPageBreaksCount, stats: { pb: statsPB.manualPageBreaksCount, lst: statsPB.listParagraphsCount, cap: statsPB.totalCaptionsCount }, listsPB, brkPB }))

    ck('AA4 proofread_doc 回显 modeNote / minConfidence / minConfidenceNote 且 byType 恒定包含全部 13 类固定键',
        typeof prPB.modeNote === 'string' && prPB.modeNote.includes('formal') &&
        prPB.minConfidence === 'all' &&
        typeof prPB.minConfidenceNote === 'string' &&
        Object.keys(prPB.byType).length === 13 &&
        prPB.byType['错别字'] === 0 && prPB.byType['口语化'] === 0 && prPB.byType['中英标点混用'] === 0,
        JSON.stringify({ modeNote: prPB.modeNote, minC: prPB.minConfidence, byTypeKeys: Object.keys(prPB.byType) }))
}

/* ============================================================================
 * [AB] 第十七波五轮全方位自提升回归（表内占位符 $100/$& 字面保真 / format_paragraphs 长段护栏 hint / 跨模块共享 helpers）
 * ============================================================================ */
console.log('\n[AB] 第十七波五轮全方位自提升回归')
{
    const mockAB = installMockWordApplication({ force: true })
    const docAB = mockAB.app.ActiveDocument
    for (let i = docAB.Paragraphs.Count; i >= 1; i--) {
        try { docAB.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docAB._insertParagraphs(['合同金额说明如下：'], { position: 'end', style: '正文', level: 0 })
    const longBody = '这是一段超过三十五个字符用于验证标题防误伤护栏提示信息是否完整且可执行的测试正文内容。'
    docAB._insertParagraphs([longBody], { position: 'end', style: '正文', level: 0 })
    docAB._insertParagraphs(['一、总则'], { position: 'end', style: '标题 1', level: 1 })
    wordApi.insertWordTable({ rows: 1, cols: 2, data: [['金额', '{{金额}}']] })

    const fillAB = wordApi.smartFillField({ keyword: '金额', value: '$100 / $&' })
    const tblAB = wordApi.readWordTable({ tableIndex: 2 })
    const cellAB = tblAB.data && tblAB.data[0] && tblAB.data[0][1]
    ck('AB1 smart_fill_field 表内占位符 {{金额}} 完整保留字面 $100 / $&（不被 String.replace 反向引用破坏）',
        fillAB.filled === 1 && cellAB === '$100 / $&',
        JSON.stringify({ fillAB, tblAB }))

    let guardErr = null
    try {
        wordApi.formatParagraphs({ paraIndex: 2, headingLevel: 1 })
    } catch (e) { guardErr = e }
    ck('AB2 format_paragraphs 长正文强设标题护栏报 EARGS 并附可执行 → hint',
        guardErr && guardErr.code === 'EARGS' && /→/.test(guardErr.message) && /forceHeading/.test(guardErr.message),
        guardErr ? guardErr.message : 'no error')

    const audAB = wordApi.auditDoc()
    const statsAB = wordApi.manageDoc({ action: 'stats' })
    ck('AB3 共享 helpers（countListParagraphs / estimateDocPages）在 audit_doc 与 stats 口径一致',
        audAB.listParagraphsCount === statsAB.listParagraphsCount &&
        audAB.estimatedPages === statsAB.estimatedPages &&
        audAB.wordCountNote === statsAB.wordCountNote,
        JSON.stringify({ lst: [audAB.listParagraphsCount, statsAB.listParagraphsCount], est: [audAB.estimatedPages, statsAB.estimatedPages] }))
}

/* ============================================================================
 * [AC] 第十八波真机写链路专项回归（update_fields 段落漂移与告警 / 删段含脚注与批注锚点预警 + \u0002 清洗 / 参考文献章节上界截断 / 表格单元格段落隔离 / docInfo·audit·stats·checkpoint 四处 words 对齐 + docDelta.tableChars / summarizeToolResult 保留 insertedRange·neighbors / revisionsNote 零修订区分）
 * ============================================================================ */
console.log('\n[AC] 第十八波真机写链路专项回归')
{
    const mockAC = installMockWordApplication({ force: true })
    const docAC = mockAC.app.ActiveDocument
    for (let i = docAC.Paragraphs.Count; i >= 1; i--) {
        try { docAC.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docAC._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docAC._insertParagraphs(['正文含脚注锚点\u0002。'], { position: 'end', style: '正文', level: 0 })
    docAC._insertParagraphs(['参考文献'], { position: 'end', style: '标题 1', level: 1 })
    docAC._insertParagraphs(['[1] 北京晚报, 2026-11-06.'], { position: 'end', style: '正文', level: 0 })
    // 模拟真实 WPS：表题 + 表内空单元格段落 + 表后空段紧接在「参考文献」之后
    docAC._insertParagraphs(['表 1 写入测试表'], { position: 'end', style: '题注', level: 0 })
    docAC._insertParagraphs(['表头甲'], { position: 'end', style: '正文', level: 0 })
    docAC._insertParagraphs([''], { position: 'end', style: '正文', level: 0 })
    docAC._insertParagraphs([''], { position: 'end', style: '正文', level: 0 })
    // 给第 6、7 段标记 Information(12) === true（模拟 WPS 表内段落）
    for (const pIdx of [6, 7]) {
        const pObj = docAC.Paragraphs.Item(pIdx)
        const origRng = pObj.Range
        const infoRng = new Proxy(origRng, {
            get(t, prop) {
                if (prop === 'Information') return (code) => code === 12 ? true : false
                return Reflect.get(t, prop)
            }
        })
        Object.defineProperty(pObj, 'Range', { get: () => infoRng, configurable: true })
    }
    wordApi.insertWordTable({ rows: 1, cols: 2, data: [['表头甲', '数据乙']] })
    wordApi.trackChanges({ action: 'enable' })

    const audAC = wordApi.auditDoc()
    const infoAC = wordApi.docInfo()
    const statsAC = wordApi.manageDoc({ action: 'stats' })
    const cpAC = wordApi.captureDocCheckpoint({ label: 'AC基线' })
    const prAC = wordApi.proofreadDoc({ mode: 'standard', dryRun: true })
    const rdAC = wordApi.readDoc({ startPara: 2, endPara: 2, force: true })
    const delDryAC = wordApi.deleteParagraphs({ paragraphs: [2], dryRun: true })

    ck('AC1 cleanWordText 剥离 \\u0002 且 delete_paragraphs(dryRun) 仍识别原 Range.Text 脚注锚点并告警',
        !/\u0002/.test(rdAC.paragraphs[0].text || '') &&
        Array.isArray(delDryAC.footnotesAffected) && delDryAC.footnotesAffected[0] === 2 &&
        delDryAC.warnings.some((w) => /脚注/.test(w)),
        JSON.stringify({ text: rdAC.paragraphs[0].text, footnotesAffected: delDryAC.footnotesAffected, warnings: delDryAC.warnings }))

    ck('AC2 参考文献遇表题/表内段截断（punctCheckExcludedReferences=1）；表内空段+表后空段不误报连续空段；revisionsNote 区分 0 条修订',
        audAC.checkedSummary.punctCheckExcludedReferences === 1 &&
        prAC.punctCheckExcludedReferences === 1 &&
        audAC.checkedSummary.proofreadTableParagraphsSkipped === 2 &&
        prAC.tableParagraphsSkipped === 2 &&
        audAC.issues.consecutiveEmptyParagraphs.length === 0 &&
        /当前尚无待处理修订/.test(audAC.revisionsNote || ''),
        JSON.stringify({ cs: audAC.checkedSummary, emp: audAC.issues.consecutiveEmptyParagraphs, revNote: audAC.revisionsNote }))

    ck('AC3 docInfo / audit_doc / manage_doc(stats) / captureDocCheckpoint 四处正文 words 严格一致且不含表内重复字符',
        infoAC.words === audAC.words &&
        audAC.words === statsAC.words &&
        statsAC.words === cpAC.words &&
        infoAC.tableChars === audAC.tableChars &&
        audAC.tableChars === statsAC.tableChars,
        JSON.stringify({ words: [infoAC.words, audAC.words, statsAC.words, cpAC.words], tc: [infoAC.tableChars, audAC.tableChars, statsAC.tableChars] }))

    // AC4: update_fields 新增目录条目时回报 shiftDelta / tocEntriesDelta / shiftWarning；docDelta 含 tableChars；summarizeToolResult 保留 insertedRange / neighbors
    wordApi.trackChanges({ action: 'disable' })
    wordApi.insertToc({ action: 'insert', position: 'start' })
    wordApi.insertHeading({ text: '二、新增章节', level: 1, position: 'end' })
    const updAC = wordApi.updateFields({ skipUndo: true })
    const runnerAC = createWordToolRunner(wordApi)
    const tblWriteRes = await runnerAC.__run('manage_word_table', { action: 'write_cell', tableIndex: 1, row: 1, col: 2, value: '测试写入' })
    const { summarizeToolResult } = await import('../src/core/agent.js')
    const sumIns = summarizeToolResult('insert_heading', {
        paragraphsAdded: 1,
        shiftDelta: 1,
        insertedRange: { startPara: 3, endPara: 3 },
        neighbors: { before: { index: 2 }, after: { index: 4 } },
        headingSkipWarning: '跳级标题警告：H1->H3'
    })
    ck('AC4 update_fields 回报 shiftDelta/tocEntriesDelta；docDelta 含 tableChars；summarizeToolResult 保留 insertedRange/neighbors/告警',
        Number.isFinite(updAC.shiftDelta) &&
        Number.isFinite(updAC.tocEntriesDelta) &&
        typeof tblWriteRes.docDelta.tableChars === 'string' &&
        /insertedRange=P3/.test(sumIns) &&
        /neighbors=\[前:P2\/后:P4\]/.test(sumIns) &&
        /跳级标题警告/.test(sumIns),
        JSON.stringify({ shift: [updAC.shiftDelta, updAC.tocEntriesDelta, updAC.shiftWarning], docDelta: tblWriteRes.docDelta, sumIns }))
}

/* ============================================================================
 * [AD] 第十九波空单元格坐标、脚注锚点追踪与空段拆分回归
 * ============================================================================ */
console.log('\n[AD] 第十九波空单元格坐标、脚注锚点追踪与空段拆分回归')
{
    const mockAD = installMockWordApplication({ force: true })
    const docAD = mockAD.app.ActiveDocument
    for (let i = docAD.Paragraphs.Count; i >= 1; i--) {
        try { docAD.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docAD._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docAD._insertParagraphs([''], { position: 'end', style: '正文', level: 0 })
    docAD._insertParagraphs(['参考文献'], { position: 'end', style: '标题 1', level: 1 })
    docAD._insertParagraphs(['[1] 测试文献\u0002'], { position: 'end', style: '正文', level: 0 })
    docAD._insertParagraphs([''], { position: 'end', style: '正文', level: 0 })
    // 第 5 段标为表内空段（Information(12) === true）
    const p5 = docAD.Paragraphs.Item(5)
    const p5Orig = p5.Range
    Object.defineProperty(p5, 'Range', {
        get: () => new Proxy(p5Orig, {
            get(t, prop) { return prop === 'Information' ? (c) => c === 12 : Reflect.get(t, prop) }
        }),
        configurable: true
    })
    wordApi.insertWordTable({ rows: 2, cols: 2, data: [['A', 'B'], ['C', '']] })
    wordApi.manageNotes({ action: 'add', type: 'footnote', paraIndex: 4, text: '疑似漂移脚注' })

    const audAD = wordApi.auditDoc()
    const tblListAD = wordApi.manageWordTable({ action: 'list' })
    const notesAD = wordApi.manageNotes({ action: 'list', type: 'footnote' })
    const statsAD = wordApi.manageDoc({ action: 'stats' })

    const tblIssueAD = audAD.issues.tableBlankCells[0]
    const tbl2AD = tblListAD.tables.find((t) => t.tableIndex === 2)
    ck('AD1 audit_doc 与 manage_word_table(list) 均返回空单元格精确坐标 blankCellCoords=[[2,2]]',
        tblIssueAD &&
        JSON.stringify(tblIssueAD.blankCellCoords) === '[[2,2]]' &&
        tbl2AD && JSON.stringify(tbl2AD.blankCellCoords) === '[[2,2]]',
        JSON.stringify({ aud: audAD.issues.tableBlankCells, tbl: tblListAD.tables }))

    ck('AD2 manage_notes(list) 与 audit_doc 均定位到脚注锚点 P4 并附 textPreview/possibleOrphanAnchor/null 语义说明',
        notesAD.notes[0] &&
        notesAD.notes[0].anchorParaIndex === 4 &&
        notesAD.notes[0].anchorInReferences === true &&
        notesAD.notes[0].possibleOrphanAnchor === true &&
        /参考文献/.test(notesAD.warning || '') &&
        /不适用/.test(notesAD.note || '') &&
        Array.isArray(audAD.noteAnchors) && audAD.noteAnchors[0].anchorParaIndex === 4 &&
        audAD.noteAnchors[0].possibleOrphanAnchor === true &&
        audAD.noteAnchors[0].textPreview === '疑似漂移脚注' &&
        /参考文献/.test(audAD.noteAnchorWarning || ''),
        JSON.stringify({ note: notesAD.notes[0], warn: notesAD.warning, noteMsg: notesAD.note, audAnchors: audAD.noteAnchors, audWarn: audAD.noteAnchorWarning }))

    ck('AD3 manage_doc(stats) 显式拆分 bodyEmptyParagraphs(1) + tableEmptyParagraphs(1) === emptyParagraphs(2)',
        statsAD.bodyEmptyParagraphs === 1 &&
        statsAD.tableEmptyParagraphs === 1 &&
        statsAD.emptyParagraphs === 2,
        JSON.stringify({ emp: statsAD.emptyParagraphs, body: statsAD.bodyEmptyParagraphs, tbl: statsAD.tableEmptyParagraphs }))
}

/* ============================================================================
 * [AE] 第二十一波 format_thesis 单行摘要/表题与参考文献边界/coverMeta/read_doc inTable/批注锚点漂移/超链接 nested 说明回归
 * ============================================================================ */
console.log('\n[AE] 第二十一波 format_thesis 与批注锚点回归')
{
    const mockAE = installMockWordApplication({ force: true })
    const docAE = mockAE.app.ActiveDocument
    for (let i = docAE.Paragraphs.Count; i >= 1; i--) {
        try { docAE.Paragraphs.Item(i).Delete() } catch { /* ignore */ }
    }
    docAE._insertParagraphs(['计算思维在我所学专业中的一次真实应用'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['——以智慧食堂为例'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['人工智能26-2班 张钦诚'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['摘要：中午下课后食堂排队时间长，本文运用计算思维建模分析。'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['关键词：计算思维；智慧食堂；学生权益'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['Abstract: This paper analyzes smart cafeteria queues.'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['Key words: computational thinking; smart cafeteria'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['一、引言'], { position: 'end', style: '标题 1', level: 1 })
    docAE._insertParagraphs(['如文献[1]所示。'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['参考文献'], { position: 'end', style: '标题 1', level: 1 })
    docAE._insertParagraphs(['[1] 示例文献[J]. 某刊, 2026.'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs(['表 1 写入测试表'], { position: 'end', style: '题注', level: 0 })
    docAE._insertParagraphs(['单元格文本'], { position: 'end', style: '正文', level: 0 })
    docAE._insertParagraphs([''], { position: 'end', style: '正文', level: 0 })
    // 移除默认表格后只留 1 张测试表，并将 P13 标记为 Information(12)===true
    for (let ti = docAE.Tables.Count; ti >= 1; ti--) {
        try { docAE.Tables.Item(ti).Delete() } catch { /* ignore */ }
    }
    const p13 = docAE.Paragraphs.Item(13)
    const p13Orig = p13.Range
    Object.defineProperty(p13, 'Range', {
        get: () => new Proxy(p13Orig, {
            get(t, prop) { return prop === 'Information' ? (c) => c === 12 : Reflect.get(t, prop) }
        }),
        configurable: true
    })
    wordApi.insertWordTable({ rows: 1, cols: 2, data: [['A', 'B']] })
    wordApi.insertToc({ action: 'insert', paraIndex: 7, position: 'after' })
    wordApi.manageComments({ action: 'add', paraIndex: 11 + 2, text: '测试批注锚点' }).catch?.(() => {})
    // 确保批注落在参考文献 [1] 段（动态按文本匹配）
    const refParaIdxAE = wordApi.readDoc({ includeAll: true }).paragraphs.find((p) => /^\[1\]/.test(p.text)).index
    wordApi.manageComments({ action: 'delete_all' })
    wordApi.manageComments({ action: 'add', paraIndex: refParaIdxAE, text: '漂移批注测试' })

    const anaAE = wordApi.formatThesis({ action: 'analyze' })
    const rdAE = wordApi.readDoc({ includeAll: true, force: true })
    const cmListAE = wordApi.manageComments({ action: 'list' })
    const audAE = wordApi.auditDoc()
    wordApi.manageHyperlinks({ action: 'add', bookmark: '_Toc12345', text: '一、引言\t1', paraIndex: 8 })
    const hlListAE = wordApi.manageHyperlinks({ action: 'list', includeInternal: true })

    ck('AE1 format_thesis(analyze) 识别同行中英文摘要/关键词及班级作者行，不误归入 body，并提供 titleParaIndex',
        anaAE.structure.hasAbstractZh === true &&
        anaAE.structure.hasKeywordsZh === true &&
        anaAE.structure.hasAbstractEn === true &&
        anaAE.structure.hasKeywordsEn === true &&
        anaAE.structure.coverMetaCount === 1 &&
        anaAE.structure.titleParaIndex === 1 &&
        anaAE.structure.subtitleParaIndex === 2 &&
        !anaAE.planDetails.body.includes(3) &&
        !anaAE.planDetails.body.includes(4) &&
        !anaAE.planDetails.body.includes(5) &&
        !anaAE.planDetails.body.includes(6) &&
        !anaAE.planDetails.body.includes(7),
        JSON.stringify({ st: anaAE.structure, pd: anaAE.planDetails }))

    ck('AE2 format_thesis(analyze) 将参考文献后的「表 1 写入测试表」判为表题而非第 2 条文献（uncaptionedTables=0）',
        anaAE.structure.referencesCount === 1 &&
        anaAE.structure.tableCaptionsCount === 1 &&
        anaAE.compliance.uncaptionedTables === 0 &&
        anaAE.compliance.referenceIssues.length === 0,
        JSON.stringify({ st: anaAE.structure, comp: anaAE.compliance }))

    const tblParaAE = rdAE.paragraphs.find((p) => p.text === '单元格文本')
    const emptyParaAE = rdAE.paragraphs.find((p) => !p.text.trim())
    ck('AE3 read_doc 暴露 inTable:true，并对空段标记 paraRefAmbiguous:true',
        tblParaAE && tblParaAE.inTable === true &&
        emptyParaAE && emptyParaAE.paraRefAmbiguous === true,
        JSON.stringify({ tblParaAE, emptyParaAE }))

    ck('AE4 manage_comments(list) 与 audit_doc 均检出批注锚点漂移至参考文献区；manage_hyperlinks 说明 nested HYPERLINK/PAGEREF',
        cmListAE.comments[0] &&
        cmListAE.comments[0].anchorParaIndex === refParaIdxAE &&
        cmListAE.comments[0].anchorInReferences === true &&
        cmListAE.comments[0].possibleOrphanAnchor === true &&
        /参考文献/.test(cmListAE.warning || '') &&
        Array.isArray(audAE.commentAnchors) && audAE.commentAnchors[0].anchorParaIndex === refParaIdxAE &&
        audAE.commentAnchors[0].possibleOrphanAnchor === true &&
        /参考文献/.test(audAE.commentAnchorWarning || '') &&
        /HYPERLINK/.test(hlListAE.note || ''),
        JSON.stringify({ cm: cmListAE.comments[0], cmWarn: cmListAE.warning, audCm: audAE.commentAnchors, audWarn: audAE.commentAnchorWarning, hlNote: hlListAE.note }))
}

/* ============================================================================
 * [AF] 模型+Harness 实测与全工具 Fuzz 回归（只读门禁 / 枚举校验 / 书签冲突 / 修订撤销 / 参考文献章节截断）
 * ============================================================================ */
console.log('\n[AF] 模型+Harness 实测与全工具 Fuzz 回归')
{
    // AF1: proofread_doc({ autoFix:true / annotateAsComments:true }) 在 0 问题的 ReadOnly 文档上必须抛 EREADONLY
    const mAF1 = installMockWordApplication({ force: true })
    const docAF1 = mAF1.app.ActiveDocument
    docAF1._restoreParagraphs([{ text: '一段没有错误的正常中文句子。', style: '正文', level: 0 }])
    docAF1.ReadOnly = true
    let af1Auto = '', af1Annot = '', af1DryOk = false
    try { wordApi.proofreadDoc({ autoFix: true }) } catch (e) { af1Auto = e.code || e.message }
    try { wordApi.proofreadDoc({ annotateAsComments: true }) } catch (e) { af1Annot = e.code || e.message }
    try { const dr = wordApi.proofreadDoc({ autoFix: true, dryRun: true }); af1DryOk = dr.issueCount === 0 } catch { af1DryOk = false }
    ck('AF1 proofread_doc 在 0 问题只读文档上拦截 autoFix/annotateAsComments (EREADONLY)，dryRun 放行',
        af1Auto === 'EREADONLY' && af1Annot === 'EREADONLY' && af1DryOk,
        JSON.stringify({ af1Auto, af1Annot, af1DryOk }))

    // AF2: assertKnownWordArgs 统一拦截非法枚举，并保留合法别名
    const mAF2 = installMockWordApplication({ force: true })
    const docAF2 = mAF2.app.ActiveDocument
    docAF2._restoreParagraphs([{ text: '第一段。', style: '正文', level: 0 }])
    const runnerAF2 = createWordToolRunner(wordApi)
    const badEnums = [
        ['manage_lists', { action: 'apply', listType: 'bogus_list', paragraphs: [1] }],
        ['manage_word_table', { action: 'style', tableIndex: 1, stylePreset: 'bogus_preset' }],
        ['manage_header_footer', { action: 'add_page_number', numberStyle: 'bogus_style' }],
        ['undo_doc', { action: 'bogus_action' }]
    ]
    const badResults = []
    for (const [nm, args] of badEnums) {
        try { await runnerAF2.__run(nm, args); badResults.push(`${nm}:PASS`) } catch (e) { badResults.push(`${nm}:${e.code || 'NO_CODE'}`) }
    }
    let aliasOk = true
    try {
        await runnerAF2.__run('manage_lists', { action: 'apply', listType: 'ordered', paragraphs: [1] })
        await runnerAF2.__run('manage_lists', { action: 'remove', paragraphs: [1] })
    } catch { aliasOk = false }
    ck('AF2 Word 工具统一拦截非法枚举值 (EARGS)，且保留 ordered 等合法别名',
        badResults.every((x) => x.endsWith(':EARGS')) && aliasOk,
        JSON.stringify({ badResults, aliasOk }))

    // AF3: manage_bookmarks(add) 拒绝混传 paraIndex/match 与 start/end，并返回 text/paraIndex/paraRef
    const mAF3 = installMockWordApplication({ force: true })
    const docAF3 = mAF3.app.ActiveDocument
    docAF3._restoreParagraphs([
        { text: '合同标题', style: '标题 1', level: 1 },
        { text: '签署处：乙方代表', style: '正文', level: 0 }
    ])
    let af3Mix = '', af3Half = '', af3Rev = ''
    try { wordApi.manageBookmarks({ action: 'add', name: 'b_mix', paraIndex: 2, start: 0, end: 4 }) } catch (e) { af3Mix = e.code || e.message }
    try { wordApi.manageBookmarks({ action: 'add', name: 'b_half', start: 0 }) } catch (e) { af3Half = e.code || e.message }
    try { wordApi.manageBookmarks({ action: 'add', name: 'b_rev', start: 4, end: 2 }) } catch (e) { af3Rev = e.code || e.message }
    const bmAF3 = wordApi.manageBookmarks({ action: 'add', name: 'sign_here', match: '签署处：乙方代表' })
    ck('AF3 manage_bookmarks(add) 拦截混传锚点/半对偏移/倒序区间 (EARGS) 并回传 text/paraIndex/paraRef',
        af3Mix === 'EARGS' && af3Half === 'EARGS' && af3Rev === 'EARGS' &&
        bmAF3.added === true && bmAF3.text === '签署处：乙方代表' && bmAF3.paraIndex === 2 && /^p_/.test(bmAF3.paraRef || ''),
        JSON.stringify({ af3Mix, af3Half, af3Rev, bmAF3 }))

    // AF4: 修订模式下 delete_paragraphs 后 undo_doc 清理过期删除修订，保留 TrackRevisions=true
    const mAF4 = installMockWordApplication({ force: true })
    const docAF4 = mAF4.app.ActiveDocument
    docAF4._restoreParagraphs([
        { text: '一、概述', style: '标题 1', level: 1 },
        { text: '保留正文。', style: '正文', level: 0 },
        { text: '临时测试段：即将删除并撤销。', style: '正文', level: 0 }
    ])
    wordApi.trackChanges({ action: 'enable' })
    wordApi.deleteParagraphs({ match: '临时测试段', count: 1, confirmDelete: true })
    const revAfterDel = docAF4.Revisions.Count
    const undoAF4 = wordApi.undoDoc({ steps: 1 })
    const parasAF4 = wordApi.readDoc({ includeAll: true }).paragraphs.map((p) => p.text)
    ck('AF4 undo_doc 撤销修订模式下的删段时自动清理过期删除修订 (actualRevisionsCount=0) 并保留 TrackRevisions=true',
        revAfterDel === 1 && undoAF4.actualRevisionsCount === 0 && undoAF4.clearedStaleRevisions === 1 &&
        undoAF4.actualTrackRevisions === true && parasAF4.some((t) => t.includes('临时测试段')),
        JSON.stringify({ revAfterDel, undoAF4, parasAF4 }))

    // AF5: buildSections 截断参考文献章节于表题/表格之前，且 insert_toc(insert) 提示已自动 Update()
    const mAF5 = installMockWordApplication({ force: true })
    const docAF5 = mAF5.app.ActiveDocument
    docAF5._restoreParagraphs([
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文。', style: '正文', level: 0 },
        { text: '参考文献', style: '标题 1', level: 1 },
        { text: '[1] 张三. 示例[J]. 杂志, 2026.', style: '正文', level: 0 }
    ])
    wordApi.insertWordTable({ headers: ['项目', '值'], data: [['A', '1']], caption: '表 1 附录表', position: 'end' })
    const infoAF5 = wordApi.docInfo()
    const refSecAF5 = (infoAF5.sections || []).find((s) => /参考文献/.test(s.headingText || ''))
    const tocAF5 = wordApi.insertToc({ action: 'insert', position: 'start' })
    ck('AF5 buildSections 在表题/表格前截断参考文献章节 (bodyCount=1)，且 insert_toc(insert) 附自动 Update 说明',
        refSecAF5 && refSecAF5.bodyCount === 1 && /Update\(\)/.test(tocAF5.note || ''),
        JSON.stringify({ refSecAF5, tocNote: tocAF5.note }))
}

/* ============================================================================
 * [AG] 第二十三波真机可用性加固（表题链式锚定 / 合并格禁排 / 增行列防覆写 / PDF 路径护栏 / 列表刷新提示）
 * ============================================================================ */
console.log('\n[AG] 第二十三波可用性加固回归')
{
    // AG1: 文段中间 insert_word_table + caption 必须把表题和表都插在原后续段落之前
    const mAG1 = installMockWordApplication({ force: true })
    const docAG1 = mAG1.app.ActiveDocument
    docAG1._restoreParagraphs([
        { text: '一、说明', style: '标题 1', level: 1 },
        { text: '下方是对比表：', style: '正文', level: 0 },
        { text: '这是必须留在表格之后的总结段。', style: '正文', level: 0 }
    ])
    const tAG1 = wordApi.insertWordTable({
        headers: ['方案', '得分'],
        data: [['甲', '80'], ['乙', '92']],
        caption: '表 1 对比结果',
        paraIndex: 2,
        position: 'after'
    })
    const textsAG1 = wordApi.readDoc({ includeAll: true }).paragraphs.map((p) => p.text)
    const capPosAG1 = textsAG1.findIndex((t) => /表 1 对比结果/.test(t))
    const tailPosAG1 = textsAG1.findIndex((t) => /总结段/.test(t))
    ck('AG1 insertWordTable 带 caption + paraIndex 保持表题位于目标段后且在后续正文之前，并回传 captionInserted',
        capPosAG1 === 2 && tailPosAG1 > capPosAG1 && tAG1.captionInserted === '表 1 对比结果' && tAG1.captionParaIndex === 3,
        JSON.stringify({ capPosAG1, tailPosAG1, tAG1, textsAG1 }))

    // AG2: 含合并单元格表格禁止 sort（EARGS）
    const mAG2 = installMockWordApplication({ force: true })
    const docAG2 = mAG2.app.ActiveDocument
    docAG2._restoreParagraphs([{ text: '表格：', style: '正文', level: 0 }])
    wordApi.insertWordTable({ headers: ['部门', '金额'], data: [['A', '100'], ['A', '300'], ['B', '200']], position: 'end' })
    docAG2.Tables.Item(1).Cell(2, 1).Merge(docAG2.Tables.Item(1).Cell(3, 1))
    let ag2Code = ''
    try { wordApi.manageWordTable({ action: 'sort', tableIndex: 1, column: '金额', order: 'desc' }) } catch (e) { ag2Code = e.code || e.message }
    ck('AG2 manageWordTable(sort) 拒绝排序含合并单元格的表格 (EARGS)', ag2Code === 'EARGS', String(ag2Code))

    // AG3: export_pdf 未保存文档无路径报 EARGS；已保存文档按同目录推导
    const mAG3 = installMockWordApplication({ force: true })
    const docAG3 = mAG3.app.ActiveDocument
    docAG3.Name = '文字文稿9'
    docAG3.FullName = '文字文稿9'
    let ag3Unsaved = ''
    try { wordApi.manageDoc({ action: 'export_pdf' }) } catch (e) { ag3Unsaved = e.code || e.message }
    docAG3.Name = '报告.docx'
    docAG3.FullName = 'D:\\docs\\报告.docx'
    const ag3Saved = wordApi.manageDoc({ action: 'export_pdf' })
    ck('AG3 export_pdf 未落盘无路径拦截 (EARGS)，已落盘文档按同目录导出 PDF',
        ag3Unsaved === 'EARGS' && ag3Saved.exported === true && ag3Saved.filePath === 'D:\\docs\\报告.pdf',
        JSON.stringify({ ag3Unsaved, ag3Saved }))

    // AG4: manage_lists(remove) 在存在目录域时返回 remaining/autoNumberedRemaining 与 update_fields hint
    const mAG4 = installMockWordApplication({ force: true })
    const docAG4 = mAG4.app.ActiveDocument
    docAG4._restoreParagraphs([
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文。', style: '正文', level: 0 }
    ])
    docAG4.Paragraphs.Item(1).Range.ListFormat.ApplyNumberDefault()
    wordApi.insertToc({ action: 'insert', position: 'start' })
    const rmAG4 = wordApi.manageLists({ action: 'remove', paragraphs: [1] })
    ck('AG4 manageLists(remove) 返回自动编号剩余数与仅调一次 update_fields 的 hint',
        rmAG4.remainingListParagraphs === 0 &&
        Array.isArray(rmAG4.autoNumberedHeadingsRemaining) &&
        rmAG4.autoNumberedHeadingsRemaining.length === 0 &&
        /update_fields/.test(rmAG4.hint || ''),
        JSON.stringify(rmAG4))

    // AG5: add_row / add_col 在 COM 回退为末尾追加时写入新行/新列而非覆写第 1 行/列
    const mAG5 = installMockWordApplication({ force: true })
    const docAG5 = mAG5.app.ActiveDocument
    docAG5._restoreParagraphs([{ text: '表格：', style: '正文', level: 0 }])
    const tAG5 = wordApi.insertWordTable({ headers: ['H1', 'H2'], data: [['A1', 'A2']], position: 'end' })
    const tblAG5 = docAG5.Tables.Item(tAG5.tableIndex)
    tblAG5._insertRowAt = undefined
    const origRowsAG5 = tblAG5.Rows
    Object.defineProperty(tblAG5, 'Rows', {
        configurable: true,
        get: () => ({
            get Count() { return origRowsAG5.Count },
            Item: (i) => origRowsAG5.Item(i),
            Add: (before) => { if (before !== undefined) throw new Error('unsupported before'); return origRowsAG5.Add() }
        })
    })
    const addRowRes = wordApi.manageWordTable({ action: 'add_row', tableIndex: tAG5.tableIndex, rowIndex: 1, values: ['NEW1', 'NEW2'] })
    const rdAG5 = wordApi.readWordTable({ tableIndex: tAG5.tableIndex })
    ck('AG5 add_row COM 回退追加时写入新末尾行而非覆写既有行 1',
        addRowRes.rowIndex === 3 && rdAG5.data[0][0] === 'H1' && rdAG5.data[2][0] === 'NEW1',
        JSON.stringify({ addRowRes, data: rdAG5.data }))
}

/* ============================================================================
 * [AH] 第二十四波真机两轮反馈全量回归（A–H 架构对齐 + 1–9 目录污染/插段偏移/样式读回/分页符剥离/修订明细）
 * ============================================================================ */
console.log('\n[AH] 第二十四波真机两轮反馈全量回归')
{
    // AH1: update_fields / readTocAndFieldDetails 跳过被 toc.Range.End 越界囊括的正文副标题段（无目录样式/无页码导引符）
    const mAH1 = installMockWordApplication({ force: true })
    const docAH1 = mAH1.app.ActiveDocument
    docAH1._restoreParagraphs([
        { text: '一、引言\t1', style: '目录 1', level: 0 },
        { text: '——副标题正文（不应被当作目录条目）', style: '正文', level: 0 },
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文内容。', style: '正文', level: 0 }
    ])
    const p1AH1 = docAH1.Paragraphs.Item(1).Range
    const p2AH1 = docAH1.Paragraphs.Item(2).Range
    // 模拟真机 WPS toc.Range.End 越界覆盖到 P2 正文副标题
    const tocAH1 = docAH1.TablesOfContents.Add(docAH1.Range(p1AH1.Start, p2AH1.End), true, 1, 3, true)
    tocAH1.Range = { Start: p1AH1.Start, End: p2AH1.End }
    const inspAH1 = wordApi.insertToc({ action: 'inspect' })
    ck('AH1 readTocAndFieldDetails 排除越界囊括的正文副标题（不误报 heading_not_found）',
        inspAH1.fieldsStatus.tocs[0].entryCount === 1 &&
        inspAH1.fieldsStatus.staleEntries.length === 0,
        JSON.stringify({ toc0: inspAH1.fieldsStatus.tocs[0], stale: inspAH1.fieldsStatus.staleEntries }))

    // AH2: 真实 COM 路径 insertText / insertHeading 在末段为空时直接写入该段，不生成多余空段、偏移准确、headings 立即 +1
    const mAH2 = installMockWordApplication({ force: true })
    const docAH2 = mAH2.app.ActiveDocument
    docAH2._restoreParagraphs([
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '', style: '正文', level: 0 }
    ])
    // 禁用 mock 的 _insertParagraphs 快捷钩子以验证真实 COM Range 路径
    docAH2._insertParagraphs = undefined
    const ihAH2 = wordApi.insertHeading({ text: '二、实验', level: 2, position: 'end' })
    const rdAH2 = wordApi.readDoc({ includeAll: true })
    ck('AH2 insertHeading 真实 COM 路径在末段为空时不生多余空段且 insertedRange/preview/headingsCount 准确',
        ihAH2.insertedRange.startPara === 2 &&
        ihAH2.insertedPreview[0] && ihAH2.insertedPreview[0].text === '二、实验' &&
        rdAH2.totalParagraphs === 2 &&
        rdAH2.paragraphs[1].level === 2 &&
        wordApi.docInfo().headings.length === 2,
        JSON.stringify({ ihAH2, paras: rdAH2.paragraphs }))

    // AH3: insert_toc(insert) 在非修订模式下自动清理目录域内残留纯空段
    const mAH3 = installMockWordApplication({ force: true })
    const docAH3 = mAH3.app.ActiveDocument
    docAH3._restoreParagraphs([
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文内容。', style: '正文', level: 0 }
    ])
    const origAddToc = docAH3.TablesOfContents.Add
    docAH3.TablesOfContents.Add = (rng, ...rest) => {
        const tc = origAddToc(rng, ...rest)
        docAH3._insertParagraphs(['一、引言\t1', ''], { position: 'start', style: '目录 1', level: 0 })
        const r1 = docAH3.Paragraphs.Item(1).Range
        const r2 = docAH3.Paragraphs.Item(2).Range
        tc.Range = { Start: r1.Start, End: r2.End }
        return tc
    }
    const insAH3 = wordApi.insertToc({ action: 'insert', position: 'start' })
    ck('AH3 insert_toc(insert) 自动清理目录域末尾残留空段（cleanedResidualEmpty=1, emptyLinesCount=0）',
        insAH3.cleanedResidualEmpty === 1 && insAH3.fieldsStatus.residualEmptyParagraphs.length === 0,
        JSON.stringify({ cleaned: insAH3.cleanedResidualEmpty, res: insAH3.fieldsStatus.residualEmptyParagraphs }))

    // AH4: cleanWordText 剥离 \f 且 read_doc 标 hasPageBreak:true、inTable:false/true、空段带 anchorHint；delete_paragraphs 仍检出 pageBreaksAffected
    const mAH4 = installMockWordApplication({ force: true })
    const docAH4 = mAH4.app.ActiveDocument
    docAH4._restoreParagraphs([
        { text: '首段正文。', style: '正文', level: 0 },
        { text: '\f', style: '正文', level: 0 },
        { text: '', style: '正文', level: 0 }
    ])
    const rdAH4 = wordApi.readDoc({ includeAll: true })
    const audAH4 = wordApi.auditDoc()
    const delPreviewAH4 = wordApi.deleteParagraphs({ paragraphs: [2], dryRun: true })
    ck('AH4 read_doc 剥离 \\f 并标 hasPageBreak/inTable:false/anchorHint；audit 与 delete dryRun 仍识别分页符',
        rdAH4.paragraphs[0].inTable === false &&
        rdAH4.paragraphs[1].text === '' && rdAH4.paragraphs[1].hasPageBreak === true &&
        rdAH4.paragraphs[2].paraRefAmbiguous === true &&
        rdAH4.paragraphs[2].anchorHint && rdAH4.paragraphs[2].anchorHint.prevNonEmptyRef === rdAH4.paragraphs[0].paraRef &&
        audAH4.manualPageBreaksCount === 1 &&
        delPreviewAH4.pageBreaksAffected && delPreviewAH4.pageBreaksAffected.includes(2),
        JSON.stringify({ paras: rdAH4.paragraphs, pb: audAH4.manualPageBreaksCount, del: delPreviewAH4.pageBreaksAffected }))

    // AH5: 表格边框样式可读回（three_line -> styleSummary.inferredPreset）+ 列表族补齐 manage_comments(list) + stats 统一 *Count + accept_all 报明细
    const mAH5 = installMockWordApplication({ force: true })
    const docAH5 = mAH5.app.ActiveDocument
    docAH5._restoreParagraphs([
        { text: '第一段正文。', style: '正文', level: 0 },
        { text: '第二段待删。', style: '正文', level: 0 }
    ])
    const tAH5 = wordApi.insertWordTable({ headers: ['A', 'B'], data: [['1', '2']], stylePreset: 'three_line', position: 'end' })
    const stAH5 = wordApi.manageWordTable({ action: 'style', tableIndex: tAH5.tableIndex, stylePreset: 'three_line' })
    const lstAH5 = wordApi.manageWordTable({ action: 'list' })
    const cmAH5 = wordApi.manageComments({ action: 'list' })
    const statAH5 = wordApi.manageDoc({ action: 'stats' })
    wordApi.trackChanges({ action: 'enable' })
    const delTrAH5 = wordApi.deleteParagraphs({ paragraphs: [2], confirmDelete: true })
    const accAH5 = wordApi.trackChanges({ action: 'accept_all' })
    ck('AH5 表格回读 styleSummary、manage_comments 补覆盖字段、stats 补齐 *Count、accept_all 报类型与段数变化',
        stAH5.styleSummary && stAH5.styleSummary.inferredPreset === 'three_line' &&
        lstAH5.totalTablesCount === lstAH5.count &&
        cmAH5.paragraphsScanned === 2 && cmAH5.scannedSource === 'doc.Comments' && cmAH5.totalCommentsCount === 0 &&
        statAH5.tablesCount === statAH5.tables && statAH5.commentsCount === statAH5.comments &&
        statAH5.headingsCount === statAH5.headings && statAH5.footnotesCount === statAH5.footnotes &&
        delTrAH5.markedForDeletion === 1 &&
        accAH5.revisionsByType && Number.isFinite(accAH5.paragraphsDelta),
        JSON.stringify({ st: stAH5.styleSummary, cm: cmAH5, del: delTrAH5.markedForDeletion, acc: accAH5 }))

    // AH6: format_thesis analyze / dryRun 统一 planDetails.coverMeta & titleParaIndex，dryRun 输出 postFormatRisks；previewNote 明确不同工具缓存差异
    const mAH6 = installMockWordApplication({ force: true })
    const docAH6 = mAH6.app.ActiveDocument
    docAH6._restoreParagraphs([
        { text: '论文标题示例', style: '正文', level: 0 },
        { text: '人工智能26-2班 张三', style: '正文', level: 0 },
        { text: '摘要：研究计算思维。', style: '正文', level: 0 },
        { text: '关键词：计算思维；教学', style: '正文', level: 0 },
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文。', style: '正文', level: 0 },
        { text: '参考文献', style: '标题 1', level: 1 },
        { text: '[1] 李四. 题名[J]. 期刊, 2026.', style: '正文', level: 0 }
    ])
    wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', pageNumberFormat: 'page' })
    const anaAH6 = wordApi.formatThesis({ action: 'analyze', profile: 'undergrad' })
    const drAH6 = wordApi.formatThesis({ action: 'format', profile: 'undergrad', dryRun: true })
    const outlineAH6 = wordApi.getSectionOutline()
    ck('AH6 format_thesis analyze/dryRun 均含 planDetails.coverMeta/titleParaIndex，dryRun 含 postFormatRisks；previewNote 说明跨工具缓存差异',
        Array.isArray(anaAH6.planDetails.coverMeta) && anaAH6.planDetails.coverMeta.length === 1 &&
        Array.isArray(drAH6.planDetails.coverMeta) && drAH6.planDetails.coverMeta.length === 1 &&
        drAH6.planDetails.titleParaIndex === 1 &&
        drAH6.affectedCounts.titleParagraphs === 1 &&
        Array.isArray(drAH6.postFormatRisks) && drAH6.postFormatRisks.length >= 1 &&
        /不同 COM 路径\/工具读取的缓存快照/.test(outlineAH6.sections[0].footers.primary.previewNote || ''),
        JSON.stringify({ anaPd: anaAH6.planDetails.coverMeta, drPd: drAH6.planDetails.coverMeta, risks: drAH6.postFormatRisks, pn: outlineAH6.sections[0].footers.primary.previewNote }))
}

/* ============================================================================
 * [AI] 第二十五波真机反馈回归（跨文档撤销隔离 / TOC 后副标题+作者行识别 / 无硬编码 note / 表行末角色 / 空标题样式与孤儿锚点入主计数）
 * ============================================================================ */
console.log('\n[AI] 第二十五波真机反馈回归')
{
    // AI1: 跨文档撤销栈严格隔离，绝不允许拿文档 A 的快照还原文档 B；close 自动清理
    const { _wordUndoStack: undoAI, _wordUndoMeta: metaAI } = await import('../src/core/word/base.js')
    undoAI.length = 0
    metaAI.dropped = 0
    if (metaAI.byDoc) metaAI.byDoc = {}
    const mAI = installMockWordApplication({ force: true })
    const docA = mAI.app.ActiveDocument
    docA.Name = '文档A.docx'
    docA.FullName = 'C:\\test\\文档A.docx'
    docA._restoreParagraphs([{ text: '文档A原文', style: '正文', level: 0 }])
    wordApi.insertText({ text: '文档A新增段', position: 'end' })
    const listA = wordApi.undoDoc({ action: 'list' })

    const docB = mAI.app.Documents.Add()
    docB.Name = '文档B.docx'
    docB.FullName = 'C:\\test\\文档B.docx'
    docB._restoreParagraphs([{ text: '文档B保护原文', style: '正文', level: 0 }])
    const listB = wordApi.undoDoc({ action: 'list' })
    let undoBErr = ''
    try { wordApi.undoDoc({ steps: 1 }) } catch (e) { undoBErr = e.code || e.message }
    // 在 B 上写一段再 close，确认 A 的栈不受影响且 B 的栈被清空
    wordApi.insertText({ text: '文档B临时段', position: 'end' })
    wordApi.manageDoc({ action: 'close', discardChanges: true })
    docA.Activate()
    const listAAfter = wordApi.undoDoc({ action: 'list' })
    ck('AI1 undo_doc 按文档严格隔离（文档 B 看不到且不能撤销文档 A 快照，关闭 B 自动清理 B 栈）',
        listA.count === 1 && listB.count === 0 && listB.otherDocsUndoCount === 1 &&
        undoBErr === 'ENOENT' && listAAfter.count === 1 && !listAAfter.otherDocsUndoCount,
        JSON.stringify({ listA: listA.count, listB, undoBErr, listAAfter: listAAfter.count, otherAfter: listAAfter.otherDocsUndoCount }))

    // AI2: TOC 紧贴题名之后时仍正确识别副标题与班级作者行，不误归入 body
    const mAI2 = installMockWordApplication({ force: true })
    const docAI2 = mAI2.app.ActiveDocument
    docAI2._restoreParagraphs([
        { text: '主标题示例', style: '正文', level: 0 },
        { text: '一、引言\t1', style: '目录 1', level: 0 },
        { text: '——副标题紧跟目录之后', style: '正文', level: 0 },
        { text: '人工智能26-2班 张钦诚', style: '正文', level: 0 },
        { text: '摘要：研究内容。', style: '正文', level: 0 },
        { text: '关键词：测试；排版', style: '正文', level: 0 },
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文段。', style: '正文', level: 0 }
    ])
    const anaAI2 = wordApi.formatThesis({ action: 'analyze', profile: 'undergrad' })
    ck('AI2 format_thesis 在目录紧随题名后仍识别副标题与作者行，不掉入 body',
        anaAI2.structure.titleParaIndex === 1 &&
        anaAI2.structure.subtitleParaIndex === 3 &&
        anaAI2.structure.coverMetaCount === 1 &&
        !anaAI2.planDetails.body.includes(3) &&
        !anaAI2.planDetails.body.includes(4),
        JSON.stringify({ st: anaAI2.structure, pd: anaAI2.planDetails }))

    // AI3: fieldsBreakdownNote 不再含硬编码 "1+8+8=17"；read_doc 显式输出 tableRole/hasPageBreak/pageBreakCount；stats 补齐 captions/sectionsCount/listParagraphs
    const mAI3 = installMockWordApplication({ force: true })
    const docAI3 = mAI3.app.ActiveDocument
    docAI3._restoreParagraphs([{ text: '首段。', style: '正文', level: 0 }])
    const rdAI3 = wordApi.readDoc({ includeAll: true })
    const stAI3 = wordApi.manageDoc({ action: 'stats' })
    const audAI3 = wordApi.auditDoc()
    ck('AI3 fieldsBreakdownNote 移除硬编码数字；read_doc 显式返回 tableRole/hasPageBreak/pageBreakCount；stats 补齐遗漏键',
        !/1\+8\+8/.test(audAI3.fieldsStatus.fieldsBreakdownNote || '') &&
        rdAI3.paragraphs[0].tableRole === null &&
        rdAI3.paragraphs[0].hasPageBreak === false &&
        rdAI3.paragraphs[0].pageBreakCount === 0 &&
        stAI3.sectionsCount === stAI3.sections &&
        stAI3.captionsCount === stAI3.totalCaptionsCount &&
        stAI3.captions === stAI3.totalCaptionsCount &&
        stAI3.listParagraphs === stAI3.listParagraphsCount,
        JSON.stringify({ note: audAI3.fieldsStatus.fieldsBreakdownNote, p0: rdAI3.paragraphs[0], st: stAI3 }))

    // AI4: audit_doc 将空文本标题样式段与孤儿批注/脚注锚点纳入 issues/issuesSummary/issueCount
    const mAI4 = installMockWordApplication({ force: true })
    const docAI4 = mAI4.app.ActiveDocument
    docAI4._restoreParagraphs([
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文。', style: '正文', level: 0 },
        { text: '参考文献', style: '标题 1', level: 1 },
        { text: '[1] 张三. 测试[J]. 杂志, 2026.', style: '正文', level: 0 },
        { text: '', style: '标题 2', level: 2 }
    ])
    wordApi.manageComments({ action: 'add', paraIndex: 4, text: '孤儿批注测试' })
    const audAI4 = wordApi.auditDoc()
    ck('AI4 audit_doc 将空文本标题样式段与孤儿批注锚点计入 issues/issuesSummary/issueCount',
        audAI4.issues.emptyHeadingStyleParagraphs.length === 1 &&
        audAI4.issues.emptyHeadingStyleParagraphs[0].index === 5 &&
        audAI4.issues.orphanCommentAnchors.length === 1 &&
        audAI4.issueCount >= 2 &&
        audAI4.issuesSummary.some((s) => /空文本标题样式段/.test(s)) &&
        audAI4.issuesSummary.some((s) => /批注锚点漂移/.test(s)),
        JSON.stringify({ issueCount: audAI4.issueCount, summary: audAI4.issuesSummary, emptyH: audAI4.issues.emptyHeadingStyleParagraphs, orphanC: audAI4.issues.orphanCommentAnchors }))
}

/* ============================================================================
 * [AJ] 第二十六波真机两轮反馈回归（otherDocsUndoCount 恒定输出 / 未分类段与 nonFormatIssues / >60 字长标题目录不误报 / 空标题末段插正文复位）
 * ============================================================================ */
console.log('\n[AJ] 第二十六波真机两轮反馈回归')
{
    // AJ1: undo_doc(list) 恒定输出 otherDocsUndoCount（含 0）；historyClearedReason 不再说切换文档清栈
    const { _wordUndoStack: uAJ, _wordUndoMeta: mAJ } = await import('../src/core/word/base.js')
    uAJ.length = 0
    mAJ.dropped = 0
    if (mAJ.byDoc) mAJ.byDoc = {}
    const mkAJ1 = installMockWordApplication({ force: true })
    mkAJ1.app.ActiveDocument._restoreParagraphs([{ text: '原文', style: '正文', level: 0 }])
    const ulAJ1 = wordApi.undoDoc({ action: 'list' })
    ck('AJ1 undo_doc(list) 恒定输出 otherDocsUndoCount:0，且说明切换文档不清空各自撤销栈',
        ulAJ1.otherDocsUndoCount === 0 &&
        /切换文档不会清空各自撤销栈/.test(ulAJ1.historyClearedReason || ''),
        JSON.stringify(ulAJ1))

    // AJ2: insert_text 在末段为空「标题 2」段且未传 style/level 时复位为正文，paragraphsAdded=0 与 docDelta 一致，preview 带 truncated
    const mkAJ2 = installMockWordApplication({ force: true })
    const docAJ2 = mkAJ2.app.ActiveDocument
    docAJ2._restoreParagraphs([
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '', style: '标题 2', level: 2 }
    ])
    docAJ2._insertParagraphs = undefined
    const longTxt = '这是一段超过八十个字符的正文验证文本，用来确认未传 style 时不会继承末尾残留的空二级标题样式，同时验证 preview 截断标记 truncated 是否如实输出，确保行为透明可核验。'
    const insAJ2 = wordApi.insertText({ text: longTxt, position: 'end' })
    const rdAJ2 = wordApi.readDoc({ includeAll: true })
    ck('AJ2 insert_text 复用末尾空标题段时复位为正文（level=0）、paragraphsAdded=0、预览带 truncated',
        insAJ2.paragraphsAdded === 0 &&
        insAJ2.filledExistingEmptyLast === true &&
        insAJ2.resetStrayHeadingStyle === true &&
        insAJ2.insertedPreview[0].level === 0 &&
        insAJ2.insertedPreview[0].truncated === true &&
        rdAJ2.paragraphs[0].level === 1 &&
        rdAJ2.paragraphs[1].level === 0,
        JSON.stringify({ insAJ2, p1: rdAJ2.paragraphs[1] }))

    // AJ3: >60 字长标题在目录中不因展示截断(60字)被误报 heading_missing_from_toc；update_fields 同样自动清理残留空段
    const mkAJ3 = installMockWordApplication({ force: true })
    const docAJ3 = mkAJ3.app.ActiveDocument
    const longHeading = '（二）这是一条刻意超过六十个字符的二级标题示例文本，专门用来验证目录条目在六十字符处截断展示时，过期检测不会拿截断文本误比完整标题并误报过期'
    docAJ3._restoreParagraphs([
        { text: `${longHeading}\t1`, style: '目录 2', level: 0 },
        { text: '', style: '正文', level: 0 },
        { text: longHeading, style: '标题 2', level: 2 },
        { text: '正文说明。', style: '正文', level: 0 }
    ])
    const r1AJ3 = docAJ3.Paragraphs.Item(1).Range
    const r2AJ3 = docAJ3.Paragraphs.Item(2).Range
    const tcAJ3 = docAJ3.TablesOfContents.Add(docAJ3.Range(r1AJ3.Start, r2AJ3.End), true, 1, 3, true)
    tcAJ3.Range = { Start: r1AJ3.Start, End: r2AJ3.End }
    const updAJ3 = wordApi.updateFields()
    ck('AJ3 >60 字长标题在目录中不误报 stale，且 update_fields 自动清理目录域残留空段',
        updAJ3.cleanedResidualEmpty === 1 &&
        updAJ3.fieldsStatus.tocs[0].entries[0].truncated === true &&
        updAJ3.fieldsStatus.staleEntries.length === 0 &&
        updAJ3.fieldsStatus.residualEmptyParagraphs.length === 0,
        JSON.stringify({ cleaned: updAJ3.cleanedResidualEmpty, entry: updAJ3.fieldsStatus.tocs[0].entries[0], stale: updAJ3.fieldsStatus.staleEntries }))

    // AJ4: format_thesis 输出 unclassifiedParagraphs + nonFormatIssues + planDetails.titleFieldNote；audit_doc 补 fieldsCheckedNote 与 issuesSummaryNote 且 summary 不混动作提示
    const mkAJ4 = installMockWordApplication({ force: true })
    const docAJ4 = mkAJ4.app.ActiveDocument
    docAJ4._restoreParagraphs([
        { text: '论文主标题', style: '正文', level: 0 },
        { text: '', style: '正文', level: 0 },
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文。', style: '正文', level: 0 },
        { text: '', style: '标题 2', level: 2 }
    ])
    const anaAJ4 = wordApi.formatThesis({ action: 'analyze', profile: 'undergrad' })
    const drAJ4 = wordApi.formatThesis({ action: 'format', profile: 'undergrad', dryRun: true })
    const audAJ4 = wordApi.auditDoc()
    ck('AJ4 format_thesis 含 unclassifiedParagraphs/nonFormatIssues/planDetails.titleFieldNote；audit_doc 含 fieldsCheckedNote/issuesSummaryNote',
        anaAJ4.planDetails.unclassifiedParagraphs.length === 2 &&
        anaAJ4.structure.unclassifiedCount === 2 &&
        anaAJ4.nonFormatIssues.some((x) => x.type === 'empty_heading_style' && x.index === 5) &&
        drAJ4.postFormatRisks.some((s) => /不会随排版自动消失/.test(s)) &&
        !!anaAJ4.planDetails.titleFieldNote &&
        !!audAJ4.checkedSummary.fieldsCheckedNote &&
        !!audAJ4.issuesSummaryNote,
        JSON.stringify({ unc: anaAJ4.planDetails.unclassifiedParagraphs, nfi: anaAJ4.nonFormatIssues, risks: drAJ4.postFormatRisks, fcn: audAJ4.checkedSummary.fieldsCheckedNote }))
}

/* ============================================================================
 * [AK] 第二十七波真机反馈回归（截断语义与宽度对齐 / 幂等与 docChanged / format_paragraphs 计数清晰 / tocChars / 清理索引 / tocLevel）
 * ============================================================================ */
console.log('\n[AK] 第二十七波真机反馈回归')
{
    const mkAK = installMockWordApplication({ force: true })
    const docAK = mkAK.app.ActiveDocument
    const longStale = '（三）这是一条不存在于正文且刻意超过六十个字符的过期目录条目示例，用来验证 entries 与 staleEntries 截断宽度和标记对齐'
    docAK._restoreParagraphs([
        { text: '一、引言\t1', style: '目录 1', level: 0 },
        { text: `${longStale}\t2`, style: '目录 2', level: 0 },
        { text: '', style: '正文', level: 0 },
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文内容。', style: '正文', level: 0 }
    ])
    const r1AK = docAK.Paragraphs.Item(1).Range
    const r3AK = docAK.Paragraphs.Item(3).Range
    const tcAK = docAK.TablesOfContents.Add(docAK.Range(r1AK.Start, r3AK.End), true, 1, 3, true)
    tcAK.Range = { Start: r1AK.Start, End: r3AK.End }

    const rdAK = wordApi.readDoc({ includeAll: true })
    const stAK = wordApi.manageDoc({ action: 'stats' })
    const audAK = wordApi.auditDoc()
    const inspAK = wordApi.insertToc({ action: 'inspect' })
    const updAK = wordApi.updateFields()
    const fmtAK = wordApi.formatParagraphs({ match: '正文内容。', bold: true })
    const { summarizeToolResult } = await import('../src/core/agent.js')
    const sumFmt = summarizeToolResult('format_paragraphs', fmtAK)

    ck('AK1 truncatedEntries/hasTruncatedEntryText 区分清楚，且 entries 与 staleEntries 均为 60 字并附 truncated/fullLength',
        inspAK.fieldsStatus.tocs[0].truncatedEntries === false &&
        inspAK.fieldsStatus.tocs[0].hasTruncatedEntryText === true &&
        !!inspAK.fieldsStatus.tocs[0].truncationNote &&
        inspAK.fieldsStatus.tocs[0].entries[1].text.length === 60 &&
        inspAK.fieldsStatus.staleEntries[0].text.length === 60 &&
        inspAK.fieldsStatus.staleEntries[0].truncated === true &&
        inspAK.fieldsStatus.staleEntries[0].fullLength === longStale.length,
        JSON.stringify({ toc0: inspAK.fieldsStatus.tocs[0], stale0: inspAK.fieldsStatus.staleEntries[0] }))

    ck('AK2 update_fields 清理空段返回 cleanedResidualIndices/cleanedNeighbors；read_doc 目录段带 tocLevel 且保持 level=0',
        updAK.cleanedResidualEmpty === 1 &&
        Array.isArray(updAK.cleanedResidualIndices) && updAK.cleanedResidualIndices[0] === 3 &&
        Array.isArray(updAK.cleanedNeighbors) && updAK.cleanedNeighbors.length === 1 &&
        rdAK.paragraphs[0].level === 0 && rdAK.paragraphs[0].tocLevel === 1 &&
        rdAK.paragraphs[1].level === 0 && rdAK.paragraphs[1].tocLevel === 2,
        JSON.stringify({ updAK: { c: updAK.cleanedResidualEmpty, idx: updAK.cleanedResidualIndices, nb: updAK.cleanedNeighbors }, p0: rdAK.paragraphs[0], p1: rdAK.paragraphs[1] }))

    const fmtChanged = 'changedCount' in fmtAK ? fmtAK.changedCount : 0
    ck('AK3 stats/audit 对账含 tocChars/bodyOnlyWords/emptyParagraphs；format_paragraphs 区分 scanned/matched/changed 且 summary 括号化数组；note 无硬编码 1~2 页',
        stAK.tocChars > 0 && stAK.bodyOnlyWords + stAK.tocChars === stAK.nonSpaceChars &&
        audAK.tocChars === stAK.tocChars &&
        audAK.emptyParagraphs === audAK.bodyEmptyParagraphs + audAK.tableEmptyParagraphs &&
        /含目录条目行/.test(audAK.wordCountNote || '') &&
        !/固定相差 1~2 页/.test((inspAK.fieldsStatus.footerPreviews[0] && inspAK.fieldsStatus.footerPreviews[0].previewNote) || '') &&
        fmtAK.scannedCount === 4 && fmtAK.matchedCount === 1 && fmtChanged === 1 &&
        /affected=\[\d+\]/.test(sumFmt),
        JSON.stringify({ st: { tocChars: stAK.tocChars, bow: stAK.bodyOnlyWords, nsc: stAK.nonSpaceChars }, audEmp: [audAK.emptyParagraphs, audAK.bodyEmptyParagraphs, audAK.tableEmptyParagraphs], fmt: { sc: fmtAK.scannedCount, mc: fmtAK.matchedCount, cc: fmtChanged }, sumFmt }))
}

/* ============================================================================
 * [AL] 第二十八波真机反馈回归（纯标点哈希独立 / 碰撞全标 paraRefAmbiguous / anchorHint 不跨表 / audit 字符细分与 stats 对齐 / 批注 ISO 日期与截断标记 / 分页符不计空段 / 表格 colWidthsCm）
 * ============================================================================ */
console.log('\n[AL] 第二十八波真机反馈回归')
{
    const mkAL = installMockWordApplication({ force: true })
    const docAL = mkAL.app.ActiveDocument
    const longTargetAL = '这是一段刻意超过八十个字符的批注目标正文文本，包含 English words 和 2026 数字，用来验证 manage_comments(list) 的 targetPreview 截断与 targetFullLength 字段是否如实输出。'
    docAL._restoreParagraphs([
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: longTargetAL, style: '正文', level: 0 },
        { text: '重复正文', style: '正文', level: 0 },
        { text: '重复正文', style: '正文', level: 0 },
        { text: '—', style: '正文', level: 0 },
        { text: '', style: '正文', level: 0 },
        { text: '', style: '正文', level: 0 }
    ])
    // 插入一张 2×2 表格并在表后追加两个纯手动分页符段，测试 anchorHint 不跨入表内且相邻分页符不误报连续空段
    const insTblAL = wordApi.insertWordTable({ headers: ['列甲', '列乙'], data: [['单元格甲', '单元格乙']], position: 'end' })
    const tblIdxAL = insTblAL.tableIndex
    const pAfterTbl1 = docAL.Paragraphs.Count + 1
    docAL._insertParagraphs(['\f', '\f'], { position: 'end', style: '正文', level: 0 })
    // 加一条批注在超长正文段 P2 上
    wordApi.manageComments({ action: 'add', paraIndex: 2, text: '核验 ISO 时间与截断' })

    const rdAL = wordApi.readDoc({ includeAll: true })
    const pRepeat1 = rdAL.paragraphs[2]
    const pRepeat2 = rdAL.paragraphs[3]
    const pDash = rdAL.paragraphs[4]
    const pEmpty1 = rdAL.paragraphs[5]
    const pEmpty2 = rdAL.paragraphs[6]
    ck('AL1 纯标点「—」拥有独立哈希不混入空段族，且重复正文与空段全族（含首条）均标 paraRefAmbiguous:true',
        pDash.paraRef !== pEmpty1.paraRef &&
        pDash.paraRefAmbiguous === false &&
        pRepeat1.paraRefAmbiguous === true &&
        pRepeat2.paraRefAmbiguous === true &&
        pEmpty1.paraRefAmbiguous === true &&
        pEmpty2.paraRefAmbiguous === true &&
        pEmpty1.paraRef.split('_')[1] === pEmpty2.paraRef.split('_')[1] &&
        pDash.paraRef.split('_')[1] !== pEmpty1.paraRef.split('_')[1],
        JSON.stringify({ pRepeat1, pRepeat2, pDash, pEmpty1, pEmpty2 }))

    const pPb1 = rdAL.paragraphs[pAfterTbl1 - 1]
    const lastBodyNonEmpty = rdAL.paragraphs.slice(0, pAfterTbl1 - 1).filter((p) => !p.inTable && !p.paraRefAmbiguous && p.text.trim()).slice(-1)[0]
    ck('AL2 表后正文段的 anchorHint 不跨表指向单元格，也不指向 ambiguous 段落',
        !!pPb1 && pPb1.inTable === false &&
        !!pPb1.anchorHint &&
        !!lastBodyNonEmpty &&
        pPb1.anchorHint.prevNonEmptyRef === lastBodyNonEmpty.paraRef &&
        pPb1.anchorHint.prevNonEmptyRef === pDash.paraRef,
        JSON.stringify({ pPb1, lastBodyNonEmpty, pDash }))

    const stAL = wordApi.manageDoc({ action: 'stats' })
    const audAL = wordApi.auditDoc()
    ck('AL3 audit_doc 补齐 totalChars/visibleChars 及全部字符细分并与 manage_doc(stats) 严格对账',
        audAL.totalChars === stAL.totalChars &&
        audAL.visibleChars === stAL.visibleChars &&
        audAL.cjkChars === stAL.cjkChars &&
        audAL.latinChars === stAL.latinChars &&
        audAL.digitChars === stAL.digitChars &&
        audAL.punctuation === stAL.punctuation &&
        audAL.otherNonSpaceChars === stAL.otherNonSpaceChars &&
        audAL.latinWords === stAL.latinWords &&
        audAL.numbers === stAL.numbers &&
        audAL.cjkChars + audAL.latinWords + audAL.numbers === audAL.wordCount &&
        audAL.cjkChars + audAL.latinChars + audAL.digitChars + audAL.punctuation + audAL.otherNonSpaceChars === audAL.nonSpaceChars,
        JSON.stringify({
            aud: { tc: audAL.totalChars, vc: audAL.visibleChars, cjk: audAL.cjkChars, lw: audAL.latinWords, num: audAL.numbers, wc: audAL.wordCount, nsc: audAL.nonSpaceChars },
            st: { tc: stAL.totalChars, vc: stAL.visibleChars, cjk: stAL.cjkChars, lw: stAL.latinWords, num: stAL.numbers, wc: stAL.wordCount, nsc: stAL.nonSpaceChars }
        }))

    const cmAL = wordApi.manageComments({ action: 'list' })
    const cm0 = cmAL.comments[0]
    ck('AL4 manage_comments(list) 返回 ISO 8601 date、targetPreviewTruncated:true 及 targetFullLength',
        !!cm0 &&
        /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/.test(cm0.date || '') &&
        cm0.targetPreview.length === 80 &&
        cm0.targetPreviewTruncated === true &&
        cm0.targetFullLength >= longTargetAL.length,
        JSON.stringify(cm0))

    ck('AL5 纯 \\f 分页符段落不计入 emptyParagraphs/bodyEmptyParagraphs，且相邻分页符不误报连续空段',
        audAL.pageBreakParagraphsCount === 2 &&
        stAL.pageBreakParagraphsCount === 2 &&
        audAL.bodyEmptyParagraphs === 2 &&
        stAL.bodyEmptyParagraphs === 2 &&
        !!audAL.emptyParagraphsNote &&
        !!stAL.emptyParagraphsNote &&
        audAL.issues.consecutiveEmptyParagraphs.length === 1 &&
        audAL.issues.consecutiveEmptyParagraphs[0].startPara === 6 &&
        audAL.issues.consecutiveEmptyParagraphs[0].endPara === 7,
        JSON.stringify({
            aud: { pb: audAL.pageBreakParagraphsCount, be: audAL.bodyEmptyParagraphs, emp: audAL.emptyParagraphs, runs: audAL.issues.consecutiveEmptyParagraphs },
            st: { pb: stAL.pageBreakParagraphsCount, be: stAL.bodyEmptyParagraphs, emp: stAL.emptyParagraphs }
        }))

    const tblListAL = wordApi.manageWordTable({ action: 'list' })
    const tblListItemAL = tblListAL.tables.find((t) => t.tableIndex === tblIdxAL)
    const tblReadAL = wordApi.readWordTable({ tableIndex: tblIdxAL })
    const tblSetWAL = wordApi.manageWordTable({ action: 'set_widths', tableIndex: tblIdxAL, colWidths: [5, 7], unit: 'cm' })
    const tblAutoAL = wordApi.manageWordTable({ action: 'autofit', tableIndex: tblIdxAL, mode: 'window' })
    ck('AL6 read_word_table 与 manage_word_table(list/set_widths/autofit) 均返回 colWidthsCm 数组且读回最新列宽',
        !!tblListItemAL && Array.isArray(tblListItemAL.colWidthsCm) && tblListItemAL.colWidthsCm.length === 2 &&
        Array.isArray(tblReadAL.colWidthsCm) && tblReadAL.colWidthsCm.length === 2 &&
        Array.isArray(tblSetWAL.colWidthsCm) && tblSetWAL.colWidthsCm.length === 2 &&
        Math.abs(tblSetWAL.colWidthsCm[0] - 5) < 0.05 && Math.abs(tblSetWAL.colWidthsCm[1] - 7) < 0.05 &&
        Array.isArray(tblAutoAL.colWidthsCm) && tblAutoAL.colWidthsCm.length === 2,
        JSON.stringify({ tblIdxAL, list: tblListItemAL && tblListItemAL.colWidthsCm, read: tblReadAL.colWidthsCm, setW: tblSetWAL.colWidthsCm, auto: tblAutoAL.colWidthsCm }))
}

/* ============================================================================
 * [AM] 第二十九波真机反馈回归（affectedCounts 对账与 schemaNote / 表格超宽检测 / read_doc offsetNote / 书签与超链接 countScope / itemsScanned / page_setup_override 0.01cm 容差 / analyze·dryRun 同构 / search·find_positions paraRef）
 * ============================================================================ */
console.log('\n[AM] 第二十九波真机反馈回归')
{
    const mkAM = installMockWordApplication({ force: true })
    const docAM = mkAM.app.ActiveDocument
    for (let t = docAM.Tables.Count; t >= 1; t--) {
        try { docAM.Tables.Item(t).Delete() } catch { /* ignore */ }
    }
    docAM._restoreParagraphs([
        { text: '论文主标题', style: '正文', level: 0 },
        { text: '——副标题测试', style: '正文', level: 0 },
        { text: '一、引言', style: '标题 1', level: 1 },
        { text: '正文检索锚点测试句子。', style: '正文', level: 0 }
    ])
    // 插入 1 个 3 列表格并人为拉宽至 3×5.01 = 15.03cm（超过默认 A4 边距 3.17/3.17 的 14.66cm，但 <= general 目标边距 3.0/2.5 的 15.5cm）
    const tblAM = wordApi.insertWordTable({ headers: ['A', 'B', 'C'], data: [['1', '2', '3']], position: 'end' })
    wordApi.manageWordTable({ action: 'set_widths', tableIndex: tblAM.tableIndex, colWidths: [5.01, 5.01, 5.01], unit: 'cm' })
    // 默认边距设为上/下 2.54cm、左/右 3.17cm（模拟 Word/WPS 默认边距）
    wordApi.setPageSetup({ marginTop: 2.54, marginBottom: 2.54, marginLeft: 3.17, marginRight: 3.17, unit: 'cm' })

    const anaAM = wordApi.formatThesis({ action: 'analyze', profile: 'general' })
    const drAM = wordApi.formatThesis({ action: 'format', profile: 'general', dryRun: true })
    const ac = drAM.affectedCounts
    const sumExclusive = ac.title + ac.abstract + ac.keywords + ac.h1 + ac.h2 + ac.h3 + ac.body +
        ac.tableCaptions + ac.figureCaptions + ac.references +
        ac.skippedToc + ac.skippedCoverMeta + ac.skippedTableParas + ac.unclassifiedCount
    ck('AM1/AM5/AM8 analyze 与 dryRun 同构（均含 structure/affectedCounts/schemaNote），区分 tables/title 拆分/skippedTableCells 子集且互斥段数闭合',
        !!anaAM.affectedCounts && !!drAM.structure &&
        anaAM.affectedCounts.affectedParagraphsTotal === drAM.affectedCounts.affectedParagraphsTotal &&
        ac.mainTitleParagraphs === 1 && ac.subtitleParagraphs === 1 && ac.title === 2 &&
        ac.tables === 1 &&
        ac.skippedTableCells + ac.skippedTableRowEnds === ac.skippedTableParas &&
        sumExclusive === ac.affectedParagraphsTotal &&
        ac.affectedParagraphsTotal === docAM.Paragraphs.Count &&
        /非段落数/.test(drAM.schemaNote || '') &&
        /勿重复相加/.test(drAM.schemaNote || ''),
        JSON.stringify({ ac, sumExclusive, paraCount: docAM.Paragraphs.Count, schemaNote: drAM.schemaNote }))

    const audAM = wordApi.auditDoc()
    const ov = audAM.issues.tableWidthOverflows
    ck('AM2 audit_doc 检出表格总宽 15.03cm 超出文本区 14.66cm（+0.37cm），且 format_thesis(dryRun) 提示调边距可顺带解决',
        audAM.checkedSummary.tableWidthsChecked === 1 &&
        Array.isArray(ov) && ov.length === 1 &&
        ov[0].tableIndex === 1 &&
        Math.abs(ov[0].totalWidthCm - 15.03) < 0.05 &&
        Math.abs(ov[0].usableWidthCm - 14.66) < 0.05 &&
        ov[0].overflowCm > 0.3 &&
        audAM.issuesSummary.some((s) => /表格总宽超出文本区/.test(s)) &&
        drAM.postFormatRisks.some((s) => /顺带解决/.test(s)),
        JSON.stringify({ ov, summary: audAM.issuesSummary, risks: drAM.postFormatRisks }))

    // AM3: read_doc(includeOffsets:true) 返回 offsetNote，且隐藏字符跨度标记 spanIncludesHiddenChars:true
    const p3AM = docAM.Paragraphs.Item(3)
    const p3RangeAM = p3AM.Range
    const origEndDesc = Object.getOwnPropertyDescriptor(p3RangeAM, 'End')
    const origEnd = p3RangeAM.End
    Object.defineProperty(p3RangeAM, 'End', { get: () => origEnd + 40, configurable: true })
    const rdAM = wordApi.readDoc({ includeAll: true, includeOffsets: true })
    if (origEndDesc) Object.defineProperty(p3RangeAM, 'End', origEndDesc)
    ck('AM3 read_doc(includeOffsets:true) 输出 offsetNote，并在跨度含隐藏字符时标 spanIncludesHiddenChars:true',
        /切勿直接用可见文本或 start\/end 跨度喂给 replace_range/.test(rdAM.offsetNote || '') &&
        rdAM.paragraphs[2].spanIncludesHiddenChars === true &&
        !rdAM.paragraphs[0].spanIncludesHiddenChars,
        JSON.stringify({ note: rdAM.offsetNote, p0: rdAM.paragraphs[0], p2: rdAM.paragraphs[2] }))

    // AM4 & AM6: 书签/超链接 countScope + countNote；5 个集合工具补齐 itemsScanned（notes 保留 paragraphsScanned:null）
    docAM.Bookmarks.Add('_Toc999', docAM.Range(0, 2))
    docAM.Hyperlinks.Add(docAM.Range(0, 2), '', '_Toc999', '', '标题\t1')
    wordApi.manageComments({ action: 'add', paraIndex: 4, text: '集合计数核验' })
    const bmAM = wordApi.manageBookmarks({ action: 'list' })
    const hlAM = wordApi.manageHyperlinks({ action: 'list' })
    const cmAM = wordApi.manageComments({ action: 'list' })
    const capAM = wordApi.manageCaptions({ action: 'list' })
    const ntAM = wordApi.manageNotes({ action: 'list' })
    ck('AM4/AM6 书签与超链接显式声明 countScope/countNote，集合工具统一补齐 itemsScanned（notes 保留 paragraphsScanned:null）',
        bmAM.count === 0 && bmAM.countScope === 'user_only' && /totalBookmarksCount/.test(bmAM.countNote || '') &&
        hlAM.count === 1 && hlAM.countScope === 'all_including_internal' && /includeInternal:false/.test(hlAM.countNote || '') &&
        bmAM.itemsScanned === 1 && hlAM.itemsScanned === 1 && cmAM.itemsScanned === 1 &&
        capAM.itemsScanned === docAM.Paragraphs.Count && ntAM.itemsScanned === 0 &&
        ntAM.paragraphsScanned === null &&
        !!bmAM.scannedCountNote && !!hlAM.scannedCountNote && !!cmAM.scannedCountNote && !!capAM.scannedCountNote && !!ntAM.scannedCountNote,
        JSON.stringify({ bm: { c: bmAM.count, s: bmAM.countScope, is: bmAM.itemsScanned }, hl: { c: hlAM.count, s: hlAM.countScope, is: hlAM.itemsScanned }, cm: cmAM.itemsScanned, cap: capAM.itemsScanned, nt: { is: ntAM.itemsScanned, ps: ntAM.paragraphsScanned } }))

    // AM7: page_setup_override.diffs 应包含 0.04cm 的 marginTop / marginBottom 差异（共 4 项边距）
    const psConflict = drAM.conflicts.find((c) => c.type === 'page_setup_override')
    const diffFields = psConflict ? psConflict.diffs.map((d) => d.field) : []
    ck('AM7 page_setup_override.diffs 容差降至 0.01cm，完整列出 marginTop/marginBottom/marginLeft/marginRight 四项差异',
        diffFields.includes('marginTop') && diffFields.includes('marginBottom') &&
        diffFields.includes('marginLeft') && diffFields.includes('marginRight'),
        JSON.stringify(psConflict))

    // AM9: search_doc 与 find_positions 命中均带 paraRef 与 paraRefAmbiguous
    const srAM = wordApi.searchDoc({ query: '正文检索锚点' })
    const fpAM = wordApi.findPositions({ findText: '正文检索锚点' })
    const targetParaAM = rdAM.paragraphs.find((p) => p.text.includes('正文检索锚点'))
    ck('AM9 search_doc 与 find_positions 命中项均携带 paraRef 与 paraRefAmbiguous',
        srAM.hits.length === 1 && srAM.hits[0].paraRef === targetParaAM.paraRef && srAM.hits[0].paraRefAmbiguous === false &&
        fpAM.results.length === 1 && fpAM.results[0].paraRef === targetParaAM.paraRef && fpAM.results[0].paraRefAmbiguous === false,
        JSON.stringify({ sr: srAM.hits[0], fp: fpAM.results[0], ref: targetParaAM && targetParaAM.paraRef }))
}

/* ============================================================================
 * [AN] 第三十波跨应用 Harness 关键短板修复回归（includeFormat 属性回读 / format_paragraphs dryRun / manage_word_table 字体字号 / paraRef 全工具入参 / alreadyInContext 明确省略 / context 前置状态 / Sheet countif·where·表头识别与诊断）
 * ============================================================================ */
console.log('\n[AN] 第三十波跨应用 Harness 短板修复回归')
{
    const mkAN = installMockWordApplication({ force: true })
    const docAN = mkAN.app.ActiveDocument
    for (let t = docAN.Tables.Count; t >= 1; t--) {
        try { docAN.Tables.Item(t).Delete() } catch { /* ignore */ }
    }
    docAN._restoreParagraphs([
        { text: '奖学金评定报告', style: '标题 1', level: 1 },
        { text: '正文第一段分析内容。', style: '正文', level: 0 },
        { text: '正文第二段分析内容。', style: '正文', level: 0 }
    ])
    wordApi.insertWordTable({ headers: ['班级', '高绩点人数'], data: [['01班', '9'], ['02班', '10']], position: 'end' })

    // AN1 & AN2: format_paragraphs dryRun + includeFormat 真实回读字号/字体/粗体 + context 采样格式与未落盘提示
    const drFmtAN = wordApi.formatParagraphs({ all: true, size: 12, dryRun: true })
    wordApi.formatParagraphs({ match: '奖学金评定报告', size: 22, bold: true, fontNameEastAsia: '黑体' })
    wordApi.formatParagraphs({ match: '正文第一段分析内容。', size: 12, fontNameEastAsia: '宋体' })
    const rdFmtAN = wordApi.readDoc({ includeAll: true, includeFormat: true })
    const ctxAN = wordApi.context()
    ck('AN1 format_paragraphs(dryRun) 预览命中与表内段数不改文档；read_doc(includeFormat:true) 真实回读字号/字体/粗体',
        drFmtAN.dryRun === true && drFmtAN.matchedCount === docAN.Paragraphs.Count && typeof drFmtAN.inTableCount === 'number' &&
        rdFmtAN.paragraphs[0].format && rdFmtAN.paragraphs[0].format.size === 22 && rdFmtAN.paragraphs[0].format.bold === true &&
        rdFmtAN.paragraphs[1].format && rdFmtAN.paragraphs[1].format.size === 12 &&
        /正文采样格式/.test(ctxAN) && /read_doc\(\{ includeFormat: true \}\)/.test(ctxAN),
        JSON.stringify({ dr: { m: drFmtAN.matchedCount, t: drFmtAN.inTableCount }, p0: rdFmtAN.paragraphs[0].format, p1: rdFmtAN.paragraphs[1].format, ctxAN }))

    // AN2: manage_word_table(style) 支持字体/字号/斜体并由 read_word_table 回读 fontSummary
    const tblStyleAN = wordApi.manageWordTable({ action: 'style', tableIndex: 1, stylePreset: 'three_line', fontNameEastAsia: '宋体', size: 10.5, headerBold: true })
    const tblRdAN = wordApi.readWordTable({ tableIndex: 1 })
    ck('AN2 manage_word_table(style) 支持字号/中文字体并由 read_word_table 回读 fontSummary',
        tblStyleAN.styled === true && tblStyleAN.fontSummary && tblStyleAN.fontSummary.body && tblStyleAN.fontSummary.body.size === 10.5 &&
        tblRdAN.fontSummary && tblRdAN.fontSummary.body && tblRdAN.fontSummary.body.size === 10.5,
        JSON.stringify({ style: tblStyleAN.fontSummary, read: tblRdAN.fontSummary }))

    // AN3: paraRef 真正作为入参（经 word-tools runner 校验与映射）+ alreadyInContext 明确省略段数
    const runnerAN = createWordToolRunner(wordApi)
    const p2RefAN = rdFmtAN.paragraphs[2].paraRef
    const repByRef = await runnerAN.__run('replace_paragraph', { paraRef: p2RefAN, text: '通过 paraRef 精准改写。' })
    const firstFull = await runnerAN.__run('read_doc', {})
    const secondDup = await runnerAN.__run('read_doc', {})
    ck('AN3 paraRef 可直接传入 replace_paragraph 等工具；alreadyInContext 明确提示 omittedParagraphs',
        repByRef && /通过 paraRef/.test(wordApi.readDoc({ startPara: 3, endPara: 3 }).paragraphs[0].text) &&
        firstFull.totalParagraphs >= 3 &&
        secondDup.alreadyInContext === true && secondDup.omitted === true &&
        secondDup.omittedParagraphs === secondDup.totalParagraphs &&
        /^已省略 \d+ 段正文/.test(secondDup.message || ''),
        JSON.stringify({ repByRef, dup: { o: secondDup.omitted, op: secondDup.omittedParagraphs, msg: secondDup.message } }))

    // AN4: Sheet 表头自动探测（跨列大标题 + 学号数据行惩罚）+ context 标注真表头行 + groupSummary countif/sumif/avgif/where + 报错候选列名
    const mockEtAN = installMockApplication({ force: true })
    const wsAN = mockEtAN.app.ActiveWorkbook.ActiveSheet
    wsAN.Name = '计科26'
    sheetApi.write('A1:E6', [
        ['计算机科学与技术 2026 级 第一学期', '', '', '', ''],
        ['学号', '姓名', '班级', '绩点', '状态'],
        ['20260301', '付可欣', '03班', 3.8, '正常'],
        ['20260302', '王明', '03班', 3.2, '正常'],
        ['20260303', '李华', '01班', 3.6, '正常'],
        ['20260304', '赵敏', '01班', 3.9, '休学']
    ])
    const { detectHeaderRow } = await import('../src/core/sheet/read.js')
    const ctxEtAN = sheetApi.context()
    const detBanner = detectHeaderRow([
        ['计算机科学与技术 2026 级 第一学期', '', '', '', ''],
        ['学号', '姓名', '班级', '绩点', '状态'],
        ['20260301', '付可欣', '03班', 3.8, '正常']
    ])
    const detDataFirst = detectHeaderRow([
        ['20260301', '付可欣', '03班', 3.8, '正常'],
        ['学号', '姓名', '班级', '绩点', '状态'],
        ['20260302', '王明', '03班', 3.2, '正常']
    ])
    const condAll = sheetApi.groupSummary('计科26!A1:E6', {
        header: 2,
        where: [{ column: '状态', op: '=', value: '正常' }],
        aggs: [
            { column: '绩点', fn: 'countif', op: '>=', value: 3.5, as: '高绩点人数' },
            { column: '绩点', fn: 'avgif', op: '>=', value: 3.5, as: '高绩点均分', digits: 2 }
        ]
    })
    const filtRead = sheetApi.read('计科26!A1:E6', { header: 2, where: [{ column: '绩点', op: '>=', value: 3.5 }] })
    let badColErr = ''
    try { sheetApi.groupSummary('计科26!A1:E6', { header: 1, groupBy: '班级' }) } catch (e) { badColErr = e.message }
    const filtOk = 'filtered' in filtRead && filtRead.filtered === true
    const filtMatched = 'matchedRows' in filtRead ? filtRead.matchedRows : 0
    ck('AN4/AN5 Sheet 表头识别避开合并标题与学号数据行；context 给真实表头行；countif/avgif/where 与报错候选列名可用',
        /表头行2/.test(ctxEtAN) && /学号、姓名、班级/.test(ctxEtAN) &&
        detBanner.rel === 2 && detDataFirst.rel === 2 &&
        condAll.groups[0]['高绩点人数'] === 2 && Math.abs(condAll.groups[0]['高绩点均分'] - 3.7) < 0.01 &&
        filtOk && filtMatched === 3 &&
        /第 2 行/.test(badColErr) && /学号/.test(badColErr) && /header:2/.test(badColErr),
        JSON.stringify({ ctxEtAN, detBanner, detDataFirst, condAll: condAll.groups, filtRead: { f: filtOk, m: filtMatched }, badColErr }))
}

/* ============================================================================
 * [AO] 第三十一波真机反馈回归（groupSummary wavg 加权平均 + avg 算术口径提示 / replace_doc_text 表格与正文一致执行 + 失败回报 skippedCells / row_end nonAddressable）
 * ============================================================================ */
console.log('\n[AO] 第三十一波真机反馈回归')
{
    // AO1: wavg 加权平均 + weighted_avg 别名 + 缺 weightColumn 报错 + avg 显式提醒算术平均并点出权重列「学分」
    const mockEtAO = installMockApplication({ force: true })
    const wsAO = mockEtAO.app.ActiveWorkbook.ActiveSheet
    wsAO.Name = '加权验证'
    sheetApi.write('A1:D5', [
        ['班级', '学分', '绩点', '姓名'],
        ['软工', 10, 4.0, '甲'],
        ['软工', 20, 3.0, '乙'],
        ['计科', 15, 3.6, '丙'],
        ['计科', 5, 2.0, '丁']
    ])
    const resAvgAO = sheetApi.groupSummary('加权验证!A1:D5', {
        groupBy: '班级',
        aggs: [{ column: '绩点', fn: 'avg', digits: 3, as: '算术均值' }]
    })
    const resWavgAO = sheetApi.groupSummary('加权验证!A1:D5', {
        groupBy: '班级',
        aggs: [
            { column: '绩点', fn: 'wavg', weightColumn: '学分', digits: 3, as: '加权绩点' },
            { column: '绩点', fn: 'weighted_avg', weightColumn: '学分', digits: 3, as: '加权别名' }
        ]
    })
    let wavgMissingErr = ''
    try { sheetApi.groupSummary('加权验证!A1:D5', { groupBy: '班级', aggs: [{ column: '绩点', fn: 'wavg' }] }) } catch (e) { wavgMissingErr = e.message }
    const sgAvg = resAvgAO.groups.find((g) => g.key === '软工')
    const sgW = resWavgAO.groups.find((g) => g.key === '软工')
    const csW = resWavgAO.groups.find((g) => g.key === '计科')
    ck('AO1 groupSummary 支持 wavg/weighted_avg 加权平均，avg 明确提醒算术口径并点出权重列「学分」',
        sgAvg && sgAvg['算术均值'] === 3.5 &&
        resAvgAO.coverage.avgBasis === 'arithmetic_mean' &&
        /等权算术平均/.test(resAvgAO.avgNote || '') && /学分/.test(resAvgAO.avgNote || '') &&
        sgW && Math.abs(sgW['加权绩点'] - 3.333) < 0.001 && sgW['加权别名'] === sgW['加权绩点'] &&
        csW && Math.abs(csW['加权绩点'] - 3.2) < 0.001 &&
        Array.isArray(resWavgAO.weightBasis) && resWavgAO.weightBasis.some((s) => /学分/.test(s)) &&
        /weightColumn/.test(wavgMissingErr),
        JSON.stringify({ avg: resAvgAO.avgNote, sgAvg, sgW, csW, wb: resWavgAO.weightBasis, wavgMissingErr }))

    // AO2: replace_doc_text(scope:'all') 正文+表格 dryRun 与实际执行一致（3 处全改），且失败不静默吞错
    const mkAO = installMockWordApplication({ force: true })
    const docAO = mkAO.app.ActiveDocument
    for (let t = docAO.Tables.Count; t >= 1; t--) {
        try { docAO.Tables.Item(t).Delete() } catch { /* ignore */ }
    }
    docAO._restoreParagraphs([
        { text: '软工平均绩点 3.206。', style: '正文', level: 0 },
        { text: '对比值同样写作 3.206。', style: '正文', level: 0 }
    ])
    wordApi.insertWordTable({ headers: ['专业', 'GPA'], data: [['软工', '3.206']], position: 'end' })
    const drRepAO = wordApi.replaceDocText({ find: '3.206', replace: '3.199', scope: 'all', dryRun: true })
    const execRepAO = wordApi.replaceDocText({ find: '3.206', replace: '3.199', scope: 'all' })
    const tblAfterAO = wordApi.readWordTable({ tableIndex: 1 })
    // 验证表格写入失败时如实回报 skippedCells 与 warning，不静默吞错
    const tblObjAO = docAO.Tables.Item(1)
    const origCellFn = tblObjAO.Cell.bind(tblObjAO)
    tblObjAO.Cell = (r, c) => {
        const cell = origCellFn(r, c)
        if (r === 2 && c === 2) {
            return { Range: { get Text() { return '3.199' }, set Text(_) { throw new Error('模拟表内只读') } } }
        }
        return cell
    }
    const failTblAO = wordApi.replaceDocText({ find: '3.199', replace: '3.200', scope: 'tables' })
    tblObjAO.Cell = origCellFn
    ck('AO2 replace_doc_text(scope:"all") 正文+表格 dryRun 与执行一致（3处），失败单元格回报 skippedCells',
        drRepAO.replaced === 3 && drRepAO.matchedParagraphs === 2 && drRepAO.matchedCells === 1 &&
        execRepAO.replaced === 3 && execRepAO.matchedParagraphs === 2 && execRepAO.matchedCells === 1 &&
        tblAfterAO.data[1][1] === '3.199' &&
        Array.isArray(failTblAO.skippedCells) && failTblAO.skippedCells.length === 1 && /skippedCells/.test(failTblAO.warning || ''),
        JSON.stringify({ dr: drRepAO, ex: execRepAO, tbl: tblAfterAO.data, fail: failTblAO }))
}

/* ============================================================================
 * [AP] 第三十二波真机反馈回归（whereApplied 与旧服务端拦截 / 全空行默认跳过与 countNote / context 表头 sig 含行号绝不掩盖差异）
 * ============================================================================ */
console.log('\n[AP] 第三十二波真机反馈回归')
{
    const mockEtAP = installMockApplication({ force: true })
    const wbAP = mockEtAP.app.ActiveWorkbook
    const wsSum = wbAP.ActiveSheet
    wsSum.Name = '汇总'
    sheetApi.write('A1:C5', [
        ['专业', '人数', '均分'],
        ['计科', 32, 3.259],
        ['软工', 29, 3.199],
        ['人工智能', 24, 3.37],
        ['合计', 85, 3.269]
    ])
    const noTotal = sheetApi.groupSummary('汇总!A1:C5', {
        where: [{ column: '专业', op: 'not_contains', value: '合计' }],
        aggs: [{ column: '人数', fn: 'sum', as: '实到人数' }]
    })
    const onlyCs = sheetApi.groupSummary('汇总!A1:C5', {
        where: [{ column: '专业', op: '=', value: '计科' }],
        aggs: [{ column: '人数', fn: 'sum', as: '实到人数' }]
    })
    const readFilt = sheetApi.read('汇总!A1:C5', { where: [{ column: '专业', op: 'not_contains', value: '合计' }] })
    // 模拟未重启的旧版 server.js 忽略 where（返回 HTTP 200 但无 whereApplied/filtered）
    const oldSrv = http.createServer((req, res) => {
        res.writeHead(200, { 'Content-Type': 'application/json' })
        res.end(JSON.stringify({ ok: true, result: { groupCount: 1, groups: [{ key: '全部', rows: 4, '实到人数': 170 }] } }))
    })
    await new Promise((r) => oldSrv.listen(0, '127.0.0.1', r))
    const oldPort = oldSrv.address().port
    const runnerAP = createWordToolRunner(wordApi, { serviceBase: `http://127.0.0.1:${oldPort}` })
    let staleSrvErr = ''
    try {
        await runnerAP.__run('pull_sheet_data', {
            action: 'profile',
            address: '汇总!A1:C5',
            where: [{ column: '专业', op: 'not_contains', value: '合计' }],
            aggs: [{ column: '人数', fn: 'sum' }]
        })
    } catch (e) { staleSrvErr = e.message }
    await new Promise((r) => oldSrv.close(r))
    ck('AP1 where(not_contains / =) 正确过滤且回报 whereApplied/skippedByWhere；旧服务端丢弃 where 时报 ESERVER_OUTDATED',
        noTotal.whereApplied === true && noTotal.skippedByWhere === 1 && noTotal.groups[0]['实到人数'] === 85 &&
        onlyCs.whereApplied === true && onlyCs.skippedByWhere === 3 && onlyCs.groups[0]['实到人数'] === 32 &&
        readFilt.whereApplied === true && readFilt.matchedRows === 3 &&
        /ESERVER_OUTDATED/.test(staleSrvErr) && /重启/.test(staleSrvErr),
        JSON.stringify({ noTotal: noTotal.groups, ntWa: noTotal.whereApplied, ntSk: noTotal.skippedByWhere, onlyCs: onlyCs.groups, rf: readFilt.matchedRows, staleSrvErr }))

    // AP2: groupSummary 默认跳过区域内的全空行（含真机已格式化空尾行或夹层空行），避免 count 把空行计入人数；skipEmpty:false 可还原；count 附 countNote
    const wsJk = wbAP.Sheets.Add()
    wsJk.Name = '计科26'
    sheetApi.write('计科26!A1:G8', [
        ['计算机科学与技术 2026 级 第一学期', '', '', '', '', '', ''],
        ['学号', '姓名', '班级', '宿舍', '学分', '绩点', '备注'],
        ['20260101', '甲', '01班', '101', 20, 3.8, ''],
        ['', '', '', '', '', '', ''],
        ['20260102', '乙', '01班', '102', 20, 3.2, ''],
        ['', '', '', '', '', '', ''],
        ['', '', '', '', '', '', ''],
        ['20260103', '丙', '01班', '103', 20, 3.6, '']
    ])
    const cntDef = sheetApi.groupSummary('计科26!A1:G8', { header: 2, aggs: [{ column: '学号', fn: 'count', as: '行数' }, { column: '学号', fn: 'counta', as: '人数' }] })
    const cntRaw = sheetApi.groupSummary('计科26!A1:G8', { header: 2, skipEmpty: false, aggs: [{ column: '学号', fn: 'count', as: '行数' }] })
    ck('AP2 groupSummary 默认跳过 3 行全空行（count=3），skipEmpty:false 还原 6，并附 countNote',
        cntDef.groups[0]['行数'] === 3 && cntDef.groups[0]['人数'] === 3 &&
        cntDef.coverage.skippedEmptyRows === 3 && /skipEmpty:false/.test(cntDef.coverage.emptyRowsNote || '') &&
        /counta/.test(cntDef.countNote || '') &&
        cntRaw.groups[0]['行数'] === 6,
        JSON.stringify({ def: cntDef.groups, cov: cntDef.coverage, cn: cntDef.countNote, raw: cntRaw.groups }))

    // AP3: 同列名但不同表头行的表（计科26 headerRow=2 vs 软工26 headerRow=1）绝不折叠成无行号的「表头同第 N 张」
    const wsRg = wbAP.Sheets.Add()
    wsRg.Name = '软工26'
    sheetApi.write('软工26!A1:G4', [
        ['学号', '姓名', '班级', '宿舍', '学分', '绩点', '备注'],
        ['20260201', '崔天佑', '02班', '208-4', 20, 3.1, ''],
        ['20260202', '张三', '02班', '208-5', 20, 3.3, ''],
        ['20260203', '李四', '02班', '208-6', 20, 3.5, '']
    ])
    const ctxAP = sheetApi.context()
    ck('AP3 context() 的 sig 纳入表头行号，计科26 标表头行2、软工26 标表头行1且不误折叠',
        /计科26.*表头行2：学号/.test(ctxAP) &&
        /软工26.*表头行1：学号/.test(ctxAP) &&
        !/软工26.*同第/.test(ctxAP),
        ctxAP)
}

/* ============================================================================
 * [AQ] 50 页大文档性能防卡死回归（docInfo fast 零遍历 / selectionSnapshot O(1) / readDoc 窗口切片 / readAllParagraphs 零 Information(12) / resolveParaIndex 数字 O(1)）
 * ============================================================================ */
console.log('\n[AQ] 50 页大文档性能防卡死回归')
{
    const mkAQ = installMockWordApplication({ force: true })
    const docAQ = mkAQ.app.ActiveDocument
    const bigParas = Array.from({ length: 1500 }, (_, i) => ({
        text: i % 50 === 0 ? `第 ${Math.floor(i / 50) + 1} 节 章节标题示例` : `这是模拟五十页长文档中的第 ${i + 1} 段正文内容，用于验证打开文档、选区变更与分页读取不再全量遍历 COM。`,
        style: i % 50 === 0 ? '标题 1' : '正文',
        level: i % 50 === 0 ? 1 : 0
    }))
    docAQ._restoreParagraphs(bigParas)
    // 模拟真实 WPS：给表格提供真实 Range.Start/End（或无表格），验证范围完备时 0 次 Information(12)
    for (let t = docAQ.Tables.Count; t >= 1; t--) {
        try { docAQ.Tables.Item(t).Delete() } catch { /* ignore */ }
    }

    let itemCalls = 0
    let info12Calls = 0
    let rangeFetches = 0
    const origItem = docAQ.Paragraphs.Item.bind(docAQ.Paragraphs)
    docAQ.Paragraphs.Item = (i) => {
        itemCalls++
        const p = origItem(i)
        if (!p) return p
        return new Proxy(p, {
            get(target, prop) {
                if (prop === 'Range') {
                    rangeFetches++
                    const r = target.Range
                    if (!r) return r
                    return new Proxy(r, {
                        get(rt, rp) {
                            if (rp === 'Information') {
                                return (code) => {
                                    if (code === 12) info12Calls++
                                    return typeof rt.Information === 'function' ? rt.Information(code) : false
                                }
                            }
                            const v = rt[rp]
                            return typeof v === 'function' ? v.bind(rt) : v
                        }
                    })
                }
                const v = target[prop]
                return typeof v === 'function' ? v.bind(target) : v
            }
        })
    }

    // AQ1: docInfo({ fast: true }) 必须是纯 O(1)，零段落读取
    itemCalls = 0; info12Calls = 0
    const fastInfoAQ = wordApi.docInfo({ fast: true })
    const fastCallsAQ = itemCalls
    ck('AQ1 50 页大文档（1500 段）docInfo({ fast:true }) 零段落遍历且返回规模信息',
        fastInfoAQ.open === true && fastInfoAQ.fast === true &&
        fastInfoAQ.paragraphs === 1500 && fastInfoAQ.words > 0 &&
        fastCallsAQ === 0 && info12Calls === 0,
        JSON.stringify({ fastInfoAQ, fastCallsAQ, info12Calls }))

    // AQ2: readDoc({ startPara: 1, endPara: 20 }) 仅读取窗口内的 20 段，且零 Information(12) 调用
    itemCalls = 0; info12Calls = 0; rangeFetches = 0
    const sliceRdAQ = wordApi.readDoc({ startPara: 1, endPara: 20 })
    ck('AQ2 1500 段大文档 readDoc(1..20) 仅读取 20 段、每段仅取 1 次 Range、零 Information(12)',
        sliceRdAQ.paragraphs.length === 20 &&
        sliceRdAQ.partialParaRefScan === true &&
        sliceRdAQ.truncated === false &&
        sliceRdAQ.hasMore === true &&
        sliceRdAQ.nextStartPara === 21 &&
        itemCalls === 20 &&
        rangeFetches === 20 &&
        info12Calls === 0,
        JSON.stringify({ len: sliceRdAQ.paragraphs.length, itemCalls, rangeFetches, info12Calls, trunc: sliceRdAQ.truncated, next: sliceRdAQ.nextStartPara }))

    // AQ3: selectionSnapshot() 在 1500 段大文档上绝不回退全量遍历（0 次 Paragraphs.Item 遍历）
    const origSelDesc = Object.getOwnPropertyDescriptor(mkAQ.app, 'Selection')
    Object.defineProperty(mkAQ.app, 'Selection', {
        get: () => ({
            Text: '模拟五十页',
            Start: 40,
            End: 45,
            Paragraphs: { Count: 1, Item: () => origItem(2) }
        }),
        configurable: true
    })
    itemCalls = 0; info12Calls = 0
    const selAQ = wordApi.selectionSnapshot()
    if (origSelDesc) Object.defineProperty(mkAQ.app, 'Selection', origSelDesc)
    ck('AQ3 1500 段大文档 selectionSnapshot() 走 O(1) 原生定位（0 次 Paragraphs.Item 遍历）',
        !!selAQ && selAQ.chars === 5 && itemCalls === 0 && info12Calls === 0,
        JSON.stringify({ selAQ, itemCalls, info12Calls }))

    // AQ4: resolveParaIndex 数字索引不触发全量 readAllParagraphs；context() 在 1500 段仅采样前 40 段
    const { resolveParaIndex } = await import('../src/core/word/base.js')
    itemCalls = 0
    const resolvedIdxAQ = resolveParaIndex(docAQ, 500)
    const resolveCallsAQ = itemCalls
    itemCalls = 0; info12Calls = 0
    const fullCtxAQ = wordApi.context()
    const fullCtxCallsAQ = itemCalls
    itemCalls = 0
    wordApi.context()
    const cachedCtxCallsAQ = itemCalls
    ck('AQ4 resolveParaIndex(500) 零遍历；大文档 context() 首读与缓存读均走 fastIfLarge（≤40 次 Item，零 Information(12)）',
        resolvedIdxAQ === 500 && resolveCallsAQ === 0 &&
        info12Calls === 0 && fullCtxAQ.includes('1500 段') &&
        fullCtxCallsAQ <= 40 && cachedCtxCallsAQ <= 40,
        JSON.stringify({ resolvedIdxAQ, resolveCallsAQ, fullCtxCallsAQ, cachedCtxCallsAQ, info12Calls }))
}

/* ============================================================================
 * [AR] 深度性能优化回归（Content.Text 单次批量搜索/定位 / fastIfLarge 写前后零双扫 / O(1) ListParagraphs / format_thesis 共享缓存 / 撤销字节缓存与大文档上限 / ContextBudget.set 记忆化）
 * ============================================================================ */
console.log('\n[AR] 深度性能优化回归')
{
    const mkAR = installMockWordApplication({ force: true })
    const docAR = mkAR.app.ActiveDocument
    for (let t = docAR.Tables.Count; t >= 1; t--) {
        try { docAR.Tables.Item(t).Delete() } catch { /* ignore */ }
    }
    const parasAR = Array.from({ length: 1500 }, (_, i) => ({
        text: i === 120 ? '独特锚点令牌 ALPHA_99' : (i === 980 ? '独特锚点令牌 ALPHA_99' : (i % 60 === 0 ? `第 ${Math.floor(i / 60) + 1} 章 标题` : `模拟长文档正文段落编号 ${i + 1}。`)),
        style: i % 60 === 0 ? '标题 1' : '正文',
        level: i % 60 === 0 ? 1 : 0
    }))
    docAR._restoreParagraphs(parasAR)

    let itemCallsAR = 0
    const origItemAR = docAR.Paragraphs.Item.bind(docAR.Paragraphs)
    docAR.Paragraphs.Item = (i) => {
        itemCallsAR++
        return origItemAR(i)
    }

    // AR1: searchDoc 与 findPositions 在 1500 段大文档走 Content.Text 批量快路径（0 命中 0 次 Item；2 命中 <= 2 次 Item）
    itemCallsAR = 0
    const srMiss = wordApi.searchDoc({ query: '不存在的词_ZZZZ' })
    const srMissCalls = itemCallsAR
    itemCallsAR = 0
    const srHit = wordApi.searchDoc({ query: 'ALPHA_99' })
    const srHitCalls = itemCallsAR
    itemCallsAR = 0
    const fpMiss = wordApi.findPositions({ findText: '不存在的词_ZZZZ' })
    const fpMissCalls = itemCallsAR
    itemCallsAR = 0
    const fpHit = wordApi.findPositions({ findText: 'ALPHA_99' })
    const fpHitCalls = itemCallsAR
    ck('AR1 1500 段大文档 searchDoc/findPositions 走单次 Content.Text 批量快路径（0 命中 0 次 Item，2 命中 ≤2 次 Item 且带精确 paraRef/偏移）',
        srMiss.totalHits === 0 && srMissCalls === 0 &&
        srHit.totalHits === 2 && srHitCalls === 2 &&
        srHit.hits[0].index === 121 && srHit.hits[1].index === 981 &&
        srHit.hits[0].paraRefAmbiguous === true && srHit.hits[0].paraRef.split('_')[1] === srHit.hits[1].paraRef.split('_')[1] &&
        fpMiss.count === 0 && fpMissCalls === 0 &&
        fpHit.count === 2 && fpHitCalls === 2 &&
        fpHit.results[0].paragraphIndex === 121 && fpHit.results[0].end - fpHit.results[0].start === 8,
        JSON.stringify({ srMissCalls, srHitCalls, fpMissCalls, fpHitCalls, srHit: srHit.hits, fpHit: fpHit.results }))

    // AR2: countListParagraphs O(1) fast path + runner replace_paragraph 使用 fastIfLarge 不触发双 1500 段全扫
    let listRangeReads = 0
    const fakeListItems = [{ ref: { get Range() { listRangeReads++; return { ListFormat: { ListType: 1 } } } } }]
    const fakeDocWithLP = { ListParagraphs: { Count: 7 } }
    const { countListParagraphs } = await import('../src/core/word/base.js')
    const lpCount = countListParagraphs(fakeListItems, fakeDocWithLP)

    wordApi.invalidateDocCaches()
    itemCallsAR = 0
    const runnerAR = createWordToolRunner(wordApi)
    const repAR = await runnerAR.__run('replace_paragraph', { index: 5, text: '快速改写第五段内容。' })
    const repItemCalls = itemCallsAR
    ck('AR2 countListParagraphs 走 O(1) ListParagraphs.Count；大文档 runner replace_paragraph 无前后双 1500 段全扫',
        lpCount === 7 && listRangeReads === 0 &&
        repAR && !!repAR.docDelta &&
        repItemCalls <= 1600,
        JSON.stringify({ lpCount, listRangeReads, repItemCalls, delta: repAR && repAR.docDelta }))

    // AR3: format_thesis(analyze) 共享 readAllParagraphs 缓存（仅 1 轮扫描）；pushWordUndo 大文档限深 10 步 + 缓存 _byteSize；ContextBudget.set 记忆化
    wordApi.invalidateDocCaches()
    itemCallsAR = 0
    const anaAR = wordApi.formatThesis({ action: 'analyze', profile: 'general' })
    const anaCalls = itemCallsAR

    const { _wordUndoStack: uAR, _wordUndoMeta: mAR } = await import('../src/core/word/base.js')
    uAR.length = 0
    mAR.dropped = 0
    if (mAR.byDoc) mAR.byDoc = {}
    for (let k = 0; k < 12; k++) wordApi.pushWordUndo(`big_${k}`)
    const bigUndoCount = uAR.length
    const hasByteSize = uAR.length > 0 && Number.isFinite(uAR[0]._byteSize) && uAR[0]._byteSize > 0

    const { ContextBudget } = await import('../src/core/budget.js')
    const cb = new ContextBudget()
    const bigTxt = '系统提示'.repeat(500)
    const t1 = cb.set('system', bigTxt, { pinned: true })
    const t2 = cb.set('system', bigTxt, { pinned: true })
    ck('AR3 format_thesis(analyze) 共享缓存单次扫描；大文档撤销栈封顶 10 步并缓存 _byteSize；ContextBudget.set 记忆化一致',
        anaAR.structure && anaCalls < 2000 &&
        bigUndoCount === 10 && hasByteSize &&
        t1 === t2 && t1 > 0,
        JSON.stringify({ anaCalls, bigUndoCount, hasByteSize, t1, t2 }))
}

console.log('\n' + '='.repeat(52))
console.log(`  真实环境模拟测试完成：通过 ${pass} 项，失败 ${fail} 项`)
if (failures.length) {
    console.log('\n  失败明细：')
    for (const f of failures) console.log(`    - ${f}`)
}
console.log('='.repeat(52) + '\n')
process.exit(fail === 0 ? 0 : 1)
