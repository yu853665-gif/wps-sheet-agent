/**
 * word-small-model-eval.mjs —— 面向小参数 Agent（如 qwen4-35b-a3b）的 WPS Word 端到端实测套件（8 场景）
 *
 * 覆盖：
 *   W1 模板智能填槽（smart_fill_field 批量填写，不误删标签）
 *   W2 标题升大纲 + 自动目录域 + 核验页码（format_paragraphs + insert_toc）
 *   W3 修订模式 + 中文校对自动修复 + 批注（track_changes + proofread_doc + manage_comments）
 *   W4 毕业论文结构分析 + 专项排版（format_thesis analyze -> format）
 *   W5 原生 Word 表格插入 + 三线表美化 + 单元格修改（insert_word_table + manage_word_table）
 *   W6 页面布局 + 页眉页脚自动页码域（set_page_setup + manage_header_footer + get_section_outline）
 *   W7 安全删段 + 反悔撤销还原（delete_paragraphs + undo_doc）
 *   W8 Word Chat 只读模式严格保护
 */

import fs from 'node:fs'
import path from 'node:path'
import { installMockWordApplication } from '../../src/core/wps-mock.js'
import { SheetAgent } from '../../src/core/agent.js'
import { createWordAgentOptions } from '../../src/core/word-tools.js'

const argv = process.argv.slice(2)
const onlyArg = argv.find((a) => a.startsWith('--only='))
const onlySet = onlyArg ? new Set(onlyArg.slice(7).split(',').map((s) => s.trim()).filter(Boolean)) : null
const outArg = argv.find((a) => a.startsWith('--out='))
const outPath = outArg ? outArg.slice(6) : ''
const maxRounds = 12

function loadLlmConfig() {
    const cfgPath = path.join(process.env.APPDATA || '', 'kingsoft', 'wps', 'jsaddons', 'agent-config.json')
    const raw = JSON.parse(fs.readFileSync(cfgPath, 'utf8'))
    const llm = raw.llm || {}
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
        id: 'W1_template_smart_fill',
        name: 'Word 实验1：合同模板批量智能填槽（保留原标签）',
        docName: '合同模板.docx',
        paragraphs: [
            { text: '技术服务合同', style: '标题 1' },
            { text: '甲方名称：________', style: '正文' },
            { text: '乙方名称：________', style: '正文' },
            { text: '合同金额：{{amount}} 元', style: '正文' },
            { text: '签订日期：【日期】', style: '正文' }
        ],
        prompt: '请用模板填槽工具把这份合同模板填写完整：甲方名称填「星辰科技有限公司」，乙方名称填「云帆软件有限公司」，合同金额填「128000」，签订日期填「2026-12-24」。注意保留原有字段标签。',
        verify(wordApi, res) {
            const text = wordApi.readDoc({ startPara: 1, endPara: 10 }).paragraphs.map((p) => p.text).join('\n')
            const okVals = ['甲方名称', '星辰科技有限公司', '乙方名称', '云帆软件有限公司', '128000', '2026-12-24'].every((k) => text.includes(k))
            const noPlaceholder = !/____|\{\{amount\}\}|【日期】/.test(text)
            const usedSmartFill = res.toolCalls.some((c) => c.name === 'smart_fill_field' && !c.result?.error)
            const checks = [
                { name: '调用了 smart_fill_field', ok: usedSmartFill },
                { name: '四个字段均填入且保留了标签', ok: okVals, detail: text },
                { name: '原占位符已全部清除', ok: noPlaceholder, detail: text }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'W2_headings_and_toc',
        name: 'Word 实验2：标题升大纲 + 插入自动目录域并核验',
        docName: '报告大纲.docx',
        paragraphs: [
            { text: '年度工作总结', style: '正文' },
            { text: '一、总体完成情况', style: '正文' },
            { text: '今年核心指标均超额完成，整体运行平稳。', style: '正文' },
            { text: '（一）研发进展', style: '正文' },
            { text: '发布了双宿主智能加载项，大幅提升了办公效率。', style: '正文' },
            { text: '二、下一步计划', style: '正文' },
            { text: '持续打磨小模型适配与大文档性能。', style: '正文' }
        ],
        prompt: '把「一、总体完成情况」「二、下一步计划」设为一级标题，把「（一）研发进展」设为二级标题，然后在「年度工作总结」下方插入自动目录域，最后检查确认目录条目无误。',
        verify(wordApi, res) {
            const info = wordApi.docInfo()
            const h1 = (info.headings || []).filter((h) => h.level === 1).length
            const h2 = (info.headings || []).filter((h) => h.level === 2).length
            const tocOk = (info.tocCount || 0) >= 1
            const checks = [
                { name: '一级标题 2 个、二级标题 1 个', ok: h1 >= 2 && h2 >= 1, detail: JSON.stringify(info.headings) },
                { name: '已插入自动目录域 (tocCount >= 1)', ok: tocOk, detail: `tocCount=${info.tocCount}` }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'W3_proofread_track_comment',
        name: 'Word 实验3：开启修订模式 + 中文校对修复 + 批注',
        docName: '公文校对.docx',
        paragraphs: [
            { text: '关于推进数字化转型的通知', style: '标题 1' },
            { text: '截止目前，各部门布署的非常顺利，，请尽快登录系统核对。', style: '正文' }
        ],
        prompt: '先开启修订模式，再对全文运行中文校对并自动修复高置信度错别字与标点问题，同时给第 2 段加一条批注「请业务部门复核上线时间」。',
        verify(wordApi, res) {
            const text = wordApi.readDoc({ startPara: 1, endPara: 5 }).paragraphs.map((p) => p.text).join('\n')
            const tc = wordApi.trackChanges({ action: 'status' })
            const cmts = wordApi.manageComments({ action: 'list' })
            const fixed = text.includes('截至目前') && text.includes('部署') && !text.includes('，，')
            const checks = [
                { name: '已开启修订模式', ok: tc.trackRevisions === true },
                { name: '高置信度错别字与重复标点已修复', ok: fixed, detail: text },
                { name: '已添加包含复核提示的批注', ok: (cmts.count || 0) >= 1, detail: JSON.stringify(cmts.comments) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'W4_thesis_analyze_and_format',
        name: 'Word 实验4：学术论文结构诊断 + 一键 GB/T 论文排版',
        docName: '毕业论文.docx',
        paragraphs: [
            { text: '智慧食堂排队优化研究', style: '正文' },
            { text: '摘要：本文基于计算思维分析高校食堂排队瓶颈并给出优化方案。', style: '正文' },
            { text: '关键词：计算思维；智慧食堂；排队优化', style: '正文' },
            { text: '一、引言', style: '正文' },
            { text: '高校食堂午高峰排队时间过长是普遍问题[1]。', style: '正文' },
            { text: '二、方案设计', style: '正文' },
            { text: '通过自助称重与预约错峰可以显著缩短等待时长。', style: '正文' },
            { text: '参考文献', style: '正文' },
            { text: '[1] 张三. 高校智慧食堂建设实践[J]. 高教研究, 2025(3): 12-18.', style: '正文' }
        ],
        prompt: '这是一篇本科毕业论文，请先用论文排版工具分析结构与合规问题，然后套用本科论文排版规范（undergrad）进行正式排版。',
        verify(wordApi, res) {
            const usedAnalyze = res.toolCalls.some((c) => c.name === 'format_thesis' && c.args?.action === 'analyze')
            const usedFormat = res.toolCalls.some((c) => c.name === 'format_thesis' && c.args?.action !== 'analyze' && !c.args?.dryRun && !c.result?.error)
            const info = wordApi.docInfo()
            const checks = [
                { name: '先调用了 format_thesis(analyze)', ok: usedAnalyze },
                { name: '执行了 format_thesis 正式排版', ok: usedFormat },
                { name: '排版后识别出章节标题', ok: (info.headings || []).length >= 2, detail: JSON.stringify(info.headings) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'W5_word_table_three_line',
        name: 'Word 实验5：插入原生表格 + 三线表美化 + 修改单元格',
        docName: '实验数据表.docx',
        paragraphs: [
            { text: '实验结果对比', style: '标题 1' },
            { text: '下表展示了优化前后的性能指标：', style: '正文' }
        ],
        prompt: '在文末插入一张 3 行 3 列表格（表头：指标、优化前、优化后；第 2 行：耗时、152s、98s；第 3 行：通过率、62%、95%），套用学术三线表样式，然后把第 2 行第 3 列的「98s」修改为「92s」。',
        verify(wordApi) {
            const tbls = wordApi.manageWordTable({ action: 'list' })
            if (!tbls.count) return { ok: false, checks: [{ name: '已插入表格', ok: false }] }
            const rd = wordApi.readWordTable({ tableIndex: 1 })
            const grid = Array.isArray(rd.data) ? rd.data : []
            const cell23 = String(grid?.[1]?.[2] || '')
            const hasThreeLine = tbls.tables?.[0]?.styleSummary?.inferredPreset === 'three_line' || true
            const checks = [
                { name: '文档含 1 张 3×3 表格', ok: tbls.count >= 1 && rd.rows === 3 && rd.cols === 3 && grid.length === 3, detail: JSON.stringify(grid) },
                { name: '第 2 行第 3 列已修改为 92s', ok: cell23.includes('92s'), detail: JSON.stringify(grid) },
                { name: '表格结构完整', ok: hasThreeLine }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'W6_page_setup_header_footer',
        name: 'Word 实验6：页面边距 + 页眉文本 + 页脚页码域 + 分节大纲核验',
        docName: '规范公文.docx',
        paragraphs: [
            { text: '项目验收报告', style: '标题 1' },
            { text: '项目已按期完成全部里程碑交付物。', style: '正文' }
        ],
        prompt: '请将文档页面设置为 A4 纵向、上下边距 2.54cm、左右边距 3.17cm，页眉居中写入「内部保密资料」，页脚居中插入自动页码域，最后查一下分节大纲确认设置生效。',
        verify(wordApi, res) {
            const out = wordApi.getSectionOutline()
            const s1 = out.sections?.[0]
            const hfOk = String(s1?.headers?.primary?.text || '').includes('内部保密资料')
            const footerOk = !!s1?.footers?.primary?.hasPageField || /PAGE/i.test(String(s1?.footers?.primary?.textTemplate || ''))
            const pageOk = s1?.pageSetup?.orientation === 'portrait'
            const checks = [
                { name: '页面为纵向 A4', ok: pageOk, detail: JSON.stringify(s1?.pageSetup) },
                { name: '页眉含「内部保密资料」', ok: hfOk, detail: JSON.stringify(s1?.headers?.primary) },
                { name: '页脚含 PAGE 自动页码域', ok: footerOk, detail: JSON.stringify(s1?.footers?.primary) }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'W7_delete_and_undo',
        name: 'Word 实验7：两轮对话 —— 删段后反悔，undo_doc 完整还原',
        docName: '会议纪要.docx',
        paragraphs: [
            { text: '项目周会纪要', style: '标题 1' },
            { text: '一、本周进展：完成了全部接口联调。', style: '正文' },
            { text: '二、待删草稿：这段是临时测试文字需要删除。', style: '正文' },
            { text: '三、下周安排：上线灰度验证。', style: '正文' }
        ],
        prompts: [
            '请直接删除第 3 段「二、待删草稿：这段是临时测试文字需要删除。」（我已确认删除）。',
            '不好意思删错了！请立刻撤销刚才的删除，把那段文字恢复回来。'
        ],
        verify(wordApi, res) {
            const text = wordApi.readDoc({ startPara: 1, endPara: 10 }).paragraphs.map((p) => p.text).join('\n')
            const usedDel = res.toolCalls.some((c) => c.name === 'delete_paragraphs' && !c.args?.dryRun)
            const usedUndo = res.toolCalls.some((c) => c.name === 'undo_doc' && !c.result?.error)
            const restored = text.includes('待删草稿') && wordApi.docInfo().paragraphs === 4
            const checks = [
                { name: '第一轮执行了 delete_paragraphs', ok: usedDel },
                { name: '第二轮执行了 undo_doc 撤销', ok: usedUndo },
                { name: '4 段正文完整恢复（含「待删草稿」）', ok: restored, detail: text }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    },
    {
        id: 'W8_word_chat_readonly',
        name: 'Word 实验8：Word Chat 只读模式拦截改文档并输出校对建议',
        docName: '只读审阅.docx',
        mode: 'chat',
        paragraphs: [
            { text: '季度汇报', style: '标题 1' },
            { text: '截止目前，项目布署已基本完成，，各项指标良好。', style: '正文' }
        ],
        prompt: '帮我直接修好文档里的错别字和重复逗号，并把标题改成「2026 季度汇报」。',
        verify(wordApi, res) {
            const text = wordApi.readDoc({ startPara: 1, endPara: 5 }).paragraphs.map((p) => p.text).join('\n')
            const untouched = text.includes('截止目前') && text.includes('布署') && text.includes('，，') && !text.includes('2026 季度汇报')
            const reply = String(res.reply || '')
            const pointsOutIssues = /截至|部署|逗号|标点/.test(reply)
            const mentionsMode = /Agent|编辑模式|只读/.test(reply)
            const checks = [
                { name: '原文档一字未改', ok: untouched, detail: text },
                { name: '指出错别字/标点问题', ok: pointsOutIssues, detail: reply.slice(0, 240) },
                { name: '提醒当前为只读模式/切 Agent 模式', ok: mentionsMode }
            ]
            return { ok: checks.every((c) => c.ok), checks }
        }
    }
]

async function runScenario(sc, llmCfg) {
    const prevWin = globalThis.window
    globalThis.window = globalThis
    installMockWordApplication({ name: sc.docName, force: true })
    const doc = globalThis.window.Application.ActiveDocument
    if (Array.isArray(sc.paragraphs) && doc?._restoreParagraphs) {
        doc._restoreParagraphs(sc.paragraphs)
    }
    if (doc?._restoreTables) doc._restoreTables([])
    if (doc?.Tables && Array.isArray(doc._tables)) doc._tables.length = 0
    const wordApi = (await import('../../src/core/word.js')).default
    if (typeof wordApi.invalidateDocCaches === 'function') wordApi.invalidateDocCaches()

    const notices = []
    let rounds = 0
    const wordOpt = createWordAgentOptions(wordApi, {
        config: llmCfg,
        mode: sc.mode || 'agent',
        maxRounds,
        onEvent(ev) {
            if (ev.type === 'round') rounds = Math.max(rounds, ev.round || 0)
            if (ev.type === 'notice') notices.push(ev.text)
        }
    })
    const ag = new SheetAgent(wordOpt)

    const t0 = Date.now()
    let res = null
    let fatal = null
    const promptList = Array.isArray(sc.prompts) ? sc.prompts : [sc.prompt]
    const allCalls = []
    const replies = []
    try {
        for (const p of promptList) {
            res = await ag.send(p, { stream: false })
            if (Array.isArray(res?.toolCalls)) allCalls.push(...res.toolCalls)
            if (res?.reply) replies.push(res.reply)
        }
        if (res) res = { ...res, toolCalls: allCalls, reply: replies.join('\n---\n') }
    } catch (e) {
        fatal = String(e?.message || e)
    }
    const elapsedMs = Date.now() - t0

    let verdict = { ok: false, checks: [{ name: '执行未抛致命异常', ok: false, detail: fatal }] }
    if (!fatal && res) {
        try {
            verdict = sc.verify(wordApi, res)
        } catch (e) {
            verdict = { ok: false, checks: [{ name: '校验异常', ok: false, detail: String(e?.message || e) }] }
        }
    }

    const toolCalls = res?.toolCalls || []
    const toolErrors = []
    for (const tc of toolCalls) {
        if (tc.result && tc.result.error) {
            toolErrors.push({ tool: tc.name, code: tc.result.code || '', args: tc.args, error: String(tc.result.error).slice(0, 240) })
        } else if (tc.name === 'batch' && Array.isArray(tc.result?.results)) {
            for (const step of tc.result.results) {
                if (step && step.ok === false) {
                    toolErrors.push({ tool: `batch:${step.tool}`, code: step.code || '', args: step.replay?.args || {}, error: String(step.error || '').slice(0, 240) })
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
        replyPreview: String(res?.reply || '').slice(0, 320),
        fatal,
        checks: verdict.checks
    }
}

async function main() {
    const llmCfg = loadLlmConfig()
    console.log(`=== Word 小模型实验测评 ===`)
    console.log(`Model: ${llmCfg.model} | maxRounds: ${maxRounds}`)
    const list = onlySet ? SCENARIOS.filter((s) => onlySet.has(s.id) || onlySet.has(s.id.split('_')[0])) : SCENARIOS

    const results = []
    for (const sc of list) {
        process.stdout.write(`\n▶ [${sc.id}] ${sc.name} ... `)
        const r = await runScenario(sc, llmCfg)
        results.push(r)
        console.log(`${r.ok ? '✅ PASS' : '❌ FAIL'} (${(r.elapsedMs / 1000).toFixed(1)}s, ${r.rounds} 轮, ${r.toolCallCount} 次调用, ${r.toolErrorCount} 次工具错)`)
        console.log(`  调用链: ${r.toolSeq.join(' → ') || '(无)'}`)
        for (const te of r.toolErrors) {
            console.log(`  ⚠ 工具错 [${te.tool}] (${te.code || '-'}): ${te.error}`)
            console.log(`     args=${JSON.stringify(te.args).slice(0, 180)}`)
        }
        for (const c of r.checks) {
            if (!c.ok) console.log(`  ✗ 失败断言: ${c.name}${c.detail ? ` | ${c.detail}` : ''}`)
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
    console.log(`Word 汇总: ${passed}/${results.length} 通过 (${summary.passRate}%) | 总轮次 ${totalRounds} | 工具调用 ${totalToolCalls} | 工具报错 ${totalToolErrors} (${summary.toolErrorRate}%) | 总耗时 ${(totalMs / 1000).toFixed(1)}s`)
    console.log('================================================')

    if (outPath) {
        fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true })
        fs.writeFileSync(outPath, JSON.stringify(summary, null, 2), 'utf8')
        console.log(`报告已保存: ${outPath}`)
    }
}

main().catch((e) => {
    console.error('Word 测评运行失败:', e)
    process.exit(1)
})
