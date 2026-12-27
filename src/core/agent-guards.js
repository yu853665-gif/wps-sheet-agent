/**
 * agent-guards.js —— Agent 幻觉拦截、回执一致性对账、结果摘要与错误分类
 *
 * 从 agent.js 拆出（无环 DAG 纯函数模块，被 agent.js 与 agent-compaction.js 共用）。
 */

/**
 * 兜底截断：头尾各留一段。
 *
 * 只在「整段没有标点」时才会走到这里。只留开头会丢掉最后补的约束，
 * 所以尾部也留一块。
 * @param {string} s 已清洗的文本
 * @param {number} max 上限
 */
export function hardCut(s, max) {
    const head = Math.max(20, Math.round(max * 0.65))
    const tail = Math.max(10, max - head - 1)
    return `${s.slice(0, head)}…${s.slice(-tail)}`
}

/** 幻觉执行检测正则（供 send() 与单元测试复用）。 */
const WRITE_ASK_RE = /(恢复|还原|回退|撤销|删除|删掉|新建|建一张|写入|修改|修复|填充|填槽|填写|排序|去重|筛选导出|导出到|美化|排版|加粗|冻结|画图|柱状图|折线图|饼图|透视表|清空|替换|转成数值|转为.*数值|插入|添加批注|加批注|开启修订|生成目录|插目录|测评|测试|实测|执行|运行|跑一下|跑一轮|跑一遍|做个|制定|制订|演练|联动|继续|重跑|重测|再测|没测|啥也没)/
const ANALYSIS_ASK_RE = /(汇总|统计|核对|对比|检查|分析)/
const ACTION_ASK_RE = new RegExp(`${WRITE_ASK_RE.source}|${ANALYSIS_ASK_RE.source}`)
const READONLY_INTENT_RE = /(不要改|别改|不要修改|别修改|只读|仅查看|只看看|不要动表|不要动文档|别动原)/
const CLAIM_DONE_RE = /(已完成|已恢复|已还原|已撤销|已删除|已写入|已修改|已修复|已创建|已新建|已填充|已填写|已排序|已去重|已清空|已替换|已美化|已排版|已冻结|已导出|已生成|已插入|已添加|已清理|创建成功|写入成功|实测完成|测评完成|全部通过|任务完成|原样恢复|原样还原|✅)/
const STRONG_FAKE_CLAIM_RE = /(测评完成|实测完成|任务完成|全部通过|链路.*通过|测试痕迹已清理|本轮实际执行记录|工具真实回执|这次是真跑了|创建成功|写入成功|筛选完成|导出完成)/
const FAKE_TOOL_NAME_RE = /\b(filter_to_sheet|write_range|manage_sheet|fill_formula|audit_range|profile_range|analyze_sheet|manage_chart|manage_image|create_pivot|restore_backup|cleanup_backups|batch|insert_text|replace_paragraph|format_paragraphs|format_thesis|insert_toc)\b/
const FAKE_TOOL_DONE_RE = /(✅|✓|成功|完成|已通过|已创建|已写入|已删除|已清理|已恢复|已修改|已导出)/
const CLAIM_NEGATION_RE = /(?:未|没有|没能|无法|未能|暂未|不要|无需|并未)$/

/**
 * 收集本轮所有成功执行的工具调用（自动展开 batch 内 ok !== false 的子步骤）。
 * @param {Array<{ name?: string, args?: object, result?: object }>} allToolCalls
 * @returns {Array<{ name: string, args: object, result: object }>}
 */
function collectSucceededToolCalls(allToolCalls) {
    const out = []
    for (const tc of allToolCalls) {
        if (!tc || !tc.name || isFailedResult(tc.result)) continue
        if (tc.name === 'batch' && Array.isArray(tc.result?.results)) {
            for (const step of tc.result.results) {
                if (!step || typeof step !== 'object' || step.ok === false) continue
                const sn = step.tool || step.name || ''
                const sr = step.data !== undefined ? step.data : (step.result || {})
                const sa = step.args || step.replay?.args || {}
                if (sn && !isFailedResult(sr)) {
                    out.push({ name: sn, args: sa, result: sr })
                }
            }
            continue
        }
        out.push({ name: tc.name, args: tc.args || {}, result: tc.result || {} })
    }
    return out
}

const CLAIM_ALIGNMENT_RULES = [
    {
        id: 'chart',
        re: /((?:已创建|已生成|已插入|已绘制|已画好?).{0,10}(?:柱状图|折线图|饼图|条形图|散点图|图表))/g,
        matchTool: (c) => c.name === 'manage_chart' && !['list', 'inspect'].includes(String(c.args?.action || 'create').toLowerCase())
    },
    {
        id: 'pivot',
        re: /((?:已创建|已生成|已插入).{0,10}透视表)/g,
        matchTool: (c) => c.name === 'create_pivot'
    },
    {
        id: 'restore',
        re: /((?:已恢复|已还原|已回退|原样恢复|原样还原))/g,
        matchTool: (c) => c.name === 'restore_backup' || c.name === 'undo_doc'
    },
    {
        id: 'delete_sheet',
        re: /((?:已删除|已删掉).{0,10}工作表)/g,
        matchTool: (c) => (c.name === 'manage_sheet' && String(c.args?.action || '').toLowerCase() === 'delete') ||
            (c.name === 'cleanup_backups' && c.args?.dryRun === false)
    },
    {
        id: 'toc',
        re: /((?:已生成|已插入|已更新|已刷新).{0,8}目录)/g,
        matchTool: (c) => c.name === 'insert_toc' && !['inspect', 'status'].includes(String(c.args?.action || 'insert').toLowerCase())
    },
    {
        id: 'comment',
        re: /((?:已添加|已插入|已删除).{0,8}批注)/g,
        matchTool: (c) => c.name === 'manage_comments' && String(c.args?.action || 'list').toLowerCase() !== 'list'
    },
    {
        id: 'track_changes',
        re: /((?:已开启|已关闭|已接受|已拒绝).{0,8}修订)/g,
        matchTool: (c) => c.name === 'track_changes' && String(c.args?.action || 'status').toLowerCase() !== 'status'
    },
    {
        id: 'sort',
        re: /((?:已完成|已按.{0,8})(?:排序|升序|降序))/g,
        matchTool: (c) => c.name === 'sort_range'
    },
    {
        id: 'dedupe',
        re: /((?:已去重|已删除重复|去重完成))/g,
        matchTool: (c) => c.name === 'remove_duplicates' || (c.name === 'filter_to_sheet' && Boolean(c.args?.dedupeBy))
    }
]

/**
 * 检测模型是否「未调用有效工具却口头宣称已执行/已完成」，或「宣称的具体操作与实际成功调用的工具不符」。
 *
 * 三条触发通道：
 *   1) 零工具强特征（不依赖 userInput 措辞）：本轮 0 次工具调用，但回复声称「测评完成/全部通过/
 *      工具真实回执/这次是真跑了」或点名具体工具名并配完成标志（防小模型少样本模仿「空气交卷」）；
 *   2) 宣称对象与实际成功工具对齐：即使本轮调用过其他写工具，若回复宣称「已创建柱状图/已删除工作表/
 *      已还原/已生成目录」等具体动作但对应工具未成功执行，同样拦截；
 *   3) 明确动作诉求：用户要求动表/测评/恢复，而本轮无任何有效写入却宣称已完成/已恢复。
 *      注意：纯分析/检查/统计诉求（未含明确写入词）且本轮已有成功只读工具调用时，免检防误报。
 *
 * @param {object} opt
 * @returns {{ hallucinated: boolean, strong: boolean, zeroTools: boolean, unmatchedClaims?: string[] }}
 */
export function detectHallucinatedExecution(opt = {}) {
    const readOnly = !!opt.readOnly
    const userInput = String(opt.userInput || '')
    const finalReply = String(opt.finalReply || '')
    const allToolCalls = Array.isArray(opt.allToolCalls) ? opt.allToolCalls : []
    const hasAnySuccessfulWrite = !!opt.hasAnySuccessfulWrite
    const hasAnySuccessfulTool = allToolCalls.some((c) => c && !c.error)
    const zeroTools = allToolCalls.length === 0

    if (readOnly || !finalReply.trim() || READONLY_INTENT_RE.test(userInput)) {
        return { hallucinated: false, strong: false, zeroTools }
    }
    if (zeroTools) {
        const strongClaim = STRONG_FAKE_CLAIM_RE.test(finalReply) ||
            (FAKE_TOOL_NAME_RE.test(finalReply) && FAKE_TOOL_DONE_RE.test(finalReply))
        if (strongClaim) {
            return { hallucinated: true, strong: true, zeroTools: true }
        }
    }
    // 纯分析/检查/统计诉求且本轮确实成功调过只读工具 → 不再因缺少写操作误报幻觉
    const isWriteAsk = WRITE_ASK_RE.test(userInput)
    const isAnalysisOnly = !isWriteAsk && ANALYSIS_ASK_RE.test(userInput)
    if (isAnalysisOnly && hasAnySuccessfulTool) {
        return { hallucinated: false, strong: false, zeroTools }
    }
    // 宣称对象与实际成功调用工具逐项对齐（跳过否定语境，如「未创建图表」）
    const succeeded = collectSucceededToolCalls(allToolCalls)
    const unmatchedClaims = []
    for (const rule of CLAIM_ALIGNMENT_RULES) {
        rule.re.lastIndex = 0
        let matchedPhrase = ''
        let m
        while ((m = rule.re.exec(finalReply)) !== null) {
            const prefix = finalReply.slice(Math.max(0, m.index - 6), m.index)
            if (CLAIM_NEGATION_RE.test(prefix)) continue
            matchedPhrase = m[1]
            break
        }
        if (matchedPhrase && !succeeded.some((c) => rule.matchTool(c))) {
            unmatchedClaims.push(matchedPhrase)
        }
    }
    if (unmatchedClaims.length) {
        return { hallucinated: true, strong: false, zeroTools, unmatchedClaims }
    }
    if (!hasAnySuccessfulWrite && ACTION_ASK_RE.test(userInput) && CLAIM_DONE_RE.test(finalReply)) {
        return { hallucinated: true, strong: false, zeroTools }
    }
    return { hallucinated: false, strong: false, zeroTools }
}

/**
 * 回执一致性校验：检查最终答复是否与本轮工具的真实回执自相矛盾（如把「0 处一致，1 处没比对」
 * 包装成「已核验一致」，或忽略 restore_backup 的动态公式丢失告警）。
 *
 * @param {object} opt
 * @returns {Array<{ tool: string, issue: string, note: string }>}
 */
export function detectReceiptContradictions(opt = {}) {
    const finalReply = String(opt.finalReply || '')
    const allToolCalls = Array.isArray(opt.allToolCalls) ? opt.allToolCalls : []
    if (!finalReply.trim() || !allToolCalls.length) return []
    const out = []

    const claimOkRe = /(结论与数据一致|与数据一致|已核验|核验通过|校验通过|核对一致|全部一致|验证通过|无误)/
    const caveatRe = /(没比对|未比对|跳过|skipped|不一致|未核验|无法比对|0\s*处一致|部分一致|待复核)/
    const checkOne = (name, r) => {
        if (!r || typeof r !== 'object' || r.error) return
        if (name === 'verify_text_claims') {
            const unverified = r.unverified === true ||
                (Number(r.verifiedCount) === 0 && (Number(r.skippedCount) > 0 || Number(r.needsReviewCount) > 0)) ||
                Number(r.mismatchCount) > 0
            if (unverified && claimOkRe.test(finalReply) && !caveatRe.test(finalReply)) {
                const detail = String(r.warning || r.note || `${r.verifiedCount ?? 0} 处一致，${r.skippedCount ?? 0} 处没比对`).slice(0, 140)
                out.push({
                    tool: 'verify_text_claims',
                    issue: 'overclaim_verified',
                    note: `\`verify_text_claims\`（${r.sheet ? `${r.sheet}!` : ''}${r.address || ''}）实际回执为「${detail}」，并非已核验一致。`
                })
            }
        } else if (name === 'restore_backup') {
            if ((r.dynamicLost === true || r.formulaWarning) && !/(静态|公式丢失|联动丢失|降级|未保留|formulaWarning)/.test(finalReply)) {
                out.push({
                    tool: 'restore_backup',
                    issue: 'omitted_dynamic_loss',
                    note: String(r.formulaWarning || 'restore_backup 未能完整保留源表原有公式/动态联动，请核对。').slice(0, 180)
                })
            }
        }
    }
    for (const tc of allToolCalls) {
        if (!tc || !tc.result || typeof tc.result !== 'object' || tc.result.error) continue
        if (tc.name === 'batch' && Array.isArray(tc.result.results)) {
            for (const step of tc.result.results) {
                if (!step || typeof step !== 'object' || step.ok === false) continue
                const sn = step.tool || step.name || ''
                const sr = step.data !== undefined ? step.data : step.result
                if (sn) checkOne(sn, sr)
            }
        } else {
            checkOne(tc.name, tc.result)
        }
    }
    return out
}


/**
 * 把工具结果压成一行摘要。
 *
 * 为什么不能只写「（早期工具结果已省略）」：
 * 模型看到那句就等于「前面的上下文没了」，于是重新去读一遍同样的区域、
 * 或者干脆说「没有之前的对话内容」。保留「读了哪里、写了多少格、有没有错」
 * 这几个关键事实，模型才能接着干。
 *
 * @param {string} name 工具名
 * @param {object} result 原始结果对象
 * @returns {string}
 */
export function summarizeToolResult(name, result) {
    if (!result || typeof result !== 'object') return ''
    const bits = []

    // batch 的结论是「几步成几步败」，不是某一格的 affected
    if (name === 'batch' && Array.isArray(result.results)) {
        const bad = result.results.filter((r) => !r.ok)
        // total 是计划步数，可能大于实际执行步数（中途停了）
        const total = Number(result.total) || result.results.length
        bits.push(`${total} 步 / 实际执行 ${result.results.length} / ${result.ok || 0} 成功` +
            (bad.length ? ` / ${bad.length} 失败（第 ${bad[0].step} 步 ${bad[0].tool}：${String(bad[0].error || '').slice(0, 60)}）` : ''))
        if (result.transaction) {
            if (result.transaction.enabled === false) {
                bits.push('未开启事务')
            } else {
                const txTag = result.transaction.mode === 'full' ? '全量事务' : '事务'
                bits.push(`${txTag}${result.transaction.rolledBack ? '已回滚' : '未回滚'}`)
                // 格式/筛选类步骤抓不到快照，必须让用户知道「回滚也没全回来」
                if (Array.isArray(result.transaction.uncoveredSteps) && result.transaction.uncoveredSteps.length) {
                    bits.push(`${result.transaction.uncoveredSteps.length} 步不在回滚范围`)
                }
            }
        } else if (typeof result.rolledBack === 'boolean') {
            bits.push(result.rolledBack ? '已回滚' : (result.docUnchanged ? '文档未改动' : '未回滚'))
        }
        if (result.stoppedAtStep) bits.push(`停在第 ${result.stoppedAtStep} 步`)
        if (result.error) bits.push(`错误=${String(result.error).slice(0, 100)}`)
        else if (result.transaction?.uncoveredNote) bits.push(String(result.transaction.uncoveredNote).slice(0, 100))
        return bits.join('，')
    }

    const keys = ['sheet', 'address', 'columns', 'valuePreview', 'rows', 'cols', 'totalRows', 'affected', 'filled',
        'formulasFrozen', 'verified', 'verifiedCount', 'skippedCount', 'mismatchCount',
        'dynamicFormulasRestored', 'dynamicLost', 'tiedRows', 'cells', 'createdSheet', 'sorted',
        'hiddenRows', 'converted', 'deleted', 'deletedWords', 'chartName', 'chartType', 'imageName', 'imagesCount', 'outputPath', 'exported', 'pivotName', 'mode',
        'sheetCount', 'sheetsCreated', 'sheetsUpdated', 'totalWrittenRows', 'deduped',
        'paragraphsAdded', 'tableIndex', 'heading', 'formatted', 'headingsCount', 'tocCount', 'breakType',
        'restoredParagraphs', 'rolledBack', 'issueCount', 'totalHits',
        'shiftDelta', 'tocEntriesDelta', 'appliedSteps', 'stoppedAtStep', 'sectionsCount', 'promotedHeadings',
        'tablesStyled', 'skippedCells', 'docUnchanged',
        'userBookmarksCount', 'internalTocBookmarksCount', 'userHyperlinksCount', 'internalTocHyperlinksCount',
        'footnotesAffected', 'commentsAffected', 'pageBreaksAffected',
        'estimatedPages', 'wordCount', 'totalChars']
    for (const k of keys) {
        if (result[k] === undefined) continue
        const v = result[k]
        if (Array.isArray(v)) bits.push(`${k}=[${v.slice(0, 8).join(',')}${v.length > 8 ? '…' : ''}]`)
        else bits.push(`${k}=${v}`)
    }
    if (result.insertedRange && Number.isFinite(result.insertedRange.startPara)) {
        const ir = result.insertedRange
        bits.push(`insertedRange=P${ir.startPara}${ir.endPara && ir.endPara !== ir.startPara ? `-P${ir.endPara}` : ''}`)
    }
    if (result.neighbors && (result.neighbors.before || result.neighbors.after)) {
        const nb = []
        if (result.neighbors.before) nb.push(`前:P${result.neighbors.before.index}`)
        if (result.neighbors.after) nb.push(`后:P${result.neighbors.after.index}`)
        if (nb.length) bits.push(`neighbors=[${nb.join('/')}]`)
    }
    if (result.headingSkipWarning) bits.push(String(result.headingSkipWarning).slice(0, 100))
    if (result.shiftWarning) bits.push(String(result.shiftWarning).slice(0, 100))
    if (result.error) bits.push(`错误=${String(result.error).slice(0, 100)}`)
    else if (result.formulaWarning) bits.push(String(result.formulaWarning).slice(0, 120))
    else if (result.warning) bits.push(String(result.warning).slice(0, 120))
    // 跨簿警告比 note 重要：写错文件是不可逆的，摘要里必须露出来
    else if (result.bookWarning) bits.push(String(result.bookWarning).slice(0, 100))
    else if (result.empty) bits.push('空表（无已用内容）')
    else if (result.note) bits.push(String(result.note).slice(0, 100))
    return bits.join('，')
}

/**
 * 把一次写类调用说成人话，用于「轮次用完」的收尾。
 *
 * 以前这里贴的是 `${name}(${JSON.stringify(args).slice(0,40)})` ——
 * 用户看到的是半截 JSON，既不知道改了哪张表，也不知道改成了什么。
 *
 * @param {{name:string,args:object,result:object}} t 一次工具调用
 * @returns {string} 如「写入 学院统计!C2:C6（5 格）」
 */
export function describeChange(t) {
    const a = t.args || {}
    const r = t.result || {}
    const where = String(a.address || a.target || a.name || '')
    const n = (v) => (Number.isFinite(v) ? v : '?')
    const fmtDocDelta = (d) => (d && typeof d === 'object'
        ? ` [段${d.paragraphs}/标题${d.headings}/目录${d.tocCount}]`
        : '')
    switch (t.name) {
        case 'manage_sheet':
            if (String(a.action || '').toLowerCase() === 'add') return `新建表「${r.name || a.name || ''}」`
            if (String(a.action || '').toLowerCase() === 'delete') return `删除表「${a.name || ''}」`
            if (String(a.action || '').toLowerCase() === 'rename') return `重命名表「${a.name || ''}」→「${a.newName || ''}」`
            return '整理工作表'
        case 'write_range': return r.sheets
            ? `广播写入 ${r.sheets} 张表 ${where}（${n(r.written?.cells)} 格）`
            : `写入 ${where}（${n(r.affected)} 格）`
        case 'analyze_sheet': return `分析 ${n(r.done)} 张表并写入结果（${n(r.totalRows)} 行）`
        case 'audit_range': return r.sheets && r.sheets > 1 ? `体检 ${r.sheets} 张表` : `体检 ${where || '区域'}`
        case 'list_sheets': return a.blocks ? '查看已写块' : '查看工作表'
        case 'set_formula': return `设公式 ${where}`
        case 'clear_range': return `清空 ${where || '区域'}`
        case 'coerce_numbers': return `转数值 ${where || '区域'}`
        case 'auto_fit': return `自适应列宽/行高 ${where || '当前表'}`
        case 'freeze_panes': return `冻结窗格 ${a.cell || where || ''}`.trim()
        case 'recalculate': return '重算公式'
        case 'restore_backup': return `恢复备份「${a.backup || a.sheet || a.name || ''}」`
        case 'cleanup_backups': return '清理备份工作表'
        case 'fill_formula': return `填充公式 ${where}（${n(r.filled)} 格）`
        case 'fill_series': return `填充序列 ${where}（${n(r.cells)} 格）`
        case 'paste_values': return `固化公式 ${where}`
        case 'format_range': return `设置格式 ${where}`
        case 'sort_range': return `排序 ${where}`
        case 'remove_duplicates': return `去重 ${where}`
        case 'insert_delete': return `${a.action === 'delete' ? '删除' : '插入'}${a.axis === 'col' ? '列' : '行'} ${where}`
        case 'filter_to_sheet': return `筛选导出到「${a.target || ''}」`
        case 'replace_cells': return `替换 ${where}（${n(r.replaced)} 处）`
        case 'copy_range': return `复制 ${a.from || ''} → ${a.to || ''}`
        case 'merge_cells': return `合并 ${where}`
        case 'manage_chart': {
            const cAct = String(a.action || '').toLowerCase()
            if (cAct === 'delete') return `删除图表「${r.chartName || a.name || ''}」`
            if (cAct === 'update') return `修改图表「${r.chartName || a.name || ''}」`
            if (cAct === 'export') return `导出图表「${r.chartName || a.name || ''}」→ ${r.outputPath || a.outputPath || ''}`
            if (cAct === 'list') return `查看图表`
            return `创建${r.chartTypeLabel || '图表'}「${r.title || r.chartName || where}」`
        }
        case 'manage_image': {
            const iAct = String(a.action || (a.path ? 'insert' : 'list')).toLowerCase()
            if (iAct === 'delete') return a.all ? `清空图片（${n(r.deletedCount)} 张）` : `删除图片「${r.imageName || a.name || ''}」`
            if (iAct === 'update') return `调整图片「${r.imageName || a.name || ''}」`
            if (iAct === 'export_range') return `导出区域图片 ${where} → ${r.outputPath || a.outputPath || ''}`
            if (iAct === 'list') return `查看图片（${n(r.count)} 张）`
            return `插入图片「${r.imageName || a.name || ''}」`
        }
        case 'create_pivot': return `生成透视表「${r.pivotName || r.sheet || ''}」（${r.mode || 'auto'}）`
        case 'set_filter': return `${a.on === false ? '关闭筛选' : '设置筛选'} ${where || '当前表'}`
        case 'spec': return `口径管理（${a.action || 'list'}${a.name ? `「${a.name}」` : ''}）`
        case 'link_formulas': return `跨表联动公式 ${where || a.target || ''}`.trim()
        case 'word_bridge': return `跨应用联动 Word（${a.action || 'status'}）`
        case 'insert_text': return `插入 ${n(r.paragraphsAdded)} 段正文${fmtDocDelta(r.docDelta)}`
        case 'replace_paragraph': return `改写第 ${n(a.index || r.index)} 段${fmtDocDelta(r.docDelta)}`
        case 'replace_range': return `范围替换 [${n(a.start ?? r.startPos)}-${n(a.end ?? r.endPos)}]`
        case 'replace_doc_text': return `${a.dryRun ? '预览替换' : '替换'}「${a.find || ''}」（${n(r.replaced)} 处）`
        case 'delete_paragraphs': return `${a.dryRun ? '预览删除' : '删除'}段落（${n(r.deleted ?? r.wouldDelete)} 段）${fmtDocDelta(r.docDelta)}`
        case 'insert_heading': return `插入标题「${a.text || ''}」${fmtDocDelta(r.docDelta)}`
        case 'smart_fill_field': return `${a.dryRun ? '预览填槽' : '智能填写'}模板字段（${n(r.filled)}/${n(r.total)}）`
        case 'manage_lists': {
            const act = String(a.action || 'list').toLowerCase()
            const label = act === 'apply'
                ? `应用自动编号${a.listType ? `(${a.listType})` : ''}`
                : (act === 'remove' ? '移除自动编号' : '查看列表')
            const cnt = act === 'list'
                ? (Array.isArray(r.runs) ? `（${r.runs.length} 组）` : '')
                : (Number.isFinite(r.affected) ? `（${r.affected} 段）` : '')
            return `列表：${label}${cnt}${fmtDocDelta(r.docDelta)}`
        }
        case 'insert_word_table': return `插入 Word 表格（${n(r.rows)}×${n(r.cols)}）`
        case 'manage_word_table': return `表格编辑（${a.action || 'list'}${a.tableIndex ? ` 表${a.tableIndex}` : ''}）`
        case 'manage_doc': return a.action === 'stats' || a.action === 'word_count'
            ? `文档统计（${n(r.paragraphs)} 段 / ${n(r.words)} 字）`
            : `文档管理（${a.action || 'list_open'}）`
        case 'manage_bookmarks': return a.action === 'prune_toc'
            ? `清理孤立目录书签（${n(r.pruned)} 个）`
            : `书签（${a.action || 'list'}${a.name ? ` ${a.name}` : ''}）`
        case 'insert_image': return `插入图片`
        case 'manage_hyperlinks': return `超链接（${a.action || 'list'}）`
        case 'manage_notes': return `${a.type === 'endnote' ? '尾注' : '脚注'}（${a.action || 'list'}）`
        case 'manage_captions': return `题注（${a.action || 'list'}）`
        case 'format_paragraphs': return `排版 ${n(r.formatted)} 段`
        case 'format_text_range': return `行内格式（${n(r.formattedCount)} 处）`
        case 'copy_format': return `格式刷（${n(r.formatted)} 段）`
        case 'apply_doc_preset': return `${a.dryRun ? '预览预设' : '套用预设'}「${r.presetName || a.preset || ''}」`
        case 'format_thesis': return a.action === 'analyze' ? '论文结构与 GB/T 合规分析' : `${a.dryRun ? '预览论文排版' : '套用论文排版'}「${r.profileName || a.profile || ''}」`
        case 'set_page_setup': return `${a.getOnly || a.action === 'get' ? '读取' : (a.action === 'outline' ? '读取分节大纲' : '设置')}页面布局`
        case 'manage_header_footer': return a.action === 'outline' ? '读取分节大纲' : `${a.target === 'footer' ? '页脚' : '页眉'}（${a.action || 'set'}）`
        case 'get_section_outline': return `读取分节大纲（${n(r.sectionsCount)} 节）`
        case 'insert_break': return `插入${r.breakType === 'column' ? '分栏符' : (/^section/.test(String(r.breakType || '')) ? '分节符' : '分页符')}`
        case 'insert_toc': {
            const act = String(a.action || 'insert').toLowerCase()
            if (act === 'inspect' || act === 'status') return '检查目录与域状态'
            if (act === 'update_fields') return `刷新全文域（${n(r.fieldsCount)} 条）${fmtDocDelta(r.docDelta)}`
            if (act === 'remove') return `移除目录域（${n(r.removed)} 个）${fmtDocDelta(r.docDelta)}`
            const modeLabel = r.mode === 'updated_existing'
                ? '就地刷新'
                : (r.mode === 'replaced_existing' ? '替换重建' : (act === 'update' ? '更新' : '新建'))
            const ec = r.fieldsStatus && Array.isArray(r.fieldsStatus.tocs) && r.fieldsStatus.tocs[0]
                ? r.fieldsStatus.tocs[0].entryCount
                : undefined
            return `目录/域：${modeLabel}${Number.isFinite(ec) ? `（${ec} 条）` : ''}${fmtDocDelta(r.docDelta)}`
        }
        case 'proofread_doc': return a.autoFix ? `校对修复（${n(r.fixedCount)}/${n(r.issueCount)} 处）` : `中文校对（${n(r.issueCount)} 处问题）`
        case 'track_changes': return `修订模式（${a.action || 'status'}）`
        case 'manage_comments': return `批注（${a.action || 'list'}）`
        case 'undo_doc': return String(a.action || '').toLowerCase() === 'list'
            ? `查看撤销历史（${n(r.count)} 条）`
            : `撤销文档操作（还原 ${n(r.restoredParagraphs)} 段）`
        case 'pull_sheet_data': return `跨应用拉取表格数据（${a.address || where || '活动区域'}）`
        case 'batch': return `批量执行（${Array.isArray(a.operations) ? a.operations.length : n(r.executed)} 步${r.rolledBack ? '，已回滚' : ''}）`
        default: return where ? `${t.name} ${where}` : t.name
    }
}

/**
 * 连续失败多少次就收手。
 *
 * 真机上的典型卡死：模型认定「序号」是列名，可表头里根本没有这一列，
 * 于是 profile_range 报 ENOENT、它换个 aggs 再试、再报 ENOENT……
 * 每轮都换一点参数，所以「相同参数才拦」的规则一次都没触发，
 * 一直到第 10 轮还在同一句「找不到列」上打转。
 *
 * 3 次是权衡：真正的试探通常 1~2 次就能改对；连着 3 次全失败，
 * 说明它对这张表的理解是错的，再跑也不会自己变对。
 * 中间只要有一次成功就清零 —— 那只说明它在换路子。
 */
export const FAIL_STREAK_LIMIT = 3

/**
 * 这次调用算不算「失败」。
 *
 * batch 单独判：全失败才算失败。部分成功说明方向是对的，只是某一步参数不对。
 * 导出是为了单测 —— 这个判断错了会直接导致「该熔断时不停」或「一次误报就中止」。
 */
export function isFailedResult(r) {
    if (!r || typeof r !== 'object') return false
    if (r.error) return true
    if (r.rolledBack || r.transaction?.rolledBack) return true
    if (r.stopped === true && typeof r.failed === 'number' && r.failed > 0 && r.transaction?.enabled) return true
    if (typeof r.failed === 'number' && typeof r.ok === 'number') return r.failed > 0 && r.ok === 0
    return false
}

/**
 * 约束类措辞：这些句子决定「不能做什么」，比背景描述重要得多。
 *
 * 「注意不要用公式」这种句子一旦被截掉，模型就会用公式重做一遍 ——
 * 丢一句背景只是少点细节，丢一句约束等于换了个需求。
 */
export const CONSTRAINT_RE = /(不要|不准|禁用|别用|别动|别改|别删|必须|只能|一定要|务必|注意|除了|保留|至少|最多|去掉|避免|不能|禁止|失败|错误|未完成|无法)/

/**
 * 把一段正文压成一行摘要。
 *
 * 纪要里放原文是不行的：用户可能粘贴几千行数据，模型答复里常带 markdown 表格。
 * 这里先去掉代码块、表格竖线、行首标记，再按「句子的重要性」抽取 ——
 * 不是从两端硬切。
 *
 * @param {*} text
 * @param {number} max 最多保留多少字符
 * @returns {string}
 */
export function clipLine(text, max) {
    const s = String(text ?? '')
        .replace(/```[\s\S]*?```/g, '（含代码/表格块）')
        /*
         * 表格整块折叠。
         *
         * 只去竖线的话，一张 5 行的表会留下「专业 人数 计算机 7」这种碎片，
         * 既占字数又读不出结构 —— 摘要是「说了什么」，不是「表格长什么样」。
         */
        .replace(/(?:^[ \t]*\|[^\n]*(?:\n|$)){2,}/gm, '（表格）')
        .replace(/\|/g, ' ')
        // markdown 表格的分隔行（| --- | --- |）去掉竖线后剩一串 ---，单独清掉
        .replace(/(^|\s)-{2,}(?=\s|$)/g, ' ')
        /*
         * 只去成对的 ** 加粗标记，绝不能动单个 * 和反引号里的内容。
         * 公式 =B2*C2 里的 * 是乘号，当成 markdown 删掉会变成 =B2C2 ——
         * 模型照着这个摘要写回去，算出来的数就是错的。
         */
        .replace(/\*\*/g, '')
        .replace(/`/g, '')
        .replace(/^\s*[>#-]+\s*/gm, '')
        .replace(/\s+/g, ' ')
        .trim()
    if (s.length <= max) return s

    const parts = s.split(/(?<=[。！？；，!?;,\n])/).map((x) => x.trim()).filter(Boolean)
    if (parts.length <= 1) return hardCut(s, max)

    /*
     * 按分数挑句子，而不是按位置切。
     *
     * 用户的长消息结构往往是「背景 + 中间步骤 + 最后的约束」，
     * 从中间截一刀正好把最后的约束切掉。打分之后：
     *   首句（要干什么）+3、末句（最后的修正）+2、含约束词 +2、短句 +0.5。
     * 预算不够时先丢背景句，约束句留得住。
     */
    const scored = parts.map((p, i) => ({
        i,
        p,
        score: (i === 0 ? 3 : 0) +
            (i === parts.length - 1 ? 2 : 0) +
            (CONSTRAINT_RE.test(p) ? 2 : 0) +
            (p.length <= 24 ? 0.5 : 0)
    }))

    const chosen = []
    let used = 0
    for (const it of [...scored].sort((a, b) => b.score - a.score)) {
        if (used + it.p.length > max) continue
        chosen.push(it)
        used += it.p.length + 1
        if (used >= max * 0.92) break
    }
    if (!chosen.length) return hardCut(s, max)

    // 按原文顺序拼回去，跳过句用 … 标出
    chosen.sort((a, b) => a.i - b.i)
    let out = ''
    let prev = -1
    for (const it of chosen) {
        out += it.i === prev + 1 ? it.p : `…${it.p}`
        prev = it.i
    }
    return out.replace(/^…/, '').replace(/[，,]\s*$/, '')
}


/**
 * 这个错误能不能「原样重试」。
 *
 * 判据只有一条：参数不变、环境不变时结果会不会变。
 * 参数类（不认识的参数、尺寸越界、JSON 坏、表名不存在）→ 不会变，不可重试；
 * 传输类（超时、加载项断开、WPS 忙）→ 可能变，可重试。
 * 不区分的话，模型对「JSON 坏了」也会原样重试三次，真正的修法一次都没试。
 * @returns {boolean} true = 硬失败，不要原样重试
 */
export function isHardFailure(code, message) {
    const hardCodes = new Set([
        'EARGS', 'EARGSJSON', 'EARGS_TRUNCATED', 'ERANGE', 'ENOENT', 'EEXIST', 'EREF',
        'EUNSUPPORTED', 'EDUP', 'ESKIPPED', 'ENAME', 'EVALUE', 'ETOOL',
        // 数据形状错（三维/对象入格）：同一份参数重试永远还是错，必须改参数
        'ESHAPE', 'EARRAY'
    ])
    if (code && hardCodes.has(String(code).toUpperCase())) return true

    const text = String(message || '')
    // 传输层/瞬时故障：这些才值得重试
    if (/超时|timeout|连接已断开|not connected|ECONNRESET|ECONNREFUSED|忙|busy|请稍后/i.test(text)) return false
    if (/不认识参数|未知工具|非法单元格地址|不是合法 JSON|超出目标区域|不存在|已存在|无法定位区域|不支持/.test(text)) return true
    return false
}


/** 规范化 JSON 序列化：按对象键排序，确保「参数完全相同」判定不受字段顺序或空白影响。 */
export function canonicalJson(val) {
    if (val === null || typeof val !== 'object') return JSON.stringify(val)
    if (Array.isArray(val)) return `[${val.map(canonicalJson).join(',')}]`
    const keys = Object.keys(val).sort()
    return `{${keys.map((k) => `${JSON.stringify(k)}:${canonicalJson(val[k])}`).join(',')}}`
}

/**
 * 把 _plan() 返回的极简计划文本解析为结构化步骤清单（供前端进度卡片与断点续跑使用）。
 * @param {string} planText
 * @returns {Array<{ text: string, status: 'pending' }>}
 */
export function parsePlanSteps(planText) {
    const raw = String(planText || '').trim()
    if (!raw) return []
    const lines = raw
        .split(/\r?\n+/)
        .map((l) => l.trim())
        .filter(Boolean)
    const out = []
    for (const line of lines) {
        // 剥离常见编号/项目符号前缀：1. / 1、 / ① / - / * / • / 步骤1：
        const cleaned = line
            .replace(/^(?:[-*•·]|[\u2460-\u2473]|\d+[.、）)]|[(（]\d+[)）]|步骤\s*\d+\s*[:：.]?)\s*/, '')
            .trim()
        if (!cleaned || cleaned.length < 2) continue
        out.push({ text: cleaned.slice(0, 120), status: 'pending' })
        if (out.length >= 8) break
    }
    return out
}

const VERIFICATION_TOOLS = new Set([
    'verify_text_claims', 'reconcile', 'recheck', 'audit_range', 'audit_doc'
])

/**
 * 从本轮工具调用真值直接生成只读「工具事实回执」（前端渲染在回答上方，根治汇报夸大）。
 * @param {Array<{ name: string, args?: object, result?: object }>} toolCalls
 * @param {object} [opt]
 * @param {'sheet'|'word'} [opt.host='sheet']
 * @param {(name: string, args?: object) => boolean} [opt.isMutatingCall]
 * @param {string} [opt.finalReply='']
 */
export function buildTurnFactSummary(toolCalls, opt = {}) {
    const calls = Array.isArray(toolCalls) ? toolCalls : []
    const host = opt.host === 'word' ? 'word' : 'sheet'
    const mutFn = typeof opt.isMutatingCall === 'function' ? opt.isMutatingCall : () => false
    const finalReply = String(opt.finalReply || '')

    let totalCalls = 0
    let readCalls = 0
    let writeCalls = 0
    let failedCalls = 0
    const modifiedTargets = []
    const modSeen = new Set()
    const backups = []
    const backupSeen = new Set()
    const verifications = []
    const warnings = []
    const warnSeen = new Set()

    const pushWarn = (msg) => {
        const s = String(msg || '').replace(/\s+/g, ' ').trim().slice(0, 180)
        if (!s || warnSeen.has(s)) return
        warnSeen.add(s)
        warnings.push(s)
    }

    const pushBackup = (name) => {
        const s = String(name || '').trim()
        if (!s || backupSeen.has(s)) return
        backupSeen.add(s)
        backups.push(s)
    }

    const pushMod = (name, args, result) => {
        const a = args || {}
        const r = result || {}
        const label = describeChange({ name, args: a, result: r })
        const key = `${name}|${label}`
        if (modSeen.has(key)) return
        modSeen.add(key)
        if (host === 'sheet') {
            const cells = Number.isFinite(r.affected) ? r.affected
                : (Number.isFinite(r.filled) ? r.filled
                    : (Number.isFinite(r.written?.cells) ? r.written.cells
                        : (Number.isFinite(r.cells) ? r.cells : null)))
            const item = {
                tool: name,
                label,
                ...(r.sheet || a.sheet ? { sheet: String(r.sheet || a.sheet) } : {}),
                ...(r.address || a.address ? { address: String(r.address || a.address) } : {}),
                ...(cells !== null ? { cells } : {}),
                ...(Array.isArray(r.columns) && r.columns.length ? { columns: r.columns.slice(0, 8) } : {})
            }
            modifiedTargets.push(item)
        } else {
            modifiedTargets.push({ tool: name, label })
        }
    }

    const recordVerification = (name, args, r) => {
        if (!VERIFICATION_TOOLS.has(name) || !r || typeof r !== 'object' || r.error) return
        if (name === 'verify_text_claims') {
            const vc = Number(r.verifiedCount || 0)
            const sc = Number(r.skippedCount || 0)
            const mc = Number(r.mismatchCount || 0)
            const unv = r.unverified === true || (vc === 0 && (sc > 0 || Number(r.needsReviewCount || 0) > 0))
            const status = mc > 0 ? 'fail' : (unv ? 'unverified' : (sc > 0 ? 'warn' : 'ok'))
            const label = r.warning
                ? String(r.warning).slice(0, 140)
                : `verify_text_claims：${vc} 处一致${mc ? ` / ${mc} 处不符` : ''}${sc ? ` / ${sc} 处未比对` : ''}`
            verifications.push({ tool: name, status, label })
        } else if (name === 'reconcile') {
            const diffs = Number(r.diffCount ?? (Array.isArray(r.diffs) ? r.diffs.length : 0))
            const status = r.ok === false || diffs > 0 ? 'fail' : 'ok'
            verifications.push({
                tool: name,
                status,
                label: r.digest ? String(r.digest).slice(0, 140) : `reconcile：${status === 'ok' ? '对账一致' : `${diffs} 项差额`}`
            })
        } else if (name === 'recheck') {
            const status = r.ok === false ? 'fail' : 'ok'
            verifications.push({
                tool: name,
                status,
                label: r.digest ? String(r.digest).slice(0, 140) : `recheck：${status === 'ok' ? '全部通过' : '存在未通过项'}`
            })
        } else if (name === 'audit_range') {
            const issues = Number(r.issueCount ?? (Array.isArray(r.issues) ? r.issues.length : 0))
            const status = issues > 0 ? 'warn' : 'ok'
            verifications.push({
                tool: name,
                status,
                label: `audit_range${args?.address ? `(${args.address})` : ''}：${issues > 0 ? `${issues} 处问题` : '未检出问题'}`
            })
        } else if (name === 'audit_doc') {
            const issues = Number(r.issueCount || 0)
            const status = issues > 0 ? 'warn' : 'ok'
            verifications.push({
                tool: name,
                status,
                label: `audit_doc：${issues > 0 ? `${issues} 处问题` : '0 处问题'}`
            })
        }
    }

    const inspectOne = (name, args, result, fromBatch = false) => {
        const a = args || {}
        const r = result && typeof result === 'object' ? result : {}
        totalCalls++
        const failed = !!r.error || (fromBatch && r.ok === false)
        if (failed) {
            failedCalls++
            return
        }
        const mutated = mutFn(name, a)
        if (mutated) {
            writeCalls++
            pushMod(name, a, r)
        } else {
            readCalls++
        }
        if (r.backup && r.backup.sheet) pushBackup(r.backup.sheet)
        if (r.checkpointId) pushBackup(r.checkpointId)
        recordVerification(name, a, r)

        if (r.dynamicLost === true) pushWarn(r.formulaWarning || `${name}：未能完整保留动态公式/联动，已退化为静态值`)
        else if (r.formulaWarning) pushWarn(r.formulaWarning)
        if (r.headerWarning) pushWarn(r.headerWarning)
        if (r.bookWarning) pushWarn(r.bookWarning)
        if (r.warning && !VERIFICATION_TOOLS.has(name)) pushWarn(r.warning)
        if (r.headingSkipWarning) pushWarn(r.headingSkipWarning)
        if (r.shiftWarning) pushWarn(r.shiftWarning)
    }

    for (const tc of calls) {
        if (!tc || !tc.name) continue
        const r = tc.result && typeof tc.result === 'object' ? tc.result : {}
        if (tc.name === 'batch' && Array.isArray(r.results)) {
            if (r.transaction) {
                if (r.transaction.enabled === false) {
                    // 非事务批量：不视作回滚告警
                } else {
                    if (r.transaction.rolledBack) {
                        pushWarn(`batch ${r.transaction.mode === 'full' ? '全量' : ''}事务已回滚`)
                    }
                    if (r.transaction.uncoveredNote) pushWarn(r.transaction.uncoveredNote)
                }
            } else if (r.rolledBack) {
                pushWarn('batch 失败，前序改动已回滚')
            }
            for (const step of r.results) {
                if (!step) continue
                const sName = step.tool || ''
                const sArgs = step.args || step.replay?.args || {}
                if (step.ok === false) {
                    totalCalls++
                    failedCalls++
                } else {
                    inspectOne(sName, sArgs, step.result || {}, true)
                }
            }
            if (r.error) pushWarn(`batch：${r.error}`)
            continue
        }
        inspectOne(tc.name, tc.args || {}, r, false)
    }

    const contradictions = detectReceiptContradictions({ finalReply, allToolCalls: calls })
    const hasWrites = writeCalls > 0

    let severity = 'none'
    if (contradictions.length > 0 || failedCalls > 0 || verifications.some((v) => v.status === 'fail' || v.status === 'unverified')) {
        severity = 'danger'
    } else if (warnings.length > 0 || verifications.some((v) => v.status === 'warn')) {
        severity = 'warn'
    } else if (hasWrites || verifications.length > 0) {
        severity = 'ok'
    }

    return {
        host,
        totalCalls,
        readCalls,
        writeCalls,
        failedCalls,
        hasWrites,
        modifiedTargets,
        backups,
        verifications,
        warnings,
        contradictions,
        severity
    }
}

