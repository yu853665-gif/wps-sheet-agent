/**
 * agent.js —— 内置 Agent 主循环
 *
 * 职责：
 *  1. 组装系统提示（基础规则 + 按需加载的技能）
 *  2. 与 LLM 进行 function calling 往返，直到模型给出最终回答
 *  3. 全程用 ContextBudget 控制上下文占用不超过预算
 */

import { ContextBudget, estimateTokens, estimateAny, truncateToolResult, HARD_LIMIT, COMPACT_RATIO } from './budget.js'
import { matchSkills, renderSkills } from './skills.js'
import { createToolRunner, selectTools, READ_ONLY_TOOLS, TOOL_SCHEMAS, isMutatingCall, isDestructiveCall } from './tools.js'
import {
    chatCompletion, chatCompletionStream, extractToolCalls, extractReasoning,
    isReasoningModel, takeLimitNote
} from './llm.js'
import {
    isContextOverflowError, extractModelContextLimit, parseToolArgs, diagnoseArgs
} from './args-diag.js'
import {
    FactLedger, extractToolFacts, FACT_LEDGER_MAX_ENTRIES, FACT_LEDGER_CHARS
} from './fact-ledger.js'
import {
    FAIL_STREAK_LIMIT, CHANGE_TOOLS, CONSTRAINT_RE,
    detectHallucinatedExecution, detectReceiptContradictions,
    buildTurnFactSummary, parsePlanSteps,
    summarizeToolResult, describeChange, isFailedResult, isHardFailure,
    clipLine, hardCut, canonicalJson
} from './agent-guards.js'
import {
    TOOL_HISTORY_CHARS, MEMORY_SUMMARY_CHARS, toolHistoryTokens, toolHistoryTarget,
    briefCallArgs, toWireMessage, dedupeReads, microCompactToolHistory,
    shrinkToolHistory, buildRuleSummary
} from './agent-compaction.js'

export {
    detectHallucinatedExecution, detectReceiptContradictions,
    buildTurnFactSummary, parsePlanSteps,
    summarizeToolResult, isFailedResult, isHardFailure,
    toolHistoryTokens, toolHistoryTarget, briefCallArgs, toWireMessage,
    dedupeReads, microCompactToolHistory
}


export {
    isContextOverflowError, extractModelContextLimit, parseToolArgs, diagnoseArgs,
    FactLedger, extractToolFacts, FACT_LEDGER_MAX_ENTRIES, FACT_LEDGER_CHARS
}

/** 系统提示基础部分：高密度、零矛盾，且只点名常驻工具（按需工具由技能与函数清单协同提供）。 */
const BASE_SYSTEM_PROMPT = `你是 WPS 表格助手，直接改好当前打开的工作簿，别反过来教用户。

〔工具与首步直达〕
只调用函数清单里已提供的工具（专项工具按需加载）。表名、数据区、表头行与选区已在「当前工作簿」给出，严禁先盲目 read_range 摸底：
· 建新表/模拟数据：直接 batch 合并 manage_sheet(add) + write_range + fill_formula + format_range + auto_fit，表头须覆盖全部新增列；模拟数据须在表内或答复中标明「模拟数据」。
· 单表/多表合并统计：直接 profile_range({addresses:[…], groupBy:"…", aggs:[…]})，拿到结果直接 write_range；多表各算各的落块用 analyze_sheet({sheets:[…], groupBy:"…", aggs:[…], out:"J1"})，勿混用。
· 脏数据体检直接 audit_range；筛选提取/多表合并去重/一键拆 N 表/总表与分表动态联动直接一步 filter_to_sheet（支持 sources/splitBy/dedupeBy/sourceColumn 与 linkMode:"filter"/"vstack" 单格溢出联动），严禁用 SMALL(IF) 数组公式、多层 IFERROR 嵌套或 $2:$100000 跨表大范围公式！
· 仅两类必先 read_range：① 清空/删除/覆盖已有数据前确认目标区；② 公式异常时用 formula:true 读公式。写完公式看 settled（errorCount=0 且 storedAsText=0）即完成，勿重复 recalculate + read_range。

〔读取、统计与观察〕
1. 只用真实存在的表名与列；read_range 默认 12000 字符预算（maxChars 上限 40000），超限按 nextOffset 续读；有筛选默认只回可见行，全量核对传 visibleOnly:false。
2. 表内联动用公式，查数/汇总用 profile_range（支持 where、aggs: sum/count/avg/wavg/countif/sumif/avgif，旁注块用 exclude）。报人数看主键回执 keyRows/keyDistinct/duplicateRows，不等以 keyDistinct 为准并注明重复行数（别用 COUNTA 修正）。
3. 一次性纯数字计算（不支持单元格引用）用 calculate，多笔直接传 expressions 数组或把几十个 calculate 装进 batch，别心算。
4. 改结构或公式前可用 trace_formula({mode:"dependents"}) 查波及、lint_range 查隐患、read_format 查合并区、verify_text_claims 核对文字结论。

〔地址、多表与事务〕
1. 地址：A1 / A1:D20 / 跨表 Sheet2!A1（含空格加单引号），跨簿用 book 或 [簿]表!A1（勿混用冲突）。合并大标题表头用 header 写绝对行号（如 2）或 "merge+2" / "auto"。
2. 广播写多表：write_range({sheets:["行管","环工"], address:"J1", value:[…]})（{sheet} 自动替换，核对传 verify:true；查已写块用 list_sheets({blocks:true})）；统一多表口径先 spec({action:"define"}) 再引用。中间辅助表用完就删（manage_sheet）。
3. 多步合并 batch；需原子回滚传 transaction:true（含格式/结构自动升级全工作簿检查点，也可显式 "full"/"cells"）。写回执 truncated=true 时按 nextAddress 续写。

〔写入、公式与安全〕
1. 多行多列传二维数组；= 开头当文本传 asText:true；合并格写左上角。
2. 公式用半角符号与绝对引用（$A$2:$D$100）；批量填公式按列用 fill_formula（勿逐格 set_formula），末行汇总 address 指向汇总行勿自引用；占位符：{row} 行号、{cell} 完整地址、{colLetter} 仅列字母（须接行号，禁单写 =B{row}*{colLetter}）。按主键拼结果行用 VLOOKUP/INDEX+MATCH 勿手写多列并抽查一行。
3. 版式用 format_range / auto_fit / freeze_panes；「整理一下」这类模糊要求先 read_format，只做保守美化（数字格式/表头加粗/冻结/列宽），不擅改结构。
4. 真实数据严禁编造或篡改（用户明确要示例时可生成并标明「模拟数据」）；删表先不带 confirm 看影响再 confirm:true；_备份_* 只读，退回用 restore_backup，清理用 cleanup_backups。严禁未调工具口头声称已完成；答复简短准确（中文）。`

/** Chat 只读模式追加规则：禁止改表，仅做读取、统计、审计与问答。 */
const CHAT_MODE_PROMPT = `【当前处于 Chat 只读模式（重要覆盖规则）】
你现在只能读取、查询、统计分析、核对对账、查看格式与公式，**严格禁止**对工作簿做任何修改（不可写入单元格、不可设置公式、不可排序/去重/删改行列、不可修改格式、不可增删重命名工作表、不可还原备份）。
如果用户的问题只是咨询、解释、查数、核对或审查，请直接调用只读工具核实后给出清晰结论。
如果用户明确要求你修改表格数据、写入公式或调整排版：
1. 不要尝试写表，先用只读工具看清结构与数据；
2. 直接给出可复制使用的公式、操作步骤或建议方案；
3. 提醒用户在输入框左下角切换到「Agent 编辑模式」后即可由你自动执行。`


/**
 * 工具历史的安全上限（字符）。
 *
 * 这不是日常压缩线 —— 日常压不压由预算水位决定（默认上限的 80%，
 * 即 100K 配置在 80K token 时才开始压）。这里只是兜底：
 * 万一预算估算偏差、或单轮工具特别多，别让内存无限往上涨。
 */
/** 工具历史安全上限由 agent-compaction.js 提供。 */

/** 工具轮次默认上限。 */
export const DEFAULT_MAX_ROUNDS = 16

/**
 * 工具轮次硬上限。
 *
 * 用户可在面板里自定义（设置 → 最大工具轮数），但最多 100 轮：
 * 每一轮都要把整段历史重新发一遍，100 轮 × 十几万 token 的代价太高，
 * 而且绝大多数任务 20 轮内就结束了。
 */
export const MAX_ROUNDS_LIMIT = 100

/** 把轮次夹到合法范围。 */
function clampRounds(n) {
    const v = Math.floor(Number(n))
    if (!Number.isFinite(v) || v <= 0) return DEFAULT_MAX_ROUNDS
    return Math.min(MAX_ROUNDS_LIMIT, Math.max(1, v))
}

/** 会话纪要最多保留多少条操作记录。 */
const RECAP_MAX = 60
/**
 * 纪要正文最多多少字符（超出从最早的开始丢）。
 *
 * 纪要每轮都随系统提示重发，是常驻开销。原来 4000 字符 ≈ 4000 token，
 * 长任务里能占到常驻部分的一半 —— 而它只是「我做过什么」的提醒，
 * 压到 2800 字符仍然够用（大约 30 条操作）。
 */
const RECAP_CHARS = 2800

/**
 * 对话脉络最多保留多少轮。
 *
 * 和操作纪要（recap）是两件不同的事：
 *   recap —— 动过哪些格子（工具名、地址、结果数字）
 *   turns —— 聊了什么（用户要什么、我答了什么、几个操作）
 * 只有 recap 时，模型知道「我写过 A1」，却不知道「用户先要按专业分组、
 * 中途改口说不要公式」—— 于是自作主张回到第一版方案。这一层必须单独记。
 */
const TURN_MAX = 15

/** 单轮对话摘要的字符上限（用户诉求 + 结论，各截一段）。 */
const TURN_CHARS = 150

/** 对话脉络的总字符上限：超出从最早的一轮开始丢。 */
const TURNS_CHARS = 2200

/** 选区块的长度上限：它跟着每条消息走，不能把预算吃穿。 */
const SELECTION_BLOCK_CHARS = 700
/** 活跃技能 LRU 上限：随话题滑动保留最近命中的技能，避免无上限堆积。 */
const SKILL_LRU_MAX = 3
/** 会话结构化长期摘要的字符上限。 */
/**
 * 把「用户当前选区」渲染成提示词片段。
 *
 * 为什么放在用户消息里、而不是系统提示里：
 *   系统提示是常驻的（pinned），而选区每次发送都可能不一样；
 *   跟着这一条消息走，历史里也留得下「当时说的是哪一块」的依据，
 *   否则后续追问「这块改成红色」时模型只能靠猜。
 *
 * @param {object} sel selectionSnapshot() 的返回值
 * @returns {string} 无选区时返回空串
 */
export function buildSelectionBlock(sel) {
    if (!sel || !sel.address) return ''

    const where = `${sel.sheet ? `${sel.sheet}!` : ''}${sel.address}`
    const size = (sel.rows > 1 || sel.cols > 1)
        ? `${sel.rows} 行 × ${sel.cols} 列`
        : '单个单元格'
    const multi = sel.areas > 1 ? `，共 ${sel.areas} 个不相邻区域` : ''

    const lines = [`【用户当前选区】${where}（${size}${multi}）`]
    if (sel.hiddenRows) lines.push(`其中 ${sel.hiddenRows} 行处于筛选隐藏状态。`)

    const hasPreview = Array.isArray(sel.preview) && sel.preview.length > 0
    if (!hasPreview) {
        // 没预览就说明「为什么没预览」，否则模型会以为选区是空的
        if (sel.areas > 1 || sel.previewSkipped === 'multiArea') {
            lines.push('多区域未预读内容；需要时按区域分别读取。')
        } else if (sel.cells > 20000) {
            lines.push('区域较大，未预读内容；需要时用 read_range 读取。')
        }
    }

    const rows = Array.isArray(sel.preview) ? sel.preview : []
    if (rows.length) {
        lines.push('内容预览：')
        for (const row of rows.slice(0, 3)) {
            const cells = (row || []).map((v) => {
                if (v === null || v === undefined || v === '') return '∅'
                return String(v)
            }).join(' | ')
            lines.push(`  ${cells.slice(0, 160)}`)
        }
        if (sel.hasMoreRows) lines.push('  …（仅预览前几行）')
    }

    lines.push('用户说「这里 / 这些 / 这块 / 选中」时，默认指上述选区。')

    const text = lines.join('\n')
    return text.length > SELECTION_BLOCK_CHARS
        ? `${text.slice(0, SELECTION_BLOCK_CHARS)}…`
        : text
}

/** 轻量读取当前工作簿状态摘要（用于熔断/中止回执，避免只说「未回滚」却不说明当前表状态）。 */
function buildSheetStateSummary(sheetApi) {
    if (!sheetApi || typeof sheetApi.workbookInfo !== 'function') return null
    try {
        const info = sheetApi.workbookInfo()
        if (!info || info.open === false) return null
        const sheets = Array.isArray(info.sheets) ? info.sheets : []
        return {
            kind: 'sheet',
            name: info.name || '未命名工作簿',
            activeSheet: info.activeSheet || '',
            sheetsCount: sheets.length,
            sheets: sheets.slice(0, 8),
            backupsCount: Number(info.backupCount) || 0
        }
    } catch {
        return null
    }
}

export class SheetAgent {
    /**
     * @param {object} opt
     * @param {object} opt.sheetApi 表格操作层
     * @param {object} [opt.config] LLM 配置
     * @param {number} [opt.limit] 上下文预算
     */
    constructor(opt = {}) {
        this.sheetApi = opt.sheetApi
        this.config = opt.config || {}
        this.mode = opt.mode === 'chat' ? 'chat' : 'agent'
        this.onBeforeWrite = typeof opt.onBeforeWrite === 'function' ? opt.onBeforeWrite : null
        this.onConfirmAction = typeof opt.onConfirmAction === 'function' ? opt.onConfirmAction : null
        this.budget = new ContextBudget({ limit: opt.limit ?? HARD_LIMIT })
        const p = opt.profile || {}
        this.profile = {
            kind: p.kind || 'sheet',
            basePrompt: p.basePrompt || BASE_SYSTEM_PROMPT,
            chatPrompt: p.chatPrompt || CHAT_MODE_PROMPT,
            contextTitle: p.contextTitle || '当前工作簿',
            opTitle: p.opTitle || '上一轮表格操作',
            recapTitle: p.recapTitle || (p.kind === 'word' ? '最近的文档操作' : '最近的表格操作'),
            selectTools: p.selectTools || selectTools,
            allToolSchemas: p.allToolSchemas || TOOL_SCHEMAS,
            readOnlyTools: p.readOnlyTools || READ_ONLY_TOOLS,
            isMutatingCall: p.isMutatingCall || isMutatingCall,
            isDestructiveCall: p.isDestructiveCall || isDestructiveCall,
            matchSkills: p.matchSkills || matchSkills,
            renderSkills: p.renderSkills || renderSkills,
            buildSelectionBlock: p.buildSelectionBlock || buildSelectionBlock,
            getStateSummary: typeof p.getStateSummary === 'function'
                ? p.getStateSummary
                : ((p.kind || 'sheet') === 'sheet' ? () => buildSheetStateSummary(opt.sheetApi) : null)
        }
        this.runner = opt.runner || createToolRunner(opt.sheetApi, {
            getServiceBase: opt.getServiceBase,
            serviceBase: opt.serviceBase,
            getToken: opt.getToken,
            token: opt.token
        })
        this.skills = []          // 当前活跃技能（按 LRU 上限维护）
        this.maxRounds = clampRounds(opt.maxRounds ?? this.config.maxRounds)
        this.recap = []
        this.turns = []
        this.turnSeq = 0
        /** 长会话被折叠或手动压缩后沉淀的长期摘要 */
        this.memorySummary = ''
        /** 零成本结构化事实账本：沉淀工具验证过的关键数字、表结构与清洗/导出状态 */
        this.facts = new FactLedger()
        /** 同一会话单调扩展的工具名集合，避免每轮增删工具破坏 KV 缓存前缀 */
        this._sessionToolNames = new Set()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions = 0
        this.onEvent = opt.onEvent || (() => {})   // 事件回调：用于 UI 展示
        /** 上一次发消息时的工作簿指纹（文档名 + 表名集合），用于发现「表已变更」 */
        this.lastDoc = null
        /**
         * 是否正在执行一条消息。
         *
         * 面板自己有 streaming 守卫，但外部脚本、定时任务、或将来第二个入口
         * 直接调 send() 时没有。两条 send 并发的结果是 history 变成
         * `user, user, assistant, assistant` —— 两个问题挨在一起、两个答复挨在一起，
         * 下一轮模型分不清谁答的谁，还会把两个需求的结论混在一起说。
         * 这比慢一点糟糕得多，所以忙的时候直接拒绝，而不是排队或放任交错。
         */
        this._busy = false
        /**
         * 这个模型是不是「会自己思考」的推理模型。
         *
         * null = 还不知道。靠 `isReasoningModel(名字)` 猜不准 ——
         * 像 deepseek-v4.1-flash 这种名字里既没有 r1 也没有 thinking，
         * 但它每次都会吐 reasoning_content。猜错的代价是：多跑一次规划调用，
         * 而规划那 220 个 token 又被它自己的思考吃光，正文为空，
         * 最后只能把整段内心独白当计划刷上屏（真机上就是「思考特别长」的观感）。
         * 所以第一次收到 reasoning 就把它记下来，之后不再多此一举。
         */
        this.reasoningModel = null
    }

    /**
     * 装载/更新 LLM 配置。
     */
    setConfig(config) {
        const prevModel = this.config?.model
        this.config = { ...this.config, ...(config || {}) }
        if (config && config.model && config.model !== prevModel) {
            // 切换模型后重新探测是否为自带推理模型
            this.reasoningModel = null
        }
        if (config && config.maxRounds !== undefined) {
            this.maxRounds = clampRounds(config.maxRounds)
        }
    }

    /**
     * 切换交互模式（agent 可修改表格 / chat 只读问答）。
     * @param {'agent'|'chat'} mode
     */
    setMode(mode) {
        const next = mode === 'chat' ? 'chat' : 'agent'
        if (next !== this.mode) {
            this.mode = next
            this._sessionToolNames.clear()
            this._sessionToolMode = null
            this._contextDirty = true
        }
    }

    /** 清空对话历史（保留配置）。 */
    reset() {
        this.budget.reset()
        this.budget.parts.delete('memory')
        this.skills = []
        this.recap = []
        this.turns = []
        this.turnSeq = 0
        this.memorySummary = ''
        this.facts.clear()
        this._sessionToolNames.clear()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions = 0
    }

    /** 把已验证事实账本与历史摘要统一同步到单点 memory 槽（仅在回合首/压缩后/导入时调用，保 KV 缓存前缀稳定）。 */
    syncMemoryPart() {
        const blocks = []
        const factText = this.facts.render()
        if (factText) blocks.push(factText)
        if (this.memorySummary) blocks.push(`【历史会话结构化摘要】\n${this.memorySummary}`)
        const merged = blocks.join('\n\n')
        if (merged) this.budget.set('memory', merged, { pinned: false })
        else this.budget.parts.delete('memory')
    }

    exportState() {
        return {
            history: this.budget.history
                .filter((m) => (m.role === 'user' || m.role === 'assistant') && typeof m.content === 'string')
                .map((m) => ({ role: m.role, content: m.content })),
            recap: [...this.recap],
            turns: [...this.turns],
            memorySummary: this.memorySummary || '',
            factLedger: this.facts.export(),
            factDeps: this.facts.exportDeps(),
            at: new Date().toISOString()
        }
    }

    importState(state) {
        this.budget.reset()
        this.budget.parts.delete('memory')
        this.recap = []
        this.turns = []
        this.turnSeq = 0
        this.memorySummary = ''
        this.facts.clear()
        this._sessionToolNames.clear()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions = 0
        if (!state || typeof state !== 'object') return { history: 0, recap: 0, turns: 0 }

        const hist = Array.isArray(state.history) ? state.history : []
        let restored = 0
        for (const m of hist) {
            if (!m || typeof m !== 'object') continue
            if (m.role !== 'user' && m.role !== 'assistant') continue
            if (typeof m.content !== 'string' || !m.content) continue
            this.budget.pushMessage({ role: m.role, content: m.content })
            restored++
        }

        if (Array.isArray(state.recap)) {
            this.recap = state.recap
                .filter((x) => typeof x === 'string' && x.trim())
                .slice(-RECAP_MAX)
        }

        if (Array.isArray(state.turns)) {
            this.turns = state.turns
                .filter((x) => typeof x === 'string' && x.trim())
                .slice(-TURN_MAX)
        }
        if (typeof state.memorySummary === 'string' && state.memorySummary.trim()) {
            this.memorySummary = state.memorySummary.trim().slice(0, MEMORY_SUMMARY_CHARS)
        }
        if (Array.isArray(state.factLedger) && state.factLedger.length) {
            this.facts.import(state.factLedger)
        }
        if (Array.isArray(state.factDeps) && state.factDeps.length) {
            this.facts.importDeps(state.factDeps)
        }
        this.syncMemoryPart()
        // 轮次编号接着用：否则下一轮又从 #1 开始，摘要里会出现两个 #1
        const nums = this.turns.map((t) => Number((/^#(\d+)/.exec(t) || [])[1] || 0))
        this.turnSeq = nums.length ? Math.max(...nums) : 0

        return { history: restored, recap: this.recap.length, turns: this.turns.length }
    }

    /** 按最近命中维护活跃技能 LRU（最多保留 SKILL_LRU_MAX 个），并按当前可用工具集合过滤。 */
    _updateSkillsLru(hint, availableTools = null) {
        const avail = availableTools
            ? (availableTools instanceof Set ? availableTools : new Set(availableTools))
            : null
        const matched = this.profile.matchSkills(hint, { max: SKILL_LRU_MAX, availableTools: avail })
        const merged = []
        const seen = new Set()
        for (const s of [...matched, ...this.skills]) {
            if (!s || seen.has(s.id)) continue
            if (avail && Array.isArray(s.requiresTools) && s.requiresTools.some((t) => !avail.has(t))) {
                continue
            }
            seen.add(s.id)
            merged.push(s)
            if (merged.length >= SKILL_LRU_MAX) break
        }
        this.skills = merged
        return merged
    }

    /** 选择会话内单调稳定工具集合，避免每轮改变 tools schema 击穿前缀缓存。 */
    _selectSessionTools(hint, opt = {}) {
        const readOnly = !!opt.readOnly
        if (this._sessionToolMode !== readOnly) {
            this._sessionToolNames.clear()
            this._sessionToolMode = readOnly
        }
        if (readOnly) {
            return this.profile.selectTools('', { readOnly: true })
        }
        const picked = this.profile.selectTools(hint, { readOnly: false })
        for (const t of picked) this._sessionToolNames.add(t.function.name)
        return this.profile.allToolSchemas.filter((t) => this._sessionToolNames.has(t.function.name))
    }

    /** 构建完全静态、跨轮不变的系统提示词前缀（用于最大化 KV-Cache 命中率）。 */
    buildStaticSystemPrompt(opt = {}) {
        const readOnly = opt.readOnly !== undefined ? !!opt.readOnly : this.mode === 'chat'
        return readOnly
            ? `${this.profile.chatPrompt}\n\n${this.profile.basePrompt}`
            : this.profile.basePrompt
    }

    /**
     * 构建动态上下文尾部块（工作簿/文档快照、LRU 技能、增量纪要 / 长期摘要），
     * 随最新 user 消息发送，保证前序 system + tools + history 前缀完全稳定。
     */
    buildDynamicContext(hint, opt = {}) {
        const availTools = opt.availableTools
            ? (opt.availableTools instanceof Set ? opt.availableTools : new Set(opt.availableTools))
            : (this._sessionToolNames.size ? this._sessionToolNames : null)
        this._updateSkillsLru(hint, availTools)
        let curCtx = ''
        try {
            curCtx = this.sheetApi.context()
        } catch {
            curCtx = '未打开文档。'
        }

        const forceFull = !!opt.forceFull || this._contextDirty || this.budget.history.length === 0
        const sections = []
        if (forceFull || curCtx !== this._lastSentCtx) {
            sections.push(`【${this.profile.contextTitle}】\n${curCtx}`)
        }
        const skillSig = this.skills.map((s) => s.id).join(',')
        if (this.skills.length && (forceFull || skillSig !== this._lastSentSkillSig)) {
            sections.push(this.profile.renderSkills(this.skills))
        }
        if (forceFull) {
            const recapStr = this.renderRecap({ includeMemory: false }).trim()
            if (recapStr) sections.push(recapStr)
        } else {
            const deltaRecap = this.recap.slice(this._recapSentIdx)
            if (deltaRecap.length) {
                sections.push(
                    `【${this.profile.opTitle}】\n` +
                    '（以下仅为上一轮历史操作记录，本轮尚未调用任何工具；严禁复述下列记录或数字充当本轮执行结果）\n' +
                    deltaRecap.join('\n')
                )
            }
        }

        if (opt.commit !== false) {
            this._lastSentCtx = curCtx
            this._lastSentSkillSig = skillSig
            this._recapSentIdx = this.recap.length
            this._contextDirty = false
        }
        return sections.join('\n\n')
    }

    /**
     * 组装系统提示：基础规则 + 动态上下文（兼容外部只读查询与自检）。
     * @param {string} hint 用户输入
     * @param {object} [opt]
     * @param {boolean} [opt.readOnly] 是否处于只读 Chat 模式
     */
    buildSystemPrompt(hint, opt = {}) {
        const readOnly = opt.readOnly !== undefined ? !!opt.readOnly : this.mode === 'chat'
        const staticPrompt = this.buildStaticSystemPrompt({ readOnly })
        const tools = this._selectSessionTools(hint, { readOnly })
        const availTools = new Set(tools.map((t) => t.function.name))
        const dyn = this.buildDynamicContext(hint, { readOnly, forceFull: true, commit: false, availableTools: availTools })

        // 预算账本：仅把真正不可变的静态系统提示与工具定义设为 pinned
        this.budget.set('system', staticPrompt, { pinned: true })
        this.budget.set('tools', JSON.stringify(tools), { pinned: true })
        return dyn ? `${staticPrompt}\n\n${dyn}` : staticPrompt
    }

    /**
     * 渲染会话纪要：对话脉络 + 表格操作。
     *
     * 顺序不能反 —— 先给骨架（我们聊到哪了），再给肌肉（最近动过哪些格子）。
     * 只给操作明细时，模型读完仍然不知道「用户到底要什么」。
     *
     * @returns {string} 提示词片段，空纪要返回空串
     */
    renderRecap(opt = {}) {
        const includeMemory = opt.includeMemory !== false
        const turnLines = this.turns.slice(-TURN_MAX)
        const opLines = this.recap.slice(-40)
        if ((!includeMemory || !this.memorySummary) && !turnLines.length && !opLines.length) return ''

        const out = []
        if (includeMemory && this.memorySummary) {
            out.push('\n\n【历史会话结构化摘要】')
            out.push(this.memorySummary)
        }
        if (turnLines.length) {
            out.push('\n\n【本次会话的对话脉络】')
            // 明确说「以这里为准」：原文被预算压掉时，模型容易说「我没有之前的对话内容」
            out.push('（每行一轮：用户要什么 → 答了什么。详细原文可能已被压缩，接不上话时以这里为准。）')
            out.push(...turnLines)
        }
        if (opLines.length) {
            out.push(`\n\n【${this.profile.recapTitle}】`)
            out.push('（以下为历史操作记录，仅作背景参考；本轮新任务必须实际调用工具执行，严禁直接复述历史记录充当本轮结果）')
            out.push(...opLines)
        }
        return out.join('\n')
    }

    /**
     * 调用序号。
     *
     * 每次工具调用都带一个 run id：失败项（含被拒绝的重复调用）靠它回指
     * 「是哪一次调用出的事」，模型下一轮只改出错字段重发即可。
     * @returns {string}
     */
    nextRunId() {
        this._runSeq = (this._runSeq || 0) + 1
        return `r${this._runSeq}`
    }

    /**
     * 记一条操作纪要。
     * @param {string} name 工具名
     * @param {object} args 参数
     * @param {object} result 结果
     */
    addRecap(name, args, result) {
        const detail = this.recapDetail(name, args)
        const summary = summarizeToolResult(name, result)
        const tail = result && result.error
            ? `✗ ${String(result.error).slice(0, 80)}`
            : (summary ? `✓ ${summary}` : '✓')
        this.recap.push(`• ${name}${detail ? ' ' + detail : ''} → ${tail}`)
        while (this.recap.length > RECAP_MAX) this.recap.shift()
        // 控制总长度：从最早的开始丢
        while (this.recap.length > 1 && this.recap.join('\n').length > RECAP_CHARS) {
            this.recap.shift()
        }
    }

    /**
     * 记一条「这一轮聊了什么」。
     *
     * 为什么不能只靠 recap：recap 记的是 `write_range A1 → affected=12`，
     * 它说明动过哪里，说明不了「用户先要按专业分组、中途改口不要公式」。
     * 而这些恰恰是模型最容易搞丢的东西 —— 丢了就会退回第一版方案重做一遍。
     *
     * @param {string} userText 用户原始输入
     * @param {string} reply 最终答复
     * @param {object} [stat] {tools: 操作数, failed: 失败数, aborted: 是否中途停止}
     */
    addTurn(userText, reply, stat = {}) {
        const rawAsk = clipLine(userText, 200)
        if (!rawAsk) return

        const bits = []
        const tools = Number(stat.tools) || 0
        const failed = Number(stat.failed) || 0
        if (tools) bits.push(failed ? `${tools} 个操作，${failed} 次失败` : `${tools} 个操作`)
        if (stat.aborted) bits.push('中途停止')

        this.turnSeq += 1
        /*
         * 统计放在序号后面，不放行尾。
         *
         * 行尾是第一个被长度上限切掉的位置，而「几个操作、有没有失败」
         * 恰恰是模型判断「这步到底成没成」的依据 —— 宁可挤掉一点用户原话。
         */
        const tag = bits.length ? `（${bits.join('，')}）` : ''
        const head = `#${this.turnSeq}${tag} 用户：`
        const room = Math.max(60, TURN_CHARS - head.length - 4)
        const ask = clipLine(rawAsk, Math.max(24, Math.floor(room * 0.55)))
        const ans = clipLine(reply, Math.max(20, room - ask.length - 2))

        const line = `${head}${ask} → ${ans ? `答：${ans}` : '（无正文）'}`
        this.turns.push(line.length > TURN_CHARS ? `${line.slice(0, TURN_CHARS)}…` : line)
        while (this.turns.length > TURN_MAX) this.turns.shift()
        while (this.turns.length > 1 && this.turns.join('\n').length > TURNS_CHARS) {
            this.turns.shift()
        }
    }

    /**
     * 从参数里挑出「值得记下来」的部分（地址、公式、模板）。
     * @returns {string}
     */
    recapDetail(name, args) {
        const a = args || {}
        const bits = []
        if (name === 'manage_sheet' && a.action) {
            bits.push(`${a.action}${a.name ? ' ' + a.name : ''}${a.newName ? '→' + a.newName : ''}`)
        }
        if (name === 'restore_backup') {
            const target = a.to || a.sheet || ''
            const src = a.backup || ''
            if (target || src) bits.push(`${target}${src ? ` ← ${src}` : ''}`)
            if (a.restoreMode) bits.push(`mode=${a.restoreMode}`)
        }
        if (a.address) bits.push(String(a.address))
        if (name === 'write_range' && a.value !== undefined) {
            const flat = Array.isArray(a.value) ? a.value.flat(2) : [a.value]
            const samples = flat.filter((v) => v !== null && v !== undefined && v !== '').slice(0, 2)
                .map((v) => String(v).replace(/\s+/g, ' ').slice(0, 18))
            if (samples.length) bits.push(`值[${samples.join(',')}${flat.length > samples.length ? '…' : ''}]`)
        }
        if (a.formula) bits.push(String(a.formula))
        if (a.template) bits.push(`模板 ${String(a.template)}`)
        if (name === 'batch' && Array.isArray(a.operations)) {
            const steps = a.operations.slice(0, 5).map((op) => {
                const t = op && op.tool ? op.tool : '?'
                const ad = op && op.args && op.args.address ? ` ${op.args.address}` : ''
                const fm = op && op.args && op.args.formula ? ` ${op.args.formula}` : ''
                return `${t}${ad}${fm}`
            })
            bits.push(`${a.operations.length} 步[${steps.join('; ')}]`)
        }
        if (!bits.length) return ''
        return bits.join(' · ')
    }

    /**
     * 检查工作簿在这两条消息之间有没有变过。
     *
     * 为什么必须做：上一次会话里「已验证 B2 的公式没问题」，
     * 用户重启 WPS 且没有保存，那张表就没了；这一轮模型还拿着旧结论往下走。
     * 工具侧看不到「上一轮」的概念，只有会话层知道 ——
     * 所以在这里记一个指纹（文档名 + 表名集合），变了就明说。
     *
     * @returns {string} 提示片段；无变化返回空串
     */
    buildDocNotice() {
        let info = null
        try { info = this.sheetApi.workbookInfo() } catch { return '' }
        if (!info || !info.open) {
            this.lastDoc = null
            return ''
        }

        const isWord = info.kind === 'word' || this.profile?.kind === 'word'
        if (isWord) {
            const heads = Array.isArray(info.headings) ? info.headings.map((h) => `H${h.level}:${String(h.text || '').slice(0, 20)}`) : []
            const sig = `word|${info.name || ''}|p=${info.paragraphs ?? 0}|w=${info.words ?? 0}|t=${info.tocCount ?? 0}|${heads.join('|')}`
            const prev = this.lastDoc
            this.lastDoc = {
                kind: 'word',
                sig,
                name: info.name,
                paragraphs: Number(info.paragraphs) || 0,
                words: Number(info.words) || 0,
                tocCount: Number(info.tocCount) || 0,
                headings: heads,
                at: Date.now()
            }

            const bits = []
            if (!prev && info.neverSaved) {
                bits.push('【保存状态】当前 Word 文档从未保存到磁盘，重要调整前请注意保存或利用存档中心备份。')
            }
            if (prev && prev.kind === 'word' && prev.sig !== sig) {
                const diffs = []
                if (prev.name !== info.name) diffs.push(`文档切换为「${info.name || '未命名'}」`)
                if (prev.paragraphs !== this.lastDoc.paragraphs) diffs.push(`段落 ${prev.paragraphs}→${this.lastDoc.paragraphs}`)
                if (prev.words !== this.lastDoc.words) diffs.push(`字数 ${prev.words}→${this.lastDoc.words}`)
                if (prev.tocCount !== this.lastDoc.tocCount) diffs.push(`目录域 ${prev.tocCount}→${this.lastDoc.tocCount}`)
                const addedH = heads.filter((n) => !prev.headings.includes(n))
                const removedH = prev.headings.filter((n) => !heads.includes(n))
                if (addedH.length) diffs.push(`大纲新增 ${addedH.slice(0, 3).join('、')}${addedH.length > 3 ? ` 等${addedH.length}条` : ''}`)
                if (removedH.length) diffs.push(`大纲移除 ${removedH.slice(0, 3).join('、')}${removedH.length > 3 ? ` 等${removedH.length}条` : ''}`)

                const wordDropPct = prev.words >= 40
                    ? Math.round(((prev.words - this.lastDoc.words) * 100) / prev.words)
                    : 0
                if (diffs.length) {
                    let msg = `【文档状态变化】${diffs.join('；')}。`
                    if (wordDropPct > 15) {
                        msg += `\n⚠️ 警告：字数比上一轮骤降 ${wordDropPct}%（${prev.words}→${this.lastDoc.words}），请核查是否误删正文，必要时立即调用 undo_doc 撤销！`
                    }
                    bits.push(msg)
                }
            }
            return bits.length ? `\n\n${bits.join('\n')}` : ''
        }

        const sheets = Array.isArray(info.sheets) ? info.sheets : []
        const sig = `${info.name || ''}|${sheets.join('|')}`
        const prev = this.lastDoc
        this.lastDoc = { sig, sheets, name: info.name, at: Date.now() }

        const bits = []

        /*
         * 从未保存只在第一次说一遍。
         * 每轮都说一遍会变成噪音，用户很快就学会无视它。
         */
        if (!prev && info.neverSaved) {
            bits.push('【保存状态】本文档从未保存到磁盘，关闭 WPS 后这些表就不存在了 —— 结论若重要，先提醒用户保存。')
        }

        if (prev && prev.sig !== sig) {
            const added = sheets.filter((n) => !prev.sheets.includes(n))
            const removed = prev.sheets.filter((n) => !sheets.includes(n))
            const changes = []
            if (prev.name !== info.name) {
                changes.push(`文档从「${prev.name || '未命名'}」换成了「${info.name || '未命名'}」`)
                this.facts.clear()
            }
            if (added.length) changes.push(`新增表：${added.join('、')}`)
            if (removed.length) {
                changes.push(`消失的表：${removed.join('、')}`)
                for (const rm of removed) this.facts.invalidateSheet(rm)
            }
            if (changes.length) {
                bits.push(
                    `【文档已变更】${changes.join('；')}。\n` +
                    '之前关于这些表的结论（尤其是「已验证通过」）可能已经失效，' +
                    '涉及它们时先重新 read_range 确认，不要直接沿用上面的纪要。'
                )
            }
        }

        return bits.length ? `\n\n${bits.join('\n')}` : ''
    }

    /**
     * 发一条消息，跑完「规划 → 工具调用 → 回答」。
     *
     * @param {string} userInput 用户输入
     * @param {object} [opt]
     * @param {boolean} [opt.stream] 是否流式
     * @param {AbortSignal} [opt.signal]
     * @param {object} [opt.selection] 当前选区快照（selectionSnapshot 的返回值）
     * @returns {Promise<object>} { reply, toolCalls, usage }
     */
    async send(userInput, opt = {}) {
        /*
         * 并发守卫：同一实例同时只能跑一条消息。
         *
         * 拒绝而不是排队 —— 排队会让用户看到「发了但半天没反应」，
         * 而且前一条可能要跑几十轮，等它结束再跑第二条时，上下文已经被它改过了。
         */
        if (this._busy) {
            const err = new Error('上一条消息还在执行中，请等它结束（或先点停止）再发送。')
            err.code = 'EBUSY'
            err.retryable = false
            throw err
        }
        this._busy = true
        /*
         * 只有这三个「finally 还要用」的变量留在 try 外面。
         *
         * 其余初始化（选区、文档变更提示）全部挪进 try —— 它们一旦抛错，
         * finally 就没机会执行，_busy 会永久停在 true，之后每条消息都 EBUSY，
         * 表现出来就是「按回车没反应」。宁可多一层缩进，也不能留这种死锁。
         */
        const thinkingOn = this.config.thinking !== false
        const allToolCalls = []
        let finalReply = ''
        let turnStarted = false
        let turnLogged = false

        try {
            const { stream = false, signal } = opt
            const readOnly = opt.mode ? opt.mode === 'chat' : this.mode === 'chat'
            const maxRounds = this.maxRounds

            // 选区跟着这一条消息走：系统提示保持静态前缀以稳定 KV-Cache
            const selBlock = this.profile.buildSelectionBlock(opt.selection)
            // 文档变过就明确说 —— 不能拿上一轮（可能已不存在）的结论继续干
            const docNotice = this.buildDocNotice()
            const staticSystem = this.buildStaticSystemPrompt({ readOnly })
            const tools = this._selectSessionTools(userInput, { readOnly })
            const availTools = new Set(tools.map((t) => t.function.name))
            this.budget.set('system', staticSystem, { pinned: true })
            this.budget.set('tools', JSON.stringify(tools), { pinned: true })
            this.syncMemoryPart()

            const dynBlock = this.buildDynamicContext(userInput, { readOnly, commit: true, availableTools: availTools })
            const planInput = [selBlock, docNotice, userInput].filter(Boolean).join('\n\n')
            const input = [dynBlock, selBlock, docNotice, userInput].filter(Boolean).join('\n\n')
            const userMsg = { role: 'user', content: input }
            this.budget.pushMessage(userMsg)
            turnStarted = true
            let turnCheckpointed = false

            const turnMetrics = {
                calls: 0,
                inputTokens: 0,
                cachedTokens: 0,
                prefillTokens: 0,
                outputTokens: 0,
                reasoningTokens: 0,
                ttftMs: 0,
                genMs: 0,
                totalMs: 0,
                tokPerSec: 0,
                genTokPerSec: 0,
                estimated: false
            }
            const addMetrics = (m) => {
                if (!m || typeof m !== 'object') return
                turnMetrics.calls += 1
                turnMetrics.inputTokens += Number(m.inputTokens) || 0
                turnMetrics.cachedTokens += Number(m.cachedTokens) || 0
                turnMetrics.prefillTokens += Number(m.prefillTokens) || 0
                turnMetrics.outputTokens += Number(m.outputTokens) || 0
                turnMetrics.reasoningTokens += Number(m.reasoningTokens) || 0
                turnMetrics.ttftMs += Number(m.ttftMs) || 0
                turnMetrics.genMs += Number(m.genMs) || 0
                turnMetrics.totalMs += Number(m.totalMs) || 0
                if (m.estimated) turnMetrics.estimated = true
                // 累计平均速度：总输出 token / 累计请求总耗时
                turnMetrics.tokPerSec = turnMetrics.outputTokens > 0 && turnMetrics.totalMs > 0
                    ? Number((turnMetrics.outputTokens / (turnMetrics.totalMs / 1000)).toFixed(1))
                    : 0
                turnMetrics.genTokPerSec = turnMetrics.outputTokens > 0 && turnMetrics.genMs > 0
                    ? Number((turnMetrics.outputTokens / (turnMetrics.genMs / 1000)).toFixed(1))
                    : 0
                this.onEvent({ type: 'metrics', metrics: { ...turnMetrics } })
            }

            // ① 思考阶段：模型本身不产出推理时，先做一次规划
            //    规划单独占一个思考块（round 0），执行阶段每轮各占一个 —— 
            //    早期只有一个块，用户以为「只有最开始才有思考」。
            //
            //    已经确认会思考的模型跳过这一步：它的思考本身就是规划，
            //    再问一遍只会得到一段更长的独白（还挤占了正文预算）。
            const needsPlan = thinkingOn && this.config.planFirst !== false &&
                !isReasoningModel(this.config.model) && this.reasoningModel !== true
            if (needsPlan) {
                this.onEvent({ type: 'thinking_start', round: 0, phase: 'plan', total: maxRounds })
                // 把 signal 传下去：规划也是几秒钟的网络等待，用户点停止就该立刻断
                const planned = await this._plan(planInput, { signal, readOnly })
                if (planned?.metrics) addMetrics(planned.metrics)
                const planText = planned.text
                this.onEvent({ type: 'thinking_end', round: 0, phase: 'plan' })

                /*
                 * 规划只写出了「思考」、没写出正文 —— 这说明模型本身在思考，
                 * 不需要额外规划。把这段兜底文本塞进历史更危险：模型会把它
                 * 当成自己的最终答复，直接「交卷」，一个工具都不调（实测踩到）。
                 * 所以：记下它是推理模型，正文丢弃，继续执行。
                 */
                if (planned.fallback) this.reasoningModel = true

                /*
                 * 计划要留在上下文里。
                 *
                 * 以前计划只推给界面：用户看得到、模型自己下一轮看不到。
                 * 于是问「刚才不是说先核对 B 列吗」时它一脸茫然，
                 * 同一个任务在十几轮里反复改主意 —— 计划越长越像白写。
                 * 这里压到 200 字存进历史：够它记住方向，又不至于吃掉预算。
                 */
                /*
                 * 计划附在当前 user 消息末尾而非独立 push 一条 role:'assistant' 消息：
                 * 否则第 1 轮会以 assistant 结尾（严格交替网关报 400 或当成续写），
                 * 且回合结束后会留下连续两条 assistant 消息破坏 budget.trim 的轮次成对裁剪。
                 */
                if (planText && !planned.fallback) {
                    const briefPlan = String(planText).replace(/\s+/g, ' ').slice(0, 200)
                    userMsg.content = `${userMsg.content}\n\n（执行计划，供后续对照）${briefPlan}`
                    userMsg._tokens = estimateAny({ role: 'user', content: userMsg.content })
                    const planSteps = parsePlanSteps(planText)
                    if (planSteps.length) {
                        this.onEvent({ type: 'plan', steps: planSteps, raw: planText })
                    }
                }
            }

            const toolHistory = []
            /** 最后一轮的结束原因（'length' 表示被 max_tokens 截断） */
            let finishReason = null
            /** 是否已经自动续写过（只续一次，避免无限套娃） */
            let continued = false
            /** 相同工具+相同参数的出现次数，用于识别死循环（只读调用附带 docStateEpoch，文档改动后允许复读核验） */
            const callCounts = new Map()
            let docStateEpoch = 0
            /** 最近一次成功写操作的签名（区分「连续死循环」与「apply → remove → update_fields → remove」正常流程） */
            let lastMutatingKey = ''
            /** 因重复调用而主动中止时的说明 */
            let stuck = null
            /** 连续失败计数：只统计「连着错」，中间成功一次就清零 */
            let failedStreak = 0
            /**
             * 连续用 set_formula 往同一列逐格写的计数。
             *
             * 实测：核对 60 人的个税，模型按「人」而不是按「列」走，一人十几个 set_formula，
             * 4 分钟只算了 4 个人就撞到轮次上限。它不是不会 fill_formula，
             * 是没意识到自己正在做一件 O(行数×列数) 的事 —— 所以到第 5 次时直接点破。
             */
            let formulaCol = { col: '', n: 0 }
            /** 最后一次失败：熔断时要把真实原因带给用户 */
            let lastFailure = null
            /** 本轮因连续失败提前收手时的说明（补齐剩余 tool_call 要用） */
            let abortNote = ''
            /** 最后一轮收到的推理内容：用来判断「输出预算是不是被思考吃光了」 */
            let lastReasoning = ''
            /**
             * 「只想了没说」的重试次数。
             *
             * 推理模型会把 reasoning 和正文算在同一个 max_tokens 里。思考写到七八千字时，
             * 正文预算见底，模型以空 content 收尾 —— 用户看到一整屏思考，却一句答复都没有。
             * 这种轮次不算结束，重试一次；只一次，第二次还是空就不是预算问题了。
             */
            let emptyRescues = 0
            /**
             * 「没调工具却口头声称已完成」的救援次数（小参数模型多轮对话最常见的幻觉）。
             * 当用户明确要求改表/删除/恢复，而模型在 0 次工具调用下直接答复「已完成/已恢复 ✅」，
             * 拦截一次并强制其真正调用工具执行，避免用户以为表已改好实际毫发未动。
             */
            let hallucinationRescues = 0
            let unverifiedHallucination = false
            let exitedByFinalAnswer = false
            /** 重试时提高的输出上限（0 表示用配置值） */
            let boostTokens = 0
            /** 空输出救援时的思考强度覆盖（空串表示沿用用户配置） */
            let rescueEffort = ''
            /** 避免单轮反复提醒超长思考 */
            let longThinkWarned = false
            /** 上下文压缩的战果：被精简的参数条数、微压缩与超窗自救次数 */
            let briefedArgs = 0
            let dedupedReads = 0
            let microCompacted = 0
            let overflowRecoveries = 0

            /** 统一四层压缩入口（Tier 1 零成本微压缩 → Tier 2 量纲对齐滞回压缩 → 历史折叠入 memorySummary）。 */
            const runCompaction = (mode = 'normal') => {
                const emergency = mode === 'emergency'
                const targetScaled = emergency
                    ? Math.max(2000, Math.floor(this.budget.compactTarget * 0.72))
                    : this.budget.compactTarget
                const beforeTok = this.budget.used()

                // Tier 1：零成本微压缩（无损去重 + 旧写回执折叠 + 旧中间叙述收拢）
                const mc = microCompactToolHistory(toolHistory, {
                    readOnlyTools: this.profile.readOnlyTools,
                    keepRecent: emergency ? 1 : 3
                })
                if (mc.deduped) dedupedReads += mc.deduped
                if (mc.stubbedWrites || mc.trimmedNarrations) microCompacted += mc.stubbedWrites + mc.trimmedNarrations
                this.budget.setTransient('toolHistory', toolHistoryTokens(toolHistory))

                // Tier 2：量纲对齐的工具历史压缩（带 maxRecentTokens 预算上限，根除 104K→67K 震荡）
                const thCharsNow = toolHistory.reduce((n, m) => n + String(m.content || '').length, 0)
                if (this.budget.used() > targetScaled || thCharsNow > TOOL_HISTORY_CHARS) {
                    const rawToolTarget = this.budget.rawBudgetFor('toolHistory', targetScaled)
                    const maxRecentTok = emergency
                        ? Math.max(600, Math.floor(rawToolTarget * 0.45))
                        : Math.max(900, Math.floor(rawToolTarget * 0.65))
                    shrinkToolHistory(toolHistory, {
                        targetTokens: rawToolTarget,
                        keepRecent: emergency ? 1 : 2,
                        maxRecentTokens: maxRecentTok,
                        readOnlyTools: this.profile.readOnlyTools
                    })
                    this.budget.setTransient('toolHistory', toolHistoryTokens(toolHistory))
                }

                // Tier 2b：仍超目标水位时折叠较旧对话轮次进单点 memorySummary，并同步最新已验证事实账本
                if (this.budget.used() > targetScaled) {
                    const droppedMsgs = []
                    this.budget.trim({
                        keepTurns: emergency ? 1 : 3,
                        target: targetScaled,
                        droppedOut: droppedMsgs
                    })
                    if (droppedMsgs.length) {
                        this.memorySummary = buildRuleSummary(this.memorySummary, droppedMsgs, this.recap.slice(-10))
                        this._contextDirty = true
                    }
                }
                this.syncMemoryPart()

                const afterTok = this.budget.used()
                const saved = Math.max(0, beforeTok - afterTok)
                if (saved > 0) {
                    this._compactions += 1
                    this.onEvent({
                        type: 'notice',
                        text: (emergency ? '触发超窗紧急压缩：' : '已自动压缩上下文：') +
                            `释放约 ${(saved / 1000).toFixed(1)}K token（${(beforeTok / 1000).toFixed(1)}K → ${(afterTok / 1000).toFixed(1)}K）`
                    })
                    this.onEvent({ type: 'usage', usage: this.budget.breakdown() })
                }
                return { beforeTok, afterTok, saved }
            }

            for (let round = 1; round <= maxRounds; round++) {
                if (signal?.aborted) throw new Error('已停止')
                this.onEvent({ type: 'round', round, total: maxRounds })

                const limitNote = takeLimitNote()
                if (limitNote) this.onEvent({ type: 'notice', text: limitNote })

                /*
                 * 滞回四层压缩（Hysteresis Tiered Compaction）：
                 * 低于高水位时不改前序消息以最大化 KV-Cache 命中；
                 * 触及高水位（80% 或工具字符超限）时一次性经 Tier 1 + Tier 2 压回低水位（58%）。
                 */
                this.budget.setTransient('toolHistory', toolHistoryTokens(toolHistory))
                const thChars = toolHistory.reduce((n, m) => n + String(m.content || '').length, 0)
                if (this.budget.used() > this.budget.watermark || thChars > TOOL_HISTORY_CHARS) {
                    runCompaction('normal')
                }

                let messages = this.budget.buildMessages(staticSystem).concat(toolHistory.map(toWireMessage))
                let estPromptTokens = this.budget.breakdown().rawTotal

                let resp

                let thinkEnded = false
                const closeThink = () => {
                    if (thinkingOn && !thinkEnded) {
                        thinkEnded = true
                        this.onEvent({ type: 'thinking_end', round, phase: 'act' })
                    }
                }
                if (thinkingOn) this.onEvent({ type: 'thinking_start', round, phase: 'act', total: maxRounds })

                // Tier 3：带 HTTP 400/413 上下文超限自救的 LLM 调用（单轮最多自动降限重压重试 1 次）
                const invokeLlm = async () => {
                    if (stream) {
                        const rStream = await this._streamOnce({
                            messages,
                            tools,
                            signal,
                            maxTokens: boostTokens || undefined,
                            reasoningEffort: rescueEffort || undefined,
                            onBeforeText: closeThink,
                            onLongThinking: () => {
                                if (!longThinkWarned) {
                                    longThinkWarned = true
                                    this.onEvent({
                                        type: 'notice',
                                        text: '模型已持续思考超过 1.2 万字；如偏慢可在右上角模型菜单将「思考强度」切为「低」或「关闭」。'
                                    })
                                }
                            }
                        })
                        addMetrics(rStream?.metrics)
                        if (rStream?.metrics && !rStream.metrics.estimated && rStream.metrics.inputTokens > 0) {
                            this.budget.calibrate(rStream.metrics.inputTokens, estPromptTokens)
                            this.onEvent({ type: 'usage', usage: this.budget.breakdown() })
                        }
                        if (rStream && rStream.reasoning) {
                            this.reasoningModel = true
                            lastReasoning = rStream.reasoning
                        }
                        return rStream
                    }
                    const reqCfg = { ...this.config }
                    if (boostTokens) reqCfg.maxTokens = boostTokens
                    if (rescueEffort) reqCfg.reasoningEffort = rescueEffort
                    const rJson = await chatCompletion({
                        config: reqCfg,
                        messages,
                        tools,
                        signal
                    })
                    addMetrics(rJson?._metrics)
                    if (rJson?._metrics && !rJson._metrics.estimated && rJson._metrics.inputTokens > 0) {
                        this.budget.calibrate(rJson._metrics.inputTokens, estPromptTokens)
                        this.onEvent({ type: 'usage', usage: this.budget.breakdown() })
                    }
                    const rThink = extractReasoning(rJson)
                    if (rThink) {
                        this.reasoningModel = true
                        lastReasoning = rThink
                        if (thinkingOn) this.onEvent({ type: 'thinking', delta: rThink })
                    }
                    return rJson
                }

                try {
                    resp = await invokeLlm()
                } catch (llmErr) {
                    if (!signal?.aborted && isContextOverflowError(llmErr) && overflowRecoveries < 2) {
                        overflowRecoveries++
                        const reportedMax = extractModelContextLimit(llmErr)
                        const prevLim = this.budget.limit
                        const newLim = this.budget.shrinkLimitForOverflow(reportedMax, this.budget.used())
                        this.onEvent({
                            type: 'notice',
                            text: `上游报上下文超限，已自动收紧预算（${Math.round(prevLim / 1000)}K → ${Math.round(newLim / 1000)}K）并紧急压缩后重试`
                        })
                        runCompaction('emergency')
                        messages = this.budget.buildMessages(staticSystem).concat(toolHistory.map(toWireMessage))
                        estPromptTokens = this.budget.breakdown().rawTotal
                        resp = await invokeLlm()
                    } else {
                        throw llmErr
                    }
                }

                closeThink()

                const toolCalls = stream ? resp.toolCalls : extractToolCalls(resp)

                /*
                 * 结束原因要在「有没有工具调用」之前取。
                 *
                 * 以前只在「没有工具调用」的分支里赋值，于是带工具调用的那一轮
                 * finishReason 永远是上一轮的值（初始为 null）——
                 * 「参数被 max_tokens 截断」根本识别不出来，只能当成语法错。
                 */
                const respFinish = stream
                    ? (resp.finishReason || null)
                    : (resp?.choices?.[0]?.finish_reason || null)
                finishReason = respFinish

                if (!toolCalls.length) {
                    finalReply = String((stream ? resp.content : resp?.choices?.[0]?.message?.content) || '')

                    /*
                     * 正文为空、思考却很长 —— 这是「想完了，一个字没说」。
                     *
                     * reasoning 和正文共用 max_tokens：思考吃掉七八千，正文就没了。
                     * 这不是正常结束，是没交卷。要求它直接产出并把上限翻倍；
                     * 只补一次 —— 第二次还空说明不是预算问题，再问也一样。
                     */
                    const thinkChars = String(lastReasoning || '').length
                    const blankReply = !finalReply.trim()
                    const worthRetry = blankReply && (respFinish === 'length' || thinkChars >= 800)

                    if (worthRetry && !signal?.aborted && emptyRescues < 1 && round < maxRounds) {
                        emptyRescues++
                        const base = Number(this.config.maxTokens) || 16384
                        // 上限放到 32768：16384 时「再翻一倍」只剩 16384，等于没提
                        boostTokens = Math.min(Math.max(base * 2, 16384), 32768)
                        const curEff = String(this.config.reasoningEffort || 'auto').toLowerCase()
                        if (curEff !== 'off') {
                            rescueEffort = thinkChars >= 8000 ? 'off' : 'low'
                        }
                        toolHistory.push({
                            role: 'user',
                            content: `你上一条只输出了思考过程（约 ${thinkChars} 字），正文是空的，用户什么都没收到。\n` +
                                '不要再重复长篇思考，直接产出结果：\n' +
                                '· 需要改表/改文档 → 立即调用工具，参数一次给全（严禁不调工具就口头声称已完成）\n' +
                                '· 只需文字回答 → 直接用简洁中文把结论写出来\n' +
                                `本轮输出上限已提高到 ${boostTokens} token${rescueEffort ? `，并已将本轮思考强度临时调为 ${rescueEffort === 'off' ? '关闭' : '低'}` : ''}。`
                        })
                        /*
                         * 让这件事在界面上留痕。
                         */
                        this.onEvent({
                            type: 'notice',
                            text: `上一轮只输出了 ${thinkChars} 字思考、没有正文，已要求它直接给结果` +
                                `（输出上限提到 ${boostTokens} token${rescueEffort ? `，思考临时降为${rescueEffort === 'off' ? '关闭' : '低'}` : ''}）`
                        })
                        continue
                    }

                    const mutCheckH = typeof this.profile.isMutatingCall === 'function' ? this.profile.isMutatingCall : () => true
                    const hasAnySuccessfulWrite = allToolCalls.some((t) => !isFailedResult(t.result) && mutCheckH(t.name, t.args || {}))
                    const hCheck = detectHallucinatedExecution({
                        finalReply,
                        userInput,
                        allToolCalls,
                        hasAnySuccessfulWrite,
                        readOnly
                    })
                    if (hCheck.hallucinated && !signal?.aborted) {
                        const isWord = this.profile.kind === 'word'
                        const targetNoun = isWord ? '文档' : '表格'
                        if (hallucinationRescues < 2 && round < maxRounds) {
                            hallucinationRescues++
                            const exTools = isWord
                                ? 'undo_doc / replace_paragraph / format_paragraphs / smart_fill_field / insert_toc'
                                : 'list_sheets / read_range / write_range / filter_to_sheet / manage_sheet / restore_backup'
                            const reasonText = allToolCalls.length === 0
                                ? '你本轮没有调用任何工具（实际调用次数 = 0）'
                                : `你本轮只执行了 ${allToolCalls.length} 次只读或失败调用，没有任何实际写入生效`
                            // 撤回流式界面上已经刷出的假回执气泡，避免真假两段同时残留
                            this.onEvent({ type: 'discard_stream', reason: 'hallucination' })
                            toolHistory.push({ role: 'assistant', content: finalReply })
                            toolHistory.push({
                                role: 'user',
                                content: `【系统硬核查驳回（第 ${hallucinationRescues} 次）】${reasonText}，但你的回复声称操作已完成/已通过 —— 当前${targetNoun}实际未发生任何变化！\n` +
                                    `1. 严禁把【上一轮历史操作】里的记录或数字复述成「本轮执行结果」；\n` +
                                    `2. 严禁口头假装执行或编造工具回执表；\n` +
                                    `3. 请立刻通过 tool_calls 调用真实工具（例如 ${exTools} 等）实际执行，拿到真实工具回执后再向用户汇报。`
                            })
                            this.onEvent({
                                type: 'notice',
                                text: allToolCalls.length === 0
                                    ? `检测到模型未调用任何工具却声称已完成操作，已自动拦截并要求实际调用工具执行（第 ${hallucinationRescues} 次）`
                                    : `检测到模型未执行任何有效写操作却声称已完成，已自动拦截并要求实际调用工具执行（第 ${hallucinationRescues} 次）`
                            })
                            finalReply = ''
                            continue
                        }
                        // 多次拦截后模型仍拒不调用工具：强制加醒目系统核查警告，绝不静默放行假回执
                        unverifiedHallucination = true
                        const warnBanner = `> ⚠️ **系统核查警告**：模型本轮未执行任何有效工具调用（实际工具调用 ${allToolCalls.length} 次），下方声称的执行步骤与结果**并未在当前${targetNoun}中真实发生**。\n\n`
                        finalReply = warnBanner + finalReply
                        if (stream) {
                            this.onEvent({ type: 'discard_stream', reason: 'hallucination_warn' })
                            this.onEvent({ type: 'text', delta: finalReply })
                        }
                    }
                    exitedByFinalAnswer = true
                    break
                }

                // 记录助手的工具调用消息
                const assistantMsg = {
                    role: 'assistant',
                    content: resp.content || null,
                    tool_calls: toolCalls.map((t) => ({
                        id: t.id,
                        type: 'function',
                        function: { name: t.function.name, arguments: t.function.arguments }
                    }))
                }
                toolHistory.push(assistantMsg)

                // 本轮被 max_tokens 截断：工具参数必然是半截，不能当成语法错去执行
                const argsTruncated = respFinish === 'length'

                /*
                 * 「这个调用不执行，但必须补齐它的响应」的统一收尾。
                 *
                 * 拒绝重复、参数被截断、参数不是 JSON 三个分支原来各写一遍
                 * （发事件 → 补 tool 消息 → 记纪要），一旦哪处漏了 push，
                 * 下一轮请求就会因为「tool_call 没有对应响应」直接 400。
                 * 收成一处，参数只留差异项：截断诊断的正文配额、是否记为硬失败。
                 */
                const rejectCall = (call, name, res, opt = {}) => {
                    this.onEvent({ type: 'tool_start', name, args: {}, id: call.id, round })
                    this.onEvent({ type: 'tool_end', name, args: {}, result: res, id: call.id, ms: 0, round })
                    toolHistory.push({
                        role: 'tool', tool_call_id: call.id, name,
                        content: truncateToolResult(res, { maxChars: opt.maxChars || 1200 }),
                        _result: res
                    })
                    allToolCalls.push({ name, args: {}, result: res })
                    this.addRecap(name, {}, res)
                    if (opt.markHard && opt.key) {
                        const slot = callCounts.get(opt.key)
                        if (slot) {
                            slot.hardFailed = true
                            slot.lastError = String(res.error).slice(0, 200)
                        }
                    }
                }

                for (const call of toolCalls) {
                    const name = call.function.name
                    const rawArgs = call.function.arguments || ''

                    /*
                     * 相同参数第一次就失败的「不可重试错误」，第二次直接拒绝执行。
                     *
                     * 以前不管什么错都允许同一参数跑到第 3 次，遇到「参数不是合法 JSON」
                     * 这种错就是纯烧轮次：参数坏了，重试一万次结果一样。
                     * 现在按上一次的结果判断 —— 明确标了 retryable:false 的，只给一次机会。
                     */
                    const preParsed = parseToolArgs(rawArgs)
                    const mutCheck = typeof this.profile.isMutatingCall === 'function' ? this.profile.isMutatingCall : () => true
                    const isMutatingGuess = name === 'batch'
                        ? Boolean(preParsed.args && Array.isArray(preParsed.args.operations) && preParsed.args.operations.some((o) => o && mutCheck(o.tool || o.name, o.args)))
                        : mutCheck(name, preParsed.args || {})
                    const isIdempotentToc = name === 'insert_toc' &&
                        ['update', 'update_fields', 'inspect', 'status'].includes(String((preParsed.args && preParsed.args.action) || '').toLowerCase())
                    const isMutatingStrict = isMutatingGuess && !isIdempotentToc
                    const normArgs = preParsed.args ? canonicalJson(preParsed.args) : rawArgs
                    const callSig = `${name}|${normArgs}`
                    const key = isMutatingStrict ? callSig : `${callSig}|ep:${docStateEpoch}`
                    const seen = callCounts.get(key)
                    const isBackToBackMut = isMutatingStrict && (lastMutatingKey === callSig || !!(seen && seen.hardFailed))
                    const times = (seen ? seen.n : 0) + 1
                    const streak = isMutatingStrict ? (isBackToBackMut ? ((seen ? seen.streak : 0) + 1) : 1) : times
                    // 保留上一次的错误文本：拒绝时要把真实原因一并带回
                    callCounts.set(key, {
                        n: times,
                        streak,
                        hardFailed: !!(seen && seen.hardFailed),
                        lastError: seen && seen.lastError
                    })

                    // 连续同参写操作（中间无其他写操作）：第 3 次拦下防死循环；
                    // 穿插了其他写操作（如 apply → remove → update_fields → remove）：放宽至 4 次，第 5 次拦下防 A↔B 震荡；
                    // 纯只读核验调用（如 insert_toc(inspect) / audit_doc / get_section_outline）：放宽至 6 次，避免正常复核被当死循环打断
                    const readOnlyVerify = !isMutatingGuess
                    const hitRepeatLimit = isMutatingStrict
                        ? (streak > 2 || times > 4)
                        : (readOnlyVerify ? (times > 6) : (times > 2))
                    if (hitRepeatLimit) {
                        stuck = {
                            name, args: rawArgs, times, streak,
                            intervening: isMutatingStrict && !isBackToBackMut && times > 4,
                            readOnlyVerify: readOnlyVerify && times > 6
                        }
                        // 剩下的调用没有响应会让下一轮请求直接 400（协议要求成对）。
                        // 这里先记下，循环外统一补齐。
                        break
                    }

                    if (times > 1 && seen && seen.hardFailed) {
                        // 不执行、不改表，但必须为这个 tool_call 补一条响应（协议要求成对）
                        const errText = `已拒绝重复执行：${name} 用完全相同的参数已经失败过一次，且该错误不可重试。` +
                            `\n上一次的错误：${seen.lastError || '（未记录）'}` +
                            `\n请先修正参数（地址/字段/长度）再调用；原样重试不会有不同结果。`
                        const res = {
                            error: errText, retryable: false, code: 'EDUP', rejected: true,
                            runId: this.nextRunId()
                        }
                        rejectCall(call, name, res)
                        continue
                    }

                    if (argsTruncated) {
                        /*
                         * finish_reason=length 且有工具调用 = 参数被输出上限砍断。
                         * 这份参数再「修」也是猜的，直接不执行，并把诊断给全：
                         * 哪个字段、多长、上限多少、怎么拆。
                         */
                        const diag = diagnoseArgs(rawArgs, {
                            maxTokens: this.config.maxTokens,
                            finishReason
                        })
                        const errText = `工具参数被输出长度上限截断，未执行（不是语法写错，是写不下了）。\n` +
                            `工具：${name}；参数原长 ${diag.length} 字符。\n` +
                            (diag.hints ? diag.hints.map((h) => `· ${h}`).join('\n') : '') +
                            `\n请缩小这一次调用要写的数据量，分多次调用；不要原样重试。`
                        const res = {
                            error: errText, retryable: false, code: 'EARGS_TRUNCATED',
                            truncatedArgs: diag,
                            runId: this.nextRunId(),
                            hint: diag.openField ? `"${diag.openField.key}" 字段超长` : '参数整体超长'
                        }
                        rejectCall(call, name, res, { maxChars: 2000, markHard: true, key })
                        continue
                    }

                    const parsed = parseToolArgs(rawArgs)

                    // 参数坏掉时不执行工具，直接把原文和诊断回给模型。
                    // 静默当空参数跑一遍只会让它一路重试，看不出真正原因。
                    if (!parsed.args) {
                        const diag = diagnoseArgs(rawArgs, {
                            maxTokens: this.config.maxTokens,
                            finishReason
                        })
                        const errText = `参数不是合法 JSON，未执行。\n` +
                            `原文 ${diag.length} 字符，末尾：${JSON.stringify(diag.tail.slice(-40))}\n` +
                            (diag.hints ? diag.hints.map((h) => `· ${h}`).join('\n') : '· 请按工具 schema 重新给出 arguments') +
                            `\n不要用相同参数重试 —— 先把语法或长度修好。`
                        const res = {
                            error: errText, retryable: false, code: 'EARGSJSON',
                            argsDiagnosis: diag, runId: this.nextRunId()
                        }
                        // 记进「同一参数硬失败过」：下一次同参数直接拒绝，不再白跑
                        rejectCall(call, name, res, { maxChars: 1600, markHard: true, key })
                        continue
                    }

                    const args = parsed.args
                    const startedAt = Date.now()
                    this.onEvent({ type: 'tool_start', name, args, id: call.id, round })

                    if (!readOnly && this.config.confirmDestructive && this.onConfirmAction) {
                        const risk = this.profile.isDestructiveCall(name, args)
                        if (risk.destructive) {
                            let approved = false
                            try {
                                approved = !!(await this.onConfirmAction({ name, args, reason: risk.reason, round }))
                            } catch { approved = false }
                            if (!approved) {
                                const res = {
                                    error: `用户取消了高危操作（${risk.reason}），未执行且未改动${this.profile.kind === 'word' ? '文档' : '表格'}。`,
                                    code: 'EUSERDENIED',
                                    retryable: false,
                                    denied: true,
                                    runId: this.nextRunId()
                                }
                                this.onEvent({
                                    type: 'tool_end', name, args, result: res,
                                    id: call.id, ms: Date.now() - startedAt, round
                                })
                                toolHistory.push({
                                    role: 'tool', tool_call_id: call.id, name,
                                    content: truncateToolResult(res, { maxChars: 600 }),
                                    _result: res
                                })
                                allToolCalls.push({ name, args, result: res })
                                this.addRecap(name, args, res)
                                continue
                            }
                        }
                    }

                    let result
                    try {
                        if (!readOnly && !turnCheckpointed && this.onBeforeWrite && this.profile.isMutatingCall(name, args)) {
                            turnCheckpointed = true
                            try {
                                await this.onBeforeWrite({ prompt: userInput, tool: name, args, round })
                            } catch { /* 自动存档失败绝不阻断正常改表 */ }
                        }
                        // 统一走 __run：batch 的嵌套调用也会得到同样的未知工具提示。
                        // 必须 await —— 工具层若返回 Promise（异步表格实现），
                        // 不 await 就会被 JSON.stringify 成 `{}`，模型以为表是空的。
                        const out = this.runner.__run
                            ? this.runner.__run(name, args, { readOnly })
                            : this.runner[name](args)
                        result = (out && typeof out.then === 'function') ? await out : out
                    } catch (err) {
                        result = {
                            error: String(err?.message || err),
                            ...(err?.code ? { code: err.code } : {}),
                            // batch 空参数：把「收到的原文」也结构化带回去，别只留在文本里
                            ...(err?.received ? { received: err.received } : {})
                        }
                    }
                    /*
                     * 每次调用带 run id，失败项连参数一起回。
                     *
                     * 模型下一轮只要改出错的那个字段重发，不用从零拼整批；
                     * 用户也能在面板/日志里把「哪一次调用」对上号。
                     */
                    if (result && typeof result === 'object') {
                        if (!result.runId) result.runId = this.nextRunId()
                        if (name === 'batch' && Array.isArray(result.results)) {
                            for (const r of result.results) {
                                if (!r || r.ok !== false || !r.replay) continue
                                if (!r.replay.runId) r.replay.runId = result.runId
                            }
                        }
                    }
                    // 错误一旦抛出就带上了 code：据此判定能不能原样重试
                    if (result && result.error && result.retryable === undefined) {
                        result.retryable = !isHardFailure(result.code, result.error)
                    }

                    /*
                     * 逐格写公式的劝停。
                     *
                     * 60 人 × 15 列 = 900 次 set_formula，轮次和耗时都撑不住，
                     * 而正确答案只需要 15 次 fill_formula。只在「同一列连写 5 次」时提醒一次，
                     * 改几个零散单元格不会被打扰。
                     */
                    if (name === 'set_formula' && result && !result.error) {
                        const m = /^\s*(?:\[[^\]]*\])?[^!]*!?\$?([A-Z]{1,3})\$?\d+/i.exec(String(args?.address || ''))
                        const col = m ? m[1].toUpperCase() : ''
                        if (col && col === formulaCol.col) formulaCol.n++
                        else formulaCol = { col, n: 1 }
                        if (formulaCol.n === 5) {
                            result.note = (result.note ? `${result.note}；` : '') +
                                `已连续 5 次用 set_formula 往 ${col} 列逐格写公式。` +
                                `这一列如果还要往下填几十行，改用 fill_formula（address:"${col}2:${col}200"，` +
                                'template 传首行公式）一次填完 —— 逐格写是 O(行数) 次跨进程调用，轮次不够用。'
                        }
                    } else if (name !== 'set_formula') {
                        formulaCol = { col: '', n: 0 }
                    }

                    const ms = Date.now() - startedAt

                    /*
                     * 单条结果上限 3000 字符（原来 1600）。
                     *
                     * 现在工具历史会按水位入账、到 80K 才压，单条没必要卡这么死：
                     * 一次 read_range 回来 20 行往往就 2KB 上下，1600 会把
                     * 有用的列直接砍掉，模型只能重读一遍，反而更费。
                     *
                     * batch 单独放宽到 4500：四五个 profile / analyze 装一批，
                     * 3000 会把步骤结果压成「4 成功 0 失败」，数据全丢、白跑一轮。
                     */
                    // 动态单结果硬顶：即使工具自带 _maxChars，单条结果也不得吃掉 >22% 总上下文窗口
                    const hardResultCap = Math.max(4000, Math.floor(this.budget.limit * 0.22 * 2.2))
                    const text = truncateToolResult(result, {
                        maxChars: name === 'batch' ? 4500 : 3000,
                        hardMaxChars: hardResultCap
                    })
                    toolHistory.push({
                        role: 'tool',
                        tool_call_id: call.id,
                        name,
                        content: text,
                        // 原样留着结果对象与参数：去重与压缩摘要时使用（发往上游前会被剥离）
                        _result: result,
                        _args: args
                    })
                    allToolCalls.push({ name, args, result })
                    /*
                     * 连续失败计数。
                     *
                     * 只在「连着错」时累加：中间有一步成功就清零，
                     * 因为那说明模型在换路子，而不是在同一个误解上打转。
                     */
                    if (isFailedResult(result)) {
                        failedStreak++
                        if (!readOnly && isMutatingGuess) lastMutatingKey = callSig
                        lastFailure = {
                            name,
                            error: String(result.error || result.note || '').slice(0, 300)
                        }
                    } else {
                        failedStreak = 0
                        if (!readOnly && isMutatingGuess) {
                            docStateEpoch++
                            lastMutatingKey = callSig
                            // 工作簿/文档结构变更（如新建/重命名/恢复工作表）后，先前因 ENOSHEET / ENOENT 硬失败的调用应允许重试
                            if (name === 'manage_sheet' || name === 'filter_to_sheet' || name === 'create_pivot' || name === 'restore_backup' || name === 'undo_doc') {
                                for (const s of callCounts.values()) {
                                    if (s && s.hardFailed && (s.failedCode === 'ENOSHEET' || s.failedCode === 'ENOENT')) {
                                        s.hardFailed = false
                                    }
                                }
                            }
                        }
                    }
                    // 记下「这个参数硬失败过」，下一个同参数调用直接拒绝
                    if (result && result.error) {
                        const slot = callCounts.get(key)
                        if (slot) {
                            slot.hardFailed = result.retryable === false
                            slot.failedCode = result.code || ''
                            slot.lastError = String(result.error).slice(0, 200)
                        }
                    }

                    /*
                     * 参数已经用过了，历史里不必再带一遍完整数据。
                     * 500 行写入的参数约 18K token，结果只有 affected 一个数字 ——
                     * 留着它在后面每一轮重发，是最亏的一种上下文开销。
                     */
                    // 失败的调用不写入「该次调用已执行完毕，此参数为省略标记」，避免模型修正重试时照抄省略标记
                    const brief = isFailedResult(result) ? null : briefCallArgs(args)
                    if (brief) {
                        const slot = assistantMsg.tool_calls.find((t) => t.id === call.id)
                        if (slot) {
                            slot.function.arguments = brief.json
                            assistantMsg._tokCallsVal = undefined
                            briefedArgs++
                        }
                    }

                    // 纪要与零成本事实账本：成功写操作先吊销被改工作表的过时读结论，再沉淀新事实，压缩后绝不失忆也不留脏事实
                    if (!isFailedResult(result) && !readOnly && isMutatingGuess) {
                        if (name === 'restore_backup' || name === 'undo_doc') {
                            this.facts.clear()
                        } else {
                            const dirtySheets = new Set()
                            if (result?.sheet) dirtySheets.add(result.sheet)
                            if (result?.targetSheet) dirtySheets.add(result.targetSheet)
                            if (args?.sheet) dirtySheets.add(args.sheet)
                            if (name === 'manage_sheet' && args?.name) dirtySheets.add(args.name)
                            if (Array.isArray(args?.sheets)) for (const s of args.sheets) dirtySheets.add(s)
                            for (const rawAddr of [args?.address, args?.to, args?.target, args?.out]) {
                                const addrStr = String(rawAddr || '').trim()
                                if (!addrStr) continue
                                const bang = addrStr.lastIndexOf('!')
                                if (bang > 0) dirtySheets.add(addrStr.slice(0, bang).replace(/^'?\[[^\]]+\]/, '').replace(/^'|'$/g, ''))
                                else if ((rawAddr === args?.target || rawAddr === args?.out) && !/^\$?[A-Za-z]{1,3}\$?\d+/.test(addrStr)) {
                                    dirtySheets.add(addrStr.replace(/^'?\[[^\]]+\]/, '').replace(/^'|'$/g, ''))
                                }
                            }
                            for (const ds of dirtySheets) this.facts.invalidateSheet(ds)
                        }
                    }
                    this.addRecap(name, args, result)
                    this.facts.record(name, args, result)
                    this.onEvent({ type: 'tool_end', name, args, result, id: call.id, ms, round })

                    /*
                     * 连着失败到上限就收手，本轮剩下的调用不再执行。
                     *
                     * 真机上很常见：同一轮发 3 个 profile_range，全报「找不到列 X」，
                     * 因为三个调用共用同一个错误前提。把后两个也跑完，
                     * 只是多打印两遍同一句话，还要多传一轮历史。
                     */
                    if (failedStreak >= FAIL_STREAK_LIMIT) {
                        abortNote = `连续 ${failedStreak} 次调用都失败，已停止本轮剩余调用`
                        break
                    }
                }

                /*
                 * 中途停下时，剩余 tool_calls 必须补响应。
                 *
                 * OpenAI 规范要求 assistant 的每个 tool_call 都有对应 tool 消息；
                 * 少了会让下一轮请求直接 400，而错误信息通常与真正原因无关 ——
                 * 表现就是「报错归属串台」，让人照着不相干的线索去查。
                 */
                const answered = new Set(toolHistory.filter((m) => m.role === 'tool').map((m) => m.tool_call_id))
                for (const call of toolCalls) {
                    if (answered.has(call.id)) continue
                    const skippedParsed = parseToolArgs(call.function.arguments || '')
                    const skippedSig = `${call.function.name}|${skippedParsed.args ? canonicalJson(skippedParsed.args) : (call.function.arguments || '')}`
                    const hitCount = (callCounts.get(skippedSig) || callCounts.get(`${skippedSig}|ep:${docStateEpoch}`))?.n || 0
                    const res = abortNote
                        ? { error: `未执行：${abortNote}。`, retryable: false, code: 'ESKIPPED', skipped: true }
                        : {
                            error: `未执行：本轮的 ${call.function.name} 因「参数完全相同」重复调用触发防震荡拦截（累计第 ${hitCount} 次；修改参数不会计入）。注意：防震荡拦截不是事务回滚，前序已生效步骤保持生效。`,
                            retryable: false,
                            code: 'ESKIPPED',
                            skipped: true
                        }
                    toolHistory.push({
                        role: 'tool', tool_call_id: call.id, name: call.function.name,
                        content: truncateToolResult(res, { maxChars: 600 }), _result: res
                    })
                }

                /*
                 * 连续失败到上限：把原因记成「熔断」，和「同参数重复调用」区分开。
                 * 两者都要停，但给用户的话完全不同 —— 一个是参数没改对，一个是理解错了。
                 */
                if (!stuck && failedStreak >= FAIL_STREAK_LIMIT) {
                    stuck = {
                        reason: 'streak',
                        name: lastFailure?.name || '',
                        times: failedStreak,
                        lastError: lastFailure?.error || ''
                    }
                    this.onEvent({
                        type: 'notice',
                        text: `连续 ${failedStreak} 次调用失败，已停下 —— 再试下去也只会重复同一个错误`
                    })
                }

                if (stuck) break

                /*
                 * 只剩最后一轮时说一句。
                 *
                 * 实测里模型在第 15 次调用后还在建临时表做二次验证 —— 它并不知道
                 * 轮次快用完了，于是把最后一轮也花在「核对」上，最后交出一份调用清单。
                 * 提前点名「不要再做验证性读取」，它才有机会收尾。
                 */
                if (maxRounds > 3 && round === maxRounds - 1) {
                    toolHistory.push({
                        role: 'user',
                        content: `工具轮次只剩 1 轮（已用 ${round}/${maxRounds}）。` +
                            '不要再做验证性读取、不要新建临时表；请直接给出结论，' +
                            '说清已完成哪些改动、还差什么。'
                    })
                }
            }

            /*
             * 长度截断自动续写。
             *
             * 撞满 max_tokens 时正文断在半句，上游却认为这一轮结束，界面上毫无迹象。
             * 判定不能只靠 finish_reason（不少兼容网关根本不发）：再加一条长度启发式，
             * 正文估算已接近 max_tokens 就按截断处理。续写最多 2 次，仍不完整就明说。
             */
            const maxTokens = Number(this.config.maxTokens) || 16384
            const looksFull = finalReply && estimateTokens(finalReply) >= maxTokens * 0.85
            let truncState = finalReply
                ? (finishReason === 'length' ? 'length' : (looksFull ? 'suspected' : null))
                : null

            /*
             * 输出预算被思考吃光了？
             *
             * 思考 3000 多、正文只剩几十 token 时 finish_reason 也是 length，
             * 但续写救不了 —— 下一次它还得从头想一遍，再补还是被吃光。
             * 阈值：思考占输出近一半（>40%）、正文不到三成（<30%）。
             */
            const thinkTokens = estimateTokens(lastReasoning)
            const bodyTokens = estimateTokens(finalReply)
            const thinkAteBudget = truncState === 'length' &&
                thinkTokens > maxTokens * 0.4 && bodyTokens < maxTokens * 0.3

            if (truncState && this.config.autoContinue !== false && !signal?.aborted) {
                // 思考型截断只补一次：再补也只会再想一遍
                const maxAttempts = thinkAteBudget ? 1 : 2
                for (let attempt = 1; attempt <= maxAttempts && truncState === 'length'; attempt++) {
                    try {
                        const contMessages = this.budget.buildMessages(staticSystem).concat(
                            toolHistory.map(toWireMessage),
                            [
                            { role: 'assistant', content: finalReply },
                            {
                                role: 'user',
                                content: '上一条回答被长度上限截断了。请从断点接着写，不要重复已写内容，不要重新开头。' +
                                    '如果是表格，从断掉的那一行继续。'
                            }
                        ])
                        let more = ''
                        const cont = await chatCompletionStream({
                            config: this.config,
                            messages: contMessages,
                            signal,
                            onText: (t) => {
                                more += t
                                this.onEvent({ type: 'text', delta: t })
                            }
                        })
                        addMetrics(cont?.metrics)
                        if (!more) break
                        finalReply += more
                        continued = true
                        finishReason = cont.finishReason || null
                        truncState = finishReason === 'length' ? 'length' : null
                    } catch (err) {
                        // 续写失败不能静默：否则用户以为回答本来就到这里结束
                        const note = `\n\n（续写中断：${String(err?.message || err).slice(0, 120)}。上面这段可能没写完，可以让我「继续」。）`
                        finalReply += note
                        this.onEvent({ type: 'text', delta: note })
                        truncState = null
                        break
                    }
                }
            }
            if (finalReply && (truncState === 'length' || truncState === 'suspected')) {
                const why = truncState === 'length'
                    ? '仍被长度上限截断'
                    : `可能被截断（正文约 ${estimateTokens(finalReply)} token，接近上限 ${maxTokens}）`
                const thinkNote = thinkAteBudget
                    ? `\n\n（这次输出上限 ${maxTokens} token 里约 ${thinkTokens} 花在思考上，正文只剩 ${bodyTokens} 左右 ——` +
                      `续写救不了这种情况。把「最大输出」调大，或把需求拆小一点。）`
                    : ''
                const note = thinkAteBudget
                    ? thinkNote
                    : `\n\n（这条回答${why}，也许还没写完 —— 可以让我「继续」，或把需求拆小一点。）`
                finalReply += note
                // 流式面板只渲染 text 增量，光改 finalReply 用户是看不到这句话的
                this.onEvent({ type: 'text', delta: note })
                this.onEvent({
                    type: 'truncated',
                    reason: thinkAteBudget ? 'thinking-budget' : truncState,
                    chars: finalReply.length,
                    tokens: estimateTokens(finalReply),
                    ...(thinkAteBudget ? { thinkTokens, bodyTokens, maxTokens } : {})
                })
            }

            // 重复调用被拦下：说清楚为什么停，而不是留一句空回复。
            // 注意措辞要与事实一致：第 3 次是被拦下的，实际只执行了 2 次。
            if (!finalReply && stuck) {
                if (stuck.reason === 'streak') {
                    /*
                     * 连续失败停下时，要说「问题出在哪一层」。
                     *
                     * 用户看到的三条 ENOENT 长得很像，但真正的原因往往是
                     * 「它以为有『序号』这一列，而表头里没有」—— 这种前提错误
                     * 不会再试出新结果，需要用户补一句真实表头。
                     */
                    finalReply = `已停止：连续 ${stuck.times} 次调用都失败，再试也只会是同一个错。\n` +
                        (stuck.lastError ? `最后一次错误（${stuck.name}）：${stuck.lastError}\n` : '') +
                        '这通常不是参数笔误，而是对表格的理解有偏差（列名、表名、区域对不上）。\n' +
                        '把正确的表头或区域告诉我，我就能接着做；也可以只让我先读一遍表头确认。'
                } else {
                    const lastErr = [...allToolCalls].reverse().find((t) => t.result && t.result.error)
                    const okCalls = allToolCalls.filter((t) => !isFailedResult(t.result))
                    const mutCheckReply = typeof this.profile.isMutatingCall === 'function' ? this.profile.isMutatingCall : () => true
                    const appliedWrites = okCalls.filter((t) => mutCheckReply(t.name, t.args || {})).map((t) => describeChange(t))
                    const okReadsCount = okCalls.length - appliedWrites.length
                    const liveState = typeof this.profile.getStateSummary === 'function' ? this.profile.getStateSummary() : null
                    let stateLine = ''
                    if (liveState && Number.isFinite(liveState.paragraphs)) {
                        stateLine = `\n当前文档状态（未回滚）：${liveState.paragraphs} 段 / ${liveState.words} 字 / ${liveState.headingsCount} 标题 / ${liveState.tocCount} 目录域 / 表格 ${liveState.tables ?? 0} / 修订 ${liveState.revisionsCount ?? 0}。`
                    } else if (liveState && liveState.kind === 'sheet') {
                        const bkPart = liveState.backupsCount ? `；表内 _备份_* 共 ${liveState.backupsCount} 张` : ''
                        stateLine = `\n当前工作簿状态（未回滚）：「${liveState.name}」，共 ${liveState.sheetsCount} 张表（活动表：${liveState.activeSheet || '未知'}${bkPart}）。`
                    }
                    const isSheetKind = this.profile.kind !== 'word'
                    const breakerNote = stuck.readOnlyVerify
                        ? ''
                        : '\n说明：防震荡拦截仅按「工具名 + 参数完全相同」计数（修改任意参数即重置，不会拦合法修参重试）；它不是 batch(transaction:true) 事务失败，因此不会自动回滚前序已生效写入。'
                    const nextStepHint = stuck.name === 'insert_toc'
                        ? '\n下一步：如需核验目录条目与页码，请改用 insert_toc({ action: "inspect" })（只读），勿反复调用 insert。'
                        : (isSheetKind
                            ? '\n下一步：请核对上述已生效写入；若要继续处理，请修改参数或更换目标区域后重试；若需撤回已自动备份的改动，可用 restore_backup 或在顶部「存档中心」一键回退。'
                            : '\n下一步：请核对当前文档状态；若要继续请调整参数再试，如需回退可调用 undo_doc。')
                    const headLine = stuck.readOnlyVerify
                        ? `已停止：${stuck.name} 在未改动${isSheetKind ? '表格' : '文档'}的情况下反复用相同参数只读查询第 ${stuck.times} 次（已超出只读核验上限 6 次，未执行）。`
                        : (stuck.intervening
                            ? `已停止：${stuck.name} 在本轮累计用完全相同参数调用第 ${stuck.times} 次（超出防震荡上限 4 次，未执行）。`
                            : `已停止：${stuck.name} 连续用完全相同参数反复调用（第 ${stuck.times} 次被拦下，未执行）。`)
                    finalReply = headLine +
                        (appliedWrites.length
                            ? `\n本轮前序已执行生效（未回滚，${appliedWrites.length} 步写入${okReadsCount ? `，另 ${okReadsCount} 步只读` : ''}）：${appliedWrites.slice(-6).join('；')}。`
                            : (okReadsCount ? `\n本轮前序仅执行了 ${okReadsCount} 步只读查询，未修改${isSheetKind ? '表格' : '文档'}。` : '')) +
                        stateLine +
                        breakerNote +
                        nextStepHint +
                        (lastErr ? `\n最后一次错误：${lastErr.result.error}` : '')
                }
            }

            // 工具失败或轮次耗尽时给出可读结论，不要返回空
            if (!finalReply) {
                const lastErr = [...allToolCalls].reverse().find((t) => t.result && t.result.error)
                if (lastErr) {
                    finalReply = `操作未完成：${lastErr.name} — ${lastErr.result.error}`
                } else if (allToolCalls.length) {
                    /*
                     * 轮次用完时的收尾。
                     *
                     * 只列「有副作用」的调用：读一百次表不算进展，把它写进
                     * 「已完成」只会让用户以为做了很多事。一条读类都没写时
                     * 要明说「还没有改动任何内容」，这比一串工具名诚实得多。
                     */
                    const changes = allToolCalls.filter((t) =>
                        !isFailedResult(t.result) && this.profile.isMutatingCall(t.name, t.args || {}))
                    const reads = allToolCalls.length - changes.length
                    const done = [...new Set(changes.map(describeChange))].slice(-6)
                    finalReply = done.length
                        ? `工具轮次用完了。已完成的改动：${done.join('；')}。\n` +
                          `还没做完的部分（例如${this.profile.kind === 'word' ? '排版、目录更新、最后的核对' : '排序、格式、最后的核对'}）请告诉我，我接着做。`
                        : `工具轮次用完了，但还没有任何实际改动 —— 前面 ${reads} 次都是读取/查询。\n` +
                          '可以让我继续，或把任务拆小一点再试。'
                } else {
                    /*
                     * 没工具调用、没工具错误、正文也是空 —— 只剩「上游什么都没给」这一种。
                     *
                     * 以前这里不做处理，send() 返回空串，面板只能打一句「未产生文字回复」，
                     * finish_reason 和思考长度都不告诉人，无从判断是「想太久」还是「服务端抽风」。
                     * 思考里有东西就把它交出去 —— 那往往就是已经想好的方案。
                     */
                    const why = finishReason
                        ? `finish_reason=${finishReason}${thinkTokens ? `，思考约 ${thinkTokens} token / 上限 ${maxTokens}` : ''}`
                        : '上游未给结束原因'
                    const tail = String(lastReasoning || '').trim()
                    finalReply = tail
                        ? `（这一轮模型只输出了思考、没有产出正文（${why}）。` +
                          `下面是思考的末尾部分，方案可能已经在这里想好了：）\n\n` +
                          (tail.length > 1200 ? `…${tail.slice(-1200)}` : tail)
                        : `（这一轮模型没有任何输出（${why}）。可以让我「继续」，或把需求拆小一点再试。）`
                }
            }

            // 最终答复写回历史。
            // 这里原本还会补一条「（本轮调用了 N 个表格工具）」——
            // 它既可能是空 content（严格校验的模型会直接拒绝请求），
            // 又会变成历史里的一句假对话，让模型下一轮以为自己说过这话。
            // 回执一致性强制对账：防止汇总把「0 处一致、1 处没比对」包装成「与数据一致」，或漏报动态联动丢失
            if (finalReply && !unverifiedHallucination && allToolCalls.length) {
                const contradictions = detectReceiptContradictions({ finalReply, allToolCalls })
                if (contradictions.length) {
                    const tailWarn = '\n\n' + contradictions.map((c) => `> ⚠️ **回执对账提示**：${c.note}`).join('\n')
                    finalReply += tailWarn
                    if (stream) this.onEvent({ type: 'text', delta: tailWarn })
                }
            }

            if (finalReply) {
                const histContent = unverifiedHallucination
                    ? `[系统核查：该轮未执行任何有效工具，下列内容为未实际执行的口头宣称，严禁当作已完成事实复用]\n${finalReply}`
                    : finalReply
                this.budget.pushMessage({ role: 'assistant', content: histContent })
            }

            /*
             * 这一轮「聊了什么」也留一份。
             *
             * 注意传的是 userInput 而不是 input —— input 里混着选区块和
             * 【文档已变更】通知，那是每轮注入的临时信息，记进脉络只会变成噪音。
             */
            this.addTurn(userInput, finalReply, {
                tools: allToolCalls.length,
                failed: allToolCalls.filter((t) => t.result && t.result.error).length
            })
            turnLogged = true

            const finalToolTok = toolHistoryTokens(toolHistory)
            const finalToolChars = toolHistory.reduce((n, m) => n + String(m.content || '').length, 0)
            let stopReason = 'completed'
            if (unverifiedHallucination) {
                stopReason = 'hallucination_blocked'
            } else if (stuck) {
                stopReason = 'breaker'
            } else if (!exitedByFinalAnswer && allToolCalls.length > 0) {
                stopReason = 'max_rounds'
            }
            const factSummary = buildTurnFactSummary(allToolCalls, {
                host: this.profile.kind,
                isMutatingCall: this.profile.isMutatingCall,
                finalReply
            })
            this.onEvent({ type: 'fact_summary', factSummary })
            // 回合结束后清理瞬态 toolHistory，避免下一轮或顶栏残留上轮工具幽灵账
            this.budget.setTransient('toolHistory', 0)
            const usage = this.budget.breakdown()
            this.onEvent({ type: 'usage', usage })
            return {
                reply: finalReply,
                toolCalls: allToolCalls,
                usage,
                metrics: turnMetrics,
                factSummary,
                stopReason,
                /*
                 * 上下文账目：光看一个总数没法判断「为什么又满了」。
                 * 工具历史（含被压掉的参数、微压缩与超窗自救）单独报一份。
                 */
                context: {
                    toolMessages: toolHistory.filter((m) => m.role === 'tool').length,
                    toolHistoryChars: finalToolChars,
                    toolHistoryTokens: finalToolTok,
                    briefedArgs,
                    dedupedReads,
                    microCompacted,
                    overflowRecoveries,
                    compactions: this._compactions,
                    tokenScale: this.budget.tokenScale,
                    peakTokens: usage.peakTokens || 0,
                    ...(this.reasoningModel !== null ? { reasoningModel: this.reasoningModel } : {}),
                    ...(lastReasoning ? { lastReasoningChars: lastReasoning.length } : {})
                },
                // 取证用：撞没撞长度上限、有没有自动续写过
                finishReason,
                ...(continued ? { continued: true } : {})
            }
        } finally {
            this._busy = false
            this.budget.setTransient('toolHistory', 0)
            /*
             * 兜底：正常路径没记成（中途停止、断网、模型报错）就在这里记。
             *
             * 只记「已经开工」的轮次 —— buildSystemPrompt 就抛错时，
             * 用户这条消息根本没进历史，记一笔反而会让下一轮模型以为做过事。
             * addTurn 本身包一层 try：finally 里抛错会把原始异常顶掉，
             * 那才是真正的信息失真。
             */
            if (turnStarted && !turnLogged) {
                try {
                    this.addTurn(userInput, finalReply, {
                        tools: allToolCalls.length,
                        failed: allToolCalls.filter((t) => t.result && t.result.error).length,
                        aborted: true
                    })
                } catch { /* 记账失败不该影响抛出原始错误 */ }
            }
            // 思考块由每一轮自己开关（thinking_start/thinking_end 成对），
            // 这里只兜底：异常中断时别把最后一个块留在「正在思考…」状态。
            if (thinkingOn) this.onEvent({ type: 'thinking_end', phase: 'abort' })
        }
    }

    /**
     * 思考阶段：让模型先给出执行计划，再进入工具调用循环。
     *
     * 目的不是好看 —— 先想清楚「看哪块数据、用什么公式、有什么风险」，
     * 能显著减少乱猜地址和重复试错。
     *
     * @param {string} userInput 用户输入
     * @param {object} [opt]
     * @param {AbortSignal} [opt.signal] 取消信号（用户点「停止」）
     * @returns {Promise<string>} 计划文本（失败返回空串，不影响主流程）
     */
    async _plan(userInput, opt = {}) {
        const { signal, readOnly } = opt
        let ctx = ''
        try {
            const info = this.sheetApi.workbookInfo()
            if (info.open) {
                ctx = `当前文档：${info.name}；工作表：${info.sheets.join('、')}；活动表：${info.activeSheet}。`
            }
        } catch { /* 无文档时忽略 */ }

        /*
         * 计划只用来「对齐方向」，不承担执行说明。
         *
         * 早期这里要求「要读哪些区域、用什么公式、有哪几步、有什么风险，
         * 需要写细就写细」，模型于是把每个地址、每条公式都写进计划 ——
         * 用户看到的是比正文还长的一大段，真正执行时又原样重说一遍，等于看两遍。
         * 现在压到 3 行：看哪块 → 怎么做 → 注意什么。
         */
        /*
         * 带上最近两轮对话。
         *
         * 不带的话，用户说「继续」或「就按刚才那样」时，规划是从零开始的：
         * 它会重新猜一遍要干什么，得出的计划跟上一轮完全不同 ——
         * 用户看到的就是「怎么又换做法了」。
         * 只取最近 4 条并各截 100 字，够它接上话，又不至于把规划变成读历史。
         */
        let recent = ''
        try {
            const hist = this.budget.history
                .filter((m) => (m.role === 'user' || m.role === 'assistant') && typeof m.content === 'string')
            // 最后一条是刚推进来的当前输入，排除掉
            const prev = hist.slice(0, -1).slice(-4)
            if (prev.length) {
                recent = '\n最近对话：\n' + prev.map((m) =>
                    `${m.role === 'user' ? '用户' : '助手'}：${String(m.content).replace(/\s+/g, ' ').slice(0, 100)}`
                ).join('\n') + '\n'
            }
        } catch { /* 没有历史就只按当前需求规划 */ }

        const ask = `${ctx}${recent}\n需求：${userInput}\n\n` +
            (readOnly
                ? '当前为 Chat 只读模式（禁止修改表格）。用不超过 3 行说清分析思路：看哪块数据、怎么核对计算、注意什么。'
                : '用不超过 3 行说清打算怎么做：先看哪块数据、按什么方法做、有什么风险。') +
            '一行一句，不写公式细节，不逐格描述。只输出计划，不要执行，不要客套。'

        let text = ''
        /** 推理模型在规划调用里吐的内心独白：只缓存，不逐字上屏 */
        let reasoning = ''
        try {
            /*
             * 规划也走流式：思考块一出现就开始往里滴字。
             *
             * 非流式时 `thinking_start` 之后要干等整段计划（常见 3~8 秒），
             * 面板上只有一个转圈，看起来像卡住 —— 这也是「初次思考没有流式输出」
             * 的直接原因。maxTokens 一并压到 220，从物理上卡住篇幅。
             */
            const resp = await chatCompletionStream({
                config: { ...this.config, maxTokens: Math.min(220, this.config.maxTokens || 220) },
                messages: [
                    {
                        role: 'system',
                        content: readOnly
                            ? '你是只读表格分析计划者（不改表）。只输出极简计划：最多 3 行，每行一句话，不展开细节。'
                            : '你是表格操作的计划者。只输出极简计划：最多 3 行，每行一句话，不展开细节。'
                    },
                    { role: 'user', content: ask }
                ],
                onText: (t) => {
                    text += t
                    this.onEvent({ type: 'thinking', delta: t })
                },
                onReasoning: (t) => { reasoning += t },
                signal
            })

            /*
             * 正文才是计划本身。
             *
             * 早期用 extractReasoning() || content，对带 reasoning_content 的模型
             * （如 deepseek-v4.1-flash）取到的是内心独白：「嗯，这里要不要…」，
             * 既长又不像计划。只有正文为空时才回落到缓存的推理内容。
             */
            text = String(text || resp?.content || '').trim()
            if (!text) {
                const fallback = String(reasoning || resp?.reasoning || '').trim()
                if (fallback) {
                    /*
                     * 规划调用的 220 token 很容易被推理模型的思考吃光，
                     * 于是正文为空、只剩几万字的内心独白。
                     *
                     * 以前把整段原样推上屏：用户看到一大片「嗯，我需要先看看…」，
                     * 既不是计划，也把面板刷爆（真机上「思考特别长」多半是这里）。
                     * 现在只取最后一段（结论通常在末尾），压到 3 行以内，
                     * 并明确标注这是「思路片段」而不是计划。
                     */
                    const tail = fallback.slice(-400)
                    const lines = tail.split(/\n+/).map((s) => s.trim()).filter(Boolean).slice(-3)
                    const brief = lines.join('\n').slice(0, 240)
                    if (brief) {
                        this.onEvent({ type: 'thinking', delta: `（未产出计划，以下是思考末尾片段）\n${brief}` })
                        // fallback=true：这段是内心独白，不是计划，别进历史
                        return { text: brief, fallback: true, metrics: resp?.metrics || null }
                    }
                }
            }
            return { text, fallback: false, metrics: resp?.metrics || null }
        } catch {
            // 规划失败不该阻断主流程；已经流出去的部分照常留着
            return { text: text.trim(), fallback: false }
        }
    }

    /**
     * 流式单轮调用，把增量文本转成标准响应结构。
     *
     * @param {object} opt
     * @param {number} [opt.maxTokens] 覆盖本轮输出上限（思考吃光预算后重试时翻倍）
     */
    async _streamOnce({ messages, tools, signal, maxTokens, reasoningEffort, onBeforeText, onLongThinking }) {
        const reqCfg = { ...this.config }
        if (maxTokens) reqCfg.maxTokens = maxTokens
        if (reasoningEffort) reqCfg.reasoningEffort = reasoningEffort
        let thoughtLen = 0
        let sawOutput = false
        let warned = false
        return await chatCompletionStream({
            config: reqCfg,
            messages,
            tools,
            signal,
            onText: (t) => {
                if (t) {
                    sawOutput = true
                    if (typeof onBeforeText === 'function') onBeforeText()
                }
                this.onEvent({ type: 'text', delta: t })
            },
            onToolCall: () => { sawOutput = true },
            // 推理模型的思考增量与规划共用同一个「思考」通道
            onReasoning: (t) => {
                thoughtLen += String(t || '').length
                if (!warned && !sawOutput && thoughtLen >= 12000 && typeof onLongThinking === 'function') {
                    warned = true
                    onLongThinking(thoughtLen)
                }
                this.onEvent({ type: 'thinking', delta: t })
            }
        })
    }

    /**
     * 手动触发上下文压缩：将较早的对话轮次折叠为结构化摘要（可选 LLM 生成，失败回退规则提炼）。
     * @param {object} [opt]
     * @param {number} [opt.keepTurns=2] 保留最近多少轮原文
     * @param {boolean} [opt.useLLM=true] 是否优先调用模型生成结构化摘要
     * @param {AbortSignal} [opt.signal]
     */
    async compact(opt = {}) {
        if (this._busy) {
            const err = new Error('当前有任务正在执行，请完成后再压缩上下文')
            err.code = 'EBUSY'
            throw err
        }
        const before = this.budget.breakdown()
        const keepTurns = Number.isFinite(opt.keepTurns) ? Math.max(1, Math.floor(opt.keepTurns)) : 2
        const anchor = this.budget.history.findIndex((m) => m.role === 'user')
        const firstDrop = anchor >= 0
            ? (this.budget.history[anchor + 1]?.role === 'assistant' ? anchor + 2 : anchor + 1)
            : 0
        const avail = Math.max(0, this.budget.history.length - firstDrop)
        let dropCount = Math.max(0, avail - keepTurns * 2)
        if (dropCount % 2 === 1 && dropCount > 1) dropCount -= 1

        if (dropCount <= 0 && this.recap.length <= 15 && this.turns.length <= 6) {
            return {
                compacted: false,
                reason: '当前上下文已经很精简，无需压缩',
                before,
                after: before,
                savedTokens: 0,
                droppedMessages: 0,
                usedLLM: false
            }
        }

        const toFold = dropCount > 0 ? this.budget.history.slice(firstDrop, firstDrop + dropCount) : []
        let summary = ''
        let usedLLM = false

        if (opt.useLLM !== false && this.config?.apiKey && toFold.length > 0) {
            try {
                const lines = toFold.map((m) => {
                    const who = m.role === 'user' ? '用户' : '助手'
                    return `${who}：${clipLine(m.content, 240)}`
                }).join('\n')
                const recapBlock = this.recap.slice(-20).join('\n')
                const req = [
                    '请将以下历史对话与表格操作压缩成结构化工作记忆（严格控制在 800 字以内，只写明确事实）：',
                    '【目标与范围】',
                    '【已确认口径与约束】',
                    '【已完成修改】',
                    '【待处理/未决事项】',
                    this.memorySummary ? `\n已有前序摘要：\n${this.memorySummary}` : '',
                    `\n待折叠对话：\n${lines}`,
                    recapBlock ? `\n操作纪要：\n${recapBlock}` : ''
                ].filter(Boolean).join('\n')

                const resp = await chatCompletion({
                    config: {
                        ...this.config,
                        maxTokens: Math.min(600, Number(this.config.maxTokens) || 600),
                        temperature: 0.1,
                        timeoutMs: Math.min(25000, Number(this.config.timeoutMs) || 25000)
                    },
                    messages: [
                        { role: 'system', content: '你是会话记忆压缩器。只提炼客观已确认的信息，不要臆测，不要寒暄。' },
                        { role: 'user', content: req }
                    ],
                    signal: opt.signal
                })
                const content = String(resp?.choices?.[0]?.message?.content || '').trim()
                if (content) {
                    summary = content.slice(0, MEMORY_SUMMARY_CHARS)
                    usedLLM = true
                }
            } catch { /* 回退规则摘要 */ }
        }

        if (!summary) {
            summary = buildRuleSummary(this.memorySummary, toFold, this.recap.slice(-15))
        }

        if (dropCount > 0) this.budget.history.splice(firstDrop, dropCount)
        this.memorySummary = summary
        if (this.turns.length > 6) this.turns = this.turns.slice(-6)
        if (this.recap.length > 15) this.recap = this.recap.slice(-15)

        this.budget.parts.delete('toolHistory')
        this.syncMemoryPart()

        this._sessionToolNames.clear()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions += 1

        const after = this.budget.breakdown()
        return {
            compacted: true,
            usedLLM,
            before,
            after,
            savedTokens: Math.max(0, before.total - after.total),
            droppedMessages: toFold.length,
            summary: this.memorySummary
        }
    }

    /** 当前上下文占用明细。 */
    usage() {
        return this.budget.breakdown()
    }
}

export { BASE_SYSTEM_PROMPT, shrinkToolHistory, TOOL_HISTORY_CHARS }
