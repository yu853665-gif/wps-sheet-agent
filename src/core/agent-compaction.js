/**
 * agent-compaction.js —— 工具历史四层压缩、只读去重与规则摘要
 *
 * 从 agent.js 拆出（无环 DAG：依赖 budget.js、tools.js 与 agent-guards.js）。
 */
import { ContextBudget, estimateTokens, estimateAny, truncateToolResult } from './budget.js'
import { READ_ONLY_TOOLS } from './tool-schemas.js'
import {
    CHANGE_TOOLS, CONSTRAINT_RE, canonicalJson, clipLine, hardCut, isFailedResult, summarizeToolResult
} from './agent-guards.js'

/** 工具历史的安全上限（字符）。 */
export const TOOL_HISTORY_CHARS = 600000

/**
 * 工具历史的 token 占用。
 *
 * 工具消息是单独拼进请求的，不在 ContextBudget.history 里，
 * 以前完全不入账 —— 面板显示 90K 时，真实请求可能已经 130K。
 *
 * @param {Array} list toolHistory
 * @returns {number}
 */
export function toolHistoryTokens(list) {
    let n = 0
    for (const m of list || []) {
        if (!m || typeof m !== 'object') continue
        const c = String(m.content || '')
        if (m._tokContent !== c) {
            m._tokContent = c
            m._tokContentVal = estimateTokens(c)
        }
        n += m._tokContentVal
        // assistant 消息里的 tool_calls 参数同样占上下文（缓存按序列化结果失效，briefCallArgs 修改时会清掉 _tokCallsVal）
        if (m.tool_calls) {
            if (m._tokCallsRef !== m.tool_calls || m._tokCallsVal === undefined) {
                m._tokCallsRef = m.tool_calls
                m._tokCallsVal = estimateTokens(JSON.stringify(m.tool_calls))
            }
            n += m._tokCallsVal
        }
    }
    return n
}

/**
 * 这一轮还能给工具历史留多少 token。
 *
 * 水位是全局限额，系统提示、工具定义、对话历史已经占了一部分，
 * 剩下的才是工具历史的额度。其它部分特别大时留 1200 的下限 ——
 * 工具调用消息不能删（OpenAI 规范要求成对），压到摘要总比让请求超窗好。
 *
 * @param {ContextBudget} budget
 * @returns {number}
 */
export function toolHistoryTarget(budget) {
    return budget.rawBudgetFor('toolHistory', budget.watermark)
}

/**
 * 把「已经执行完的工具参数」压成精简版，留在历史里。
 *
 * 一次 write_range 写 500 行 × 6 列，参数 18K 字符，而结果只有一句
 * `affected: 3006` —— 这条调用每一轮请求都要重发一遍，50 轮能吃掉几十万 token。
 * 数据不必再带，但**不能删字段或加自定义字段**：模型会照抄历史重发，
 * 多一个键就会被参数校验拒绝。
 * @param {number} [opt.limit] 超过多少字符才压
 * @returns {{json:string, originalChars:number}|null} 无需压缩时返回 null
 */
function compactArgValue(v, rootLen) {
    if (Array.isArray(v) && v.length > 3) {
        const first = v[0]
        const cols = Array.isArray(first) ? first.length : 1
        const kind = first && typeof first === 'object' && !Array.isArray(first)
            ? `${v.length} 项对象`
            : `${v.length} 行 × ${cols} 列`
        // 说明写在值里而不是加字段：模型照抄参数时不会撞上「未知参数」
        return `[${kind}数据，共 ${rootLen} 字符；该次调用已执行完毕，此参数为省略标记，不要当作待写入的数据]`
    }
    if (typeof v === 'string' && v.length > 400) {
        return `${v.slice(0, 400)}…（原长 ${v.length} 字符，已截断）`
    }
    return v
}

export function briefCallArgs(args, opt = {}) {
    const limit = Number.isFinite(opt.limit) ? opt.limit : 600
    let raw = ''
    try { raw = JSON.stringify(args) } catch { return null }
    if (raw.length <= limit) return null

    const out = {}
    for (const [k, v] of Object.entries(args || {})) {
        // batch.operations 绝不能压成「省略标记」字符串：模型构造新 batch 时容易照抄历史形状，
        // 把省略标记文本直接当成 operations 传入触发 [EARGS]；保留真实对象数组，仅压缩各步内的大数据字段。
        if (k === 'operations' && Array.isArray(v) && v.every((o) => o && typeof o === 'object' && !Array.isArray(o) && (o.tool || o.name))) {
            out[k] = v.map((o) => {
                if (!o.args || typeof o.args !== 'object' || Array.isArray(o.args)) return o
                const inner = {}
                let innerRawLen = raw.length
                try { innerRawLen = JSON.stringify(o.args).length } catch { /* ignore */ }
                for (const [ik, iv] of Object.entries(o.args)) {
                    inner[ik] = compactArgValue(iv, innerRawLen)
                }
                return { ...o, args: inner }
            })
            continue
        }
        out[k] = compactArgValue(v, raw.length)
    }
    return { json: JSON.stringify(out), originalChars: raw.length }
}

/**
 * 清理发往上游 LLM 的消息对象，剥离内部诊断字段（如 _result / _args / _tokens）。
 * @param {object} m
 * @returns {object}
 */
export function toWireMessage(m) {
    if (!m || typeof m !== 'object') return m
    const out = { role: m.role, content: m.content ?? null }
    if (m.tool_calls) out.tool_calls = m.tool_calls
    if (m.tool_call_id) out.tool_call_id = m.tool_call_id
    if (m.role === 'tool' && m.name) out.name = m.name
    return out
}

/**
 * 压掉「同一区域被反复读」的旧结果（仅限参数完全一致的同一类读取）。
 *
 * 注意区分 formula / offset / limit / visibleOnly / groupBy / mode 等读参，
 * 避免分页续读或「值 + 公式」双读时被误判为重复而抹掉有效结果。
 *
 * @param {Array} list toolHistory
 * @returns {number} 被压掉的条数
 */
export function dedupeReads(list, readOnlySet = READ_ONLY_TOOLS) {
    const roSet = readOnlySet || READ_ONLY_TOOLS
    const keyOf = (m) => {
        const r = m._result || {}
        const a = m._args || {}
        const book = r.book || a.book || ''
        const sheet = r.sheet || r.doc || a.sheet || ''
        const addr = r.address || r.range || a.address || (Array.isArray(a.addresses) ? a.addresses.join(',') : '') || ''
        const paraKey = m.name === 'read_doc'
            ? `read:${a.outlineOnly ? 'outline:' : ''}${a.includeOffsets ? 'off:' : ''}${a.includeFormat ? 'fmt:' : ''}${a.section ? `sec=${a.section}:` : ''}${r.startPara ?? a.startPara ?? 1}..${r.endPara ?? a.endPara ?? ''}`
            : (m.name === 'read_range'
                ? `range:${r.start ?? a.start ?? 0}..${r.end ?? a.end ?? ''}`
                : (a.startPara !== undefined ? `${a.startPara}..${a.endPara ?? ''}` : ''))
        const targetKey = addr || paraKey || (a.tableIndex ? `tbl${a.tableIndex}` : '')
        if (!targetKey && !sheet && !['audit_doc', 'proofread_doc', 'get_section_outline'].includes(m.name)) return ''
        const f = a.formula !== undefined ? (a.formula ? 1 : 0) : (r.formulas ? 1 : 0)
        const o = Number(a.offset ?? r.offset ?? 0) || 0
        const l = Number(a.limit ?? a.maxRows ?? a.maxResults ?? 0) || 0
        const v = a.visibleOnly === false ? 0 : 1
        const g = a.groupBy ? String(a.groupBy) : ''
        const mode = a.mode ? String(a.mode) : (a.action ? String(a.action) : '')
        const q = a.what !== undefined ? String(a.what)
            : (a.query !== undefined ? String(a.query) : (a.findText !== undefined ? String(a.findText) : (a.pattern !== undefined ? String(a.pattern) : '')))
        const x = a.exclude ? String(a.exclude) : ''
        const rx = a.regex ? 1 : 0
        const mc = a.matchCase ? 1 : 0
        const mw = a.matchWholeWord ? 1 : 0
        const secNo = a.section !== undefined ? String(a.section) : ''
        const inc = a.includeInternal === undefined ? '' : (a.includeInternal ? 1 : 0)
        const hdr = a.header !== undefined ? String(a.header) : ''
        const extraFilter = (a.where || a.aggs || a.key || a.required || a.checks)
            ? canonicalJson({ w: a.where, ag: a.aggs, k: a.key, rq: a.required, ch: a.checks })
            : ''
        const sub = `${a.target || ''}:${a.headerType || ''}:${a.type || ''}:${inc}:h=${hdr}`
        return `${m.name}|${book}|${sheet}|${targetKey}|f=${f}|o=${o}|l=${l}|v=${v}|g=${g}|m=${mode}|q=${q}|x=${x}|rx=${rx}|mc=${mc}|mw=${mw}|sc=${secNo}|sb=${sub}|ef=${extraFilter}`
    }

    /*
     * 倒着扫一遍就够。
     *
     * 正序需要两趟（先记每个 key 的最后位置，再回头标记旧的）；
     * 从后往前时「第一次遇到的 key」就是最新的，之后同 key 的都是旧结果。
     */
    const seen = new Set()
    let n = 0
    for (let i = list.length - 1; i >= 0; i--) {
        const m = list[i]
        if (m.role !== 'tool' || !roSet.has(m.name)) continue
        const k = keyOf(m)
        if (!k) continue
        if (seen.has(k)) {
            if (String(m.content || '').startsWith('（同一区域')) continue
            const r = m._result || {}
            const a = m._args || {}
            const sh = r.sheet || r.doc || a.sheet || ''
            const ad = r.address || r.range || a.address || (r.startPara ? `P${r.startPara}..${r.endPara ?? ''}` : '')
            m.content = `（同一区域 ${sh ? `${sh}!` : ''}${ad} 的更早一次 ${m.name} 结果已省略：` +
                '后面又读过同一块，以最新一次为准）'
            m._deduped = true
            n++
        } else {
            seen.add(k)
        }
    }
    return n
}

/**
 * Tier 1 零成本确定性微压缩（参考 dsh-sieve / Claude Code microCompact）：
 *   1) 无损去重相同参数的只读调用（dedupeReads）；
 *   2) 把早于最近 keepRecent 条的成功写类/状态类回执折成单行权威凭证（保留坐标/计数/预警），
 *      不丢任何状态事实、不消耗 LLM 摘要调用；
 *   3) 把早于最近 2 轮的过长 assistant 中间叙述压到 140 字（保留完整 tool_calls）。
 */
export function microCompactToolHistory(list, opt = {}) {
    if (!Array.isArray(list) || !list.length) {
        return { deduped: 0, stubbedWrites: 0, trimmedNarrations: 0, savedTokens: 0 }
    }
    const roSet = opt.readOnlyTools || READ_ONLY_TOOLS
    const keepRecent = Number.isFinite(opt.keepRecent) ? Math.max(0, Math.floor(opt.keepRecent)) : 4
    const before = toolHistoryTokens(list)

    const deduped = dedupeReads(list, roSet)

    const toolIndices = []
    const asstIndices = []
    for (let i = 0; i < list.length; i++) {
        if (list[i]?.role === 'tool') toolIndices.push(i)
        else if (list[i]?.role === 'assistant' && Array.isArray(list[i].tool_calls)) asstIndices.push(i)
    }
    const recentTools = new Set(keepRecent > 0 ? toolIndices.slice(-keepRecent) : [])
    const recentAssts = new Set(asstIndices.slice(-2))

    let stubbedWrites = 0
    for (const idx of toolIndices) {
        if (recentTools.has(idx)) continue
        const m = list[idx]
        if (m._deduped || m._microStubbed) continue
        // 只读工具与报错结果留在 Tier 2 按需处理；写/格式化/建表等成功回执直接无损折叠成单行凭证
        if (roSet.has(m.name)) continue
        if (m._result && (m._result.error || m._result.failed > 0)) continue
        const body = String(m.content || '')
        if (body.length <= 220) continue
        const summary = summarizeToolResult(m.name, m._result)
        if (!summary) continue
        m.content = `✓ ${m.name}：${summary}`
        m._microStubbed = true
        stubbedWrites++
    }

    let trimmedNarrations = 0
    for (const idx of asstIndices) {
        if (recentAssts.has(idx)) continue
        const m = list[idx]
        if (typeof m.content === 'string' && m.content.length > 260) {
            m.content = `${m.content.slice(0, 140).trim()}…`
            trimmedNarrations++
        }
    }

    const after = toolHistoryTokens(list)
    return {
        deduped,
        stubbedWrites,
        trimmedNarrations,
        savedTokens: Math.max(0, before - after)
    }
}

/**
 * 压缩过长的工具历史（就地修改）。
 *
 * 只替换 content、保留消息结构 —— OpenAI 规范要求每个 tool_call 都必须
 * 有对应的 tool 消息，删消息会让请求直接 400。
 * 默认保护最近 keepRecent 条工具返回原文不被压缩；当传入 maxRecentTokens 时，
 * 同时受 token 预算约束，避免 2 条超大 read_range 死锁在 67K 引发每轮 100K 震荡。
 *
 * @param {Array} list toolHistory
 * @param {object} [opt]
 * @param {number} [opt.targetTokens] 压到多少 raw token 以内
 * @param {number} [opt.keepRecent] 最多完整保留的最近工具结果条数（默认 2）
 * @param {number} [opt.maxRecentTokens] 最近保护区的最大 token 预算（默认 Infinity 保持单测向后兼容）
 */
export function shrinkToolHistory(list, opt = {}) {
    const target = Number.isFinite(opt.targetTokens) ? Math.max(0, opt.targetTokens) : Infinity
    const keepRecent = Number.isFinite(opt.keepRecent) ? Math.max(0, Math.floor(opt.keepRecent)) : 2
    const maxRecentTokens = Number.isFinite(opt.maxRecentTokens) ? Math.max(1200, Math.floor(opt.maxRecentTokens)) : Infinity
    let chars = list.reduce((n, m) => n + String(m.content || '').length, 0)
    let tokens = toolHistoryTokens(list)
    if (chars <= TOOL_HISTORY_CHARS && tokens <= target) return list

    // Tier 1：无损去重 + 旧写回执单行折叠 + 旧中间叙述收拢
    microCompactToolHistory(list, { readOnlyTools: opt.readOnlyTools, keepRecent: Math.max(2, keepRecent) })
    chars = list.reduce((n, m) => n + String(m.content || '').length, 0)
    tokens = toolHistoryTokens(list)
    if (chars <= TOOL_HISTORY_CHARS && tokens <= target) return list

    const toolIndices = []
    for (let i = 0; i < list.length; i++) {
        if (list[i].role === 'tool') toolIndices.push(i)
    }

    // 兼具「条数上限 + token 预算」的尾部保护区：从最新往回累加，不让超大单条锁死整个窗口
    const protectedIdx = new Set()
    if (keepRecent > 0 && toolIndices.length) {
        let recentTok = 0
        const candidates = toolIndices.slice(-keepRecent)
        for (let k = candidates.length - 1; k >= 0; k--) {
            const idx = candidates[k]
            const t = estimateTokens(String(list[idx].content || ''))
            if (protectedIdx.size === 0 || recentTok + t <= maxRecentTokens) {
                protectedIdx.add(idx)
                recentTok += t
            } else {
                break
            }
        }
    }

    // 从最早的开始压，跳过受保护的尾部结果
    for (let i = 0; i < list.length; i++) {
        if (tokens <= target && chars <= TOOL_HISTORY_CHARS) break
        if (protectedIdx.has(i)) continue
        const m = list[i]
        if (m.role !== 'tool') continue
        if (m._deduped) continue
        const body = String(m.content || '')
        if (body.length <= 160) continue

        const summary = summarizeToolResult(m.name, m._result)
        const next = summary
            ? `（${m.name} 的详细数据已省略：${summary}。需要明细请重新调用该工具。）`
            : `（${m.name} 的详细数据已省略，原长 ${body.length} 字符。需要这些数据请重新调用该工具。）`

        tokens += estimateTokens(next) - estimateTokens(body)
        chars += next.length - body.length
        m.content = next
    }

    // 极端兜底：如果压完旧消息后仍远超目标，说明受保护的最新单条本身超重（如 35K 大表 read_range），
    // 对该条做结构化摘要裁剪（保留字段与首尾样本，不破坏 JSON），彻底杜绝 104K→67K 死循环震荡！
    if ((tokens > target || chars > TOOL_HISTORY_CHARS) && Number.isFinite(maxRecentTokens) && protectedIdx.size > 0) {
        for (const idx of [...protectedIdx].sort((a, b) => a - b)) {
            if (tokens <= target && chars <= TOOL_HISTORY_CHARS) break
            const m = list[idx]
            if (!m || m.role !== 'tool') continue
            const body = String(m.content || '')
            const curTok = estimateTokens(body)
            if (curTok <= Math.floor(maxRecentTokens * 1.15) || body.length <= 1200) continue
            const capChars = Math.max(1200, Math.floor(Math.min(maxRecentTokens, Math.max(2000, target)) * 2.1))
            const next = m._result && typeof m._result === 'object'
                ? truncateToolResult(m._result, { maxChars: capChars, hardMaxChars: capChars })
                : `${body.slice(0, Math.floor(capChars * 0.7))}\n…[超长工具输出已按上下文预算压缩，原长 ${body.length} 字符]…\n${body.slice(-Math.floor(capChars * 0.2))}`
            if (next.length < body.length) {
                tokens += estimateTokens(next) - curTok
                chars += next.length - body.length
                m.content = next
            }
        }
    }
    return list
}


export const MEMORY_SUMMARY_CHARS = 2200

/**
 * 从被裁剪的对话消息与操作纪要里提炼规则型结构化摘要（LLM 不可用或自动滞回裁剪时使用）。
 * @param {string} prevSummary
 * @param {Array<{role:string, content:string}>} droppedMsgs
 * @param {string[]} recapLines
 * @returns {string}
 */
export function buildRuleSummary(prevSummary, droppedMsgs = [], recapLines = []) {
    const lines = []
    const seen = new Set()
    const pushLine = (line) => {
        const s = String(line || '').trim()
        if (!s || seen.has(s)) return
        seen.add(s)
        lines.push(s)
    }
    if (prevSummary) {
        for (const l of String(prevSummary).split(/\r?\n/)) pushLine(l)
    }
    for (const m of droppedMsgs || []) {
        if (!m || typeof m.content !== 'string') continue
        // 剥离每轮附带的静态结构注入块，保留真实对话意图与结论
        let raw = m.content
            .replace(/【当前工作簿】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【本次会话的对话脉络】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【最近的表格操作】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【上一轮表格操作】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【用户当前选区】[\s\S]*?(?=\n\n|$)/g, '')
            .trim()
        if (!raw) raw = m.content
        const c = clipLine(raw, 120)
        if (!c) continue
        pushLine(m.role === 'user' ? `- 用户诉求：${c}` : `- 处理结论：${c}`)
    }
    for (const r of (recapLines || []).slice(-10)) {
        pushLine(r)
    }
    while (lines.length > 1 && lines.join('\n').length > MEMORY_SUMMARY_CHARS) {
        lines.shift()
    }
    return lines.join('\n').slice(0, MEMORY_SUMMARY_CHARS)
}

