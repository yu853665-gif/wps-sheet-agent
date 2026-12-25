/**
 * turn-rewind.js —— 每轮用户消息「撤销到此处」（同步回退对话、模型上下文与文件存档）
 *
 * 核心不变量：
 *   1. 发送每条用户消息前记录 pre-turn `agent.exportState()` 到 `userEntry.rewind`；
 *   2. 本轮首次写入触发 `onBeforeWrite` 生成改前存档后，把 `checkpointId` 绑定到 `userEntry.rewind.checkpointId`；
 *   3. 回退到第 K 条用户消息之前时，取 `messages[K .. end]` 中**第一个**带 `checkpointId` 的用户消息存档：
 *      - 若第 K 轮只读、第 K+1 轮改表，则 K+1 的改前存档恰好就是第 K 轮之前的精确文件状态；
 *      - 若 K..end 全都未改文件，则 `checkpointId === ''`，只回退对话不动文件。
 */

/** 最多保留最近多少条用户消息的完整 agentState 快照（更早的只保留 prompt/checkpointId，防会话 JSON 膨胀）。 */
export const MAX_REWIND_AGENT_STATES = 20

/** 去掉 HTML 标签与选区芯片文本，提取纯提问文本（兼容旧会话无 rewind.prompt 的情况）。 */
function stripHtmlToText(html) {
    return String(html || '')
        .replace(/<div class="msg-sel"[\s\S]*?<\/div>/gi, '')
        .replace(/<br\s*\/?>/gi, '\n')
        .replace(/<[^>]+>/g, '')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&#39;/g, "'")
        .replace(/&amp;/g, '&')
        .trim()
}

/**
 * 裁剪较早用户消息上的 agentState 快照，保留最近 `keep` 条（但始终保留 prompt 与 checkpointId）。
 * @param {Array} messages
 * @param {number} [keep=MAX_REWIND_AGENT_STATES]
 */
export function pruneOldRewindStates(messages, keep = MAX_REWIND_AGENT_STATES) {
    if (!Array.isArray(messages)) return
    let seen = 0
    for (let i = messages.length - 1; i >= 0; i--) {
        const m = messages[i]
        if (!m || m.role !== 'user' || !m.rewind || typeof m.rewind !== 'object') continue
        seen++
        if (seen > keep && m.rewind.agentState !== undefined) {
            delete m.rewind.agentState
        }
    }
}

/**
 * 为旧版会话（无 pre-turn agentState）构造兜底模型历史。
 * @param {Array} messagesBefore
 */
export function buildFallbackAgentState(messagesBefore) {
    const history = []
    for (const m of (Array.isArray(messagesBefore) ? messagesBefore : [])) {
        if (!m || (m.role !== 'user' && m.role !== 'assistant')) continue
        const text = m.role === 'user' && m.rewind?.prompt
            ? String(m.rewind.prompt).trim()
            : stripHtmlToText(m.html)
        if (!text) continue
        history.push({ role: m.role, content: text.slice(0, 4000) })
    }
    return {
        history,
        recap: [],
        turns: [],
        memorySummary: '',
        factLedger: []
    }
}

/**
 * 解析回退到某条用户消息之前的完整执行计划。
 * @param {Array} messages 当前会话消息数组
 * @param {number} userIdx 目标用户消息下标
 */
export function resolveRewindPlan(messages, userIdx) {
    if (!Array.isArray(messages) || userIdx < 0 || userIdx >= messages.length) return null
    const target = messages[userIdx]
    if (!target || target.role !== 'user') return null

    const tail = messages.slice(userIdx)
    const droppedTurns = tail.filter((m) => m && m.role === 'user').length
    let checkpointId = ''
    for (const m of tail) {
        if (m && m.role === 'user' && m.rewind && typeof m.rewind.checkpointId === 'string' && m.rewind.checkpointId.trim()) {
            checkpointId = m.rewind.checkpointId.trim()
            break
        }
    }

    const prompt = (target.rewind && typeof target.rewind.prompt === 'string' && target.rewind.prompt.trim())
        ? target.rewind.prompt
        : stripHtmlToText(target.html)
    const doc = (target.rewind && typeof target.rewind.doc === 'string') ? target.rewind.doc : ''
    const hasExactState = !!(target.rewind && target.rewind.agentState && typeof target.rewind.agentState === 'object')
    const agentState = hasExactState
        ? target.rewind.agentState
        : buildFallbackAgentState(messages.slice(0, userIdx))

    return {
        userIdx,
        droppedMessages: tail.length,
        droppedTurns,
        checkpointId,
        hasFileChange: !!checkpointId,
        prompt,
        doc,
        agentState,
        exactAgentState: hasExactState
    }
}

/**
 * 为用户消息气泡下方挂载操作条（复制 + 撤销到此处）。
 * 挂在 `.msg` 上而非 `.bubble` 内，避免按钮 HTML 被写入会话存档。
 * @param {HTMLElement} bubble 用户消息 `.bubble` 元素
 */
export function addUserMsgOps(bubble) {
    const wrap = bubble && bubble.parentElement
    if (!wrap || wrap.querySelector('.msg-ops')) return
    const ops = document.createElement('div')
    ops.className = 'msg-ops user-ops'
    ops.innerHTML =
        '<button class="msg-op" data-act="copy" type="button" title="复制这条提问">复制</button>' +
        '<button class="msg-op msg-op-rewind" data-act="rewind-turn" type="button" title="撤销对话与文件到此条消息之前">↩ 撤销到此处</button>'
    wrap.appendChild(ops)
}
