/**
 * metrics-ui.js —— 通用转义、错误卡片、Token/缓存/速度指标条与写操作撤销条
 */

/** HTML 转义。 */
export function esc(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
}

/** 属性值转义：esc 不管引号，拼进 data-* 时要补这一层。 */
export function escAttr(s) {
    return esc(s).replace(/"/g, '&quot;').replace(/'/g, '&#39;')
}

/** 把 Markdown 风格的 `code` 转成等宽样式。 */
export function mdLite(s) {
    return esc(s).replace(/`([^`]+)`/g, '<code>$1</code>')
}

/** 把毫秒变成人看的时长。 */
export function fmtMs(ms) {
    if (ms < 1000) return `${Math.round(ms)}ms`
    return `${(ms / 1000).toFixed(1)}s`
}

/** 格式化 token 数：小于 1000 原样，以上保留 1 位小数 K。 */
export function fmtTok(n) {
    const v = Math.max(0, Math.round(Number(n) || 0))
    if (v < 1000) return String(v)
    return `${(v / 1000).toFixed(1).replace(/\.0$/, '')}K`
}

/** 构造实时阶段条后缀（累计均速 + 缓存命中 + 新增 prefill）。 */
export function metricsBrief(m) {
    if (!m) return ''
    const bits = []
    if (m.tokPerSec > 0) bits.push(`均速 ${m.estimated ? '≈' : ''}${m.tokPerSec} tok/s`)
    if (m.inputTokens > 0) {
        const pct = Math.round((m.cachedTokens / m.inputTokens) * 100)
        bits.push(`缓存 ${pct}%`)
        bits.push(`+${fmtTok(m.prefillTokens)}`)
    }
    return bits.join(' · ')
}

/** 汇总当前会话全部消息的累计 token、缓存命中率与均速。 */
export function summarizeSessionMetrics(session) {
    const msgs = Array.isArray(session?.messages) ? session.messages : []
    const acc = {
        turns: 0,
        calls: 0,
        inputTokens: 0,
        cachedTokens: 0,
        prefillTokens: 0,
        outputTokens: 0,
        reasoningTokens: 0,
        totalMs: 0,
        estimated: false
    }
    for (const msg of msgs) {
        const m = msg && msg.metrics
        if (!m || typeof m !== 'object' || !m.calls) continue
        acc.turns += 1
        acc.calls += Number(m.calls) || 0
        acc.inputTokens += Number(m.inputTokens) || 0
        acc.cachedTokens += Number(m.cachedTokens) || 0
        acc.prefillTokens += Number(m.prefillTokens) || 0
        acc.outputTokens += Number(m.outputTokens) || 0
        acc.reasoningTokens += Number(m.reasoningTokens) || 0
        acc.totalMs += Number(m.totalMs) || 0
        if (m.estimated) acc.estimated = true
    }
    acc.cachePct = acc.inputTokens > 0 ? Math.round((acc.cachedTokens / acc.inputTokens) * 100) : 0
    acc.tokPerSec = acc.outputTokens > 0 && acc.totalMs > 0
        ? Number((acc.outputTokens / (acc.totalMs / 1000)).toFixed(1))
        : 0
    return acc
}

/** 构造结构化错误卡片 HTML，附带可操作的恢复按钮与折叠详情。 */
export function buildErrorCardHtml(msg, retryText) {
    const raw = String(msg || '未知错误')
    let badge = '执行失败'
    let summary = '任务未能完成，可查看详情或重试。'
    let actBtn = retryText
        ? `<button class="btn small primary" type="button" data-act="retry" data-retry="${escAttr(retryText)}">重试</button>`
        : ''

    if (/api\s*key|unauthorized|401|鉴权|密钥/i.test(raw)) {
        badge = '配置异常'
        summary = 'API Key 未配置或鉴权未通过，请打开设置检查服务商与密钥。'
        actBtn = '<button class="btn small primary" type="button" data-act="settings">打开设置</button>'
    } else if (/超时|timeout|timed out|failed to fetch|network|502|503|econnrefused/i.test(raw)) {
        badge = '连接异常'
        summary = '请求超时或本地/上游服务暂不可用，请检查网络后重试。'
    } else if (/只读|保护|eperm|未打开|不可用/i.test(raw)) {
        badge = '文档限制'
        summary = '当前工作簿未打开、为只读状态或工作表受保护，无法写入。'
        actBtn = ''
    }

    return (
        '<div class="error-card">' +
        `<div class="err-head"><span class="err-badge">${esc(badge)}</span><span>无法完成本次操作</span></div>` +
        `<div class="err-summary">${esc(summary)}</div>` +
        `<details class="err-raw"><summary>查看报错详情</summary><pre>${esc(raw)}</pre></details>` +
        (actBtn ? `<div class="err-actions">${actBtn}</div>` : '') +
        '</div>'
    )
}

/** 在助手消息下方渲染本轮输入/缓存命中/+N prefill/输出/平均速度指标条。 */
export function attachMetricsBar(bubble, m, onPersist) {
    const wrap = bubble && bubble.parentElement
    if (!wrap || !m || !m.calls) return
    const old = wrap.querySelector('.msg-metrics')
    if (old) old.remove()

    const cachePct = m.inputTokens > 0 ? Math.round((m.cachedTokens / m.inputTokens) * 100) : 0
    const approx = m.estimated ? '≈' : ''
    const parts = []

    if (m.inputTokens > 0) {
        parts.push(`<span>输入 ${fmtTok(m.inputTokens)}</span>`)
        parts.push(`<span class="m-prefill" title="本次新增 Prefill（未命中缓存）">+${fmtTok(m.prefillTokens)}</span>`)
        parts.push(
            `<span class="m-cache${m.cachedTokens > 0 ? ' hit' : ''}" title="输入缓存命中 ${m.cachedTokens} / ${m.inputTokens}">` +
            `缓存 ${cachePct}%${m.cachedTokens > 0 ? ` (${fmtTok(m.cachedTokens)})` : ''}</span>`
        )
        parts.push('<span class="m-sep">·</span>')
    }
    parts.push(`<span>输出 ${approx}${fmtTok(m.outputTokens)}</span>`)
    if (m.tokPerSec > 0) {
        parts.push(`<span class="m-speed">均速 ${approx}${m.tokPerSec} tok/s</span>`)
    }

    const bar = document.createElement('div')
    bar.className = 'msg-metrics'
    bar.innerHTML = parts.join('')
    bar.title = [
        `输入总计：${m.inputTokens} token（缓存命中 ${m.cachedTokens} · ${cachePct}%，新增 Prefill +${m.prefillTokens}）`,
        `输出总计：${m.outputTokens} token${m.reasoningTokens ? `（含思考 ${m.reasoningTokens}）` : ''}${m.estimated ? '（网关未返回 usage，按字符估算）' : ''}`,
        `平均速度：${m.tokPerSec} tok/s（总耗时 ${fmtMs(m.totalMs)}，含首字 ${fmtMs(m.ttftMs)}）` +
        (m.genTokPerSec ? ` · 纯生成速率 ${m.genTokPerSec} tok/s（${fmtMs(m.genMs)}）` : '') +
        ` · 模型调用 ${m.calls} 次`
    ].join('\n')

    const undo = wrap.querySelector('.undo-pill')
    if (undo) wrap.insertBefore(bar, undo)
    else wrap.appendChild(bar)

    if (bubble._entry) {
        bubble._entry.metrics = { ...m }
        if (typeof onPersist === 'function') onPersist()
    }
}

/** 在完成写操作的助手消息下方附加撤销/提示条（不写入历史存档）。 */
export function attachUndoPill(bubble, writes, backupSheet, checkpointId = '') {
    const wrap = bubble && bubble.parentElement
    if (!wrap || writes <= 0 || wrap.querySelector('.undo-pill')) return
    const pill = document.createElement('div')
    pill.className = 'undo-pill'
    const meta = document.createElement('span')
    meta.className = 'undo-meta'
    meta.textContent = checkpointId
        ? `已执行 ${writes} 步写操作 · 已自动存档`
        : `已执行 ${writes} 步写操作（WPS 脚本修改不支持 Ctrl+Z）`
    pill.appendChild(meta)

    if (checkpointId || backupSheet) {
        const actions = document.createElement('div')
        actions.className = 'undo-actions'
        if (checkpointId) {
            const btn = document.createElement('button')
            btn.className = 'undo-btn'
            btn.type = 'button'
            btn.dataset.act = 'undo-cp'
            btn.dataset.cp = checkpointId
            btn.textContent = '回退到修改前'
            actions.appendChild(btn)
        } else if (backupSheet) {
            const btn = document.createElement('button')
            btn.className = 'undo-btn'
            btn.type = 'button'
            btn.dataset.act = 'undo'
            btn.dataset.backup = backupSheet
            btn.textContent = '撤销修改'
            actions.appendChild(btn)
        }
        const openBtn = document.createElement('button')
        openBtn.className = 'undo-btn'
        openBtn.type = 'button'
        openBtn.dataset.act = 'open-archive'
        openBtn.textContent = '存档中心'
        actions.appendChild(openBtn)
        pill.appendChild(actions)
    }
    wrap.appendChild(pill)
}
