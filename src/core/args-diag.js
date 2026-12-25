/**
 * args-diag.js —— 工具调用参数容错解析、截断诊断与上游上下文超窗识别
 *
 * 从 agent.js 拆出，专注纯函数级的 JSON 容错修复、截断定位与错误分类，零外部依赖。
 */

/** 识别上游 LLM 返回的上下文长度超限错误（HTTP 400/413），用于 Tier 3 自动降限重压自救。 */
export function isContextOverflowError(err) {
    const msg = String(err?.message || err || '')
    return /(?:context[_\s-]?length|maximum context|max(?:imum)?\s+tokens?\s+(?:exceeded|limit)|too many tokens|prompt is too long|input(?:\s+length)?\s+.*too long|tokens?\s+exceed|reduce the length of the messages|HTTP\s*413|\(413\))/i.test(msg)
}

/** 从上游报错文本中尽量提取真实窗口上限（如 "maximum context length is 65536 tokens"）。 */
export function extractModelContextLimit(err) {
    const msg = String(err?.message || err || '')
    const m = /(?:maximum context length is|max(?:imum)?\s+(?:context|input|token)\s*(?:length|limit|size)?\s*(?:is|of|:|=)?\s*|exceeds?\s+(?:the\s+)?(?:limit|max)\s*(?:of)?\s*)(\d{4,7})/i.exec(msg)
    return m ? Number(m[1]) : 0
}

/**
 * 解析模型给出的工具参数（容忍 markdown 围栏、尾逗号、外层引号与前后说明文字）。
 *
 * @param {string} raw 模型给的 arguments 文本
 * @returns {{args: object|null, error?: string}}
 */
export function parseToolArgs(raw) {
    const text = String(raw ?? '').trim()
    if (!text) return { args: {} }

    const attempt = (s) => {
        try {
            const v = JSON.parse(s)
            return (v && typeof v === 'object' && !Array.isArray(v)) ? v : null
        } catch {
            return null
        }
    }

    const stripTrailingCommas = (s) => {
        let res = ''
        let inStr = false
        let esc = false
        for (let i = 0; i < s.length; i++) {
            const ch = s[i]
            if (inStr) {
                res += ch
                if (esc) esc = false
                else if (ch === '\\') esc = true
                else if (ch === '"') inStr = false
                continue
            }
            if (ch === '"') { inStr = true; res += ch; continue }
            if (ch === ',') {
                let j = i + 1
                while (j < s.length && /\s/.test(s[j])) j++
                if (s[j] === '}' || s[j] === ']') continue
            }
            res += ch
        }
        return res
    }

    const direct = attempt(text)
    if (direct) return { args: direct }

    const unfenced = text.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim()
    if (unfenced !== text) {
        const hit = attempt(unfenced) || attempt(stripTrailingCommas(unfenced))
        if (hit) return { args: hit }
    }
    const noTrail = stripTrailingCommas(text)
    if (noTrail !== text) {
        const hit = attempt(noTrail)
        if (hit) return { args: hit }
    }

    const unquoted = text.replace(/^["'`]+|["'`]+$/g, '').trim()
    if (unquoted !== text) {
        const inner = attempt(unquoted) || attempt(stripTrailingCommas(unquoted))
        if (inner) return { args: inner }
    }

    const start = text.indexOf('{')
    const end = text.lastIndexOf('}')
    if (start >= 0 && end > start) {
        const sub = text.slice(start, end + 1)
        const sliced = attempt(sub) || attempt(stripTrailingCommas(sub))
        if (sliced) return { args: sliced }
    }

    return { args: null, error: text.slice(0, 400) }
}

/**
 * 逐字符扫描 JSON，找出「断在哪里、缺的是什么」并给出具体拆分建议。
 *
 * @param {string} raw
 * @param {object} [opt]
 * @param {number} [opt.maxTokens]
 * @param {string} [opt.finishReason]
 */
export function diagnoseArgs(raw, opt = {}) {
    const text = String(raw ?? '')
    const n = text.length
    const maxChars = Number(opt.maxTokens) > 0 ? Math.floor(Number(opt.maxTokens) * 3.2) : null

    const stack = []
    let inString = false
    let escape = false
    let stringStart = -1
    let lastKey = null
    let depth = 0

    for (let i = 0; i < n; i++) {
        const ch = text[i]
        if (inString) {
            if (escape) { escape = false; continue }
            if (ch === '\\') { escape = true; continue }
            if (ch === '"') {
                inString = false
                let k = i + 1
                while (k < n && /\s/.test(text[k])) k++
                if (text[k] === ':') {
                    let s = i - 1
                    while (s > 0 && text[s] !== '"') s--
                    let v = k + 1
                    while (v < n && /\s/.test(text[v])) v++
                    lastKey = { key: text.slice(s + 1, i), at: i, valueAt: v, depth }
                }
            }
            continue
        }
        if (ch === '"') { inString = true; stringStart = i; continue }
        if (ch === '{' || ch === '[') { depth++; stack.push({ ch, at: i, depth }) }
        else if (ch === '}' || ch === ']') { depth = Math.max(0, depth - 1); stack.pop() }
    }

    const unclosed = stack.map((s) => `${s.ch}@${s.at}`)
    const tail = text.slice(-80)

    let openField = null
    if (lastKey) {
        const from = lastKey.valueAt ?? lastKey.at
        openField = {
            key: lastKey.key,
            from,
            chars: n - from,
            share: n ? Math.round(((n - from) / n) * 100) : 0
        }
    }

    const diag = {
        length: n,
        looksTruncated: unclosed.length > 0 || inString || /[:,]\s*$/.test(text),
        unclosedBrackets: unclosed,
        inString,
        ...(inString ? { openStringAt: stringStart } : {}),
        tail,
        ...(openField ? { openField } : {})
    }
    if (maxChars) diag.approxLimitChars = maxChars
    if (opt.finishReason) diag.finishReason = opt.finishReason

    const hints = []
    if (diag.looksTruncated) {
        const nearComplete = unclosed.length <= 1 && !inString && !/[:,]\s*$/.test(text)
        if (nearComplete) {
            hints.push(`参数末尾只缺 ${unclosed.length || 0} 个闭合括号（原文 ${n} 字符），补全后即可执行`)
        } else {
            hints.push(`参数在 ${n} 字符处断开（${inString ? '停在字符串中间' : unclosed.length ? `未闭合：${unclosed.slice(-2).join('、')}` : '停在分隔符后'}）`)
            if (maxChars) hints.push(`本轮输出上限约 ${maxChars} 字符，已用 ${n}`)
            const hot = openField && /^(value|values|rows|data|operations)$/.test(openField.key)
            if (hot) {
                const emphasis = openField.share >= 40
                    ? `最后一个字段是 "${openField.key}"，已写 ${openField.chars} 字符（占全文 ${openField.share}%）—— 超长的大概率就是它`
                    : `最后一个字段是 "${openField.key}"（已写 ${openField.chars} 字符），它最可能是写不下的那一段`
                hints.push(emphasis)
                hints.push(openField.key === 'operations'
                    ? '把 batch 拆成多个较小的 batch（每批 3~5 步）'
                    : '按行分批写：每次 write_range 只带 20~50 行，用不同地址分多次调用')
            } else if (openField) {
                hints.push(`最后一个字段是 "${openField.key}"（已写 ${openField.chars} 字符）`)
            }
            hints.push('下一次调用请缩小参数，不要原样重试')
        }
    }
    if (hints.length) diag.hints = hints
    return diag
}
