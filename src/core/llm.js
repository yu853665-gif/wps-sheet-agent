/**
 * llm.js —— LLM 客户端
 *
 * 支持 OpenAI 兼容接口（OpenAI / DeepSeek / 智谱 / 通义 / 本地 vLLM 等），
 * 走 /chat/completions，自带 SSE 流式解析与 function calling。
 */

/** 默认配置，可被用户配置覆盖。 */
export const DEFAULT_LLM_CONFIG = {
    baseUrl: 'https://api.openai.com/v1',
    apiKey: '',
    hasApiKey: false,
    model: 'gpt-4o-mini',
    temperature: 0.2,
    /*
     * 输出上限即「思考 + 正文」的总预算（推理模型两者共用）。
     *
     * 4096 时真机上出现过「思考 1 万字、正文 0 字」：预算全被思考吃掉，
     * 模型以空 content 收尾，用户看到的是一屏思考加一个没说完的答案。
     * 8192 仍会撞顶，所以放到 16384 —— 上限只是「允许写多长」，
     * 不是预扣费用；实际生成多少 token 才计多少。
     */
    maxTokens: 16384,
    /*
     * 推理模型思考强度：'auto'（默认不显式传参，零 400 风险）| 'off' | 'low' | 'medium' | 'high'
     */
    reasoningEffort: 'auto'
}

/**
 * 按模型家族安全注入思考强度 / 开关参数（auto 不加任何字段）。
 * 上游若不支持这些字段，retryableBadRequestBody 会自动剥离重试。
 * @param {object} body 请求体
 * @param {object} cfg LLM 配置
 * @returns {object}
 */
export function applyReasoningParams(body, cfg) {
    const out = { ...(body || {}) }
    const eff = String(cfg?.reasoningEffort || 'auto').toLowerCase().trim()
    if (!eff || eff === 'auto') return out
    const model = String(cfg?.model || out.model || '')
    if (eff === 'off') {
        if (/\b(o1|o3|o4|gpt-5)/i.test(model)) out.reasoning_effort = 'low'
        else out.enable_thinking = false
        return out
    }
    if (eff === 'low' || eff === 'medium' || eff === 'high') {
        out.reasoning_effort = eff
    }
    return out
}

/**
 * 上游不接受这个大 max_tokens 时的降级记录。
 *
 * 有些网关会把 max_tokens 限制在 8192，超出直接 400。
 * 静默折半会让用户以为「放开了但没变化」，所以把这件事记下来，
 * 由 Agent 在过程区说一句。
 */
let lastLimitNote = ''

/** 取出并清空降级提示（Agent 每轮调一次）。 */
export function takeLimitNote() {
    const t = lastLimitNote
    lastLimitNote = ''
    return t
}

/**
 * 本次页面会话的 id。
 *
 * 服务端会把它作为 `x-opencode-session` 传给 OpenCode 网关（缺这个头会 400
 * MissingSessionID）。用「一次页面会话一个 id」而不是每个请求一个新 id，
 * 这样上游的会话路由才有意义，缓存也能命中。
 */
const LLM_SESSION_ID = (() => {
    try {
        if (globalThis.crypto?.randomUUID) return globalThis.crypto.randomUUID()
    } catch { /* ignore */ }
    return `s-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`
})()

/**
 * 构造请求地址。
 * @param {string} baseUrl
 */
function endpoint(baseUrl, path) {
    const b = String(baseUrl || '').replace(/\/+$/, '')
    return `${b}${path}`
}

/**
 * 判断是否应经由本地服务代理。
 *
 * 浏览器直连第三方 LLM 常因对方未开放 CORS 而失败，
 * 因此优先走同源的本地代理（/llm/chat），失败时再回落直连。
 *
 * @param {object} config LLM 配置
 * @returns {string|null} 代理地址；null 表示直连
 */
function proxyUrl(config) {
    // 显式关闭代理
    if (config.proxy === false) return null
    /*
     * 允许把代理写成完整 URL。
     * Node 里没有 location，harness / 测试跑真模型时只能直连 ——
     * 而某些网关（OpenCode）直连需要额外会话头，走本地 /llm/chat 更稳。
     */
    if (typeof config.proxy === 'string' && /^https?:\/\//i.test(config.proxy)) return config.proxy
    if (typeof location === 'undefined') return null
    const origin = location.origin
    if (!origin || origin === 'null' || !origin.startsWith('http')) return null
    return `${origin}/llm/chat`
}

/**
 * 构造请求头。
 * 走代理时不需要 Authorization（由服务端附加），直连时需要。
 */
function buildHeaders(config, useProxy) {
    const headers = { 'Content-Type': 'application/json' }
    if (useProxy) {
        // 本地服务端启用 --token 时，经由 /llm/chat 代理也必须带上桥接令牌
        const pt = String(config.proxyToken || '').trim()
        if (pt) headers['X-Agent-Token'] = pt
    } else {
        headers.Authorization = `Bearer ${config.apiKey}`
        /*
         * 直连 OpenCode 网关必须带 x-opencode-session，缺了就是 400 MissingSessionID。
         *
         * 面板里走 /llm/chat 代理时这个头由服务端补；但 Node 里没有 location，
         * proxyUrl 返回 null，于是走直连 —— 以前这条路径**必然 400**，
         * 表现为「harness 跑不了真模型」。不补这个头，headless 实测就是废的。
         */
        if (isOpencodeGateway(config.baseUrl)) headers['x-opencode-session'] = LLM_SESSION_ID
    }
    return headers
}

/** 上游是否是 OpenCode 网关（只有它要求会话头）。 */
function isOpencodeGateway(baseUrl) {
    try {
        return /(^|\.)opencode\.ai$/i.test(new URL(String(baseUrl || '')).hostname)
    } catch { return false }
}

/**
 * 把「用户点停止」和「等太久」合成一个可重置的取消信号。
 *
 * 为什么需要它：fetch 和 reader.read() 本身都没有超时。上游一旦不响应，
 * 这个 Promise 就永远不 resolve —— 面板的 streaming 标志永远为真，
 * `_busy` 也永远不复位，之后每次按回车都被静默拦下，用户只能重启面板。
 * 表现不是「报错」，而是「键盘坏了」，这才是最难查的那种。
 *
 * reset(ms) 用于流式：收到数据就重新计时，等的是「多久没有新数据」，
 * 而不是「总共多久」—— 长回答本来就要几分钟，不能整体掐断。
 *
 * @param {AbortSignal | null | undefined} signal 用户取消
 * @param {number} ms 超时毫秒
 */
function makeDeadline(signal, ms) {
    const ctrl = new AbortController()
    let wait = Number(ms) > 0 ? Number(ms) : 120000
    let timer = null

    const arm = () => {
        if (timer) clearTimeout(timer)
        timer = setTimeout(() => {
            /*
             * 打标记再 abort。
             *
             * 打在 signal 上而不是闭包里：requestCompletion 的 catch 会把
             * 网络异常当成「代理不可用」并自动回落直连。不加这个标记，
             * 一次超时会变成「代理超时 + 直连再超时」——用户干等两倍时间。
             */
            try { ctrl.signal._timedOut = true } catch { /* ignore */ }
            try { ctrl.abort() } catch { /* ignore */ }
        }, wait)
    }

    const onUserAbort = () => {
        if (timer) clearTimeout(timer)
        try { ctrl.abort() } catch { /* ignore */ }
    }

    if (signal) {
        if (signal.aborted) onUserAbort()
        else signal.addEventListener('abort', onUserAbort, { once: true })
    }
    arm()

    return {
        signal: ctrl.signal,
        get timedOut() { return !!ctrl.signal._timedOut },
        /** 重新计时（流式每收到一块数据调用一次） */
        reset(nextMs) {
            if (Number(nextMs) > 0) wait = Number(nextMs)
            if (!ctrl.signal.aborted) arm()
        },
        /** 清掉计时器与监听，避免长任务里越积越多 */
        done() {
            if (timer) clearTimeout(timer)
            timer = null
            if (signal) signal.removeEventListener('abort', onUserAbort)
        }
    }
}

/** 超时说明统一口径：告诉用户「等的是哪一段」，而不是只说一句超时。 */
function timeoutMessage(kind, ms) {
    const sec = Math.round(ms / 1000)
    const what = kind === 'idle' ? `${sec} 秒没有收到任何新数据` : `${sec} 秒内没有响应`
    return `LLM 请求超时：${what}。检查网络与 API 地址；若模型确实很慢，可在设置里换一个更快/更稳的服务商。`
}

/**
 * 发起补全请求：优先本地代理，必要时回落直连。
 *
 * 回落策略刻意保守：只有代理**链路本身不可用**（网络错误 / 5xx / 404 路由缺失）才直连。
 * 代理返回 4xx 说明是密钥或参数问题 —— 直连只会被 CORS 拦成更难懂的错误，
 * 把真实原因盖掉。
 *
 * @param {object} cfg LLM 配置
 * @param {object} body 请求体（不含代理私有字段）
 * @param {AbortSignal} [signal] 取消信号
 * @returns {Promise<Response>} 已确认 ok 的响应
 */
/**
 * HTTP 400/422 参数兼容性自动降级重试（代理路径与直连路径共用）：
 *   - max_tokens 过大时自动折半重试
 *   - 上游拒绝 reasoning_effort / enable_thinking / thinking 时自动剥离重试
 *   - 老版兼容网关拒绝 stream_options 时自动剥离重试
 */
function retryableBadRequestBody(body, status, text) {
    if (status !== 400 && status !== 422) return null
    const tooBig = /max[_\s-]?tokens?/i.test(text) && Number(body.max_tokens) > 2048
    if (tooBig) {
        const smaller = Math.max(2048, Math.floor(Number(body.max_tokens) / 2))
        lastLimitNote = `上游不接受 max_tokens=${body.max_tokens}，已自动降到 ${smaller}`
        return { ...body, max_tokens: smaller }
    }
    const hasThinkingParam = body.reasoning_effort !== undefined || body.enable_thinking !== undefined || body.thinking !== undefined
    if (hasThinkingParam && /reasoning[_\s-]?effort|enable[_\s-]?thinking|thinking|extra[_\s-]?forbidden|unrecognized|unknown\s+field|invalid\s+param/i.test(text)) {
        const stripped = { ...body }
        delete stripped.reasoning_effort
        delete stripped.enable_thinking
        delete stripped.thinking
        lastLimitNote = '上游不支持思考强度参数，已自动忽略并重试'
        return stripped
    }
    if (body.stream_options && /stream[_\s-]?options|include[_\s-]?usage/i.test(text)) {
        const stripped = { ...body }
        delete stripped.stream_options
        return stripped
    }
    return null
}

/** 判断是否有可用密钥（显式明文 Key，或走本地代理使用服务端托管 Key）。 */
function hasUsableKey(cfg) {
    return Boolean(cfg.apiKey || (cfg.hasApiKey && proxyUrl(cfg)))
}

/** 构造结构化 LLM 错误（保留 HTTP status / code / retryable / fromUpstream / retryAfterMs）。 */
export function makeLlmError(message, meta = {}) {
    const err = new Error(message)
    const status = Number(meta.status) || 0
    err.status = status
    err.code = meta.code || (
        status === 429 ? 'ERATELIMIT'
            : (status === 401 || status === 403) ? 'EAUTH'
                : (status === 408 || status === 504) ? 'ETIMEOUT'
                    : status >= 500 ? 'EUPSTREAM'
                        : status >= 400 ? 'EBADREQUEST'
                            : 'ENETWORK'
    )
    err.retryable = meta.retryable !== undefined
        ? !!meta.retryable
        : (status === 429 || status === 408 || status === 500 || status === 502 || status === 503 || status === 504 || status === 0)
    err.fromUpstream = !!meta.fromUpstream
    if (meta.retryAfterMs !== undefined && Number(meta.retryAfterMs) > 0) {
        err.retryAfterMs = Number(meta.retryAfterMs)
    }
    return err
}

function isRetryableHttpStatus(status) {
    return status === 429 || status === 500 || status === 502 || status === 503 || status === 504
}

function parseRetryAfterMs(headerVal) {
    if (!headerVal) return 0
    const raw = String(headerVal).trim()
    if (!raw) return 0
    if (/^\d+(?:\.\d+)?$/.test(raw)) {
        return Math.min(10000, Math.max(0, Math.round(Number(raw) * 1000)))
    }
    const ts = Date.parse(raw)
    if (Number.isFinite(ts)) {
        return Math.min(10000, Math.max(0, ts - Date.now()))
    }
    return 0
}

function sleepWithAbort(ms, signal) {
    return new Promise((resolve, reject) => {
        if (signal?.aborted) {
            const abortErr = new Error('已取消')
            abortErr.name = 'AbortError'
            abortErr.code = 'EABORT'
            abortErr.retryable = false
            return reject(abortErr)
        }
        const timer = setTimeout(() => {
            if (signal) signal.removeEventListener('abort', onAbort)
            resolve()
        }, Math.max(0, ms))
        const onAbort = () => {
            clearTimeout(timer)
            const abortErr = new Error('已取消')
            abortErr.name = 'AbortError'
            abortErr.code = 'EABORT'
            abortErr.retryable = false
            reject(abortErr)
        }
        if (signal) signal.addEventListener('abort', onAbort, { once: true })
    })
}

function computeBackoffMs(attempt, retryBaseMs, retryAfterMs) {
    if (retryAfterMs > 0) return Math.min(8000, retryAfterMs)
    const jitter = 0.85 + Math.random() * 0.3
    return Math.min(8000, Math.round(retryBaseMs * Math.pow(2, attempt) * jitter))
}

async function requestCompletion(cfg, body, signal) {
    const proxy = proxyUrl(cfg)
    const maxRetries = Number.isInteger(cfg.maxRetries) && cfg.maxRetries >= 0
        ? Math.min(cfg.maxRetries, 5)
        : 2
    const retryBaseMs = Number.isFinite(Number(cfg.retryBaseMs)) && Number(cfg.retryBaseMs) >= 0
        ? Number(cfg.retryBaseMs)
        : 800

    for (let attempt = 0; attempt <= maxRetries; attempt++) {
        let failure = null
        let fallbackToDirect = false

        if (proxy) {
            const useSavedKey = !cfg.apiKey && !!cfg.hasApiKey
            try {
                const reqPayload = useSavedKey
                    ? { ...body, baseUrl: cfg.baseUrl, useSavedKey: true, session: LLM_SESSION_ID }
                    : { ...body, baseUrl: cfg.baseUrl, apiKey: cfg.apiKey, session: LLM_SESSION_ID }
                const res = await fetch(proxy, {
                    method: 'POST',
                    headers: buildHeaders(cfg, true),
                    body: JSON.stringify(reqPayload),
                    signal
                })
                if (res.ok) return res
                const text = await res.text().catch(() => '')
                const degraded = retryableBadRequestBody(body, res.status, text)
                if (degraded) return requestCompletion(cfg, degraded, signal)
                const fromUpstream = res.headers?.get?.('x-llm-proxy-upstream') === '1'
                const retryAfterMs = parseRetryAfterMs(res.headers?.get?.('retry-after'))
                failure = { status: res.status, message: text.slice(0, 500), fromUpstream, retryAfterMs }
            } catch (e) {
                // 用户主动停止、或已经超时：都不要当作「代理不可用」再回落一次
                if (signal?.aborted) throw e
                failure = { status: 0, message: `代理不可用：${e?.message || e}`, fromUpstream: false, retryAfterMs: 0 }
            }

            // 上游真实返回的 5xx 不应误判为「本地代理不可用」而回落直连 CORS；
            // 使用服务端托管密钥（无本地明文 apiKey）时同样禁止直连。
            const canFallbackDirect = !!cfg.apiKey && !failure.fromUpstream &&
                (!failure.status || failure.status >= 500 || failure.status === 404) &&
                cfg.fallbackDirect !== false
            if (canFallbackDirect) {
                fallbackToDirect = true
            } else if (failure.fromUpstream && isRetryableHttpStatus(failure.status) && attempt < maxRetries && !signal?.aborted) {
                const delay = computeBackoffMs(attempt, retryBaseMs, failure.retryAfterMs)
                lastLimitNote = `上游返回 HTTP ${failure.status}，已自动退避重试（第 ${attempt + 1}/${maxRetries} 次）`
                await sleepWithAbort(delay, signal)
                continue
            } else {
                throw makeLlmError(`LLM 请求失败（${failure.status || '网络'}）：${failure.message}`, {
                    status: failure.status,
                    fromUpstream: failure.fromUpstream,
                    retryAfterMs: failure.retryAfterMs
                })
            }
        }

        if (!proxy || fallbackToDirect) {
            let res
            try {
                res = await fetch(endpoint(cfg.baseUrl, '/chat/completions'), {
                    method: 'POST',
                    headers: buildHeaders(cfg, false),
                    body: JSON.stringify(body),
                    signal
                })
            } catch (e) {
                if (signal?.aborted) throw e
                if (attempt < maxRetries) {
                    const delay = computeBackoffMs(attempt, retryBaseMs, 0)
                    lastLimitNote = `LLM 网络连接异常，已自动退避重试（第 ${attempt + 1}/${maxRetries} 次）`
                    await sleepWithAbort(delay, signal)
                    continue
                }
                throw makeLlmError(`LLM 网络请求失败：${e?.message || e}`, {
                    status: 0,
                    code: 'ENETWORK',
                    retryable: true
                })
            }
            if (res.ok) return res
            const text = await res.text().catch(() => '')
            const degraded = retryableBadRequestBody(body, res.status, text)
            if (degraded) return requestCompletion(cfg, degraded, signal)
            const retryAfterMs = parseRetryAfterMs(res.headers?.get?.('retry-after'))
            if (isRetryableHttpStatus(res.status) && attempt < maxRetries && !signal?.aborted) {
                const delay = computeBackoffMs(attempt, retryBaseMs, retryAfterMs)
                lastLimitNote = `上游返回 HTTP ${res.status}，已自动退避重试（第 ${attempt + 1}/${maxRetries} 次）`
                await sleepWithAbort(delay, signal)
                continue
            }
            const hint = proxy ? '（代理与直连均失败；直连常被服务商 CORS 拦截）' : ''
            throw makeLlmError(`LLM 请求失败（${res.status}）：${text.slice(0, 500)}${hint}`, {
                status: res.status,
                fromUpstream: true,
                retryAfterMs
            })
        }
    }
    throw makeLlmError('LLM 请求重试耗尽', { status: 0, code: 'ENETWORK', retryable: true })
}

/**
 * 归一化单次 LLM 调用的 token 用量与速度指标。
 * @param {object|null} rawUsage 上游返回的 usage 对象
 * @param {object} timing { tStart, tFirstToken, tEnd, fallbackChars }
 */
export function normalizeUsageMetrics(rawUsage, timing = {}) {
    const u = rawUsage && typeof rawUsage === 'object' ? rawUsage : null
    const tStart = Number(timing.tStart) || Date.now()
    const tEnd = Math.max(tStart + 1, Number(timing.tEnd) || Date.now())
    const tFirst = Number(timing.tFirstToken) > tStart ? Number(timing.tFirstToken) : 0

    const inputTokens = u ? (Number(u.prompt_tokens ?? u.input_tokens ?? 0) || 0) : 0
    const cachedTokens = u
        ? (Number(
            u.prompt_tokens_details?.cached_tokens ??
            u.prompt_cache_hit_tokens ??
            u.cache_read_input_tokens ??
            u.opencode?.tokens?.cache_read ??
            0
        ) || 0)
        : 0
    const prefillTokens = Math.max(0, inputTokens - cachedTokens)

    let outputTokens = u ? (Number(u.completion_tokens ?? u.output_tokens ?? 0) || 0) : 0
    const reasoningTokens = u
        ? (Number(
            u.completion_tokens_details?.reasoning_tokens ??
            u.opencode?.tokens?.reasoning ??
            0
        ) || 0)
        : 0
    let estimated = false
    if (!outputTokens && Number(timing.fallbackChars) > 0) {
        outputTokens = Math.max(1, Math.round(Number(timing.fallbackChars) / 3))
        estimated = true
    }

    const ttftMs = tFirst ? Math.max(0, tFirst - tStart) : 0
    const genMs = tFirst ? Math.max(1, tEnd - tFirst) : Math.max(1, tEnd - tStart)
    const totalMs = Math.max(1, tEnd - tStart)
    // 平均速度：按整次请求总耗时（含首字等待/Prefill）计算累计输出均值
    const tokPerSec = outputTokens > 0 && totalMs > 0
        ? Number((outputTokens / (totalMs / 1000)).toFixed(1))
        : 0
    const genTokPerSec = outputTokens > 0 && genMs > 0
        ? Number((outputTokens / (genMs / 1000)).toFixed(1))
        : 0

    return {
        inputTokens,
        cachedTokens,
        prefillTokens,
        outputTokens,
        reasoningTokens,
        ttftMs,
        genMs,
        totalMs,
        tokPerSec,
        genTokPerSec,
        estimated
    }
}

/**
 * 从正文中剥离内联 <think>...</think> 思考标签（兼容 vLLM / Ollama / LM Studio 等不拆分 reasoning_content 的网关）。
 * @param {string} raw
 * @returns {{ content: string, reasoning: string }}
 */
export function splitInlineThink(raw) {
    const text = String(raw ?? '')
    if (!text || !text.includes('<think>')) return { content: text, reasoning: '' }
    const thoughts = []
    let cleaned = text.replace(/<think>([\s\S]*?)<\/think>/gi, (_, inner) => {
        if (inner && inner.trim()) thoughts.push(inner.trim())
        return ''
    })
    // 处理未闭合的尾部 <think>...（被 max_tokens 截断时）
    const openIdx = cleaned.search(/<think>/i)
    if (openIdx >= 0) {
        const tail = cleaned.slice(openIdx + 7).trim()
        if (tail) thoughts.push(tail)
        cleaned = cleaned.slice(0, openIdx)
    }
    return {
        content: cleaned.replace(/^\s*\n+/, ''),
        reasoning: thoughts.join('\n\n')
    }
}

/**
 * 流式增量 <think>...</think> 分流状态机：
 * 即使标签被拆在两个 SSE chunk 之间（例如 "<thi" + "nk>"），也能精准分流到 reasoning / content。
 */
export function createThinkTagSplitter({ onReasoning, onText } = {}) {
    const OPEN = '<think>'
    const CLOSE = '</think>'
    let inThink = false
    let pending = ''
    let sawContent = false

    const partialTagLen = (buf, tag) => {
        const low = buf.toLowerCase()
        const max = Math.min(buf.length, tag.length - 1)
        for (let k = max; k >= 1; k--) {
            if (low.endsWith(tag.slice(0, k))) return k
        }
        return 0
    }

    const emitText = (s) => {
        if (!s) return
        // 刚结束 </think> 后跳过紧邻的纯空白换行，避免正文开头多出空行
        let out = s
        if (!sawContent) {
            out = out.replace(/^\s+/, '')
            if (!out) return
            sawContent = true
        }
        if (onText) onText(out)
    }

    const push = (chunk) => {
        if (!chunk) return
        pending += chunk
        while (pending.length) {
            if (inThink) {
                const idx = pending.toLowerCase().indexOf(CLOSE)
                if (idx >= 0) {
                    const part = pending.slice(0, idx)
                    if (part && onReasoning) onReasoning(part)
                    pending = pending.slice(idx + CLOSE.length)
                    inThink = false
                    continue
                }
                const keep = partialTagLen(pending, CLOSE)
                const safe = pending.slice(0, pending.length - keep)
                if (safe && onReasoning) onReasoning(safe)
                pending = pending.slice(pending.length - keep)
                break
            } else {
                const idx = pending.toLowerCase().indexOf(OPEN)
                if (idx >= 0) {
                    const before = pending.slice(0, idx)
                    if (before) emitText(before)
                    pending = pending.slice(idx + OPEN.length)
                    inThink = true
                    continue
                }
                const keep = partialTagLen(pending, OPEN)
                const safe = pending.slice(0, pending.length - keep)
                if (safe) emitText(safe)
                pending = pending.slice(pending.length - keep)
                break
            }
        }
    }

    const flush = () => {
        if (!pending) return
        if (inThink) { if (onReasoning) onReasoning(pending) }
        else emitText(pending)
        pending = ''
    }

    return { push, flush }
}

/**
 * 调用聊天补全接口（非流式）。
 *
 * @param {object} opt
 * @param {object} opt.config LLM 配置
 * @param {Array}  opt.messages 消息数组
 * @param {Array}  [opt.tools] 工具定义
 * @param {AbortSignal} [opt.signal] 取消信号
 * @returns {Promise<object>} OpenAI 兼容响应体
 */
export async function chatCompletion(opt) {
    const { config, messages, tools, signal } = opt
    const cfg = { ...DEFAULT_LLM_CONFIG, ...(config || {}) }
    if (!hasUsableKey(cfg)) {
        throw makeLlmError('未配置 API Key，请先在设置中填写', { status: 401, code: 'ENOKEY', retryable: false })
    }

    const body = applyReasoningParams({
        model: cfg.model,
        messages,
        temperature: cfg.temperature ?? 0.2,
        max_tokens: cfg.maxTokens ?? 16384,
        stream: false
    }, cfg)
    if (tools && tools.length) {
        body.tools = tools
        body.tool_choice = 'auto'
    }

    /*
     * 非流式整体超时：从发请求到把 JSON 读完，都在计时内。
     * 只给 fetch 加超时是不够的 —— 响应头回来了、正文一直流不完，
     * `res.json()` 会照样挂死。
     */
    const wait = Number(cfg.timeoutMs) > 0 ? Number(cfg.timeoutMs) : 120000
    const guard = makeDeadline(signal, wait)
    const tStart = Date.now()
    try {
        const res = await requestCompletion(cfg, body, guard.signal)
        const data = await res.json()
        const msg = data?.choices?.[0]?.message
        if (msg && typeof msg.content === 'string' && msg.content.includes('<think>')) {
            const split = splitInlineThink(msg.content)
            msg.content = split.content
            if (split.reasoning) {
                const prev = typeof msg.reasoning_content === 'string' ? msg.reasoning_content : ''
                msg.reasoning_content = prev ? `${prev}\n${split.reasoning}` : split.reasoning
            }
        }
        const fallbackChars = String(msg?.content || '').length + String(msg?.reasoning_content || msg?.reasoning || '').length
        if (data && typeof data === 'object') {
            data._metrics = normalizeUsageMetrics(data.usage, { tStart, tFirstToken: 0, tEnd: Date.now(), fallbackChars })
        }
        return data
    } catch (e) {
        if (guard.timedOut) {
            throw makeLlmError(timeoutMessage('first', wait), { status: 408, code: 'ETIMEOUT', retryable: true })
        }
        throw e
    } finally {
        guard.done()
    }
}

/**
 * 流式调用，逐块回调增量文本与工具调用增量。
 *
 * @param {object} opt
 * @param {function} opt.onText 文本增量回调
 * @param {function} [opt.onToolCall] 工具调用增量回调
 * @param {AbortSignal} [opt.signal]
 * @returns {Promise<object>} 汇总后的 { content, toolCalls }
 */
export async function chatCompletionStream(opt) {
    const { config, messages, tools, signal, onText, onToolCall, onReasoning } = opt
    const cfg = { ...DEFAULT_LLM_CONFIG, ...(config || {}) }
    if (!hasUsableKey(cfg)) {
        throw makeLlmError('未配置 API Key，请先在设置中填写', { status: 401, code: 'ENOKEY', retryable: false })
    }

    const body = applyReasoningParams({
        model: cfg.model,
        messages,
        temperature: cfg.temperature ?? 0.2,
        max_tokens: cfg.maxTokens ?? 16384,
        stream: true,
        stream_options: { include_usage: true }
    }, cfg)
    if (tools && tools.length) {
        body.tools = tools
        body.tool_choice = 'auto'
    }

    const wait = Number(cfg.timeoutMs) > 0 ? Number(cfg.timeoutMs) : 120000
    const idle = Number(cfg.idleTimeoutMs) > 0 ? Number(cfg.idleTimeoutMs) : 120000
    const guard = makeDeadline(signal, wait)

    let res
    try {
        res = await requestCompletion(cfg, body, guard.signal)
    } catch (e) {
        guard.done()
        if (guard.timedOut) {
            throw makeLlmError(timeoutMessage('first', wait), { status: 408, code: 'ETIMEOUT', retryable: true })
        }
        throw e
    }
    if (!res.body) {
        guard.done()
        throw new Error('响应不支持流式读取')
    }

    /*
     * 拿到响应头之后改成「空闲超时」：长回答几分钟是正常的，
     * 该盯的是「多久没有新数据」，而不是总共花了多久。
     */
    guard.reset(idle)

    const reader = res.body.getReader()
    const decoder = new TextDecoder('utf-8')
    let buffer = ''
    let content = ''
    /** 推理模型（DeepSeek R1 / Qwen Thinking 等）的思考过程 */
    let reasoning = ''
    let finishReason = null
    let rawUsage = null
    const tStart = Date.now()
    let tFirstToken = 0
    /** 累积中的工具调用：index -> { id, name, args } */
    const toolAcc = new Map()
    const thinkSplitter = createThinkTagSplitter({
        onReasoning: (t) => {
            reasoning += t
            if (onReasoning) onReasoning(t)
        },
        onText: (t) => {
            content += t
            if (onText) onText(t)
        }
    })

    /** 处理一个完整的 SSE 事件块。 */
    const handleChunk = (chunk) => {
            for (const line of chunk.split('\n')) {
                const trimmed = line.trim()
                if (!trimmed.startsWith('data:')) continue
                const data = trimmed.slice(5).trim()
                if (!data || data === '[DONE]') continue

                let json
                try {
                    json = JSON.parse(data)
                } catch {
                    continue
                }
                if (json.error) {
                    const msg = typeof json.error === 'string'
                        ? json.error
                        : (json.error.message || JSON.stringify(json.error))
                    throw new Error(`LLM 流式响应错误：${msg}`)
                }
                if (json.usage && typeof json.usage === 'object') rawUsage = json.usage
                const choice = json.choices?.[0]
                if (choice && choice.finish_reason) finishReason = choice.finish_reason
                const delta = choice?.delta
                if (!delta) continue

                // 推理模型的思考增量：字段名各家不同
                const think = delta.reasoning_content ?? delta.reasoning ?? delta.thinking
                if (typeof think === 'string' && think) {
                    if (!tFirstToken) tFirstToken = Date.now()
                    reasoning += think
                    if (onReasoning) onReasoning(think)
                }

                if (delta.content) {
                    if (!tFirstToken) tFirstToken = Date.now()
                    thinkSplitter.push(delta.content)
                }

                if (delta.tool_calls) {
                    if (!tFirstToken) tFirstToken = Date.now()
                    for (const tc of delta.tool_calls) {
                        let idx = tc.index
                        if (idx === undefined || idx === null) {
                            // 兼容省略 tc.index 的网关（如部分 Ollama / Gemini 代理）：按 tc.id 匹配或顺序分配新槽位
                            if (tc.id) {
                                let matched = null
                                for (const [k, v] of toolAcc.entries()) {
                                    if (v.id === tc.id) { matched = k; break }
                                }
                                idx = matched !== null ? matched : toolAcc.size
                            } else {
                                idx = toolAcc.size ? (toolAcc.size - 1) : 0
                            }
                        }
                        if (!toolAcc.has(idx)) {
                            toolAcc.set(idx, { id: tc.id, name: '', args: '' })
                        }
                        const acc = toolAcc.get(idx)
                        if (tc.id) acc.id = tc.id
                        // 函数名只取第一次出现的那个：按协议首个分片就是完整名字，
                        // 但不少兼容网关每块都重复带上完整 name，
                        // 盲目拼接会得到 "write_rangewrite_range"。
                        if (tc.function?.name && !acc.name) acc.name = tc.function.name
                        if (tc.function?.arguments) acc.args += tc.function.arguments
                        if (onToolCall) onToolCall(acc)
                    }
                }
            }
    }

    /** 从缓冲区里切出所有完整事件。 */
    const drain = () => {
        let sep
        while ((sep = buffer.indexOf('\n\n')) >= 0) {
            const chunk = buffer.slice(0, sep)
            buffer = buffer.slice(sep + 2)
            handleChunk(chunk)
        }
    }

    let streamDone = false
    try {
        while (true) {
            const { value, done } = await reader.read()
            if (done) {
                streamDone = true
                const tail = decoder.decode()
                if (tail) buffer = (buffer + tail).replace(/\r\n/g, '\n')
                break
            }
            // 收到数据就把空闲计时器推后：只有「彻底没动静」才算超时
            guard.reset(idle)
            // 先拼接再统一 CRLF，避免 \r 和 \n 恰好落跨在两个分片边界导致漏切事件
            buffer = (buffer + decoder.decode(value, { stream: true })).replace(/\r\n/g, '\n')
            drain()
        }

        // 流直接结束、末尾事件没跟空行时，残留的最后一段也要处理，否则丢掉最终答复。
        // 注意不能只调 drain()：它只切有 \n\n 的完整事件，残留段永远切不出来。
        buffer = buffer.replace(/\r\n/g, '\n')
        if (buffer.trim()) {
            handleChunk(buffer.trim())
            buffer = ''
        }
        thinkSplitter.flush()
    } catch (e) {
        if (guard.timedOut) {
            throw makeLlmError(timeoutMessage('idle', idle), { status: 408, code: 'ETIMEOUT', retryable: true })
        }
        throw e
    } finally {
        if (!streamDone) {
            try { await reader.cancel() } catch { /* ignore */ }
        }
        try { reader.releaseLock() } catch { /* ignore */ }
        guard.done()
    }

    const toolCalls = [...toolAcc.entries()]
        .sort((a, b) => a[0] - b[0])
        .map(([, t]) => ({
            id: t.id || `call_${Math.random().toString(36).slice(2)}`,
            type: 'function',
            function: { name: t.name, arguments: t.args || '{}' }
        }))

    const toolArgChars = [...toolAcc.values()].reduce((n, t) => n + String(t.args || '').length, 0)
    const metrics = normalizeUsageMetrics(rawUsage, {
        tStart,
        tFirstToken,
        tEnd: Date.now(),
        fallbackChars: content.length + reasoning.length + toolArgChars
    })

    return { content, toolCalls, reasoning, finishReason, usage: rawUsage, metrics }
}

/**
 * 从非流式响应里取思考过程（推理模型才有）。
 *
 * @param {object} resp OpenAI 兼容响应
 * @returns {string} 思考文本；无则空串
 */
export function extractReasoning(resp) {
    const msg = resp?.choices?.[0]?.message
    if (!msg) return ''
    const r = msg.reasoning_content ?? msg.reasoning ?? msg.thinking
    if (typeof r === 'string' && r) return r
    if (typeof msg.content === 'string' && msg.content.includes('<think>')) {
        return splitInlineThink(msg.content).reasoning
    }
    return ''
}

/**
 * 判断模型名是否本身就会输出思考过程。
 *
 * 是的话就不需要再额外做一次「规划」调用 —— 模型已经在思考了。
 *
 * @param {string} model 模型名
 * @returns {boolean}
 */
export function isReasoningModel(model) {
    const m = String(model || '').toLowerCase()
    /*
     * deepseek-v4* 必须算进来。
     *
     * 名字里既没有 r1 也没有 thinking，但它每次都吐 reasoning_content ——
     * 漏判的代价不是「少显示一段思考」，而是**多跑一次规划调用**：
     * 规划只有 220 token，被思考吃光后正文为空，只能把内心独白当计划，
     * 这段假计划还会被塞进历史，模型下一轮照着它「交卷」，一个工具都不调。
     */
    return /reasoner|-r1|r1-|thinking|think-|qwq|o1|o3|o4|deepseek-r|deepseek-v4|qwen3|qwen4/.test(m)
}

/** 从响应中取出工具调用（兼容各家字段命名差异）。 */
export function extractToolCalls(resp) {
    const msg = resp?.choices?.[0]?.message
    if (!msg) return []
    const calls = msg.tool_calls || msg.function_call
    if (!calls) return []
    const arr = Array.isArray(calls) ? calls : [calls]
    return arr.map((c, i) => ({
        id: c.id || `call_${i}`,
        type: 'function',
        function: {
            name: c.function?.name || c.name,
            arguments: c.function?.arguments || c.arguments || '{}'
        }
    }))
}
