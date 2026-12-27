/**
 * budget.js —— 上下文预算管理
 *
 * 目标：整个 Agent 会话的初始上下文（系统提示 + 工具定义 + 技能）保持在 100K token 以内。
 *
 * 做法：
 *  1. 统一用同一个 token 估算器计量所有文本，保证口径一致；
 *  2. 工具定义按「常驻 + 按需」两层组织，常驻部分只放最常用的一组；
 *  3. 技能（skill）按需加载，未命中关键词时不进入上下文；
 *  4. 对话历史与工具结果做裁剪，保证总占用不越界。
 */

/** 预算上限（token）。默认 100K，压缩水位为它的 80%（80K）。 */
export const HARD_LIMIT = 100000

/** 历史的目标水位（硬上限留出的余量）。当前压缩逻辑按 {@link SOFT_RATIO} 走。 */
export const TARGET_LIMIT = 96000

/**
 * 压缩水位：到达上限的这个比例就开始压，而不是贴着硬上限才动手。
 *
 * 为什么不是 1.0：总占用里还有工具定义、系统提示这些不能压的常驻部分，
 * 贴着 100% 再压时，最后几轮一定会超出模型窗口。0.8 意味着默认 100K 的配置
 * 在 80K 开始压缩 —— 既能尽量多留上下文，又留出安全余量。
 */
export const SOFT_RATIO = 0.8

/** 滞回压缩目标比例：触发压缩后一次性压回低水位，避免贴着水位线逐轮震荡击穿缓存。 */
export const COMPACT_RATIO = 0.58

/**
 * token 估算（BPE 校准版，按 Unicode 码点遍历）。
 * CJK 统一表意文字（含 Ext A/B–G/兼容）、假名、韩文及全角/中文标点按 ~1.0 token/字，
 * JSON 结构符号与数字按 ~0.34 token/字符（防止大表 JSON 被低估），其余 ASCII 按 ~0.25 token/字符。
 */
export function estimateTokens(text) {
    if (text == null) return 0
    const s = String(text)
    if (!s) return 0
    let cjk = 0
    let dense = 0
    let other = 0
    for (let i = 0; i < s.length; i++) {
        const cp = s.codePointAt(i)
        if (cp > 0xffff) i++
        if (
            (cp >= 0x4e00 && cp <= 0x9fff) ||   // CJK 统一表意文字
            (cp >= 0x3400 && cp <= 0x4dbf) ||   // CJK 扩展 A
            (cp >= 0x20000 && cp <= 0x323af) || // CJK 扩展 B–G
            (cp >= 0xf900 && cp <= 0xfaff) ||   // CJK 兼容表意文字
            (cp >= 0x3000 && cp <= 0x303f) ||   // CJK 标点
            (cp >= 0xff00 && cp <= 0xffef) ||   // 全角字符
            (cp >= 0x3040 && cp <= 0x30ff) ||   // 日文平假名 + 片假名
            (cp >= 0x31f0 && cp <= 0x31ff) ||   // 片假名音标扩展
            (cp >= 0xac00 && cp <= 0xd7af) ||   // 韩文音节
            (cp >= 0x1100 && cp <= 0x11ff) ||   // 韩文字母
            (cp >= 0x3130 && cp <= 0x318f)      // 韩文兼容字母
        ) {
            cjk++
        } else if (
            (cp >= 48 && cp <= 57) || // 0-9
            cp === 34 || cp === 44 || cp === 58 || // " , :
            cp === 91 || cp === 93 || cp === 123 || cp === 125 // [ ] { }
        ) {
            dense++
        } else {
            other++
        }
    }
    return Math.ceil(cjk * 1.0 + dense * 0.34 + other / 4)
}

/** 估算任意对象的 token（对象走 JSON 序列化）。 */
export function estimateAny(obj) {
    if (obj == null) return 0
    if (typeof obj === 'string') return estimateTokens(obj)
    if (typeof obj === 'number' || typeof obj === 'boolean') return 1
    try {
        return estimateTokens(JSON.stringify(obj))
    } catch {
        return 0
    }
}

/**
 * 上下文账本：跟踪各部分占用并做裁剪。
 */
export class ContextBudget {
    /**
     * @param {object} opt
     * @param {number} [opt.limit] 总预算
     */
    constructor(opt = {}) {
        this.limit = opt.limit ?? TARGET_LIMIT
        this.softRatio = Number.isFinite(opt.softRatio) ? opt.softRatio : SOFT_RATIO
        this.compactRatio = Number.isFinite(opt.compactRatio) ? opt.compactRatio : COMPACT_RATIO
        this.tokenScale = 1
        this._calibrated = false
        this.lastActualInputTokens = 0
        this.peakTokens = 0
        this.parts = new Map()   // name -> { tokens, text, pinned }
        this.history = []        // 对话消息
    }

    /**
     * 压缩水位（token）。
     *
     * 到达这个值就开始压，而不是等到硬上限 —— 常驻部分压不动，
     * 贴着上限跑最后几轮一定会超窗。
     */
    get watermark() {
        return Math.max(1000, Math.floor(this.limit * this.softRatio))
    }

    /** 批量压缩后的目标低水位（token）。 */
    get compactTarget() {
        return Math.max(1000, Math.floor(this.limit * this.compactRatio))
    }

    /**
     * 用上游返回的真实 prompt_tokens 校准估算倍率。
     * @param {number} actualPromptTokens 上游实际计费输入 token
     * @param {number} estimatedPromptTokens 本轮发送前估算的总输入 token
     * @returns {number} 更新后的缩放系数
     */
    calibrate(actualPromptTokens, estimatedPromptTokens) {
        if (!Number.isFinite(actualPromptTokens) || actualPromptTokens <= 0) return this.tokenScale
        this.lastActualInputTokens = Math.round(actualPromptTokens)
        if (this.lastActualInputTokens > this.peakTokens) this.peakTokens = this.lastActualInputTokens
        if (!Number.isFinite(estimatedPromptTokens) || estimatedPromptTokens <= 0) return this.tokenScale
        const rawRatio = actualPromptTokens / estimatedPromptTokens
        const clamped = Math.min(1.8, Math.max(0.6, rawRatio))
        if (!this._calibrated) {
            this.tokenScale = Number(clamped.toFixed(3))
            this._calibrated = true
        } else {
            this.tokenScale = Number((this.tokenScale * 0.5 + clamped * 0.5).toFixed(3))
        }
        return this.tokenScale
    }

    /**
     * 把「缩放后目标总预算」换算成指定部分可用的「未缩放 raw token 额度」。
     * 避免 scaled 目标直接与 raw token 比较导致压不回低水位。
     */
    rawBudgetFor(name, scaledTarget) {
        const target = Number.isFinite(scaledTarget) ? scaledTarget : this.compactTarget
        const availScaled = Math.max(0, target - this.usedWithout(name))
        const scale = Number.isFinite(this.tokenScale) && this.tokenScale > 0 ? this.tokenScale : 1
        return Math.max(1200, Math.floor(availScaled / scale))
    }

    /**
     * 上游报 context_length_exceeded / 413 时自适应收紧预算上限，防止后续轮次继续撞墙。
     */
    shrinkLimitForOverflow(reportedMaxTokens = 0, currentTokens = 0) {
        let next = this.limit
        if (Number.isFinite(reportedMaxTokens) && reportedMaxTokens >= 4096) {
            next = Math.min(next, Math.floor(reportedMaxTokens * 0.9))
        } else {
            const ref = Number.isFinite(currentTokens) && currentTokens > 0 ? Math.min(this.limit, currentTokens) : this.limit
            next = Math.max(16000, Math.floor(ref * 0.78))
        }
        this.limit = Math.max(8000, next)
        return this.limit
    }

    /** 设置/覆盖一个常驻部分（如系统提示、工具定义）。 */
    set(name, text, opt = {}) {
        const pinned = !!opt.pinned
        const prev = this.parts.get(name)
        if (prev && !prev.transient && prev.text === text && prev.pinned === pinned) {
            return prev.tokens
        }
        const tokens = estimateTokens(text)
        this.parts.set(name, { tokens, text, pinned })
        return tokens
    }

    /**
     * 登记一个「临时占用」（只有 token 数、没有正文）。
     *
     * 工具调用历史是单独拼进请求的，不在 history 里；以前它完全不入账，
     * 面板显示 90K 时真实请求可能已经 130K。现在按轮登记，账才对得上。
     *
     * @param {string} name
     * @param {number} tokens
     */
    setTransient(name, tokens) {
        const n = Number.isFinite(tokens) && tokens > 0 ? Math.round(tokens) : 0
        if (!n) {
            this.parts.delete(name)
            return 0
        }
        this.parts.set(name, { tokens: n, text: '', pinned: false, transient: true })
        return n
    }

    /** 除某个部分之外的占用（用于算「还能给工具历史留多少」）。 */
    usedWithout(name) {
        const part = this.parts.get(name)
        const raw = Math.max(0, this.breakdown().rawTotal - (part ? part.tokens : 0))
        return Math.max(0, Math.round(raw * this.tokenScale))
    }

    /** 追加对话消息。 */
    pushMessage(msg) {
        const tokens = estimateAny(msg)
        this.history.push({ ...msg, _tokens: tokens })
        return tokens
    }

    /** 各部分明细。 */
    breakdown() {
        const out = {}
        let partsSum = 0
        for (const [name, p] of this.parts) {
            out[name] = p.tokens
            partsSum += p.tokens
        }
        const historyTokens = this.history.reduce((s, m) => s + m._tokens, 0)
        out.history = historyTokens
        const rawTotal = partsSum + historyTokens
        out.rawTotal = rawTotal
        out.total = Math.round(rawTotal * this.tokenScale)
        if (out.total > this.peakTokens) this.peakTokens = out.total
        out.limit = this.limit
        out.usage = this.limit > 0 ? out.total / this.limit : 0
        out.scale = this.tokenScale
        out.calibrated = this._calibrated
        out.lastActualInputTokens = this.lastActualInputTokens
        out.peakTokens = this.peakTokens
        out.watermark = this.watermark
        out.compactTarget = this.compactTarget
        return out
    }

    /** 当前总占用。 */
    used() {
        return this.breakdown().total
    }

    /**
     * 裁剪历史直到总占用回到限额内。
     * 策略：优先丢弃最旧的、非 pinned 的工具结果；其次丢弃最旧的对话轮次。
     * 始终保留系统提示与工具定义。
     *
     * 特别注意：**第一条用户消息永远不丢**。
     * 那是「用户到底要干什么」，跑到第 40 轮时模型最容易忘的就是这个 ——
     * 忘了就会自作主张改方向，或者反复问「你想做什么」。
     *
     * @param {object} [opt]
     * @param {number} [opt.keepTurns] 至少保留的对话轮数
     * @returns {number} 被裁剪掉的消息条数
     */
    trim(opt = {}) {
        const keepTurns = opt.keepTurns ?? 2
        // 默认压到水位（limit × 0.8），而不是压到硬上限
        const target = Number.isFinite(opt.target) ? Math.min(opt.target, this.limit) : this.watermark
        let dropped = 0

        // 1) 先裁剪工具结果（保留首尾各一小段）
        while (this.used() > target) {
            const idx = this.history.findIndex((m) => m.role === 'tool' && !m._trimmed)
            if (idx < 0) break
            const m = this.history[idx]
            const body = typeof m.content === 'string' ? m.content : ''
            const head = body.slice(0, 200)
            const tail = body.slice(-200)
            m.content = `${head}\n…[已裁剪 ${body.length - 400} 字符]…\n${tail}`
            m._trimmed = true
            m._tokens = estimateAny({ role: m.role, content: m.content })
            dropped++
        }

        /*
         * 2) 再丢弃最旧的用户/助手轮次，但保留下限。
         *
         * anchor = 第一条 user 消息的下标；连同它紧跟的 assistant 一起作为第 0 轮锚点，
         * 确保裁剪后依然保持严格的 user/assistant 成对交替。
         */
        const anchor = this.history.findIndex((m) => m.role === 'user')
        const firstDrop = anchor >= 0
            ? (this.history[anchor + 1]?.role === 'assistant' ? anchor + 2 : anchor + 1)
            : 0
        const protectedCount = firstDrop
        while (this.used() > target && this.history.length - protectedCount > keepTurns * 2) {
            if (firstDrop >= this.history.length) break
            const cur = this.history[firstDrop]
            const next = this.history[firstDrop + 1]
            const count = (cur && next && cur.role !== next.role && this.history.length - protectedCount >= 2) ? 2 : 1
            const removed = this.history.splice(firstDrop, count)
            if (Array.isArray(opt.droppedOut)) opt.droppedOut.push(...removed)
            dropped += removed.length
        }

        // 3) 仍然超限：裁剪常驻的可选部分（未 pinned；临时占用没有正文，跳过）
        if (this.used() > target) {
            for (const [, p] of this.parts) {
                if (p.pinned || p.transient || this.used() <= target) continue
                if (p.text && p.text.length > 400) {
                    const head = p.text.slice(0, 200)
                    const tail = p.text.slice(-200)
                    p.text = `${head}\n…[已裁剪]…\n${tail}`
                    p.tokens = estimateTokens(p.text)
                    dropped++
                }
            }
        }

        return dropped
    }

    /** 组装最终发给模型的消息列表（若存在长期记忆摘要 memory，单点并入 system 消息避免重复入账）。 */
    buildMessages(systemPrompt) {
        const messages = []
        const memPart = this.parts.get('memory')
        const memText = memPart && typeof memPart.text === 'string' ? memPart.text.trim() : ''
        const fullSystem = systemPrompt
            ? (memText ? `${systemPrompt}\n\n【历史会话结构化摘要】\n${memText}` : systemPrompt)
            : (memText ? `【历史会话结构化摘要】\n${memText}` : '')
        if (fullSystem) messages.push({ role: 'system', content: fullSystem })
        for (const m of this.history) {
            messages.push({ role: m.role, content: m.content })
        }
        return messages
    }

    /** 重置 tokenizer 估算校准系数（切换模型后避免沿用旧模型倍率）。 */
    resetCalibration() {
        this.tokenScale = 1
        this._calibrated = false
        this.lastActualInputTokens = 0
    }

    /** 清空历史（保留常驻部分；临时占用一并清掉，别把上一轮的账留着）。 */
    reset() {
        this.history = []
        this.resetCalibration()
        this.peakTokens = 0
        for (const [name, p] of this.parts) {
            if (p.transient) this.parts.delete(name)
        }
    }
}

/**
 * 工具结果裁剪：把大块结果压成摘要，避免工具输出吞掉上下文。
 *
 * 关键约束：**结果必须是合法 JSON**。
 *
 * 以前一律按字符数切（头 70% + 尾 20%），于是一次 read_range 回来 20 行
 * 会被切成 `{"rows":20,"values":[["姓名","人数"],` 这种半截 JSON。
 * 模型读到的既不是「数据」也不是「错误」，很容易把上一轮的字段当成这一轮的，
 * 报错归属串乱的另一个来源就在这儿。
 * 现在对象走结构化裁剪：先砍大数组、再砍长字符串，结构始终完整。
 *
 * @param {*} value 工具返回值
 * @param {object} [opt]
 * @param {number} [opt.maxChars] 最大字符数
 * @param {number} [opt.hardMaxChars] 单条结果绝对字符上限（不高于窗口 22%）
 */
export function truncateToolResult(value, opt = {}) {
    /*
     * 工具可以自己声明「这次结果需要多大空间」。
     *
     * read_range 按 maxCells 自己算好了返回几行，结果拿回来后又被这里按
     * 3000 字符砍成 3 行 —— 工具里的分页、预算、提示全部作废，用户看到的是
     * 「rows:52 / totalRows:52 / valuesTruncated:true」这种自相矛盾的回复。
     * 声明用不可枚举的 `_maxChars`（不进 JSON，模型看不到），这里取较大值。
     */
    const declared = value && typeof value === 'object' && Number.isFinite(value._maxChars)
        ? Math.floor(value._maxChars)
        : 0
    const rawMax = Math.max(opt.maxChars ?? 4000, declared)
    const hardCap = Number.isFinite(opt.hardMaxChars) && opt.hardMaxChars > 0 ? Math.floor(opt.hardMaxChars) : Infinity
    const maxChars = Math.min(rawMax, hardCap)
    if (typeof value === 'string') {
        if (value.length <= maxChars) return value
        const head = value.slice(0, Math.floor(maxChars * 0.7))
        const tail = value.slice(-Math.floor(maxChars * 0.2))
        return `${head}\n…[结果已裁剪，原长度 ${value.length} 字符]…\n${tail}`
    }

    if (value === undefined) return 'null'
    const full = safeStringify(value)
    if (full.length <= maxChars) return full

    const shrunk = shrinkValue(value, maxChars)
    const text = safeStringify(shrunk)
    if (text.length <= maxChars) return text

    // 极端情况（单个超长字符串字段）也返回合法 JSON，避免把半截 JSON 喂给模型
    const previewLen = Math.max(80, maxChars - 120)
    return JSON.stringify({
        truncated: true,
        originalLength: text.length,
        preview: text.slice(0, previewLen)
    })
}

/** JSON.stringify 的安全版本：循环引用或 undefined 时给合法字符串。 */
function safeStringify(v) {
    try {
        const s = JSON.stringify(v)
        return s === undefined ? 'null' : s
    } catch {
        return JSON.stringify({ value: String(v) })
    }
}

/**
 * 结构字段：表名 / 簿名 / 列名这类**索引**，不能按体积随便砍。
 *
 * 实测：一个 25 张表的簿，`list_sheets` 的 `sheets` 有 25 项、每条 4~8 字，
 * 总共不到 200 字符 —— 却因为「数组长度 > 6」被压成 4 项加一句「共 25 项」。
 * 于是「有哪些表」这个唯一该由它回答的问题，变成了必须猜。
 * 这些键最多保留 200 项（足够真实工作簿），超过才省略并标注。
 */
const STRUCT_KEYS = new Set([
    'sheets', 'allSheets', 'sheetMeta', 'books', 'bookList', 'names', 'columns',
    'issuesSummary', 'entries', 'footerPreviews', 'unupdatedPageFields', 'conflicts'
])
const STRUCT_MAX = 200

function shrinkStruct(out) {
    for (const k of Object.keys(out)) {
        if (!STRUCT_KEYS.has(k) || !Array.isArray(out[k]) || out[k].length <= STRUCT_MAX) continue
        out[k] = [...out[k].slice(0, STRUCT_MAX), `…（共 ${out[k].length} 项，只列前 ${STRUCT_MAX}）`]
        out[k + 'Truncated'] = true
    }
    return out
}

/**
 * 结构化压缩：优先牺牲「明细数组」，保留结论字段。
 *
 * 顺序很重要 —— 模型最需要的是 error/warning/hint/rows/address 这些
 * 「这个操作到底成没成」，最不需要的是完整数据（它可以重新读一次）。
 */
/**
 * 把一步工具结果压成「能看懂结论」的摘要。
 *
 * 关键是别把数据整块丢掉：模型问「4 个 profile 的结果」，它要的是每列
 * 的 distinct/区间/频次，不是「ok:true」。所以表格类字段留前 20 行，
 * 其余标量全留 —— 既保住信息，也压得住体积。
 */
function digestValue(input, depth = 2) {
    if (input === null || input === undefined) return input
    if (typeof input !== 'object') {
        return typeof input === 'string' && input.length > 240 ? `${input.slice(0, 240)}…` : input
    }
    if (Array.isArray(input)) {
        const keep = depth <= 0 ? 2 : 20
        const rows = input.slice(0, keep).map((x) => digestValue(x, depth - 1))
        if (input.length > keep) rows.push(`…（共 ${input.length} 项，已省略 ${input.length - keep} 项）`)
        return rows
    }
    if (depth <= 0) {
        const keys = Object.keys(input)
        return keys.length <= 6 ? input : `…（${keys.length} 个字段的对象）`
    }
    const out = {}
    for (const [k, v] of Object.entries(input)) {
        if (v === undefined) continue
        if (Array.isArray(v)) {
            // 结构字段（表名清单）在 batch 摘要里也不压：它就是答案本身
            const keep = STRUCT_KEYS.has(k) ? STRUCT_MAX : ((k === 'table' || k === 'rows' || k === 'values') ? 20 : 6)
            out[k] = v.slice(0, keep).map((x) => digestValue(x, depth - 1))
            if (v.length > keep) out[k].push(`…（共 ${v.length} 项）`)
            continue
        }
        out[k] = digestValue(v, depth - 1)
    }
    return out
}

function shrinkValue(input, maxChars) {
    if (input === null || typeof input !== 'object') {
        return typeof input === 'string' && input.length > 400
            ? `${input.slice(0, 400)}…`
            : input
    }
    if (Array.isArray(input)) {
        if (input.length > 8) {
            return [...input.slice(0, 4), `…（省略 ${input.length - 4} 项）`]
        }
        return input
    }

    const out = { ...input }

    /*
     * ① 先对 batch 的 results 做每步摘要（保留全部步骤结论），再决定是否裁剪其他大数组，
     *    避免 7+ 步的 batch 还没摘要就被外层 arrayKeys 一刀砍到只剩 4 步。
     */
    if (Array.isArray(out.results) && safeStringify(out).length > maxChars) {
        out.results = out.results.map((r) => (r && typeof r === 'object'
            ? {
                step: r.step, tool: r.tool, ok: r.ok,
                ...(r.error ? { error: String(r.error).slice(0, 240) } : {}),
                ...(r.result !== undefined ? { result: digestValue(r.result) } : {}),
                ...(r.replay ? { replay: r.replay } : {})
            }
            : r))
    }

    /*
     * ② 大数组：values / rows / columns …
     *    values 是最常见的「大头」，一次只留前几行，并明确标示被省略。
     */
    const arrayKeys = Object.keys(out)
        .filter((k) => Array.isArray(out[k]) && out[k].length > 6 && !STRUCT_KEYS.has(k))
        .sort((a, b) => out[b].length - out[a].length)

    for (const k of arrayKeys) {
        const arr = out[k]
        if (safeStringify(out).length <= maxChars) break
        const keep = k === 'values' || k === 'rows' ? 3 : (k === 'results' ? 8 : 4)
        if (arr.length <= keep) continue
        out[k] = [...arr.slice(0, keep), `…（共 ${arr.length} 项，已省略 ${arr.length - keep} 项）`]
        if (k === 'values') {
            out.valuesTruncated = true
            out.omittedRows = arr.length - keep
            out.truncatedReason = 'transport'
            out.transportNote = `values 被结果体积上限（${maxChars} 字符）压到前 ${keep} 行；` +
                '要读更多请用 read_range 的 maxCells/maxChars 或分段读（offset）。'
        }
        if (k === 'results') out.resultsTruncated = true
    }

    /*
     * 结构字段兜底：即使超限也不许把它们砍成 4 项。
     * 真到这一步说明明细太大，那就该牺牲明细 —— 不能牺牲「有哪些表」。
     */
    if (safeStringify(out).length > maxChars) shrinkStruct(out)

    // ③ 若前面未触发（或压缩后仍略超），再对 results 兜底摘要一次
    if (Array.isArray(out.results) && safeStringify(out).length > maxChars) {
        out.results = out.results.map((r) => (r && typeof r === 'object'
            ? {
                step: r.step, tool: r.tool, ok: r.ok,
                // 错误文本保留到能带位置的程度：ESHAPE/ERANGE 的「哪一行哪一格」就在前 240 字里
                ...(r.error ? { error: String(r.error).slice(0, 240) } : {}),
                ...(r.result !== undefined ? { result: digestValue(r.result) } : {}),
                /*
                 * replay 必须留着：模型靠它「改一个字段重发本步」。
                 * replayOf 已经把参数控制在 1200 字以内，这里不做二次裁剪。
                 */
                ...(r.replay ? { replay: r.replay } : {})
            }
            : r))
    }

    // ③ 仍然超长：从最长的字符串字段开始截断，并标注原长
    if (safeStringify(out).length > maxChars) {
        const strKeys = Object.keys(out)
            .filter((k) => typeof out[k] === 'string' && out[k].length > 200)
            .sort((a, b) => out[b].length - out[a].length)
        for (const k of strKeys) {
            if (safeStringify(out).length <= maxChars) break
            const s = out[k]
            const room = Math.max(120, Math.floor(maxChars / 4))
            out[k] = `${s.slice(0, room)}…（原长 ${s.length} 字符）`
        }
    }

    // ④ 嵌套过的对象：递归压一层（columns 里的 top 列表之类）
    if (safeStringify(out).length > maxChars) {
        for (const k of Object.keys(out)) {
            if (safeStringify(out).length <= maxChars) break
            const v = out[k]
            if (!v || typeof v !== 'object' || Array.isArray(v)) continue
            out[k] = shrinkValue(v, Math.floor(maxChars / 3))
        }
    }

    /*
     * ⑤ 兜底：只留「结论字段」。
     *
     * 到这一步还超长，说明数据本身已经无法保留。
     * 与其把 JSON 切断（模型会误读），不如只留成败与位置 ——
     * 这些字段决定「下一步该干什么」，明细可以重新读。
     */
    if (safeStringify(out).length > maxChars) {
        /*
         * batch 的每步结果在最后的兜底里也要留一份「哪步成了」。
         *
         * 以前 keep 里没有 results，六步批量一旦超体积就整块消失，
         * 只剩 {ok:5, detailOmitted:true} —— 连哪五步成功都看不出来。
         * 这里按步压成 step/tool/ok + 少量结论字段，保证每步都还在。
         */
        const stepKeys = ['sheet', 'address', 'rows', 'cols', 'written', 'affected', 'ok',
            'nextOffset', 'headerRow', 'empty', 'truncated', 'createdSheet']
        if (Array.isArray(out.results)) {
            out.results = out.results.slice(0, 30).map((r) => {
                if (!r || typeof r !== 'object') return r
                const base = { step: r.step, tool: r.tool, ok: r.ok }
                if (r.error) base.error = String(r.error).slice(0, 200)
                const res = r.result
                if (res && typeof res === 'object') {
                    const sum = {}
                    for (const k of stepKeys) if (res[k] !== undefined) sum[k] = res[k]
                    if (Object.keys(sum).length) base.summary = sum
                }
                return base
            })
        }
        const keep = ['error', 'code', 'retryable', 'hint', 'warning', 'note', 'message',
            'ok', 'sheet', 'address', 'rows', 'cols', 'affected', 'written', 'createdSheet',
            'needsConfirm', 'truncated', 'settled', 'verify', 'results']
        const slim = {}
        for (const k of keep) {
            if (out[k] !== undefined) slim[k] = out[k]
        }
        /*
         * 结构字段必须跟着走：省掉它们等于把「这个簿有哪些表」从答案里删掉，
         * 调用方只能再发一次完全相同的请求。
         */
        for (const k of STRUCT_KEYS) {
            if (out[k] === undefined) continue
            slim[k] = Array.isArray(out[k]) && out[k].length > 60 ? out[k].slice(0, 60) : out[k]
            if (Array.isArray(out[k]) && out[k].length > 60) slim[k + 'Truncated'] = true
        }
        // 单个字段本身也可能超长，再截一次
        for (const k of Object.keys(slim)) {
            if (typeof slim[k] === 'string' && slim[k].length > 300) {
                slim[k] = `${slim[k].slice(0, 300)}…（原长 ${slim[k].length} 字符）`
            }
        }
        slim.detailOmitted = true
        return slim
    }

    return out
}
