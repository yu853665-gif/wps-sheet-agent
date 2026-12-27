/**
 * common.js —— 双宿主（Sheet / Word）共用的无依赖纯工具函数
 *
 * 严格保持 Chrome 80+ 兼容（不使用 structuredClone / replaceAll / at / Object.hasOwn）。
 */

/**
 * 构造带错误码与可执行提示的 Error 对象。
 * @param {string} code 错误码
 * @param {string} message 错误说明
 * @param {object} [extra] 附加字段（如 hint / retryable / details）
 * @param {Set<string>|null} [hardCodes] 命中时默认将 retryable 设为 false
 */
export function codedError(code, message, extra = {}, hardCodes = null) {
    const raw = String(message || '')
    const head = raw.startsWith(`[${code}]`) ? raw : `[${code}] ${raw}`
    const fullMsg = extra && extra.hint ? `${head}\n→ ${extra.hint}` : head
    const err = new Error(fullMsg)
    err.code = code
    if (extra && typeof extra === 'object') {
        for (const [k, v] of Object.entries(extra)) {
            if (k !== 'hint') err[k] = v
        }
    }
    if (err.retryable === undefined && hardCodes && hardCodes.has(code)) {
        err.retryable = false
    }
    return err
}

/** 常用中英文颜色名 -> 6 位十六进制 RGB。 */
export const NAMED_COLORS = {
    black: '000000', white: 'ffffff', red: 'ff0000', green: '008000',
    blue: '0000ff', yellow: 'ffff00', orange: 'ffa500', purple: '800080',
    gray: '808080', grey: '808080', navy: '000080', teal: '008080',
    darkred: '8b0000', darkblue: '00008b', darkgreen: '006400',
    '黑': '000000', '白': 'ffffff', '红': 'ff0000', '绿': '008000',
    '蓝': '0000ff', '黄': 'ffff00', '灰': '808080', '橙': 'ffa500',
    '深蓝': '1f4e78', '深红': 'c00000'
}

/** 判断颜色值是否合法（支持数字、常用颜色名、3/6 位 hex）。 */
export function isValidColor(color) {
    if (typeof color === 'number') return Number.isFinite(color) && color >= 0 && color <= 0xffffff
    const raw = String(color || '').trim().toLowerCase()
    if (!raw) return false
    if (NAMED_COLORS[raw]) return true
    const clean = raw.replace(/^#/, '').trim()
    return /^[0-9a-fA-F]{3}$/.test(clean) || /^[0-9a-fA-F]{6}$/.test(clean)
}

/**
 * 颜色转 WPS 使用的 BGR 整数（0xBBGGRR）。
 * @param {string|number} color 颜色值
 * @param {object} [opt]
 * @param {boolean} [opt.strict=false] true 时仅接受数字或严格 6 位 hex，非法抛错（表格口径）
 */
export function toBgr(color, opt = {}) {
    if (opt && opt.strict) {
        if (typeof color === 'number') return color
        const s = String(color).replace('#', '').trim()
        if (!/^[0-9a-fA-F]{6}$/.test(s)) {
            throw new Error(`非法颜色值：${color}（应为 6 位十六进制，如 FF0000）`)
        }
        const r = parseInt(s.slice(0, 2), 16)
        const g = parseInt(s.slice(2, 4), 16)
        const b = parseInt(s.slice(4, 6), 16)
        return (b << 16) | (g << 8) | r
    }
    if (typeof color === 'number' && Number.isFinite(color)) return color
    const raw = String(color || '').trim().toLowerCase()
    const clean = (NAMED_COLORS[raw] || raw.replace(/^#/, '')).trim()
    if (/^[0-9a-fA-F]{3}$/.test(clean)) {
        const exp = clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2]
        return (parseInt(exp.slice(4, 6), 16) << 16) | (parseInt(exp.slice(2, 4), 16) << 8) | parseInt(exp.slice(0, 2), 16)
    }
    if (!/^[0-9a-fA-F]{6}$/.test(clean)) return 0
    return (parseInt(clean.slice(4, 6), 16) << 16) | (parseInt(clean.slice(2, 4), 16) << 8) | parseInt(clean.slice(0, 2), 16)
}

/** BGR 整数转 #RRGGBB 大写十六进制字符串。 */
export function fromBgrToHex(bgr) {
    if (typeof bgr !== 'number' || !Number.isFinite(bgr) || bgr < 0) return ''
    const r = bgr & 0xff
    const g = (bgr >> 8) & 0xff
    const b = (bgr >> 16) & 0xff
    const h = (v) => v.toString(16).padStart(2, '0')
    return `#${h(r)}${h(g)}${h(b)}`.toUpperCase()
}

/**
 * 按工具 Schema + 额外别名表校验未知参数（Sheet/Word 共用）。
 * @param {Array} schemas 工具 Schema 数组
 * @param {Record<string, string[]>} extraArgsMap 额外允许的参数映射
 * @param {string} name 工具名
 * @param {any} args 实际入参
 * @param {string} [label=''] 报错前缀标签（可选）
 */
export function assertKnownArgsFromSchemas(schemas, extraArgsMap, name, args, label = '') {
    if (!args || typeof args !== 'object' || Array.isArray(args)) return
    const schema = Array.isArray(schemas) ? schemas.find((t) => t.function && t.function.name === name) : null
    if (!schema) return
    const props = (schema.function.parameters && schema.function.parameters.properties) || {}
    const allowed = new Set(Object.keys(props))
    const extras = (extraArgsMap && extraArgsMap[name]) || []
    for (const k of extras) allowed.add(k)
    if (!label && !allowed.size) return
    const unknown = Object.keys(args).filter((k) => !allowed.has(k))
    if (!unknown.length) return
    const hintList = allowed.size ? [...allowed].join('、') : '（无参数）'
    const prefix = label ? `${label}${name}` : name
    throw codedError('EARGS', `${prefix} 不认识参数：${unknown.join('、')}。`, {
        retryable: false,
        hint: `可用参数：${hintList}`
    })
}

/** 安全读取 localStorage（不可用或抛错时返回 null）。 */
export function safeStorageGet(key) {
    try {
        if (typeof localStorage === 'undefined') return null
        return localStorage.getItem(String(key))
    } catch {
        return null
    }
}

/** 安全写入 localStorage（不可用或配额满时静默返回 false）。 */
export function safeStorageSet(key, val) {
    try {
        if (typeof localStorage === 'undefined') return false
        localStorage.setItem(String(key), String(val))
        return true
    } catch {
        return false
    }
}

/** 安全删除 localStorage 项。 */
export function safeStorageRemove(key) {
    try {
        if (typeof localStorage === 'undefined') return false
        localStorage.removeItem(String(key))
        return true
    } catch {
        return false
    }
}

/**
 * 关键恢复路径（回滚 / 存档还原）吞错诊断统计器。
 * 正常路径零开销；一旦子步骤抛错，记录计数与前 maxWarnings 条摘要回传给回执。
 * @param {number} [maxWarnings=6]
 */
export function createRecoveryCatchTracker(maxWarnings = 6) {
    const warnings = []
    let count = 0
    return {
        record(stage, err) {
            count++
            if (warnings.length < maxWarnings) {
                const msg = String((err && err.message) || err || 'unknown').replace(/\s+/g, ' ').slice(0, 120)
                warnings.push(`${stage}: ${msg}`)
            }
        },
        get count() { return count },
        summary() {
            return count > 0 ? { swallowedErrors: count, restoreWarnings: warnings.slice() } : {}
        }
    }
}
