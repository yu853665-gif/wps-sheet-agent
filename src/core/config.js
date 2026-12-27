/**
 * config.js —— 配置存储
 *
 * 三层，由近及远：
 *   1. localStorage   —— 同源页面立即可用，页面刷新不丢
 *   2. WPS PluginStorage —— 随加载项走（部分版本仅会话内有效）
 *   3. 服务端 agent-config.json —— **真正的持久化来源**，重开 WPS / 换文档都还在
 *
 * 早期只依赖前两层，导致用户每次打开面板都要重填 API Key。
 */

/** 配置默认值。 */
export const DEFAULTS = {
    llm: {
        baseUrl: 'https://api.deepseek.com/v1',
        apiKey: '',
        hasApiKey: false,
        apiKeyMasked: '',
        model: 'deepseek-chat',
        temperature: 0.2,
        maxTokens: 16384,
        // 是否经由本地服务代理调用模型。留空表示自动（同源且服务可用时用代理）
        proxy: '',
        // 是否展示「思考过程」。关掉可省一轮规划调用
        thinking: true,
        // 模型本身不带推理时，是否先做一次规划再执行
        planFirst: true,
        // 推理模型思考强度：auto（不显式传参，默认）/ off / low / medium / high
        reasoningEffort: 'auto'
    },
    api: {
        // 桥接地址留空表示自动使用当前页面来源（同源部署）
        url: '',
        token: '',
        hasToken: false,
        tokenMasked: ''
    },
    contextLimit: 100000,
    // 工具轮次上限：可在设置里改，硬上限 100
    maxRounds: 16,
    // 启动 WPS 时自动弹出 Agent 面板。ribbon.js 启动时读这个开关（纯 HTTP）。
    autoOpenPane: true,
    // 主题偏好：auto（跟随系统）/ light / dark
    theme: 'auto',
    // 交互模式：agent（可读写表格）/ chat（只读问答，拦截一切修改）
    mode: 'agent',
    // 高危操作前二次确认（删表 / 清空 / 排序 / 去重 / 删行列 / 固化 / 覆盖备份）
    confirmDestructive: false,
    // 最近使用过的模型列表（快捷切换面板展示，最多 6 个）
    recentModels: [],
    // 用户自定义斜杠指令与提示词模板（最多 30 条）
    customTemplates: []
}

/**
 * 常见服务商预设。
 * 用户只需要选一个、填 Key —— 不用再手抄 Base URL 和模型名。
 */
export const PRESETS = [
    { id: 'opencode-go', label: 'OpenCode Go (DeepSeek V4.1 Flash)', baseUrl: 'https://opencode.ai/zen/go/v1', model: 'deepseek-v4.1-flash' },
    { id: 'deepseek', label: 'DeepSeek V3', baseUrl: 'https://api.deepseek.com/v1', model: 'deepseek-chat' },
    { id: 'deepseek-r1', label: 'DeepSeek R1（自带推理）', baseUrl: 'https://api.deepseek.com/v1', model: 'deepseek-reasoner' },
    { id: 'openai', label: 'OpenAI', baseUrl: 'https://api.openai.com/v1', model: 'gpt-4o-mini' },
    { id: 'zhipu', label: '智谱 GLM', baseUrl: 'https://open.bigmodel.cn/api/paas/v4', model: 'glm-4-flash' },
    { id: 'qwen', label: '通义千问', baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1', model: 'qwen-plus' },
    { id: 'moonshot', label: 'Moonshot', baseUrl: 'https://api.moonshot.cn/v1', model: 'moonshot-v1-8k' },
    { id: 'siliconflow', label: 'SiliconFlow', baseUrl: 'https://api.siliconflow.cn/v1', model: 'Qwen/Qwen2.5-7B-Instruct' },
    { id: 'custom', label: '自定义', baseUrl: '', model: '' }
]

const KEY = 'agent_config'

/** 读取本地存储（localStorage 优先，其次 WPS PluginStorage）。 */
function store() {
    try {
        if (window.localStorage) {
            return {
                getItem: (k) => window.localStorage.getItem(k),
                setItem: (k, v) => window.localStorage.setItem(k, v)
            }
        }
    } catch { /* ignore */ }
    try {
        if (window.Application?.PluginStorage) {
            const ps = window.Application.PluginStorage
            return {
                getItem: (k) => ps.getItem(k),
                setItem: (k, v) => ps.setItem(k, v)
            }
        }
    } catch { /* ignore */ }
    return { getItem: () => null, setItem: () => {} }
}

/** 同源服务基址；非同源（file://）时返回空串。 */
export function serviceBase() {
    try {
        if (typeof location === 'undefined') return ''
        const o = location.origin
        if (!o || o === 'null' || !o.startsWith('http')) return ''
        return o
    } catch {
        return ''
    }
}

/** 兼容旧版 WPS Chromium 的浅安全深拷贝（不依赖 Chrome 98+ 的 structuredClone）。 */
function deepClone(obj) {
    return JSON.parse(JSON.stringify(obj))
}

const VALID_EFFORTS = new Set(['auto', 'off', 'low', 'medium', 'high'])

function normalizeTemplates(raw) {
    if (!Array.isArray(raw)) return []
    const out = []
    const seen = new Set()
    for (const item of raw) {
        if (!item || typeof item !== 'object') continue
        const cmd = String(item.cmd || '').trim().replace(/^\/+/, '').slice(0, 24)
        const prompt = String(item.prompt || '').trim().slice(0, 2000)
        if (!cmd || !prompt || seen.has(cmd.toLowerCase())) continue
        seen.add(cmd.toLowerCase())
        const host = item.host === 'sheet' || item.host === 'word' ? item.host : 'all'
        const title = String(item.title || cmd).trim().slice(0, 40)
        const id = String(item.id || `tpl_${Date.now().toString(36)}_${out.length}`).trim().slice(0, 48)
        out.push({ id, cmd, title, host, prompt })
        if (out.length >= 30) break
    }
    return out
}

/** 归一化配置对象，补齐缺省字段。 */
function normalize(parsed) {
    const p = parsed && typeof parsed === 'object' ? parsed : {}
    const theme = p.theme === 'light' || p.theme === 'dark' ? p.theme : 'auto'
    const mode = p.mode === 'chat' ? 'chat' : 'agent'
    const recentRaw = Array.isArray(p.recentModels) ? p.recentModels : []
    const recentModels = [...new Set(recentRaw.map((s) => String(s || '').trim()).filter(Boolean))].slice(0, 6)
    const llmMerged = { ...DEFAULTS.llm, ...(p.llm || {}) }
    const eff = String(llmMerged.reasoningEffort || 'auto').toLowerCase().trim()
    llmMerged.reasoningEffort = VALID_EFFORTS.has(eff) ? eff : 'auto'
    llmMerged.hasApiKey = !!(llmMerged.apiKey || llmMerged.hasApiKey)
    llmMerged.apiKeyMasked = String(llmMerged.apiKeyMasked || '')
    const apiMerged = { ...DEFAULTS.api, ...(p.api || {}) }
    apiMerged.hasToken = !!(apiMerged.token || apiMerged.hasToken)
    apiMerged.tokenMasked = String(apiMerged.tokenMasked || '')
    return {
        llm: llmMerged,
        api: apiMerged,
        contextLimit: Number(p.contextLimit) > 0 ? Number(p.contextLimit) : DEFAULTS.contextLimit,
        maxRounds: Math.min(100, Math.max(1, Math.floor(Number(p.maxRounds) || DEFAULTS.maxRounds))),
        // 只有显式 false 才算关：旧配置文件里没这个字段，必须按「开」处理
        autoOpenPane: p.autoOpenPane !== false,
        theme,
        mode,
        confirmDestructive: !!p.confirmDestructive,
        recentModels,
        customTemplates: normalizeTemplates(p.customTemplates)
    }
}

/** 读取本地缓存的配置（同步，用于首屏）。 */
export function loadConfig() {
    try {
        const raw = store().getItem(KEY)
        if (!raw) return deepClone(DEFAULTS)
        return normalize(JSON.parse(raw))
    } catch {
        return deepClone(DEFAULTS)
    }
}

/**
 * 从服务端读取配置（真正的持久化来源）。
 *
 * 服务未启动时静默回落本地缓存。
 *
 * @returns {Promise<object>} 配置
 */
export async function loadConfigFromService() {
    const local = loadConfig()
    const base = serviceBase()
    if (!base) return local
    const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null
    const timer = ctrl ? setTimeout(() => ctrl.abort(), 3000) : null
    try {
        const res = await fetch(`${base}/config`, {
            headers: authHeaders(),
            signal: ctrl ? ctrl.signal : undefined
        })
        if (!res.ok) return local
        const body = await res.json()
        const remote = body && body.result ? body.result : body
        const remoteLlm = (remote && remote.llm) || {}
        const remoteApi = (remote && remote.api) || {}

        // 服务端还没有内容：保留本地缓存，并把它补写上去
        const remoteHasContent = !!(remoteLlm.apiKey || remoteLlm.hasApiKey || remoteLlm.baseUrl)
        if (!remoteHasContent) {
            if (local.llm.apiKey) pushToService(local)
            return local
        }

        // 服务端托管密钥（GET /config 已脱敏）：清掉本地残留的明文 apiKey
        const serverManagesKey = !!remoteLlm.hasApiKey
        const merged = normalize({
            llm: {
                ...local.llm,
                ...remoteLlm,
                apiKey: serverManagesKey ? '' : (remoteLlm.apiKey || local.llm.apiKey),
                hasApiKey: serverManagesKey || !!(remoteLlm.apiKey || local.llm.apiKey),
                apiKeyMasked: remoteLlm.apiKeyMasked || local.llm.apiKeyMasked || '',
                baseUrl: remoteLlm.baseUrl || local.llm.baseUrl
            },
            api: {
                ...local.api,
                ...remoteApi,
                token: local.api.token || remoteApi.token || '',
                hasToken: !!(remoteApi.hasToken || local.api.token || remoteApi.token),
                tokenMasked: remoteApi.tokenMasked || local.api.tokenMasked || ''
            },
            contextLimit: remote.contextLimit ?? local.contextLimit,
            maxRounds: remote.maxRounds ?? local.maxRounds,
            autoOpenPane: remote.autoOpenPane !== undefined ? remote.autoOpenPane !== false : local.autoOpenPane,
            theme: remote.theme ?? local.theme,
            mode: remote.mode ?? local.mode,
            confirmDestructive: remote.confirmDestructive !== undefined ? !!remote.confirmDestructive : local.confirmDestructive,
            recentModels: Array.isArray(remote.recentModels) && remote.recentModels.length ? remote.recentModels : local.recentModels,
            customTemplates: Array.isArray(remote.customTemplates) && remote.customTemplates.length ? remote.customTemplates : local.customTemplates
        })
        writeLocal(merged)
        // 服务端缺 Key 而本地有：自动迁移推到服务端托管
        if (!serverManagesKey && !remoteLlm.apiKey && merged.llm.apiKey) pushToService(merged)
        return merged
    } catch {
        return local
    } finally {
        if (timer) clearTimeout(timer)
    }
}

/** 读取运行时鉴权令牌（用户显式配置优先，其次服务端注入的同源内存令牌）。 */
export function getRuntimeToken() {
    try {
        const cfg = loadConfig()
        const t = String(cfg.api?.token || '').trim()
        if (t) return t
    } catch { /* ignore */ }
    try {
        const injected = typeof window !== 'undefined' ? window.__WPS_AGENT_TOKEN__ : (globalThis?.__WPS_AGENT_TOKEN__ || '')
        return String(injected || '').trim()
    } catch {
        return ''
    }
}

/** 鉴权头（用户配置 token 或服务端注入的内存 token）。 */
function authHeaders() {
    const t = getRuntimeToken()
    return t ? { Authorization: `Bearer ${t}` } : {}
}

/** 写本地缓存。 */
function writeLocal(cfg) {
    try {
        store().setItem(KEY, JSON.stringify(cfg))
    } catch { /* ignore */ }
}

/** 把配置推到服务端（失败静默：服务没起也不该阻塞使用）。 */
async function pushToService(cfg) {
    const base = serviceBase()
    if (!base) return false
    try {
        const res = await fetch(`${base}/config`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', ...authHeaders() },
            body: JSON.stringify(cfg)
        })
        if (!res.ok) return false
        try {
            const body = await res.json()
            const r = body && body.result ? body.result : body
            if (r && r.hasApiKey) {
                const cur = loadConfig()
                if (cur.llm.apiKey === cfg.llm?.apiKey) {
                    writeLocal(normalize({
                        ...cur,
                        llm: {
                            ...cur.llm,
                            apiKey: '',
                            hasApiKey: true,
                            apiKeyMasked: String(r.apiKeyMasked || cur.llm.apiKeyMasked || '')
                        },
                        api: {
                            ...cur.api,
                            hasToken: !!r.hasToken || cur.api.hasToken,
                            tokenMasked: String(r.tokenMasked || cur.api.tokenMasked || '')
                        }
                    }))
                }
            }
        } catch { /* ignore */ }
        return true
    } catch {
        return false
    }
}

/** 更新局部配置。 */
export function updateConfig(patch) {
    const cur = loadConfig()
    const nextLlm = { ...cur.llm, ...(patch.llm || {}) }
    const m = String(nextLlm.model || '').trim()
    const baseRecent = Array.isArray(patch.recentModels) ? patch.recentModels : (cur.recentModels || [])
    const recentModels = m
        ? [m, ...baseRecent.filter((x) => x !== m)].slice(0, 6)
        : baseRecent.slice(0, 6)
    const next = normalize({
        llm: nextLlm,
        api: { ...cur.api, ...(patch.api || {}) },
        contextLimit: patch.contextLimit ?? cur.contextLimit,
        maxRounds: patch.maxRounds ?? cur.maxRounds,
        autoOpenPane: patch.autoOpenPane !== undefined ? patch.autoOpenPane !== false : cur.autoOpenPane,
        theme: patch.theme ?? cur.theme,
        mode: patch.mode ?? cur.mode,
        confirmDestructive: patch.confirmDestructive !== undefined ? !!patch.confirmDestructive : cur.confirmDestructive,
        recentModels,
        customTemplates: patch.customTemplates !== undefined ? patch.customTemplates : cur.customTemplates
    })
    writeLocal(next)
    pushToService(next)
    return next
}

/**
 * 反查配置对应的服务商预设。
 * @param {object} llm 配置
 * @returns {object} 预设；无匹配时返回「自定义」
 */
export function matchPreset(llm) {
    const base = String(llm?.baseUrl || '').replace(/\/+$/, '').toLowerCase()
    const model = String(llm?.model || '').toLowerCase()
    // 同一服务商可能有多个模型，优先按 baseUrl + 模型精确匹配
    const byBoth = PRESETS.find(
        (p) => p.baseUrl && p.baseUrl.toLowerCase() === base && p.model.toLowerCase() === model
    )
    if (byBoth) return byBoth
    const byBase = PRESETS.find((p) => p.baseUrl && p.baseUrl.toLowerCase() === base)
    return byBase || PRESETS[PRESETS.length - 1]
}
