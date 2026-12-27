/**
 * server.js —— 本地服务（REST API + 加载项托管 + WebSocket 桥接）
 *
 * 只有运行在 WPS 进程内的加载项才能操作当前打开的表格，因此：
 *   外部调用方 ──HTTP──> 本服务 ──WebSocket──> 加载项 ──JSAPI──> 表格
 *
 * 本服务同时托管加载项的静态资源，好处有两个：
 *   1. 加载项以 http:// 加载，绕开 file:// 下 ES 模块与 WebSocket 的同源限制；
 *   2. 加载项与 API 同源，WebSocket 桥接不需要任何跨域处理。
 *
 * 启动：node server/server.js [--port 8787] [--token xxx]
 */

import http from 'node:http'
import { spawn } from 'node:child_process'
import { WebSocketServer } from 'ws'
import { randomUUID, randomBytes, timingSafeEqual } from 'node:crypto'
import { readFileSync, existsSync, statSync, writeFileSync, mkdirSync, readdirSync, renameSync, unlinkSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { homedir } from 'node:os'
import { SessionStore, sessionStoreInfo } from './sessions.js'
import { CheckpointStore, checkpointStoreInfo } from './checkpoints.js'
import { LOG_DIR, LOG_FILE, PID_FILE, SUP_PID_FILE, STOP_FLAG, TOKEN_FILE, isLoopbackHost } from './paths.js'
import { writeJsonAtomic as writeJsonAtomicFile } from './utils.js'
import { createStaticHandler } from './static.js'
import { createGuardian } from './guardian.js'

const __dirname = dirname(fileURLToPath(import.meta.url))

/** 加载项静态资源根目录（构建产物）。 */
/** 进程启动时刻（/health 用来判断是否重启过）。 */
const BOOT_AT = new Date().toISOString()

/** 块登记簿的落盘文件：localStorage 靠不住时它就是唯一能找回「写到哪」的地方。 */
const BLOCKS_FILE = join(LOG_DIR || '.', 'agent-blocks.json')

function readBlockStore() {
    try {
        const raw = readFileSync(BLOCKS_FILE, 'utf8')
        const obj = JSON.parse(raw)
        return obj && typeof obj === 'object' && !Array.isArray(obj) ? obj : {}
    } catch { return {} }
}

function writeJsonAtomic(file, data, pretty = false) {
    writeJsonAtomicFile(file, data, { pretty, ensureDir: true, uniqueTmp: true })
}

function writeBlockStore(all) {
    try {
        writeJsonAtomic(BLOCKS_FILE, all, false)
    } catch { /* 落盘失败不影响写表格本身 */ }
}

/**
 * 进程级 LLM 会话 id。
 *
 * OpenCode 的 Go 网关按 `x-opencode-session` 做会话路由，缺这个头直接回
 * 400 MissingSessionID —— 不是密钥错、也不是模型名错。面板通常会带自己的
 * 会话 id，没带的时候用这个兜底，保证同一进程内路由稳定。
 */
const LLM_SESSION_ID = randomUUID()

// LOG_FILE / PID_FILE / STOP_FLAG 统一在 paths.js 定义（与 watchdog 共用同一份）

const ADDON_ROOT = join(__dirname, '..', 'dist')
const PROJECT_ROOT = join(__dirname, '..')

/**
 * 计算加载项源码指纹（文件数 + 最新 mtime + 总字节数）。
 *
 * 只扫 src/ 与几个入口文件 —— 面板据此判断「要不要重新载入」，
 * 扫整个工程会把 node_modules 也带进来，慢且无意义。
 */
let _verCache = { at: 0, ver: '' }
function addonVersion() {
    if (Date.now() - _verCache.at < 800) return _verCache.ver
    let count = 0
    let maxMtime = 0
    let bytes = 0
    /** 累加一个文件的指纹；stat 失败（文件刚被删/改名）就当没看见 */
    const addFile = (p) => {
        try {
            const st = statSync(p)
            count++
            bytes += st.size
            if (st.mtimeMs > maxMtime) maxMtime = st.mtimeMs
        } catch { /* ignore */ }
    }
    const walk = (dir) => {
        let items = []
        try { items = readdirSync(dir, { withFileTypes: true }) } catch { return }
        for (const it of items) {
            const p = join(dir, it.name)
            if (it.isDirectory()) walk(p)
            else if (/\.(js|mjs|css|html|json)$/.test(it.name)) addFile(p)
        }
    }
    walk(join(PROJECT_ROOT, 'src'))
    for (const f of ['index.html', 'ribbon.xml', 'main.js']) addFile(join(PROJECT_ROOT, f))
    _verCache = { at: Date.now(), ver: `${count}-${Math.round(maxMtime)}-${bytes}` }
    return _verCache.ver
}


/** 数据目录：与 WPS 加载项注册目录同处，便于排查。 */
const DATA_DIR = process.env.WPS_AGENT_DATA_DIR ||
    join(process.env.APPDATA || join(homedir(), 'AppData', 'Roaming'), 'kingsoft', 'wps', 'jsaddons')

/**
 * 用户配置持久化文件。
 *
 * 放在服务端而不是只放加载项里，是因为：
 *  1. WPS 的 PluginStorage 在部分版本上只随会话有效，重开 WPS 就丢；
 *  2. 换文档、重开面板都从同一个来源取，用户不必反复填写。
 */
const USER_CONFIG_FILE = join(DATA_DIR, 'agent-config.json')

/**
 * 会话存储。
 *
 * 对话记录必须活过面板重载与 WPS 重启，所以放在服务端的数据目录里，
 * 而不是面板的 sessionStorage —— 后者每次打开都是新的网页上下文。
 */
const sessions = new SessionStore(DATA_DIR)
/** 检查点存档中心存储（支持工作簿一键时间点回退）。 */
const checkpoints = new CheckpointStore(DATA_DIR)

/** 对密钥做脱敏展示，绝不向 HTTP 调用方回吐明文。 */
export function maskSecret(raw) {
    const s = String(raw || '').trim()
    if (!s) return ''
    if (s.length <= 8) return '***'
    return `${s.slice(0, 4)}****${s.slice(-4)}`
}

/** 返回脱敏后的用户配置：清空明文 apiKey / api.token，改为下发 has* 与 *Masked。 */
export function sanitizeUserConfig(cfg) {
    const src = cfg && typeof cfg === 'object' ? cfg : {}
    const out = JSON.parse(JSON.stringify(src))
    if (out.llm && typeof out.llm === 'object') {
        const rawKey = String(out.llm.apiKey || '').trim()
        out.llm.apiKey = ''
        out.llm.hasApiKey = !!rawKey
        out.llm.apiKeyMasked = maskSecret(rawKey)
    }
    if (out.api && typeof out.api === 'object') {
        const rawTok = String(out.api.token || '').trim()
        out.api.token = ''
        out.api.hasToken = !!rawTok
        out.api.tokenMasked = maskSecret(rawTok)
    }
    return out
}

/** 合并待写入配置，保护已有密钥不被空值或脱敏占位串覆盖，并剥离展示用字段。 */
function mergeUserConfigForSave(prev, body) {
    const p = prev && typeof prev === 'object' ? prev : {}
    const b = body && typeof body === 'object' ? body : {}
    const next = JSON.parse(JSON.stringify(b))

    if (next.llm && typeof next.llm === 'object') {
        const prevKey = String(p.llm?.apiKey || '').trim()
        const prevMask = maskSecret(prevKey)
        const incomingKey = typeof next.llm.apiKey === 'string' ? next.llm.apiKey.trim() : ''
        if (next.llm.clearApiKey === true) {
            next.llm.apiKey = ''
        } else if (incomingKey && incomingKey !== prevMask) {
            next.llm.apiKey = incomingKey
        } else {
            next.llm.apiKey = prevKey
        }
        delete next.llm.hasApiKey
        delete next.llm.apiKeyMasked
        delete next.llm.clearApiKey
    }

    if (next.api && typeof next.api === 'object') {
        const prevTok = String(p.api?.token || '').trim()
        const prevMask = maskSecret(prevTok)
        const incomingTok = typeof next.api.token === 'string' ? next.api.token.trim() : ''
        if (next.api.clearToken === true) {
            next.api.token = ''
        } else if (incomingTok && incomingTok !== prevMask) {
            next.api.token = incomingTok
        } else {
            next.api.token = prevTok
        }
        delete next.api.hasToken
        delete next.api.tokenMasked
        delete next.api.clearToken
    }

    return next
}

/** 读取持久化配置。 */
function readUserConfig() {
    try {
        if (!existsSync(USER_CONFIG_FILE)) return {}
        const raw = readFileSync(USER_CONFIG_FILE, 'utf8')
        const parsed = JSON.parse(raw)
        return parsed && typeof parsed === 'object' ? parsed : {}
    } catch {
        return {}
    }
}

/** 写入持久化配置（临时文件 + rename 原子写，防止崩溃写坏变空）。 */
function writeUserConfig(cfg) {
    try {
        writeJsonAtomic(USER_CONFIG_FILE, cfg, true)
    } catch (e) {
        throw new Error(`写入配置文件失败：${e.message}`)
    }
}

/**
 * 校验浏览器 CORS Origin 是否来自本机或 WPS 加载项内嵌视图。
 * 拒绝任意第三方网站跨站读取 /config（含明文 API Key）或调用本地表格写入接口。
 */
export function isAllowedOrigin(origin) {
    if (!origin) return true
    const s = String(origin).trim()
    if (!s) return true
    // 拒绝 Origin: null（任意第三方网页可通过 <iframe sandbox> 伪造 Origin: null 跨站读取本机 /config）
    if (s === 'null') return false
    try {
        const u = new URL(s)
        if (u.protocol !== 'http:' && u.protocol !== 'https:') return false
        const h = u.hostname.toLowerCase()
        return h === '127.0.0.1' || h === 'localhost' || h === '::1' || h === '[::1]'
    } catch {
        return false
    }
}

/** 校验 POST /config 请求体 schema，拦截异常字段与非法 URL/范围。 */
export function validateUserConfigPayload(body) {
    if (!body || typeof body !== 'object' || Array.isArray(body)) {
        const err = new Error('配置请求体必须是 JSON 对象')
        err.status = 400
        throw err
    }
    const ALLOWED_TOP = new Set([
        'llm', 'api', 'contextLimit', 'maxRounds', 'autoOpenPane',
        'theme', 'mode', 'confirmDestructive', 'recentModels', 'customTemplates'
    ])
    for (const k of Object.keys(body)) {
        if (!ALLOWED_TOP.has(k)) {
            const err = new Error(`不支持的配置字段：${k}`)
            err.status = 400
            throw err
        }
    }
    if (body.llm !== undefined) {
        if (!body.llm || typeof body.llm !== 'object' || Array.isArray(body.llm)) {
            throw Object.assign(new Error('llm 必须是对象'), { status: 400 })
        }
        if (body.llm.baseUrl !== undefined && body.llm.baseUrl !== '') {
            let u
            try { u = new URL(String(body.llm.baseUrl)) } catch {
                throw Object.assign(new Error('llm.baseUrl 不是合法 URL'), { status: 400 })
            }
            if (u.protocol !== 'http:' && u.protocol !== 'https:') {
                throw Object.assign(new Error('llm.baseUrl 仅支持 http/https 协议'), { status: 400 })
            }
        }
        if (body.llm.apiKey !== undefined && typeof body.llm.apiKey !== 'string') {
            throw Object.assign(new Error('llm.apiKey 必须是字符串'), { status: 400 })
        }
        if (body.llm.maxTokens !== undefined && (!Number.isFinite(Number(body.llm.maxTokens)) || Number(body.llm.maxTokens) < 1 || Number(body.llm.maxTokens) > 200000)) {
            throw Object.assign(new Error('llm.maxTokens 必须在 1~200000 之间'), { status: 400 })
        }
    }
    if (body.api !== undefined) {
        if (!body.api || typeof body.api !== 'object' || Array.isArray(body.api)) {
            throw Object.assign(new Error('api 必须是对象'), { status: 400 })
        }
        if (body.api.token !== undefined && typeof body.api.token !== 'string') {
            throw Object.assign(new Error('api.token 必须是字符串'), { status: 400 })
        }
    }
    if (body.contextLimit !== undefined) {
        const n = Number(body.contextLimit)
        if (!Number.isFinite(n) || n < 1000 || n > 2000000) {
            throw Object.assign(new Error('contextLimit 必须在 1000~2000000 之间'), { status: 400 })
        }
    }
    if (body.maxRounds !== undefined) {
        const n = Number(body.maxRounds)
        if (!Number.isFinite(n) || n < 1 || n > 100) {
            throw Object.assign(new Error('maxRounds 必须在 1~100 之间'), { status: 400 })
        }
    }
    if (body.theme !== undefined && !['auto', 'light', 'dark'].includes(body.theme)) {
        throw Object.assign(new Error('theme 仅支持 auto/light/dark'), { status: 400 })
    }
    if (body.mode !== undefined && !['agent', 'chat'].includes(body.mode)) {
        throw Object.assign(new Error('mode 仅支持 agent/chat'), { status: 400 })
    }
    if (body.recentModels !== undefined && (!Array.isArray(body.recentModels) || body.recentModels.length > 20)) {
        throw Object.assign(new Error('recentModels 必须是长度不超过 20 的数组'), { status: 400 })
    }
    if (body.customTemplates !== undefined && (!Array.isArray(body.customTemplates) || body.customTemplates.length > 50)) {
        throw Object.assign(new Error('customTemplates 必须是长度不超过 50 的数组'), { status: 400 })
    }
}

/** 常量时间比较两个 Token，避免时序侧信道。 */
function safeTokenEqual(a, b) {
    const ba = Buffer.from(String(a || ''), 'utf8')
    const bb = Buffer.from(String(b || ''), 'utf8')
    if (!ba.length || ba.length !== bb.length) return false
    return timingSafeEqual(ba, bb)
}

/**
 * 校验 LLM 代理目标地址（精准 SSRF 防护）：
 *  - 仅允许 http/https；
 *  - 硬拦截云元数据与 link-local 地址；
 *  - 默认拦截局域网私网 IP（WPS_AGENT_ALLOW_PRIVATE_LLM=1 可显式放行）；
 *  - 放行本机回环（兼容 Ollama / vLLM / LM Studio），但禁止打到本服务自身端口防自递归。
 */
export function assertSafeLlmUrl(urlStr, ownPort = CONFIG.port) {
    let u
    try { u = new URL(String(urlStr)) } catch {
        throw Object.assign(new Error(`baseUrl 不是合法 URL：${String(urlStr).slice(0, 120)}`), { status: 400 })
    }
    if (u.protocol !== 'http:' && u.protocol !== 'https:') {
        throw Object.assign(new Error(`不支持的 baseUrl 协议：${u.protocol}（仅允许 http/https）`), { status: 400 })
    }
    let h = u.hostname.toLowerCase().replace(/^\[|\]$/g, '')
    if (h.startsWith('::ffff:')) h = h.slice(7)

    // 云元数据主机名与地址（始终硬拦截）
    if (
        h === 'metadata.google.internal' ||
        h === 'metadata.goog' ||
        h === '169.254.169.254' ||
        h === '169.254.170.2' ||
        h === 'fd00:ec2::254' ||
        h === '0.0.0.0'
    ) {
        throw Object.assign(new Error(`出于安全考虑，禁止代理访问元数据/保留地址：${u.hostname}`), { status: 400 })
    }

    // link-local（IPv4 169.254/16 与 IPv6 fe80::/10）
    if (/^169\.254\.\d+\.\d+$/.test(h) || /^fe[89ab][0-9a-f]:/i.test(h)) {
        throw Object.assign(new Error(`出于安全考虑，禁止代理访问链路本地地址：${u.hostname}`), { status: 400 })
    }

    // 本机回环：允许本地模型（Ollama / vLLM / LM Studio），但禁止自递归访问本服务自身端口
    const isLoopback = h === '127.0.0.1' || h === 'localhost' || h === '::1' || /^127\.\d+\.\d+\.\d+$/.test(h)
    if (isLoopback) {
        const effPort = u.port ? Number(u.port) : (u.protocol === 'https:' ? 443 : 80)
        if (ownPort && effPort === Number(ownPort)) {
            throw Object.assign(new Error(`禁止 LLM 代理回环调用本服务自身端口（${effPort}）`), { status: 400 })
        }
        return u
    }

    // 私网 LAN（默认拦截，可通过 WPS_AGENT_ALLOW_PRIVATE_LLM=1 显式放行内网自建模型）
    if (process.env.WPS_AGENT_ALLOW_PRIVATE_LLM !== '1') {
        const isPrivateV4 =
            /^10\.\d+\.\d+\.\d+$/.test(h) ||
            /^192\.168\.\d+\.\d+$/.test(h) ||
            /^172\.(1[6-9]|2\d|3[01])\.\d+\.\d+$/.test(h)
        const isPrivateV6 = /^f[cd][0-9a-f]{2}:/i.test(h)
        if (isPrivateV4 || isPrivateV6) {
            throw Object.assign(
                new Error(`出于安全考虑，默认禁止代理访问私网地址：${u.hostname}（如需内网自建模型请设 WPS_AGENT_ALLOW_PRIVATE_LLM=1）`),
                { status: 400 }
            )
        }
    }
    return u
}

/** 命令行参数解析。 */
function parseArgs(argv) {
    const out = {}
    for (let i = 2; i < argv.length; i++) {
        const a = argv[i]
        if (a === '--port' || a === '-p') out.port = Number(argv[++i])
        else if (a === '--token' || a === '-t') out.token = argv[++i]
        else if (a === '--host') out.host = argv[++i]
        else if (a === '--no-auth') out.noAuth = true
    }
    return out
}

const args = parseArgs(process.argv)

/** 服务配置（优先级：CLI > env > server/config.json > default）。 */
export const CONFIG = {
    port: args.port || Number(process.env.WPS_AGENT_PORT) || 8787,
    host: args.host || process.env.WPS_AGENT_HOST || '127.0.0.1',
    token: args.token || process.env.WPS_AGENT_TOKEN || ''
}

/** 已连接的加载项客户端。 */
const clients = new Set()

/** 等待响应的请求表：id -> { resolve, reject, timer } */
const pending = new Map()

/** 客户端 ID -> 状态。 */
const clientState = new Map()

/* ------------------------------------------------------------------ *
 * 桥接层
 * ------------------------------------------------------------------ */

/** 耗时可能较长的操作（与实际派发的 bridge op 名严格对齐）：给 60 秒超时避免 15 秒误中断。 */
const SLOW_OPS = new Set([
    'read', 'inspect', 'fill_formula', 'sort', 'shift', 'copy', 'format', 'clear',
    'filter_to_sheet', 'filter', 'analyze', 'analyze_sheet', 'audit', 'audit_range',
    'profile', 'group_summary', 'create_pivot', 'link_formulas', 'batch', 'batch_tx', 'manage_sheet', 'manage_workbook', 'sheet',
    'paste_values', 'dedupe', 'remove_duplicates', 'replace', 'coerce_numbers',
    'reconcile', 'recheck', 'trace_formula', 'lint_range',
    'word_thesis', 'word_audit', 'word_toc', 'word_proofread', 'word_preset',
    'word_format', 'word_batch',
    'word_format_thesis', 'word_audit_doc', 'word_insert_toc'
])

/**
 * 参数的简短摘要，只为日志可读（不要把整张表的内容写进日志）。
 */
function briefParams(params) {
    if (!params || typeof params !== 'object') return ''
    const keys = ['address', 'target', 'name', 'tool', 'what', 'formula', 'template', 'action', 'from', 'to']
    const parts = []
    for (const k of keys) {
        if (params[k] === undefined || params[k] === null || params[k] === '') continue
        let v = String(params[k])
        if (v.length > 60) v = `${v.slice(0, 60)}…`
        parts.push(`${k}=${v}`)
    }
    if (Array.isArray(params.values) || Array.isArray(params.value)) {
        const m = params.values || params.value
        parts.push(`rows=${m.length}`)
    }
    return parts.join(' ')
}

/** 按宿主类型（et / wps）筛选已就绪的在线加载项客户端。 */
function clientsFor(targetApp = 'et') {
    const out = []
    for (const ws of clients) {
        if (ws.readyState !== 1) continue
        // 未完成身份识别（ws._appType === null）的客户端先不盲目当作 et，避免 Word 连接瞬间误收表格写命令
        if (!ws._appType) continue
        if (ws._appType === targetApp) out.push(ws)
    }
    return out
}

function selectTargetClient(targets, cmd) {
    if (!targets.length) return null
    if (targets.length === 1) return targets[0]
    const wantBook = String(cmd?.params?.book || '').trim().toLowerCase()
    if (wantBook) {
        for (let i = targets.length - 1; i >= 0; i--) {
            const st = clientState.get(targets[i]._cid)
            const docName = String(st?.document || '').trim().toLowerCase()
            if (docName && (docName === wantBook || docName.endsWith(wantBook) || docName.includes(wantBook))) {
                return targets[i]
            }
        }
    }
    // 默认选最近连接（最后活跃）的单个客户端，绝不把写操作广播到全部窗口造成重复写入
    return targets[targets.length - 1]
}

function dispatch(cmd, timeoutMs, targetApp = 'et') {
    const op = (cmd && cmd.op) || '?'
    const budget = timeoutMs ?? (SLOW_OPS.has(cmd && cmd.op) ? 60000 : 15000)
    const started = Date.now()
    const brief = briefParams(cmd && cmd.params)

    /** 统一的收尾日志。 */
    const trace = (ok, detail) => {
        const dur = Date.now() - started
        const slow = dur >= 1500 ? ' [SLOW]' : ''
        if (ok) console.log(`[op:${targetApp}] ${op} ${dur}ms${slow}  ${brief}`)
        else console.log(`[op:${targetApp}] ${op} ${dur}ms FAILED${slow}  ${brief}  ⟵ ${detail}`)
    }

    return new Promise((resolve, reject) => {
        const targets = clientsFor(targetApp)
        const targetWs = selectTargetClient(targets, cmd)
        if (!targetWs) {
            const label = targetApp === 'wps' ? 'WPS 文字（Word）中打开「文档 Agent」' : 'WPS 表格中打开「表格 Agent」'
            reject(new Error(`没有已连接的 WPS 加载项。请在${label}面板以建立连接。`))
            return
        }
        if (pending.size >= 64) {
            trace(false, `queue full (${pending.size})`)
            const err = new Error('服务繁忙：等待队列已满（上限 64），请稍后重试')
            err.status = 503
            return reject(err)
        }
        // 加载项里的 JS 是单线程：前一个没回来，后面全在排队。
        // 「整体越来越慢」的真相往往就是这个，日志里必须能看出来。
        if (pending.size > 0) {
            console.log(`[queue] ${op} 排在 ${pending.size} 个请求之后`)
        }

        const id = randomUUID()
        const timer = setTimeout(() => {
            pending.delete(id)
            trace(false, `timeout ${budget}ms`)
            reject(new Error(
                `等待加载项响应超时（${budget}ms）。` +
                `常见原因：① WPS 弹出了对话框（如「确认删除工作表」）挡住了加载项线程，请先点掉它；` +
                `② 操作范围过大，缩小区域后重试。`
            ))
        }, budget)

        pending.set(id, {
            targetApp,
            ws: targetWs,
            resolve: (v) => { trace(true); resolve(v) },
            reject: (e) => { trace(false, String(e && e.message || e)); reject(e) },
            timer
        })

        const payload = JSON.stringify({ id, ...cmd })
        try {
            targetWs.send(payload)
        } catch (err) {
            clearTimeout(timer)
            pending.delete(id)
            trace(false, `send failed: ${err?.message || err}`)
            reject(new Error(`向加载项发送命令失败：${err?.message || err}`))
        }
    })
}

/* ------------------------------------------------------------------ *
 * 控制台数据源
 *
 * 为什么要单独读工具定义：
 *   控制台要展示「有哪些功能」，而工具名/描述/参数只在 src/core/tools.js 里。
 *   直接 import 那份模块（Node 下可以，模块顶层没有浏览器依赖），
 *   就不用再维护一份手写清单 —— 否则新增工具时页面永远落后一拍。
 * ------------------------------------------------------------------ */

let _toolCatalogCache = null
let _wordToolCatalogCache = null

async function toolCatalog() {
    if (_toolCatalogCache) return _toolCatalogCache
    try {
        const mod = await import('../src/core/tools.js')
        _toolCatalogCache = mod.TOOL_SCHEMAS || []
    } catch (e) {
        console.warn(`[admin] failed to load tool schemas: ${e.message}`)
        _toolCatalogCache = []
    }
    return _toolCatalogCache
}

async function wordToolCatalog() {
    if (_wordToolCatalogCache) return _wordToolCatalogCache
    try {
        const mod = await import('../src/core/word-tools.js')
        _wordToolCatalogCache = mod.WORD_TOOL_SCHEMAS || []
    } catch (e) {
        console.warn(`[admin] failed to load word tool schemas: ${e.message}`)
        _wordToolCatalogCache = []
    }
    return _wordToolCatalogCache
}

/** REST 接口的用途说明（未登记的新接口会显示为空，至少不会被藏起来）。 */
const REST_DOC = {
    'GET /health': '健康检查：进程、连接数、运行时长',
    'GET /status': '服务与配置摘要',
    'GET /api/sheets': '列出工作表与当前活动表',
    'POST /api/context': '工作簿结构文本（与面板 Agent 同口径）',
    'POST /api/read': '读取区域（offset 分页、visibleOnly 可见行、verify 校验公式）',
    'POST /api/write': '写入值或公式（二维数组；sheets 广播 / verify 自校验）',
    'POST /api/analyze': '多表一站式分析（分组聚合+落块+回读）',
    'POST /api/blocks': '已写块清单（表/区域/时间）',
    'POST /api/blocks/record': '块登记落盘（面板写块时同步一份，防 localStorage 丢）',
    'POST /api/blocks/persisted': '读回落盘的块登记',
    'POST /api/formula': '写单个公式',
    'POST /api/fill-formula': '按模板批量填充公式（自动相对引用平移）',
    'POST /api/fill-series': '填数字序列（名次/编号列）',
    'POST /api/paste-values': '公式固化为静态值',
    'POST /api/replace': '查找替换（跳过公式格）',
    'POST /api/dedupe': '按列去重（默认先备份原区域）',
    'POST /api/filter-to-sheet': '按条件筛选并导出到新表（不改源表）',
    'POST /api/filter': '自动筛选开关（field+criteria 可按条件筛选）',
    'POST /api/clear': '清空内容或格式',
    'POST /api/format': '设置字体/颜色/边框/条件格式',
    'POST /api/merge': '合并或取消合并',
    'POST /api/sort': '排序',
    'POST /api/insert-delete': '插入/删除行列',
    'POST /api/copy': '复制区域（可跨表、可只复制值）',
    'POST /api/autofit': '自适应列宽/行高',
    'POST /api/freeze': '冻结窗格',
    'POST /api/chart': '图表管理（创建/列出/修改/删除/导出图片）',
    'POST /api/image': '表格图片管理（插入/列出/调整/删除/区域导出图片）',
    'POST /api/pivot': '创建数据透视表（auto/native/matrix）',
    'POST /api/link-formulas': '按列名语义生成零错位跨表联动公式（columns/metrics/lookup）',
    'POST /api/sheet': '新增/删除/重命名工作表',
    'POST /api/workbook': '新建/列出/安全关闭工作簿',
    'POST /api/batch-tx': '带 cells/full 事务回滚的批量工具调用',
    'POST /api/recalculate': '重算',
    'POST /api/inspect': '区域概览',
    'POST /api/selection': '当前选区（preview:true 带前几行内容）',
    'POST /api/profile': '列画像：去重值/频次/数值区间（exclude 排除旁注区）',
    'POST /api/audit': '脏数据体检：重复行/文本型数字/首尾空格/同值异型（只读）',
    'POST /api/group-summary': '分组聚合：groupBy + aggs（profile_range 的 REST 版）',
    'POST /api/coerce-numbers': '文本型数字转真数值（格式设 General）',
    'POST /api/cleanup-backups': '列出/清理 _备份_* 表（默认只预览）',
    'POST /api/find': '查找单元格',
    'POST /api/extent': '探测已用区域',
    'POST /api/batch': '一次执行多步',
    'POST /api/probe': '加载项能力与耗时探测',
    'POST /api/reload': '让面板重新载入',
    'POST /api/service/restart': '重启本地服务（单实例安全）',
    'POST /api/service/stop': '停止本地服务（立停止闸门，不自动复活）',
    'GET /api/sessions': '会话列表（?id=xxx 取单个会话全文）',
    'POST /api/sessions': '会话保存/归档/改名/删除/切换',
    'GET /api/checkpoints': '存档中心列表（支持 ?doc=&kind=sheet|word 或 ?id=xxx）',
    'POST /api/checkpoints': '存档中心写入（save/update/delete/clear，支持 kind 隔离）',
    'GET /api/word/info': 'Word 文档基本信息（段数/字数/表格数）',
    'GET /api/word/context': 'Word 文档上下文快照',
    'GET /api/word/selection': 'Word 当前选区快照',
    'GET /api/word/thesis-analyze': 'Word 论文结构与 GB/T 合规分析',
    'GET /api/word/sections': 'Word 分节、页面设置与页眉页脚大纲',
    'GET /api/word/undo': 'Word 内存撤销快照栈列表',
    'POST /api/word/read': 'Word 分页读取段落',
    'POST /api/word/audit': 'Word 文档全面体检',
    'POST /api/word/table': 'Word 插入原生表格（支持三线表）',
    'POST /api/word/insert': 'Word 插入正文段落',
    'POST /api/word/heading': 'Word 插入标题段落',
    'POST /api/word/thesis': 'Word 学术论文专项排版',
    'POST /api/word/proofread': 'Word 本地中文校对与自动修复',
    'POST /api/word/toc': 'Word 目录域插入/刷新/检视',
    'POST /api/word/undo': 'Word 撤销最近 N 步修改',
    'POST /llm/chat': 'LLM 代理（流式 SSE，支持思考强度参数转发）',
    'POST /log': '面板上报错误日志',
    'GET /config': '读取面板配置（API Key 与 Token 已脱敏）',
    'POST /config': '保存面板配置（配置 --token 时需鉴权）',
    'GET /api/version': '加载项源码指纹（热重载用）',
    'GET /admin': '本控制台',
    'GET /api/features': '功能目录（本接口）',
    'GET /api/ops': '最近的操作日志'
}

/** 把 ROUTES 的键转成控制台用的列表（未登记的也列出来）。 */
function restCatalog() {
    const skip = new Set(['GET /admin', 'GET /api/features', 'GET /api/ops', 'GET /favicon.ico'])
    return Object.keys(ROUTES)
        .filter((k) => !skip.has(k))
        .map((k) => {
            const [method, path] = k.split(' ')
            return { method, path, desc: REST_DOC[k] || '' }
        })
}

/**
 * 读日志尾部，只挑「操作类」行。
 *
 * 为什么只挑这些：访问日志里 80% 是 /health 心跳，混进来根本看不清。
 * 控制台要看的是 [op]（每个桥接操作及耗时）、[queue]（排队）、
 * [bridge]（连接）、[client:…]（面板上报的异常）。
 */
function readOpsTail(n) {
    if (!existsSync(LOG_FILE)) return []
    try {
        const all = readFileSync(LOG_FILE, 'utf8').split(/\r?\n/)
        const picked = []
        for (let i = all.length - 1; i >= 0 && picked.length < n; i--) {
            const line = all[i]
            if (!line) continue
            if (/^\s*\[op(?::[^\]]+)?\]|^\s*\[queue\]|\[bridge\]|\[client|\[fatal\]|⟵/.test(line)) {
                picked.push(line.trim())
            }
        }
        return picked.reverse()
    } catch {
        return []
    }
}

/* ------------------------------------------------------------------ *
 * HTTP API
 * ------------------------------------------------------------------ */

const JSON_HEADERS = { 'Content-Type': 'application/json; charset=utf-8' }

/** 写 JSON 响应。 */
function sendJson(res, status, body) {
    const text = JSON.stringify(body, null, 2)
    res.writeHead(status, {
        ...JSON_HEADERS,
        'Content-Length': Buffer.byteLength(text)
    })
    res.end(text)
}

/** 鉴权：token 为空时不校验（仅本机监听时可用）；使用常量时间比较。 */
function authorized(req) {
    if (!CONFIG.token) return true
    if (!req || !req.headers) return false
    const h = String(req.headers['authorization'] || '')
    const bearer = h.startsWith('Bearer ') ? h.slice(7).trim() : ''
    const xToken = String(req.headers['x-agent-token'] || '').trim()
    return safeTokenEqual(bearer, CONFIG.token) || safeTokenEqual(xToken, CONFIG.token)
}

/** 读取请求体 JSON（按 Buffer 拼接后一次性按 UTF-8 解码，严禁逐 chunk 字符串拼接以免切断多字节中文产生 \uFFFD）。 */
function readBody(req, limit = 2 * 1024 * 1024) {
    return new Promise((resolve, reject) => {
        const LIMIT = limit
        const chunks = []
        let byteLen = 0
        let tooLarge = false
        req.on('data', (chunk) => {
            /*
             * 超限不要 destroy 请求。
             *
             * 以前超限直接 `req.destroy()`：连接被掐断，catch 里那条
             * 「请求体过大」的 400 根本写不出去，客户端只看到 `fetch failed` ——
             * 既不知道是大小问题，也不知道上限是多少，只会原样重试。
             * 现在继续把剩余数据排空（不累积），等 end 后正常回一个 413。
             */
            if (tooLarge) return
            const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk)
            byteLen += buf.length
            if (byteLen > LIMIT) {
                tooLarge = true
                chunks.length = 0
                return
            }
            chunks.push(buf)
        })
        req.on('end', () => {
            if (tooLarge) {
                const err = new Error(`请求体过大：上限 ${LIMIT / 1024 / 1024}MB。请拆成多次请求（例如分批 write_range）。`)
                err.status = 413
                return reject(err)
            }
            if (!chunks.length) return resolve({})
            try {
                const raw = Buffer.concat(chunks, byteLen).toString('utf8')
                resolve(JSON.parse(raw))
            } catch {
                reject(new Error('请求体不是合法 JSON'))
            }
        })
        req.on('error', reject)
    })
}

/**
 * 健康检查等元信息接口：直接返回顶层字段，不套 result 包装，
 * 方便负载均衡/监控直接读取。
 */
const RAW_ROUTES = new Set(['GET /health', 'GET /status'])

/**
 * 免鉴权路由。
 *
 * 仅保留健康探测（未鉴权返回最小字段）、源码指纹与已脱敏的配置读取（供 ribbon.js 启动读 autoOpenPane）。
 * 写配置、会话、存档、日志上报全部受 Bearer Token 保护。
 */
const AUTH_EXEMPT = new Set([
    'GET /health', 'GET /api/version', 'GET /config', 'GET /admin'
])

/** 需要自行接管响应（流式）的路由。 */
// 自行接管响应的路由：流式接口，以及需要直接吐静态文件的控制台页面
// （非流式路由只会收到 (body, query)，拿不到 res）
const STREAM_ROUTES = new Set(['POST /llm/chat', 'GET /admin'])

/** 是否打印访问日志。 */
const LOG_REQUESTS = process.env.WPS_AGENT_QUIET !== '1'

/**
 * 打印一行访问日志。
 *
 * 排查加载项是否被 WPS 加载时，这是唯一可靠的依据：
 * WPS 启动时会请求 url+ribbon.xml，日志里能看到它到底拉了什么。
 */
function logRequest(req, res, ms) {
    if (!LOG_REQUESTS) return
    const ua = req.headers['user-agent'] || '-'
    const shortUa = ua.includes('WPS') || ua.includes('Kingsoft') ? '[WPS]' : '     '
    // 错误详情必须落到日志里：只记状态码时，400 到底是 Key 错还是上游拒绝根本分不清
    const err = res._errMsg ? `  ⟵ ${res._errMsg}` : ''
    console.log(
        `  ${new Date().toISOString().slice(11, 19)} ${req.method} ${req.url} ` +
        `-> ${res.statusCode} ${shortUa} ${ms}ms${err}`
    )
}

let activeHttpServer = null

/** 读取看门狗 PID 与存活状态，供 /health 与重启接口使用。 */
function readWatchdogStatus() {
    let watchdogPid = null
    let watchdogAlive = false
    try {
        if (existsSync(SUP_PID_FILE)) {
            const p = Number(readFileSync(SUP_PID_FILE, 'utf8').trim())
            if (p > 0) {
                watchdogPid = p
                process.kill(p, 0)
                watchdogAlive = true
            }
        }
    } catch {
        watchdogAlive = false
    }
    return { watchdogPid, watchdogAlive }
}

/**
 * API 路由表。
 * 每个处理函数收到 (body, query) 并返回结果对象。
 */
const ROUTES = {
    /** 健康检查（未鉴权仅返回最小存活状态，已鉴权返回完整诊断）。 */
    'GET /health': async (_body, _query, _res, req) => {
        if (CONFIG.token && !authorized(req)) {
            return {
                ok: true,
                service: 'wps-sheet-agent',
                clients: clients.size,
                version: '1.0.1'
            }
        }
        const wd = readWatchdogStatus()
        return {
            ok: true,
            service: 'wps-sheet-agent',
            port: CONFIG.port,
            pid: process.pid,
            watchdogPid: wd.watchdogPid,
            watchdogAlive: wd.watchdogAlive,
            uptime: Math.round(process.uptime()),
            startedAt: BOOT_AT,
            clients: clients.size,
            etConnected: clientsFor('et').length,
            wpsConnected: clientsFor('wps').length,
            clientStates: [...clientState.values()],
            checkpoints: checkpoints.list().counts,
            version: '1.0.1'
        }
    },

    'GET /status': async () => ({
        clients: clients.size,
        clients_detail: [...clientState.values()],
        // 会话条数：排查「对话没了」时先看这里，区分「没存」和「没读到」
        sessions: sessionStoreInfo(DATA_DIR).files,
        checkpoints: checkpoints.list().counts
    }),

    /** 读取区域值 */
    'POST /api/read': async (body) => {
        // address 可省略：省掉表示读当前工作表整张已用区域，与 Agent 侧一致
        const { address, book, formula, maxRows, verify, offset, visibleOnly, header, where } = body || {}
        return dispatch({
            op: 'read',
            params: { address, book, formula: !!formula, maxRows, verify: !!verify, offset, visibleOnly, header, where }
        })
    },

    /** 写入值或公式 */
    'POST /api/write': async (body) => {
        const { address, book, value, formula, asText, createSheet, sheets, values, verify } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({
            op: 'write',
            params: {
                address, book, value, formula: !!formula, asText: !!asText, createSheet: !!createSheet,
                sheets: Array.isArray(sheets) && sheets.length ? sheets : undefined,
                values: values && typeof values === 'object' && !Array.isArray(values) ? values : undefined,
                verify: !!verify
            }
        })
    },

    /** 设置公式 */
    'POST /api/formula': async (body) => {
        const { address, formula } = body || {}
        if (!address) throw new Error('缺少参数 address')
        if (typeof formula !== 'string' || !formula) throw new Error('缺少参数 formula')
        return dispatch({ op: 'set_formula', params: { address, formula } })
    },

    /** 批量填充公式 */
    'POST /api/fill-formula': async (body) => {
        const { address, template, book, anchor } = body || {}
        if (!address) throw new Error('缺少参数 address')
        if (!template) throw new Error('缺少参数 template')
        return dispatch({ op: 'fill_formula', params: { address, template, book, anchor } })
    },

    /** 填数字序列 */
    'POST /api/fill-series': async (body) => {
        const { address, start, step, direction } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'fill_series', params: { address, start, step, direction } })
    },

    /** 公式固化为值 */
    'POST /api/paste-values': async (body) => {
        const { address, to, createSheet, backup } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'paste_values', params: { address, to, createSheet: !!createSheet, backup } })
    },

    /** 查找替换（只改值，跳过公式格） */
    'POST /api/replace': async (body) => {
        const { address, what, to, matchCase, wholeCell } = body || {}
        if (!address) throw new Error('缺少参数 address')
        if (what === undefined || what === '') throw new Error('缺少参数 what（要查找的内容）')
        return dispatch({
            op: 'replace',
            params: { address, what, to: to ?? '', matchCase: !!matchCase, wholeCell: !!wholeCell }
        })
    },

    /** 按列去重 */
    'POST /api/dedupe': async (body) => {
        const { address, columns, header, backup } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'dedupe', params: { address, columns, header, backup } })
    },

    /** 按条件筛选/合并/拆分导出到新表（支持 linkMode: filter/vstack） */
    'POST /api/filter-to-sheet': async (body) => {
        const {
            sources, source, address, filter, where, target, targetBook, columns, header, createSheet, backup,
            dedupeBy, sourceColumn, splitBy, linkMode, overwrite, maxSheets, book, style,
            autoStyle, sortGroups, blankLabel, headroomRows, fallbackStatic
        } = body || {}
        const src = (Array.isArray(sources) && sources.length) ? sources : (source || address)
        if (!src) throw new Error('缺少参数 source 或 sources')
        const isMultiMerge = Array.isArray(sources) && sources.length > 0
        if (!splitBy && linkMode !== 'vstack' && !isMultiMerge && !filter && !where) {
            throw new Error('缺少参数 filter（如 C2>=60）')
        }
        if (!splitBy && !target) throw new Error('缺少参数 target（如 筛选结果）')
        return dispatch({
            op: 'filter_to_sheet',
            params: {
                ...(isMultiMerge ? { sources } : { source: src }),
                filter, where, target, targetBook, columns, header, createSheet, backup,
                dedupeBy, sourceColumn, splitBy, linkMode, overwrite, maxSheets, book, style,
                autoStyle, sortGroups, blankLabel, headroomRows, fallbackStatic
            }
        })
    },

    /** 自动筛选开关 */
    'POST /api/filter': async (body) => {
        const { address, on, field, criteria } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'filter', params: { address, on: on !== false, field, criteria } })
    },

    /** 清空区域 */
    'POST /api/clear': async (body) => {
        const { address, formats } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'clear', params: { address, formats: !!formats } })
    },

    /** 设置格式 */
    'POST /api/format': async (body) => {
        const { address, format } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'format', params: { address, format: format || {} } })
    },

    /**
     * 读格式（数字格式、对齐、合并区、列宽）。
     *
     * 只加了写没有读，harness 跑真机时 read_format 直接报
     * 「sheetApi.readFormat is not a function」—— 面板里能用的工具，
     * 绕开面板就不可用。格式类题目（日期列、百分比列）全靠它，
     * 缺了这条，C 组测出来的结论不可信。
     */
    'POST /api/read-format': async (body) => {
        const { address, book } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'read_format', params: { address, book } })
    },

    /** 合并单元格 */
    'POST /api/merge': async (body) => {
        const { address, on } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'merge', params: { address, on: on !== false } })
    },

    /** 列出工作表 */
    'GET /api/sheets': async () => dispatch({ op: 'list_sheets', params: {} }),

    /** 控制台页面（静态文件，直接从工程目录托管，不需要构建） */
    'GET /admin': async (body, query, res, req) => {
        // 用 serveStatic 复用缓存头/路径穿越拦截；找不到就退回提示
        if (serveStatic(req, res, '/admin/index.html')) return
        throw new Error('控制台页面缺失：admin/index.html')
    },

    /** 功能目录：双宿主 Agent 工具 + REST 接口（控制台左侧列表） */
    'GET /api/features': async () => ({
        tools: await toolCatalog(),
        wordTools: await wordToolCatalog(),
        rest: restCatalog(),
        generatedAt: new Date().toISOString()
    }),

    /**
     * 当前选区。
     *
     * 面板自己会读，这个接口是给外部脚本/调试用的：
     * 「用户现在选的是哪一块」只有加载项知道，而 REST 是唯一的外部入口。
     */
    'POST /api/selection': async (body) => {
        const { preview, maxRows } = body || {}
        return dispatch({ op: 'selection', params: { preview: !!preview, maxRows } })
    },

    /** 最近的操作日志（控制台右侧实时面板） */
    'GET /api/ops': async (body, query) => {
        const n = Math.min(300, Math.max(10, Number(query && query.lines) || 60))
        return { lines: readOpsTail(n) }
    },

    /** 工作簿结构文本（与面板 Agent 看到的「当前工作簿」完全一致） */
    'POST /api/context': async () => dispatch({ op: 'context', params: {} }),

    /** 管理工作表 */
    'POST /api/sheet': async (body) => {
        const { action, name, newName, activate, backup, confirm, book } = body || {}
        if (!action) throw new Error('缺少参数 action')
        return dispatch({ op: 'manage_sheet', params: { action, name, newName, activate, backup, confirm, book } })
    },

    /** 管理工作簿（list / new / close） */
    'POST /api/workbook': async (body) => {
        const { action, name, save, allowActive } = body || {}
        return dispatch({ op: 'manage_workbook', params: { action: action || 'list', name, save: save === true, allowActive: allowActive === true } })
    },

    /** 事务批量工具执行（直接复用前端工具层 batch，支持 transaction: true / 'cells' / 'full'） */
    'POST /api/batch-tx': async (body) => {
        return dispatch({ op: 'batch_tx', params: body || {} }, 60000)
    },

    /** 重算 */
    'POST /api/recalculate': async (body) =>
        dispatch({ op: 'recalculate', params: { full: !!(body || {}).full } }),

    /** 列画像：去重值 + 频次 + 数值统计（统计类请求的正解） */
    'POST /api/profile': async (body) => {
        const { address, book, topN, header, exclude } = body || {}
        return dispatch({ op: 'profile', params: { address, book, topN, header, exclude } })
    },

    /** 脏数据体检：与面板里 audit_range 同一实现 */
    'POST /api/audit': async (body) => {
        const { address, addresses, book, key, header, required } = body || {}
        return dispatch({ op: 'audit_range', params: { address, addresses, book, key, header, required } })
    },

    /** 多表一站式分析：分组聚合 + 落块 + 回读，与面板里 analyze_sheet 同一实现 */
    'POST /api/analyze': async (body) => {
        const { sheets, address, book, spec, header, groupBy, aggs, sortBy, sortDir, topN, out, outSheet, exclude, verify } = body || {}
        if (!Array.isArray(sheets) || !sheets.length) throw new Error('缺少参数 sheets（表名数组）')
        if (!groupBy && !spec) throw new Error('缺少参数 groupBy')
        return dispatch({
            op: 'analyze',
            params: { sheets, address, book, spec, header, groupBy, aggs, sortBy, sortDir, topN, out, outSheet, exclude, verify }
        })
    },

    /** 已写块清单：会话压缩后找回「上一轮写到哪」 */
    'POST /api/blocks': async (body) => {
        const { book, sheet, limit, minutes } = body || {}
        return dispatch({ op: 'blocks', params: { book, sheet, limit, minutes } })
    },

    /**
     * 块登记簿落盘。
     *
     * 面板里的 localStorage 在 WPS 的 CEF 里不一定可用/可持久（file:// 源、
     * 隐私模式、加载项换端口都会让它变空）。实测 21 个块只剩 2 条，
     * 而那 2 条恰好是最后一次 reload 之后写的 —— 这就是「日志没持久化」。
     * 这里在服务端再存一份 JSON，面板侧写块时顺手同步过来。
     */
    'POST /api/blocks/record': async (body) => {
        const { book, entry } = body || {}
        if (!book || !entry || !entry.sheet || !entry.address) throw new Error('缺少 book/entry')
        const all = readBlockStore()
        const key = String(book)
        const list = Array.isArray(all[key]) ? all[key] : []
        const id = `${entry.sheet}!${entry.address}`
        const i = list.findIndex((x) => x && `${x.sheet}!${x.address}` === id)
        if (i >= 0) list[i] = entry
        else list.push(entry)
        list.sort((a, b) => (b.at || 0) - (a.at || 0))
        all[key] = list.slice(0, 200)
        writeBlockStore(all)
        return { saved: true, book: key, total: all[key].length }
    },

    /** 读回落盘的块清单（面板 list_blocks 会与本地合并） */
    'POST /api/blocks/persisted': async (body) => {
        const { book } = body || {}
        const all = readBlockStore()
        if (!book) return { books: Object.keys(all) }
        /* book:"*" = 跨簿总览：一次返回所有簿的登记，每条带 book */
        if (book === '*') {
            const entries = []
            for (const [k, list] of Object.entries(all)) {
                for (const e of (Array.isArray(list) ? list : [])) entries.push({ ...e, book: k })
            }
            return { allBooks: true, total: entries.length, entries }
        }
        const key = Object.keys(all).find((k) => k === book) ||
            Object.keys(all).find((k) => String(k).split(/[\\/]/).pop() === String(book).split(/[\\/]/).pop())
        return { book: key || book, total: key ? all[key].length : 0, entries: key ? all[key] : [] }
    },

    /** 分组聚合：与面板里 profile_range 的 groupBy 分支同一实现 */
    'POST /api/group-summary': async (body) => {
        // addresses：多张同构表一次分组（REST 与工具 op 必须同一套入参）
        const { address, addresses, book, groupBy, aggs, sortBy, sortDir, topN, header, exclude, where, asTable } = body || {}
        return dispatch({
            op: 'group_summary',
            params: { address, addresses, book, groupBy, aggs, sortBy, sortDir, topN, header, exclude, where, asTable }
        })
    },

    /** 文本型数字转真数值 */
    'POST /api/coerce-numbers': async (body) => {
        const { address, backup } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'coerce_numbers', params: { address, backup } })
    },

    /** 备份表清理：默认只预览 */
    'POST /api/cleanup-backups': async (body) => {
        const { keep, dryRun, sheet } = body || {}
        return dispatch({ op: 'cleanup_backups', params: { keep, dryRun, sheet } })
    },

    /** 表格概览 */
    'POST /api/inspect': async (body) => {
        const { address, maxRows } = body || {}
        return dispatch({ op: 'inspect', params: { address, maxRows } })
    },

    /** 查找单元格 */
    'POST /api/find': async (body) => {
        const { address, what, max } = body || {}
        if (!what) throw new Error('缺少参数 what')
        return dispatch({ op: 'find', params: { address: address || 'A1', what, max } })
    },

    /** 排序 */
    'POST /api/sort': async (body) => {
        const { address, column, keys, order, header, native, backup } = body || {}
        if (!address) throw new Error('缺少参数 address')
        if (column === undefined && !(Array.isArray(keys) && keys.length)) {
            throw new Error('缺少参数 column（或 keys）')
        }
        return dispatch({
            op: 'sort',
            params: { address, column, keys, order, header, native: !!native, backup }
        })
    },

    /** 插入 / 删除整行整列 */
    'POST /api/insert-delete': async (body) => {
        const { address, action, axis, count, backup } = body || {}
        if (!address) throw new Error('缺少参数 address')
        if (!action) throw new Error('缺少参数 action（insert / delete）')
        return dispatch({ op: 'shift', params: { address, action, axis, count, backup } })
    },

    /** 复制区域（可跨表） */
    'POST /api/copy': async (body) => {
        const { from, to, onlyValues, createSheet } = body || {}
        if (!from) throw new Error('缺少参数 from')
        if (!to) throw new Error('缺少参数 to')
        return dispatch({ op: 'copy', params: { from, to, onlyValues: !!onlyValues, createSheet: !!createSheet } })
    },

    /** 自适应列宽 / 行高 */
    'POST /api/autofit': async (body) => {
        const { address, axis } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'autofit', params: { address, axis: axis || 'col' } })
    },

    /** 冻结窗格 */
    'POST /api/freeze': async (body) => {
        const { target, sheet } = body || {}
        return dispatch({ op: 'freeze', params: { target: target || 'row', sheet } })
    },

    /** 图表管理（创建 / 列出 / 修改 / 删除 / 导出） */
    'POST /api/chart': async (body) => {
        return dispatch({ op: 'manage_chart', params: body || {} })
    },

    /** 图片管理（插入 / 列出 / 调整 / 删除 / 区域导出图片） */
    'POST /api/image': async (body) => {
        return dispatch({ op: 'manage_image', params: body || {} })
    },

    /** 创建数据透视表（auto / native / matrix） */
    'POST /api/pivot': async (body) => {
        const { address } = body || {}
        if (!address) throw new Error('缺少参数 address')
        return dispatch({ op: 'create_pivot', params: body || {} })
    },

    /** 语义化跨表联动公式生成（columns / metrics / lookup） */
    'POST /api/link-formulas': async (body) => {
        return dispatch({ op: 'link_formulas', params: body || {} })
    },

    /* ---------------- WPS 文字（Word）REST API ---------------- */

    'GET /api/word/info': async () => dispatch({ op: 'word_info', params: {} }, undefined, 'wps'),
    'GET /api/word/context': async () => dispatch({ op: 'word_context', params: {} }, undefined, 'wps'),
    'GET /api/word/selection': async () => dispatch({ op: 'word_selection', params: {} }, undefined, 'wps'),
    'GET /api/word/thesis-analyze': async () => dispatch({ op: 'word_thesis_analyze', params: {} }, undefined, 'wps'),
    'POST /api/word/read': async (body) => dispatch({ op: 'word_read', params: body || {} }, undefined, 'wps'),
    'POST /api/word/read-range': async (body) => dispatch({ op: 'word_read_range', params: body || {} }, undefined, 'wps'),
    'POST /api/word/search': async (body) => dispatch({ op: 'word_search', params: body || {} }, undefined, 'wps'),
    'POST /api/word/find': async (body) => dispatch({ op: 'word_find_positions', params: body || {} }, undefined, 'wps'),
    'POST /api/word/doc': async (body) => dispatch({ op: 'word_manage_doc', params: body || {} }, undefined, 'wps'),
    'POST /api/word/insert': async (body) => dispatch({ op: 'word_insert', params: body || {} }, undefined, 'wps'),
    'POST /api/word/replace-para': async (body) => dispatch({ op: 'word_replace_para', params: body || {} }, undefined, 'wps'),
    'POST /api/word/replace-range': async (body) => dispatch({ op: 'word_replace_range', params: body || {} }, undefined, 'wps'),
    'POST /api/word/replace': async (body) => dispatch({ op: 'word_replace', params: body || {} }, undefined, 'wps'),
    'POST /api/word/delete-para': async (body) => dispatch({ op: 'word_delete_para', params: body || {} }, undefined, 'wps'),
    'POST /api/word/heading': async (body) => dispatch({ op: 'word_heading', params: body || {} }, undefined, 'wps'),
    'POST /api/word/smart-fill': async (body) => dispatch({ op: 'word_smart_fill', params: body || {} }, undefined, 'wps'),
    'POST /api/word/lists': async (body) => dispatch({ op: 'word_lists', params: body || {} }, undefined, 'wps'),
    'POST /api/word/table': async (body) => dispatch({ op: 'word_table_insert', params: body || {} }, undefined, 'wps'),
    'POST /api/word/table-read': async (body) => dispatch({ op: 'word_table_read', params: body || {} }, undefined, 'wps'),
    'POST /api/word/table-manage': async (body) => dispatch({ op: 'word_table_manage', params: body || {} }, undefined, 'wps'),
    'POST /api/word/bookmarks': async (body) => dispatch({ op: 'word_bookmarks', params: body || {} }, undefined, 'wps'),
    'POST /api/word/image': async (body) => dispatch({ op: 'word_image', params: body || {} }, undefined, 'wps'),
    'POST /api/word/hyperlinks': async (body) => dispatch({ op: 'word_hyperlinks', params: body || {} }, undefined, 'wps'),
    'POST /api/word/notes': async (body) => dispatch({ op: 'word_notes', params: body || {} }, undefined, 'wps'),
    'POST /api/word/captions': async (body) => dispatch({ op: 'word_captions', params: body || {} }, undefined, 'wps'),
    'POST /api/word/format': async (body) => dispatch({ op: 'word_format', params: body || {} }, undefined, 'wps'),
    'POST /api/word/format-text': async (body) => dispatch({ op: 'word_format_text', params: body || {} }, undefined, 'wps'),
    'POST /api/word/copy-format': async (body) => dispatch({ op: 'word_copy_format', params: body || {} }, undefined, 'wps'),
    'POST /api/word/preset': async (body) => dispatch({ op: 'word_preset', params: body || {} }, undefined, 'wps'),
    'POST /api/word/thesis': async (body) => dispatch({ op: 'word_thesis', params: body || {} }, undefined, 'wps'),
    'POST /api/word/page-setup': async (body) => dispatch({ op: 'word_page_setup', params: body || {} }, undefined, 'wps'),
    'POST /api/word/header-footer': async (body) => dispatch({ op: 'word_header_footer', params: body || {} }, undefined, 'wps'),
    'GET /api/word/sections': async () => dispatch({ op: 'word_section_outline', params: {} }, undefined, 'wps'),
    'POST /api/word/break': async (body) => dispatch({ op: 'word_break', params: body || {} }, undefined, 'wps'),
    'POST /api/word/toc': async (body) => dispatch({ op: 'word_toc', params: body || {} }, undefined, 'wps'),
    'POST /api/word/update-fields': async () => dispatch({ op: 'word_update_fields', params: {} }, undefined, 'wps'),
    'POST /api/word/proofread': async (body) => dispatch({ op: 'word_proofread', params: body || {} }, undefined, 'wps'),
    'POST /api/word/track-changes': async (body) => dispatch({ op: 'word_track_changes', params: body || {} }, undefined, 'wps'),
    'POST /api/word/comments': async (body) => dispatch({ op: 'word_comments', params: body || {} }, undefined, 'wps'),
    'POST /api/word/undo': async (body) => dispatch({ op: 'word_undo', params: body || {} }, undefined, 'wps'),
    'GET /api/word/undo': async () => dispatch({ op: 'word_undo_list', params: {} }, undefined, 'wps'),
    'POST /api/word/audit': async () => dispatch({ op: 'word_audit', params: {} }, undefined, 'wps'),

    /**
     * 加载项环境诊断。
     *
     * 真机上的怪现象（整列读取 4 秒、删表弹框卡死、冻结跑错表）都取决于
     * WPS 对象模型的实际能力，服务端和单元测试都看不到 —— 只能现场量。
     */
    'POST /api/probe': async () => dispatch({ op: 'probe', params: {} }, 30000),

    /**
     * 让加载项面板重新载入。
     *
     * 面板里的 ES 模块是向本服务按需拉取的，改完代码必须刷新页面才生效。
     * 没有这个接口时，每次改完都得手动关掉任务窗格再点开。
     */
    'POST /api/reload': async (body) => {
        const host = body && body.host === 'wps' ? 'wps' : 'et'
        return dispatch({ op: 'reload', params: {} }, 5000, host)
    },

    /** 停止本地服务（立停止闸门，确保看门狗不会复活）。 */
    'POST /api/service/stop': async () => {
        try {
            if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })
            writeFileSync(STOP_FLAG, new Date().toISOString(), 'utf8')
        } catch { /* ignore */ }
        const wd = readWatchdogStatus()
        setTimeout(() => {
            console.log('[service] Stopping by API request (stop flag written)')
            try { activeHttpServer && activeHttpServer.close() } catch { /* ignore */ }
            setTimeout(() => process.exit(0), 60).unref()
        }, 80).unref()
        return {
            stopping: true,
            pid: process.pid,
            watchdogPid: wd.watchdogPid,
            message: '服务正在停止，不会自动重启。重新启动请双击 start.bat。'
        }
    },

    /** 重启本地服务：有看门狗时由看门狗自动拉起新实例，无看门狗时通过 launch.js 拉起。 */
    'POST /api/service/restart': async () => {
        try {
            if (existsSync(STOP_FLAG)) unlinkSync(STOP_FLAG)
        } catch { /* ignore */ }
        const wd = readWatchdogStatus()
        const mode = wd.watchdogAlive ? 'watchdog' : 'launch'
        setTimeout(() => {
            console.log(`[service] Restarting by API request (mode=${mode})`)
            try { activeHttpServer && activeHttpServer.close() } catch { /* ignore */ }
            if (!wd.watchdogAlive) {
                try {
                    const child = spawn(process.execPath, [join(__dirname, 'launch.js'), '--port', String(CONFIG.port)], {
                        detached: true,
                        stdio: 'ignore',
                        windowsHide: true,
                        cwd: PROJECT_ROOT
                    })
                    child.unref()
                } catch (e) {
                    console.warn('[service] launch.js fallback failed:', e?.message || e)
                }
            }
            setTimeout(() => process.exit(0), 80).unref()
        }, 80).unref()
        return {
            restarting: true,
            pid: process.pid,
            mode,
            message: '服务正在重启，预计 1~3 秒内恢复。'
        }
    },

    /**
     * 批量操作：把多个步骤串成一次调用。
     *
     * 与面板内的 batch 工具等价，只是这里由服务端串行转发。
     * 任意一步失败默认即停，返回已完成的结果，避免半途而废还看不出进度。
     */
    'POST /api/batch': async (body) => {
        const { operations, stopOnError } = body || {}
        if (!Array.isArray(operations) || !operations.length) {
            throw new Error('缺少参数 operations（非空数组）')
        }
        if (operations.length > 50) {
            throw new Error(`batch 单次最多 50 步（收到 ${operations.length} 步），请拆分调用`)
        }
        // 执行前预检嵌套 batch，确保前序 0 步已执行
        for (let i = 0; i < operations.length; i++) {
            const item = operations[i] || {}
            const rawPath = String(item.path || '').split('?')[0].replace(/\/+$/, '') || '/'
            const method = String(item.method || 'POST').toUpperCase()
            const k = `${method} ${rawPath}`
            if (k === 'POST /api/batch' || k === 'POST /api/batch-tx') {
                throw new Error(`batch 内不能再嵌套 batch（第 ${i + 1} 步：${k}），请把步骤平铺在 operations 里`)
            }
        }
        const results = []
        for (let i = 0; i < operations.length; i++) {
            const item = operations[i] || {}
            const rawPath = String(item.path || '').split('?')[0].replace(/\/+$/, '') || '/'
            const method = String(item.method || 'POST').toUpperCase()
            const key = `${method} ${rawPath}`
            const handler = ROUTES[key]
            try {
                if (!handler) throw new Error(`未知接口：${key}`)
                results.push({ step: i + 1, path: key, ok: true, result: await handler(item.body || {}, item.query || {}) })
            } catch (err) {
                results.push({ step: i + 1, path: key, ok: false, error: String(err?.message || err) })
                if (stopOnError !== false) {
                    return { executed: results.length, total: operations.length, stopped: true, results }
                }
            }
        }
        return { executed: results.length, total: operations.length, stopped: false, results }
    },

    /** 数据范围探测 */
    'POST /api/extent': async (body) => {
        const { address } = body || {}
        return dispatch({ op: 'locate_extent', params: { address: address || 'A1' } })
    },

    /**
     * LLM 代理：加载项经由本服务转发到模型服务。
     *
     * 浏览器直连第三方 LLM 常因缺少 CORS 头而失败，
     * 且 API Key 暴露在页面里也不理想。走代理两者都解决。
     */
    /**
     * 加载项错误上报。
     *
     * 面板里的异常（工具执行失败、未捕获异常、模型调用失败）只发生在
     * WPS 内嵌浏览器里，服务端原本完全看不见 —— 用户说「有 bug」时
     * 只能靠猜。这条通道把真实错误写进同一份日志。
     */
    'POST /log': async (body) => {
        const { level, source, message, detail } = body || {}
        const msg = String(message || '').replace(/\s+/g, ' ').slice(0, 400)
        if (!msg) throw new Error('缺少参数 message')

        const lv = String(level || 'error').toLowerCase().slice(0, 8)
        const src = String(source || 'panel').slice(0, 40)
        let extra = ''
        if (detail !== undefined && detail !== null) {
            const text = typeof detail === 'string' ? detail : JSON.stringify(detail)
            extra = ` | ${String(text).replace(/\s+/g, ' ').slice(0, 700)}`
        }

        /*
         * 面板里的工具是本地执行（不经 WebSocket），服务端看不到它们的耗时。
         * 面板会以 level=op / source=tool 上报，这里原样打成 [op] 行 ——
         * 这样控制台的「实时操作日志」和外部 API 的调用记录是同一种格式，
         * 排查「卡在工具还是卡在模型」时不用分两套看。
         */
        if (lv === 'op' && src === 'tool') {
            console.log(`[op] ${msg}  (panel)`)
        } else {
            console.log(`  [client:${lv}] ${src} — ${msg}${extra}`)
        }
        return { logged: true }
    },

    /** 读取持久化配置（脱敏返回，绝不回吐明文 API Key 或 Token）。 */
    'GET /config': async () => sanitizeUserConfig(readUserConfig()),

    /**
     * 加载项源码指纹。
     *
     * 面板每 5 秒比一次：变了就自动 reload。否则改完代码必须手动关掉任务窗格
     * 再打开才生效，真机调试时极易误判成「改了没用」。
     */
    'GET /api/version': async () => ({ version: addonVersion() }),

    /** 保存配置到磁盘（schema 校验 + 空密钥保留原值，支持 clearApiKey/clearToken 显式清空）。 */
    'POST /config': async (body) => {
        validateUserConfigPayload(body)
        const prev = readUserConfig()
        const next = mergeUserConfigForSave(prev, body)
        writeUserConfig(next)
        const rawKey = String(next.llm?.apiKey || '').trim()
        const rawTok = String(next.api?.token || '').trim()
        return {
            saved: true,
            file: USER_CONFIG_FILE,
            hasApiKey: !!rawKey,
            apiKeyMasked: maskSecret(rawKey),
            hasToken: !!rawTok,
            tokenMasked: maskSecret(rawTok)
        }
    },

    /* ---------------- 会话 ---------------- */

    /**
     * 会话列表；带 id 时返回单个会话的完整内容。
     *
     * 列表只读索引（一个 JSON），不扫目录、不解析每个会话文件 ——
     * 会话攒到几十个以后，逐文件读会让面板打开明显变卡。
     */
    'GET /api/sessions': async (_body, query) => {
        const id = String(query?.id || '')
        if (id) {
            const s = sessions.get(id)
            if (!s) throw new Error(`会话不存在：${id}`)
            return s
        }
        const host = String(query?.host || '').toLowerCase()
        return { ...sessions.list(host), info: sessionStoreInfo(DATA_DIR) }
    },

    /**
     * 会话写入入口。
     *
     * 用 action 而不是拆成多个路径，是因为面板的桥接与外部调用都能用同一个
     * 端点，减少「这个动作走哪个接口」的记忆负担。所有动作都返回最新索引，
     * 面板不必再取一次列表。
     */
    'POST /api/sessions': async (body) => {
        const { action, id, title, archived, session, host } = body || {}
        const act = String(action || 'save').toLowerCase()
        const h = String(host || session?.host || '').toLowerCase()

        if (act === 'save') {
            const payload = session || body?.data
            if (!payload || typeof payload !== 'object') throw new Error('缺少参数 session')
            const meta = sessions.save(payload)
            return { saved: true, session: meta, list: sessions.list(h || meta.host) }
        }

        if (act === 'archive' || act === 'unarchive') {
            if (!id) throw new Error('缺少参数 id')
            const meta = sessions.archive(id, act === 'archive' ? true : !!archived)
            return { archived: meta.archived, session: meta, list: sessions.list(h || meta.host) }
        }

        if (act === 'rename') {
            if (!id) throw new Error('缺少参数 id')
            if (!title) throw new Error('缺少参数 title')
            const meta = sessions.rename(id, title)
            return { session: meta, list: sessions.list(h || meta.host) }
        }

        if (act === 'delete') {
            if (!id) throw new Error('缺少参数 id')
            const out = sessions.remove(id)
            return { ...out, list: sessions.list(h) }
        }

        if (act === 'active') {
            const out = sessions.setActive(id || '', h)
            return { ...out, list: sessions.list(h) }
        }

        if (act === 'purge-archived') {
            const out = sessions.purgeArchived(h)
            return { ...out, list: sessions.list(h) }
        }

        throw new Error(`未知的会话操作：${act}（可用 save / archive / unarchive / rename / delete / active / purge-archived）`)
    },

    /* ---------------- 存档中心（检查点） ---------------- */

    /** 检查点列表或单个快照全文。 */
    'GET /api/checkpoints': async (_body, query) => {
        const id = String(query?.id || '')
        if (id) {
            const cp = checkpoints.get(id)
            if (!cp) throw new Error(`存档不存在：${id}`)
            return cp
        }
        return { ...checkpoints.list(query?.doc || '', query?.kind || ''), info: checkpointStoreInfo(DATA_DIR) }
    },

    /** 检查点写入入口（save / update / delete / clear）。 */
    'POST /api/checkpoints': async (body) => {
        const { action, id, label, writes, pinned, doc, kind, keepPinned, checkpoint } = body || {}
        const act = String(action || 'save').toLowerCase()

        if (act === 'save') {
            const payload = checkpoint || body?.data
            if (!payload || typeof payload !== 'object') throw new Error('缺少参数 checkpoint')
            const meta = checkpoints.save(payload)
            return { saved: true, checkpoint: meta, list: checkpoints.list(meta.doc || doc || '', meta.kind || kind || '') }
        }

        if (act === 'update') {
            if (!id) throw new Error('缺少参数 id')
            const patch = {}
            if (label !== undefined) patch.label = label
            if (writes !== undefined) patch.writes = writes
            if (pinned !== undefined) patch.pinned = pinned
            const meta = checkpoints.update(id, patch)
            return { checkpoint: meta, list: checkpoints.list(meta.doc || doc || '', meta.kind || kind || '') }
        }

        if (act === 'delete') {
            if (!id) throw new Error('缺少参数 id')
            const out = checkpoints.remove(id)
            return { ...out, list: checkpoints.list(doc || '', kind || '') }
        }

        if (act === 'clear') {
            const out = checkpoints.clear({ doc: doc || '', kind: kind || '', keepPinned: keepPinned !== false })
            return { ...out, list: checkpoints.list(doc || '', kind || '') }
        }

        throw new Error(`未知的存档操作：${act}（可用 save / update / delete / clear）`)
    },

    /**
     * LLM 代理：把浏览器请求转发到 OpenAI 兼容端点。
     *
     * 存在的意义：多数模型服务不开放 CORS，加载项直连必被拦。
     *
     * ⚠ 这里**必须**用 res 参数写 HTTP 响应。历史上这里写成了
     *   `const res = await fetch(...)`，把 HTTP 响应对象遮蔽掉，
     *   随后对 fetch 的 Response 调 writeHead → TypeError → 每次都 400。
     */
    'POST /llm/chat': async (body, _query, res, req) => {
        const {
            baseUrl, model, messages, tools, temperature,
            maxTokens, max_tokens, stream, reasoning_effort, enable_thinking, thinking,
            useSavedKey
        } = body || {}
        let apiKey = typeof body?.apiKey === 'string' ? body.apiKey.trim() : ''
        if (!baseUrl) throw new Error('缺少参数 baseUrl')
        if (!Array.isArray(messages) || !messages.length) throw new Error('缺少参数 messages')

        const endpoint = `${String(baseUrl).replace(/\/+$/, '')}/chat/completions`
        const parsedEndpoint = assertSafeLlmUrl(endpoint, activePort)

        if (!apiKey && useSavedKey === true) {
            const savedLlm = readUserConfig()?.llm || {}
            const savedKey = String(savedLlm.apiKey || '').trim()
            const savedBase = String(savedLlm.baseUrl || '').trim()
            if (!savedKey) throw new Error('缺少参数 apiKey')
            let savedOrigin = ''
            try {
                savedOrigin = new URL(savedBase).origin
            } catch {
                throw new Error('已保存的 baseUrl 无效，拒绝使用托管密钥')
            }
            if (parsedEndpoint.origin !== savedOrigin) {
                throw new Error('useSavedKey 仅允许请求已保存 baseUrl 的同源地址')
            }
            apiKey = savedKey
        }
        if (!apiKey) throw new Error('缺少参数 apiKey')

        const payload = {
            model: model || 'gpt-4o-mini',
            messages,
            temperature: temperature ?? 0.2,
            max_tokens: max_tokens ?? maxTokens ?? 16384,
            stream: !!stream
        }
        if (typeof reasoning_effort === 'string' && reasoning_effort.trim()) {
            payload.reasoning_effort = reasoning_effort.trim()
        }
        if (typeof enable_thinking === 'boolean') {
            payload.enable_thinking = enable_thinking
        }
        if (thinking && typeof thinking === 'object' && !Array.isArray(thinking)) {
            payload.thinking = thinking
        }
        if (payload.stream && body.stream_options && typeof body.stream_options === 'object') {
            payload.stream_options = body.stream_options
        }
        if (tools && tools.length) {
            payload.tools = tools
            payload.tool_choice = 'auto'
        }

        /*
         * OpenCode 网关要求 x-opencode-session，缺了就是 400 MissingSessionID。
         * 只对它的域名发这个头：别的兼容端点（OpenAI / 各家 MaaS）不需要，
         * 多送一个自定义头虽然通常没事，但没必要给自己加变量。
         */
        const headers = {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${apiKey}`
        }
        const opencodeHost = /(^|\.)opencode\.ai$/i.test(parsedEndpoint.hostname)
        if (opencodeHost || body.session) {
            headers['x-opencode-session'] = String(body.session || '') || LLM_SESSION_ID
        }

        // 客户端断连（用户点「停止」/关闭面板）或上游超时时立即中止上游 LLM 请求
        const llmTimeoutMs = Math.max(1000, Number(process.env.WPS_AGENT_LLM_TIMEOUT_MS) || 120000)
        const ac = new AbortController()
        let upstreamTimedOut = false
        const upstreamTimer = setTimeout(() => {
            upstreamTimedOut = true
            try { ac.abort() } catch { /* ignore */ }
        }, llmTimeoutMs)
        const onClientClose = () => {
            if (!res.writableEnded) {
                try { ac.abort() } catch { /* ignore */ }
            }
        }
        if (req) req.on('close', onClientClose)
        res.on('close', onClientClose)

        let upstream
        try {
            upstream = await fetch(endpoint, {
                method: 'POST',
                headers,
                body: JSON.stringify(payload),
                signal: ac.signal
            })
        } catch (err) {
            clearTimeout(upstreamTimer)
            if (upstreamTimedOut) {
                throw Object.assign(new Error(`上游 LLM 请求超时（${llmTimeoutMs}ms）`), { status: 504 })
            }
            if (ac.signal.aborted) {
                if (!res.writableEnded) res.end()
                return { aborted: true }
            }
            throw err
        }

        if (!upstream.ok) {
            clearTimeout(upstreamTimer)
            const text = await upstream.text().catch(() => '')
            if (!res.headersSent) {
                res.writeHead(upstream.status, {
                    'Content-Type': 'text/plain; charset=utf-8',
                    'X-LLM-Proxy-Upstream': '1'
                })
                res.end(`LLM 请求失败（${upstream.status}）：${text.slice(0, 500)}`)
                return { proxied: false, status: upstream.status }
            }
            const err = new Error(`LLM 请求失败（${upstream.status}）：${text.slice(0, 500)}`)
            err.status = upstream.status
            throw err
        }

        // 流式：上游 SSE 原样透传
        if (stream && upstream.body) {
            res.writeHead(200, {
                'Content-Type': 'text/event-stream; charset=utf-8',
                'Cache-Control': 'no-cache',
                Connection: 'keep-alive',
                'X-Accel-Buffering': 'no',
                'X-LLM-Proxy-Upstream': '1'
            })
            const reader = upstream.body.getReader()
            try {
                while (true) {
                    if (ac.signal.aborted) {
                        try { await reader.cancel() } catch { /* ignore */ }
                        break
                    }
                    const { value, done } = await reader.read()
                    if (done) break
                    if (!res.writableEnded) res.write(Buffer.from(value))
                }
            } catch (err) {
                if (!ac.signal.aborted && !res.writableEnded) {
                    try {
                        res.write(`data: ${JSON.stringify({ error: `上游流式响应中断：${String(err?.message || err)}` })}\n\n`)
                    } catch { /* ignore */ }
                }
            } finally {
                clearTimeout(upstreamTimer)
                if (!res.writableEnded) res.end()
            }
            return { streamed: true }
        }

        // 非流式：限制响应体积上限（4 MB），防止异常上游打爆本地内存
        const MAX_JSON_BYTES = 4 * 1024 * 1024
        try {
            const chunks = []
            let total = 0
            if (upstream.body) {
                const reader = upstream.body.getReader()
                while (true) {
                    const { value, done } = await reader.read()
                    if (done) break
                    total += value.byteLength
                    if (total > MAX_JSON_BYTES) {
                        try { await reader.cancel() } catch { /* ignore */ }
                        throw Object.assign(new Error('上游响应体积超出上限（4MB）'), { status: 502 })
                    }
                    chunks.push(Buffer.from(value))
                }
            }
            const rawText = Buffer.concat(chunks, total).toString('utf8')
            const data = JSON.parse(rawText || '{}')
            if (!res.writableEnded) sendJson(res, 200, data)
            return { proxied: true }
        } finally {
            clearTimeout(upstreamTimer)
        }
    }
}

/** 静态资源托管（路径穿越/敏感文件/symlink 越界/本机回环令牌注入已拆至 server/static.js）。 */
const serveStatic = createStaticHandler({
    addonRoot: ADDON_ROOT,
    projectRoot: PROJECT_ROOT,
    getToken: () => CONFIG.token
})

/**
 * 统一请求处理。
 */
async function handleRequest(req, res) {
    const started = Date.now()
    res.on('finish', () => logRequest(req, res, Date.now() - started))

    const url = new URL(req.url, `http://${req.headers.host || 'localhost'}`)
    const pathname = url.pathname.replace(/\/+$/, '') || '/'
    const key = `${req.method} ${pathname}`

    // CORS 严格白名单：仅允许本机 localhost / 127.0.0.1 及 WPS 加载项来源，拒绝任意外部网页跨站窃取 Key 或改表
    const origin = req.headers.origin || ''
    if (origin && !isAllowedOrigin(origin)) {
        sendJson(res, 403, { ok: false, error: `禁止跨站来源访问本地 WPS 服务：${origin}` })
        return
    }
    if (origin) {
        res.setHeader('Access-Control-Allow-Origin', origin)
        res.setHeader('Vary', 'Origin')
    }
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization, X-Agent-Token')
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')

    if (req.method === 'OPTIONS') {
        res.writeHead(204)
        res.end()
        return
    }

    // 浏览器/WPS 会主动请求 favicon，没这个文件是常态，不必留 404 噪音
    if (pathname === '/favicon.ico') {
        res.writeHead(204)
        res.end()
        return
    }

    const handler = ROUTES[key]
    if (!handler) {
        // API 未命中时，尝试作为静态资源响应（加载项入口）
        if (req.method === 'GET' && serveStatic(req, res, pathname)) return
        sendJson(res, 404, {
            error: `未知接口：${key}`,
            available: Object.keys(ROUTES)
        })
        return
    }

    if (!AUTH_EXEMPT.has(key) && !authorized(req)) {
        sendJson(res, 401, { error: '未授权：请提供正确的 Bearer Token' })
        return
    }

    try {
        const bodyLimit = key === 'POST /api/checkpoints' ? 16 * 1024 * 1024 : 2 * 1024 * 1024
        const body = req.method === 'POST' ? await readBody(req, bodyLimit) : {}
        const query = Object.fromEntries(url.searchParams.entries())

        // 流式接口（如 LLM 代理）自行写入响应
        if (STREAM_ROUTES.has(key)) {
            await handler(body, query, res, req)
            return
        }

        const result = await handler(body, query, res, req)
        // 元信息接口直接返回顶层字段，其它接口统一包一层 result
        if (RAW_ROUTES.has(key)) {
            sendJson(res, 200, result)
        } else {
            sendJson(res, 200, { ok: true, result })
        }
    } catch (err) {
        const message = String(err?.message || err)
        // 记到 res 上，由 finish 事件带进访问日志
        res._errMsg = message.replace(/\s+/g, ' ').slice(0, 400)
        if (res.headersSent) {
            res.end()
            return
        }
        sendJson(res, err?.status || 400, { ok: false, error: message })
    }
}

/* ------------------------------------------------------------------ *
 * 启动
 * ------------------------------------------------------------------ */

let activePort = CONFIG.port

export function startServer(opt = {}) {
    const port = opt.port ?? CONFIG.port
    const host = opt.host ?? CONFIG.host
    if (opt.token !== undefined) CONFIG.token = String(opt.token || '')
    activePort = port

    if (!isLoopbackHost(host) && !CONFIG.token) {
        throw new Error(`拒绝在非回环地址（${host}）无鉴权启动！请通过 --token 或 WPS_AGENT_TOKEN 设置强密钥。`)
    }

    /*
     * 是否占「生产 pid 槽位」。
     *
     * e2e 会另起一个服务（8898 端口）跑完全流程，它同样会走到这段 listen 回调。
     * 以前它也会把 pid 写进 agent-server.pid —— 测试进程退出后文件里留下一个
     * 死 pid，daemon status 显示「Server: 7332 / Alive: no」，而 daemon stop
     * 会照着这个 pid 去杀：万一被系统复用过，就是误杀一个毫不相干的进程。
     */
    const writePid = opt.pidFile !== false && process.env.WPS_AGENT_NO_PID !== '1'

    const server = http.createServer(handleRequest)
    activeHttpServer = server
    const wss = new WebSocketServer({
        server,
        path: '/bridge',
        maxPayload: 8 * 1024 * 1024,
        verifyClient: ({ req }) => isAllowedOrigin(req.headers.origin)
    })

    wss.on('connection', (ws, req) => {
        const reqUrl = new URL(req.url, 'http://localhost')
        // 校验 token（常量时间比较）
        if (CONFIG.token) {
            const t = reqUrl.searchParams.get('token')
            const h = req.headers['authorization'] || ''
            const bearer = h.startsWith('Bearer ') ? h.slice(7).trim() : ''
            if (!safeTokenEqual(t, CONFIG.token) && !safeTokenEqual(bearer, CONFIG.token)) {
                ws.close(4001, 'unauthorized')
                return
            }
        }

        const qApp = reqUrl.searchParams.get('appType')
        const initKind = qApp === 'wps' ? 'wps' : (qApp === 'et' ? 'et' : 'et')
        clients.add(ws)
        ws._appType = initKind
        const cid = randomUUID().slice(0, 8)
        ws._cid = cid
        clientState.set(cid, { id: cid, appType: initKind, connectedAt: Date.now(), busy: false })
        console.log(`[bridge] Addon connected: ${cid} (${initKind}, ${clients.size} total)`)

        ws.on('message', (raw) => {
            let msg
            try {
                msg = JSON.parse(raw.toString())
            } catch {
                return
            }
            if (msg.id && pending.has(msg.id)) {
                const p = pending.get(msg.id)
                pending.delete(msg.id)
                clearTimeout(p.timer)
                if (msg.error) p.reject(new Error(msg.error))
                else p.resolve(msg.result)
            } else if (msg.type === 'hello') {
                const kind = msg.appType === 'wps' ? 'wps' : 'et'
                ws._appType = kind
                const st = clientState.get(cid)
                if (st) {
                    st.appType = kind
                    st.document = msg.document
                    if (msg.sheets !== undefined) st.sheets = msg.sheets
                    if (msg.paragraphs !== undefined) st.paragraphs = msg.paragraphs
                }
            }
        })

        ws.on('close', () => {
            const kind = ws._appType || 'et'
            clients.delete(ws)
            clientState.delete(cid)
            console.log(`[bridge] Addon disconnected: ${cid} (${kind}, ${clients.size} left)`)
            // 立即拒绝所有正在该断连客户端上执行的 in-flight 请求，不必干等 15s/60s 超时
            for (const [id, p] of pending) {
                if (p.ws === ws || ((p.targetApp || 'et') === kind && clientsFor(kind).length === 0)) {
                    clearTimeout(p.timer)
                    pending.delete(id)
                    p.reject(new Error('加载项连接已断开'))
                }
            }
        })

        ws.on('error', () => { /* close 事件会处理清理 */ })
    })

    /**
     * 全局异常兜底。
     *
     * 线程里抛出的未捕获异常默认会**直接杀掉进程** —— 表现为服务「无声消失」，
     * 日志里连一行错误都没有，排查时只能靠猜。这里改成记日志后继续跑：
     * 单个请求出错不该带走整个服务；真卡死了还有 watchdog 兜底重启。
     */
    const installProcessHandlers = opt.handleProcessEvents !== false && opt.pidFile !== false
    if (installProcessHandlers) {
        process.on('uncaughtException', (err) => {
            console.error(`[fatal] uncaughtException: ${err?.stack || err}`)
        })
        process.on('unhandledRejection', (reason) => {
            console.error(`[fatal] unhandledRejection: ${reason?.stack || reason}`)
        })
        process.on('exit', (code) => {
            console.log(`[server] exiting, code=${code}, uptime=${Math.round(process.uptime())}s`)
        })
        for (const sig of ['SIGTERM', 'SIGINT']) {
            process.on(sig, () => {
                console.log(`[server] received ${sig}, shutting down`)
                server.close(() => process.exit(0))
                setTimeout(() => process.exit(0), 500)
            })
        }
    }

    /**
     * 确保「有人在看门」。
     *
     * 自愈不能只靠看门狗单向看住 server：看门狗自己被杀掉时，服务就永久失去
     * 兜底（真机上正是这样：进程无声消失，之后没人再拉起它）。
     * 所以反过来让 server 也盯一眼看门狗 —— 它没了就把它重新拉起来。
     * 两者互为保险，只要有一个活着，服务最终一定会自愈。
     *
     * 计划任务装不上（标准用户被拒）时，这条就是唯一的自愈来源。
     */
    /** 看门狗双向自愈守护（实现已拆至 server/guardian.js）。 */
    const guardian = createGuardian({
        logDir: LOG_DIR,
        logFile: LOG_FILE,
        supPidFile: SUP_PID_FILE,
        stopFlag: STOP_FLAG,
        projectRoot: PROJECT_ROOT,
        getPort: () => CONFIG.port,
        getHost: () => CONFIG.host,
        getToken: () => CONFIG.token
    })
    if (installProcessHandlers) {
        guardian.start(20000)
    }

    /**
     * 端口被占时要「安静地退出」，而不是反复重启。
     *
     * 真机日志里出现过 19 次连锁重启：端口已被另一个实例占着，本进程 listen
     * 抛 EADDRINUSE → uncaughtException 兜底记一行 → 事件循环空了自然退出 →
     * 看门狗以为挂了又拉起，循环往复。日志被刷满，真正的问题反而看不见。
     */
    server.on('error', (err) => {
        if (err && err.code === 'EADDRINUSE') {
            console.error(`[server] port ${port} is already in use — another instance is serving; exiting`)
            process.exit(0)
        }
        console.error(`[fatal] server error: ${err?.stack || err}`)
    })

    server.listen(port, host, () => {
        // 把自己写进 PID 文件：独立启动（非看门狗）时 daemon status/stop 也能找到它。
        // 看门狗会覆盖成子进程 pid，两处写的都是"真正在干活的 server"，语义一致。
        try {
            if (writePid && existsSync(LOG_DIR)) {
                // 原子写：先写 .tmp 再改名。直接覆盖时，另一个进程可能正读到
                // 半截内容（真机上出现过 pid 文件里只有 "144" 这种残值，
                // 导致 daemon stop 杀掉一个毫不相干的进程）。
                const target = PID_FILE
                const tmp = `${target}.tmp`
                writeFileSync(tmp, String(process.pid), 'utf8')
                renameSync(tmp, target)
            }
        } catch { /* 无权限就算了 */ }

        const addonOk = existsSync(ADDON_ROOT)
        console.log('==============================================')
        console.log('  WPS Sheet Agent - Local Service')
        console.log('==============================================')
        console.log(`  URL       : http://${host}:${port}`)
        console.log(`  Addon     : http://${host}:${port}/  ${addonOk ? '' : '(not built - run npm run build)'}`)
        console.log(`  Console   : http://${host}:${port}/admin  (功能目录 / 实时操作日志)`)
        console.log(`  Bridge    : ws://${host}:${port}/bridge`)
        console.log(`  Auth      : ${CONFIG.token ? 'enabled (Bearer Token)' : 'disabled (explicit --no-auth, loopback only)'}`)
        if (!isLoopbackHost(host)) {
            console.log(`  [WARNING] Listening on non-loopback address (${host}). Ensure firewall rules and keep token secret!`)
        }
        console.log('----------------------------------------------')
        console.log('  Endpoints : GET  /health | /status | /api/sheets')
        console.log('  Table ops : POST /api/read | /api/write | /api/formula')
        console.log('              POST /api/fill-formula | /api/clear | /api/format')
        console.log('              POST /api/merge | /api/recalculate | /api/inspect')
        console.log('              POST /api/find | /api/extent | /api/sheet')
        console.log('  LLM proxy : POST /llm/chat')
        console.log('==============================================')
        if (!addonOk) {
            console.log('  [hint] dist not found. Run: npm run build')
        }
    })

    return { server, wss }
}

/** 读取可选的配置文件（server/config.json），优先级低于 CLI 与 env。 */
function loadConfigFile() {
    const p = join(__dirname, 'config.json')
    if (!existsSync(p)) return
    try {
        const raw = JSON.parse(readFileSync(p, 'utf8'))
        if (!args.port && !process.env.WPS_AGENT_PORT && raw.port) CONFIG.port = Number(raw.port)
        if (!args.host && !process.env.WPS_AGENT_HOST && raw.host) CONFIG.host = raw.host
        if (!args.token && !process.env.WPS_AGENT_TOKEN && raw.token) CONFIG.token = String(raw.token)
        console.log('[config] Loaded server/config.json')
    } catch (e) {
        console.warn('[config] Failed to read server/config.json:', e.message)
    }
}

/** 独立启动时若未配置 token，自动生成/复用持久化随机 token（agent-token，mode 0600）。 */
function ensureStandaloneToken() {
    if (args.noAuth || process.env.WPS_AGENT_NO_AUTH === '1') {
        if (!isLoopbackHost(CONFIG.host)) {
            throw new Error(`非回环地址（${CONFIG.host}）禁止使用 --no-auth`)
        }
        return
    }
    if (CONFIG.token) return
    try {
        if (existsSync(TOKEN_FILE)) {
            const saved = readFileSync(TOKEN_FILE, 'utf8').trim()
            if (saved.length >= 16) {
                CONFIG.token = saved
                return
            }
        }
    } catch { /* fallback to generate */ }
    const fresh = randomBytes(32).toString('hex')
    try {
        if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })
        const tmp = `${TOKEN_FILE}.tmp`
        writeFileSync(tmp, fresh, { encoding: 'utf8', mode: 0o600 })
        renameSync(tmp, TOKEN_FILE)
    } catch { /* 若目录只读则仅内存生效 */ }
    CONFIG.token = fresh
    console.log(`[auth] Generated local Bearer token -> ${TOKEN_FILE}`)
}

loadConfigFile()

// 直接运行时启动服务
if (process.argv[1] && process.argv[1].endsWith('server.js')) {
    ensureStandaloneToken()
    startServer()
}
