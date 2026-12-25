/**
 * session.js —— 会话（对话记录）的客户端封装
 *
 * 数据存在本地服务端（`<数据目录>/sessions/`），这里只负责 HTTP 往返与
 * 本地对象构造。面板不直接碰存储细节，将来换实现也不影响 UI。
 *
 * 为什么不用 localStorage：
 *   面板是 WPS 内嵌网页，每次打开都是新上下文；清理缓存、换端口、
 *   重装加载项都会把 localStorage 带走。会话是用户的工作记录，
 *   不能依附在这么脆的地方。
 */

import { serviceBase } from './config.js'
import { serviceRequest } from './http-client.js'

/** 单次请求超时（毫秒）。服务没起时不要让人干等。 */
const TIMEOUT = 8000

/** 服务是否可用（同源才能连）。 */
export function sessionsAvailable() {
    return !!serviceBase()
}

/**
 * 发一个请求并把 { ok, result } 拆开。
 * @param {string} path
 * @param {object} [opt]
 */
function request(path, opt = {}) {
    return serviceRequest(path, {
        ...opt,
        timeout: TIMEOUT,
        unavailableMessage: '本地服务未连接，会话无法保存'
    })
}

/**
 * 会话列表。
 * @returns {Promise<{activeId:string, sessions:Array, archived:Array, total:number}>}
 */
export async function fetchSessionList(host = '') {
    const q = host === 'word' || host === 'sheet' ? `?host=${host}` : ''
    const out = await request(`/api/sessions${q}`)
    return {
        activeId: out?.activeId || '',
        sessions: Array.isArray(out?.sessions) ? out.sessions : [],
        archived: Array.isArray(out?.archived) ? out.archived : [],
        total: Number(out?.total) || 0,
        info: out?.info || null
    }
}

/**
 * 取单个会话全文。
 * @param {string} id
 */
export async function fetchSession(id) {
    if (!id) return null
    return await request(`/api/sessions?id=${encodeURIComponent(id)}`)
}

/**
 * 保存会话（不存在则创建）。
 * @param {object} session
 */
export async function saveSession(session) {
    return await request('/api/sessions', {
        method: 'POST',
        body: JSON.stringify({ action: 'save', session })
    })
}

/**
 * 归档 / 取消归档。
 * @param {string} id
 * @param {boolean} archived
 */
export async function archiveSession(id, archived = true, host = '') {
    return await request('/api/sessions', {
        method: 'POST',
        body: JSON.stringify({ action: archived ? 'archive' : 'unarchive', id, ...(host ? { host } : {}) })
    })
}

/** 重命名。 */
export async function renameSession(id, title, host = '') {
    return await request('/api/sessions', {
        method: 'POST',
        body: JSON.stringify({ action: 'rename', id, title, ...(host ? { host } : {}) })
    })
}

/** 删除。 */
export async function deleteSession(id, host = '') {
    return await request('/api/sessions', {
        method: 'POST',
        body: JSON.stringify({ action: 'delete', id, ...(host ? { host } : {}) })
    })
}

/** 记住当前打开的会话。 */
export async function setActiveSession(id, host = '') {
    return await request('/api/sessions', {
        method: 'POST',
        body: JSON.stringify({ action: 'active', id: id || '', ...(host ? { host } : {}) })
    })
}

/** 清空全部已归档（用户显式点「清空归档」时才调用）。 */
export async function purgeArchivedSessions(host = '') {
    return await request('/api/sessions', {
        method: 'POST',
        body: JSON.stringify({ action: 'purge-archived', ...(host ? { host } : {}) })
    })
}

/* ---------------- 本地对象构造 ---------------- */

/** 生成会话 id（与服务端格式一致：字母数字，无分隔符）。 */
export function newSessionId() {
    const t = Date.now().toString(36)
    const r = Math.random().toString(36).slice(2, 8)
    return `s${t}${r}`
}

/**
 * 从用户输入里提炼标题。
 *
 * 取第一句、去掉命令性前缀（「帮我」「请」），截断到 24 字 ——
 * 列表里要能一眼认出「那次整理排名的会话」，而不是一屏「新会话」。
 *
 * @param {string} text
 * @returns {string}
 */
export function titleFromText(text) {
    const raw = String(text ?? '')
        .replace(/<[^>]*>/g, '')
        .replace(/[`*_#>]/g, '')
        .replace(/\s+/g, ' ')
        .trim()
    if (!raw) return '新会话'
    const cleaned = raw.replace(/^(帮我|请|麻烦|我想|能不能|可以)\s*/u, '').trim() || raw
    return cleaned.length > 24 ? `${cleaned.slice(0, 24)}…` : cleaned
}

/**
 * 造一个空会话对象。
 * @param {object} [opt]
 * @param {string} [opt.doc] 当前文档名
 * @returns {object}
 */
export function createSession(opt = {}) {
    const now = new Date().toISOString()
    return {
        id: newSessionId(),
        host: opt.host === 'word' ? 'word' : 'sheet',
        title: opt.title || '新会话',
        // 标题还是自动的：第一条用户消息会把它替换掉
        titleAuto: !opt.title,
        createdAt: now,
        updatedAt: now,
        archived: false,
        doc: opt.doc || '',
        preview: '',
        messages: [],
        agent: { history: [], recap: [] },
        usage: null
    }
}

/** 会话里「有内容」的判定：没有消息就是空会话，不值得进列表。 */
export function isEmptySession(session) {
    return !session || !Array.isArray(session.messages) || session.messages.length === 0
}

/** 时间显示：今天只给时分，更早给月日。 */
export function formatSessionTime(iso) {
    if (!iso) return ''
    const d = new Date(iso)
    if (Number.isNaN(d.getTime())) return ''
    const now = new Date()
    const pad = (n) => String(n).padStart(2, '0')
    const sameDay = d.toDateString() === now.toDateString()
    if (sameDay) return `${pad(d.getHours())}:${pad(d.getMinutes())}`
    const sameYear = d.getFullYear() === now.getFullYear()
    const md = `${pad(d.getMonth() + 1)}-${pad(d.getDate())}`
    return sameYear ? md : `${d.getFullYear()}-${md}`
}
