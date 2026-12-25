/**
 * http-client.js —— 前端访问本地服务的统一轻量 HTTP 封装
 *
 * 供 session.js、checkpoints.js 等客户端持久化模块共用，统一鉴权头、
 * 超时中止与 `{ ok, result }` 解包逻辑。
 */

import { serviceBase, loadConfig } from './config.js'

const DEFAULT_TIMEOUT = 8000

/** 构造带可选 Bearer Token 的 JSON 请求头。 */
export function serviceHeaders() {
    const h = { 'Content-Type': 'application/json' }
    try {
        const t = loadConfig().api?.token
        if (t) h.Authorization = `Bearer ${t}`
    } catch { /* ignore */ }
    return h
}

/**
 * 向本地服务发起 JSON 请求并解包 `{ ok, result }`。
 *
 * @param {string} path 以 `/` 开头的相对路径
 * @param {object} [opt] fetch 选项 + 可选 `{ timeout, unavailableMessage, requireJsonBody }`
 */
export async function serviceRequest(path, opt = {}) {
    const {
        timeout = DEFAULT_TIMEOUT,
        unavailableMessage = '本地服务未连接',
        requireJsonBody = false,
        headers: extraHeaders,
        ...fetchOpt
    } = opt || {}

    const base = serviceBase()
    if (!base) throw new Error(unavailableMessage)

    const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null
    const timer = ctrl ? setTimeout(() => ctrl.abort(), timeout) : null
    try {
        const res = await fetch(`${base}${path}`, {
            ...fetchOpt,
            headers: { ...serviceHeaders(), ...(extraHeaders || {}) },
            signal: ctrl ? ctrl.signal : undefined
        })
        const text = await res.text()
        let body = null
        try { body = text ? JSON.parse(text) : null } catch { body = null }
        if (requireJsonBody && (res.status === 404 || !body || typeof body !== 'object')) {
            throw new Error('NO_API_ROUTE')
        }
        if (!res.ok || (body && body.ok === false)) {
            throw new Error((body && body.error) || `HTTP ${res.status}`)
        }
        return body && body.result !== undefined ? body.result : body
    } finally {
        if (timer) clearTimeout(timer)
    }
}
