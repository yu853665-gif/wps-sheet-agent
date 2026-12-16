/**
 * host.js —— WPS 宿主适配层与安全存储封装
 *
 * 统一判断当前运行环境（真实 WPS 客户端 / 浏览器 Mock 预览 / 纯浏览器预览），
 * 并收口 localStorage / PluginStorage / 内存兜底的安全访问。
 */

const memStore = new Map()

/**
 * 获取当前宿主 Application 对象。
 * @returns {object|null}
 */
export function getApp() {
    try {
        return (typeof window !== 'undefined' && window.Application) || null
    } catch {
        return null
    }
}

/**
 * 当前是否处于真实 WPS 客户端宿主内（非 Mock）。
 * @returns {boolean}
 */
export function isWpsHost() {
    const app = getApp()
    return !!(app && !app.__isMock)
}

/**
 * 当前是否处于浏览器 Mock 预览模式。
 * @returns {boolean}
 */
export function isMockHost() {
    const app = getApp()
    return !!(app && app.__isMock)
}

/**
 * 返回统一的安全键值存储（localStorage 优先，其次 WPS PluginStorage，最后内存兜底）。
 */
export function safeStorage() {
    try {
        if (typeof window !== 'undefined' && window.localStorage) {
            return {
                getItem: (k) => window.localStorage.getItem(k),
                setItem: (k, v) => window.localStorage.setItem(k, String(v)),
                removeItem: (k) => window.localStorage.removeItem(k)
            }
        }
    } catch { /* ignore */ }
    try {
        const ps = getApp()?.PluginStorage
        if (ps) {
            return {
                getItem: (k) => ps.getItem(k) ?? null,
                setItem: (k, v) => ps.setItem(k, String(v)),
                removeItem: (k) => { try { ps.setItem(k, '') } catch { /* ignore */ } }
            }
        }
    } catch { /* ignore */ }
    return {
        getItem: (k) => (memStore.has(k) ? memStore.get(k) : null),
        setItem: (k, v) => memStore.set(k, String(v)),
        removeItem: (k) => memStore.delete(k)
    }
}
