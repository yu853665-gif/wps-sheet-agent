/**
 * checkpoints.js —— 工作簿存档中心客户端封装
 *
 * 优先走本地服务端 `/api/checkpoints` 落盘到 `<DATA_DIR>/checkpoints/`；
 * 当以纯静态预览或 `?mock=1` 离线方式打开时，自动回落到本地存储 + 内存缓存（最多 12 条）。
 */

import { serviceBase, loadConfig } from './config.js'

const TIMEOUT = 8000
const LOCAL_KEY = 'agent_checkpoints_local_v1'
const LOCAL_CAP = 12
const memStore = new Map()

function headers() {
    const h = { 'Content-Type': 'application/json' }
    try {
        const t = loadConfig().api?.token
        if (t) h.Authorization = `Bearer ${t}`
    } catch { /* ignore */ }
    return h
}

function canUseServer() {
    return !!serviceBase()
}

function readLocalAll() {
    const items = new Map()
    try {
        if (typeof window !== 'undefined' && window.localStorage) {
            const raw = window.localStorage.getItem(LOCAL_KEY)
            const arr = raw ? JSON.parse(raw) : []
            if (Array.isArray(arr)) {
                for (const cp of arr) {
                    if (cp && cp.id) items.set(cp.id, cp)
                }
            }
        }
    } catch { /* ignore */ }
    for (const [id, cp] of memStore) items.set(id, cp)
    return [...items.values()].sort((a, b) => String(b.createdAt || '').localeCompare(String(a.createdAt || '')))
}

function writeLocalAll(list) {
    const trimmed = list
        .slice()
        .sort((a, b) => String(b.createdAt || '').localeCompare(String(a.createdAt || '')))
    // 优先保留置顶项，最多存 LOCAL_CAP 条，避免撑爆 localStorage
    const pinned = trimmed.filter((c) => c.pinned)
    const rest = trimmed.filter((c) => !c.pinned).slice(0, Math.max(0, LOCAL_CAP - pinned.length))
    const final = [...pinned, ...rest].sort((a, b) => String(b.createdAt || '').localeCompare(String(a.createdAt || '')))

    memStore.clear()
    for (const cp of final) memStore.set(cp.id, cp)
    try {
        if (typeof window !== 'undefined' && window.localStorage) {
            window.localStorage.setItem(LOCAL_KEY, JSON.stringify(final))
        }
    } catch { /* localStorage 配额不足时继续依赖 memStore */ }
    return final
}

function metaOf(cp) {
    const names = Array.isArray(cp.sheetNames)
        ? cp.sheetNames
        : (Array.isArray(cp.sheets) ? cp.sheets.map((s) => s.name) : [])
    return {
        id: cp.id,
        label: cp.label || '工作簿存档',
        source: cp.source || 'manual',
        doc: cp.doc || '',
        activeSheet: cp.activeSheet || '',
        createdAt: cp.createdAt || new Date().toISOString(),
        sheetCount: Number(cp.sheetCount) || names.length,
        sheetNames: names,
        totalCells: Number(cp.totalCells) || 0,
        partial: !!cp.partial,
        pinned: !!cp.pinned,
        prompt: cp.prompt || '',
        sessionId: cp.sessionId || '',
        writes: cp.writes || ''
    }
}

function listLocal(doc = '') {
    const all = readLocalAll()
    const d = String(doc || '').trim()
    const filtered = d ? all.filter((c) => !c.doc || c.doc === d) : all
    return {
        checkpoints: filtered.map(metaOf),
        total: filtered.length,
        allTotal: all.length,
        localFallback: true
    }
}

async function request(path, opt = {}) {
    const base = serviceBase()
    if (!base) throw new Error('LOCAL_ONLY')

    const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null
    const timer = ctrl ? setTimeout(() => ctrl.abort(), TIMEOUT) : null
    try {
        const res = await fetch(`${base}${path}`, {
            ...opt,
            headers: { ...headers(), ...(opt.headers || {}) },
            signal: ctrl ? ctrl.signal : undefined
        })
        const text = await res.text()
        let body = null
        try { body = text ? JSON.parse(text) : null } catch { body = null }
        // Vite 等静态预览服务器无 /api/checkpoints 路由时会返回 404 或 HTML fallback（HTTP 200 但非 JSON）
        if (res.status === 404 || !body || typeof body !== 'object') {
            throw new Error('NO_API_ROUTE')
        }
        if (!res.ok || body.ok === false) {
            throw new Error(body.error || `HTTP ${res.status}`)
        }
        return body && body.result !== undefined ? body.result : body
    } catch (err) {
        if (err?.message === 'LOCAL_ONLY' || err?.message === 'NO_API_ROUTE' ||
            /Failed to fetch|NetworkError|abort/i.test(String(err?.message || ''))) {
            err._fallback = true
        }
        throw err
    } finally {
        if (timer) clearTimeout(timer)
    }
}

/** 列出当前文档的检查点元信息。 */
export async function fetchCheckpointList(doc = '') {
    if (!canUseServer()) return listLocal(doc)
    try {
        const qs = doc ? `?doc=${encodeURIComponent(doc)}` : ''
        const out = await request(`/api/checkpoints${qs}`)
        return {
            checkpoints: Array.isArray(out?.checkpoints) ? out.checkpoints : [],
            total: Number(out?.total) || 0,
            allTotal: Number(out?.allTotal) || Number(out?.total) || 0,
            info: out?.info || null
        }
    } catch (err) {
        if (err?._fallback) return listLocal(doc)
        throw err
    }
}

/** 读取单个完整检查点快照（含表数据）。 */
export async function fetchCheckpoint(id) {
    if (!id) return null
    if (canUseServer()) {
        try {
            return await request(`/api/checkpoints?id=${encodeURIComponent(id)}`)
        } catch (err) {
            if (!err?._fallback) throw err
        }
    }
    return readLocalAll().find((c) => c.id === id) || null
}

/** 保存新检查点（自动落盘，离线自动走本地兜底）。 */
export async function saveCheckpoint(checkpoint) {
    if (canUseServer()) {
        try {
            return await request('/api/checkpoints', {
                method: 'POST',
                body: JSON.stringify({ action: 'save', checkpoint })
            })
        } catch (err) {
            if (!err?._fallback) throw err
        }
    }
    const all = readLocalAll().filter((c) => c.id !== checkpoint.id)
    all.unshift(checkpoint)
    writeLocalAll(all)
    return {
        saved: true,
        checkpoint: metaOf(checkpoint),
        list: listLocal(checkpoint.doc)
    }
}

/** 更新检查点元信息（如置顶、改备注、补写执行操作摘要）。 */
export async function updateCheckpoint(id, patch = {}) {
    if (canUseServer()) {
        try {
            return await request('/api/checkpoints', {
                method: 'POST',
                body: JSON.stringify({ action: 'update', id, ...patch })
            })
        } catch (err) {
            if (!err?._fallback) throw err
        }
    }
    const all = readLocalAll()
    const item = all.find((c) => c.id === id)
    if (!item) return null
    if (patch.label !== undefined) item.label = String(patch.label).slice(0, 80)
    if (patch.writes !== undefined) item.writes = String(patch.writes).slice(0, 120)
    if (patch.pinned !== undefined) item.pinned = !!patch.pinned
    writeLocalAll(all)
    return { checkpoint: metaOf(item), list: listLocal(item.doc) }
}

/** 删除单个检查点。 */
export async function deleteCheckpoint(id, doc = '') {
    if (canUseServer()) {
        try {
            return await request('/api/checkpoints', {
                method: 'POST',
                body: JSON.stringify({ action: 'delete', id, doc })
            })
        } catch (err) {
            if (!err?._fallback) throw err
        }
    }
    const all = readLocalAll().filter((c) => c.id !== id)
    writeLocalAll(all)
    return { deleted: true, id, list: listLocal(doc) }
}

/** 清理检查点（默认保留置顶项）。 */
export async function clearCheckpoints(opt = {}) {
    const keepPinned = opt.keepPinned !== false
    const doc = String(opt.doc || '').trim()
    if (canUseServer()) {
        try {
            return await request('/api/checkpoints', {
                method: 'POST',
                body: JSON.stringify({ action: 'clear', doc, keepPinned })
            })
        } catch (err) {
            if (!err?._fallback) throw err
        }
    }
    const all = readLocalAll()
    const kept = all.filter((c) => {
        const docMatch = !doc || !c.doc || c.doc === doc
        return !(docMatch && (!keepPinned || !c.pinned))
    })
    writeLocalAll(kept)
    return { removed: all.length - kept.length, list: listLocal(doc) }
}

/** 格式化存档时间戳（HH:mm 或 MM-DD HH:mm）。 */
export function formatCheckpointTime(iso) {
    if (!iso) return ''
    const d = new Date(iso)
    if (Number.isNaN(d.getTime())) return ''
    const pad = (n) => String(n).padStart(2, '0')
    const now = new Date()
    const hm = `${pad(d.getHours())}:${pad(d.getMinutes())}`
    if (d.toDateString() === now.toDateString()) return hm
    return `${d.getMonth() + 1}-${d.getDate()} ${hm}`
}
