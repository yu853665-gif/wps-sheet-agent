/**
 * checkpoints.js —— 工作簿存档中心客户端封装
 *
 * 优先走本地服务端 `/api/checkpoints` 落盘到 `<DATA_DIR>/checkpoints/`；
 * 当以纯静态预览或 `?mock=1` 离线方式打开时，自动回落到本地存储 + 内存缓存（最多 12 条）。
 */

import { serviceBase } from './config.js'
import { serviceRequest } from './http-client.js'

const TIMEOUT = 8000
const LOCAL_KEY = 'agent_checkpoints_local_v1'
const LOCAL_CAP = 12
const memStore = new Map()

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
    const isWord = cp.kind === 'word'
    const names = Array.isArray(cp.sheetNames)
        ? cp.sheetNames
        : (Array.isArray(cp.sheets) ? cp.sheets.map((s) => s.name) : [])
    return {
        id: cp.id,
        kind: isWord ? 'word' : 'sheet',
        label: cp.label || (isWord ? '文档存档' : '工作簿存档'),
        source: cp.source || 'manual',
        doc: cp.doc || '',
        activeSheet: cp.activeSheet || '',
        createdAt: cp.createdAt || new Date().toISOString(),
        sheetCount: isWord ? 0 : (Number(cp.sheetCount) || names.length),
        sheetNames: isWord ? [] : names,
        totalCells: isWord ? 0 : (Number(cp.totalCells) || 0),
        ...(isWord ? {
            paragraphs: Number(cp.paragraphs) || (Array.isArray(cp.items) ? cp.items.length : 0),
            words: Number(cp.words) || 0,
            tablesCount: Number(cp.tablesCount) || (Array.isArray(cp.tables) ? cp.tables.length : 0),
            tocsCount: Number(cp.tocCount ?? cp.tocsCount) || (Array.isArray(cp.tocs) ? cp.tocs.length : 0),
            bookmarksCount: Number(cp.bookmarksCount) || (Array.isArray(cp.bookmarks) ? cp.bookmarks.length : 0)
        } : {}),
        sizeBytes: Number(cp.sizeBytes) || 0,
        partial: !!cp.partial,
        pinned: !!cp.pinned,
        prompt: cp.prompt || '',
        sessionId: cp.sessionId || '',
        writes: cp.writes || ''
    }
}

function listLocal(doc = '', kind = '') {
    const all = readLocalAll()
    const d = String(doc || '').trim()
    const k = kind === 'word' || kind === 'sheet' ? kind : ''
    const filtered = all.filter((c) => {
        if (k && (c.kind === 'word' ? 'word' : 'sheet') !== k) return false
        if (d && c.doc && c.doc !== d) return false
        return true
    })
    return {
        checkpoints: filtered.map(metaOf),
        total: filtered.length,
        allTotal: all.length,
        localFallback: true
    }
}

async function request(path, opt = {}) {
    try {
        return await serviceRequest(path, {
            ...opt,
            timeout: TIMEOUT,
            unavailableMessage: 'LOCAL_ONLY',
            requireJsonBody: true
        })
    } catch (err) {
        if (err?.message === 'LOCAL_ONLY' || err?.message === 'NO_API_ROUTE' ||
            /Failed to fetch|NetworkError|abort/i.test(String(err?.message || ''))) {
            err._fallback = true
        }
        throw err
    }
}

/** 列出当前文档的检查点元信息（可选按 kind='sheet'|'word' 过滤）。 */
export async function fetchCheckpointList(doc = '', kind = '') {
    const k = kind === 'word' || kind === 'sheet' ? kind : ''
    if (!canUseServer()) return listLocal(doc, k)
    try {
        const params = new URLSearchParams()
        if (doc) params.set('doc', doc)
        if (k) params.set('kind', k)
        const qs = params.toString() ? `?${params.toString()}` : ''
        const out = await request(`/api/checkpoints${qs}`)
        return {
            checkpoints: Array.isArray(out?.checkpoints) ? out.checkpoints : [],
            total: Number(out?.total) || 0,
            allTotal: Number(out?.allTotal) || Number(out?.total) || 0,
            counts: out?.counts || null,
            info: out?.info || null
        }
    } catch (err) {
        if (err?._fallback) return listLocal(doc, k)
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
        list: listLocal(checkpoint.doc, checkpoint.kind)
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
    return { checkpoint: metaOf(item), list: listLocal(patch.doc || item.doc, patch.kind || item.kind) }
}

/** 删除单个检查点。 */
export async function deleteCheckpoint(id, doc = '', kind = '') {
    if (canUseServer()) {
        try {
            return await request('/api/checkpoints', {
                method: 'POST',
                body: JSON.stringify({ action: 'delete', id, doc, kind })
            })
        } catch (err) {
            if (!err?._fallback) throw err
        }
    }
    const all = readLocalAll().filter((c) => c.id !== id)
    writeLocalAll(all)
    return { deleted: true, id, list: listLocal(doc, kind) }
}

/** 清理检查点（默认保留置顶项，支持按 doc 与 kind 过滤）。 */
export async function clearCheckpoints(opt = {}) {
    const keepPinned = opt.keepPinned !== false
    const doc = String(opt.doc || '').trim()
    const kind = opt.kind === 'word' || opt.kind === 'sheet' ? opt.kind : ''
    if (canUseServer()) {
        try {
            return await request('/api/checkpoints', {
                method: 'POST',
                body: JSON.stringify({ action: 'clear', doc, kind, keepPinned })
            })
        } catch (err) {
            if (!err?._fallback) throw err
        }
    }
    const all = readLocalAll()
    const kept = all.filter((c) => {
        const kindMatch = !kind || (c.kind === 'word' ? 'word' : 'sheet') === kind
        const docMatch = !doc || !c.doc || c.doc === doc
        return !(kindMatch && docMatch && (!keepPinned || !c.pinned))
    })
    writeLocalAll(kept)
    return { removed: all.length - kept.length, list: listLocal(doc, kind) }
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
