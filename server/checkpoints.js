/**
 * checkpoints.js —— 工作簿检查点（存档中心）磁盘持久化
 *
 * 与 sessions.js 同构，落在 `<DATA_DIR>/checkpoints/` 下：
 *   - `index.json`      轻量元信息索引（绝不放单元格矩阵，列表秒开）
 *   - `<id>.json`       完整工作簿快照（值 + 公式，原子写入）
 */

import {
    existsSync, mkdirSync, readFileSync, writeFileSync, renameSync,
    readdirSync, unlinkSync
} from 'node:fs'
import { join } from 'node:path'

const INDEX_VERSION = 1
const MAX_CHECKPOINTS = 40
const ID_RE = /^[A-Za-z0-9_-]{4,64}$/

function newCheckpointId() {
    const t = Date.now().toString(36)
    const r = Math.random().toString(36).slice(2, 7)
    return `cp_${t}_${r}`
}

function writeJsonAtomic(file, data) {
    const tmp = `${file}.tmp`
    writeFileSync(tmp, JSON.stringify(data), 'utf8')
    renameSync(tmp, file)
}

function readJson(file) {
    try {
        if (!existsSync(file)) return null
        const raw = readFileSync(file, 'utf8')
        if (!raw.trim()) return null
        const v = JSON.parse(raw)
        return v && typeof v === 'object' ? v : null
    } catch {
        return null
    }
}

export class CheckpointStore {
    /**
     * @param {string} dataDir 数据目录（与 agent-config.json / sessions 同级）
     */
    constructor(dataDir) {
        this.root = join(dataDir, 'checkpoints')
        this.indexFile = join(this.root, 'index.json')
        this._index = null
    }

    _ensureDir() {
        if (!existsSync(this.root)) mkdirSync(this.root, { recursive: true })
    }

    _file(id) {
        return join(this.root, `${id}.json`)
    }

    /** 抽出轻量索引字段，绝不把 sheets 二维矩阵带进 index.json。 */
    _metaOf(cp) {
        const sheets = Array.isArray(cp.sheets) ? cp.sheets : []
        const names = Array.isArray(cp.sheetNames)
            ? cp.sheetNames.map((n) => String(n))
            : sheets.map((s) => String(s?.name || '')).filter(Boolean)
        return {
            id: String(cp.id),
            label: String(cp.label || '工作簿存档').slice(0, 80),
            source: ['auto', 'manual', 'pre-restore'].includes(cp.source) ? cp.source : 'manual',
            doc: String(cp.doc || '').slice(0, 120),
            activeSheet: String(cp.activeSheet || '').slice(0, 80),
            createdAt: cp.createdAt || new Date().toISOString(),
            sheetCount: Number(cp.sheetCount) || names.length,
            sheetNames: names.slice(0, 30),
            totalCells: Number(cp.totalCells) || 0,
            partial: !!cp.partial,
            pinned: !!cp.pinned,
            prompt: String(cp.prompt || '').slice(0, 120),
            sessionId: String(cp.sessionId || '').slice(0, 64),
            writes: String(cp.writes || '').slice(0, 120)
        }
    }

    _readIndex() {
        if (this._index) return this._index
        this._ensureDir()

        const raw = readJson(this.indexFile)
        if (raw && Array.isArray(raw.checkpoints)) {
            this._index = {
                version: raw.version || INDEX_VERSION,
                checkpoints: raw.checkpoints.filter((m) => m && ID_RE.test(String(m.id || '')))
            }
            return this._index
        }

        const checkpoints = []
        let files = []
        try {
            files = readdirSync(this.root).filter((f) => f.endsWith('.json') && f !== 'index.json')
        } catch { /* ignore */ }

        for (const f of files) {
            const id = f.replace(/\.json$/, '')
            if (!ID_RE.test(id)) continue
            const cp = readJson(join(this.root, f))
            if (!cp) continue
            checkpoints.push(this._metaOf({ ...cp, id }))
        }
        checkpoints.sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)))
        this._index = { version: INDEX_VERSION, checkpoints }
        if (checkpoints.length) this._writeIndex()
        return this._index
    }

    _writeIndex() {
        this._ensureDir()
        writeJsonAtomic(this.indexFile, this._index)
    }

    /** 超过软上限时仅淘汰最旧的未置顶存档。 */
    _sweep(idx) {
        while (idx.checkpoints.length > MAX_CHECKPOINTS) {
            let victimIdx = -1
            let oldestAt = Infinity
            for (let i = 0; i < idx.checkpoints.length; i++) {
                const m = idx.checkpoints[i]
                if (m.pinned) continue
                const t = Date.parse(m.createdAt) || 0
                if (t <= oldestAt) {
                    oldestAt = t
                    victimIdx = i
                }
            }
            if (victimIdx < 0) break
            const [victim] = idx.checkpoints.splice(victimIdx, 1)
            try {
                const f = this._file(victim.id)
                if (existsSync(f)) unlinkSync(f)
            } catch { /* ignore */ }
        }
    }

    /**
     * 列出存档元信息（按创建时间倒序）。
     * @param {string} [doc] 传文档名时仅返回该文档存档，同时提供 allTotal
     */
    list(doc = '') {
        const idx = this._readIndex()
        const all = idx.checkpoints
            .slice()
            .sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)))
        const d = String(doc || '').trim()
        const checkpoints = d ? all.filter((m) => !m.doc || m.doc === d) : all
        return {
            checkpoints,
            total: checkpoints.length,
            allTotal: all.length
        }
    }

    /** 读取完整检查点快照。 */
    get(id) {
        if (!ID_RE.test(String(id || ''))) return null
        return readJson(this._file(id))
    }

    /** 保存（新建或覆盖）一个检查点。 */
    save(input) {
        const cp = input && typeof input === 'object' ? { ...input } : null
        if (!cp || !Array.isArray(cp.sheets) || !cp.sheets.length) {
            throw new Error('缺少有效的检查点工作表快照（sheets）')
        }
        const id = ID_RE.test(String(cp.id || '')) ? String(cp.id) : newCheckpointId()
        cp.id = id
        if (!cp.createdAt) cp.createdAt = new Date().toISOString()

        this._ensureDir()
        writeJsonAtomic(this._file(id), cp)

        const idx = this._readIndex()
        const meta = this._metaOf(cp)
        const at = idx.checkpoints.findIndex((m) => m.id === id)
        if (at >= 0) idx.checkpoints[at] = meta
        else idx.checkpoints.push(meta)
        this._sweep(idx)
        this._writeIndex()
        return meta
    }

    /** 更新元信息（备注 / 置顶 / 写操作摘要）。 */
    update(id, patch = {}) {
        const key = String(id || '')
        if (!ID_RE.test(key)) throw new Error('无效的存档 ID')
        const idx = this._readIndex()
        const at = idx.checkpoints.findIndex((m) => m.id === key)
        if (at < 0) throw new Error(`存档不存在：${key}`)

        const cur = this.get(key)
        const nextMeta = { ...idx.checkpoints[at] }
        if (patch.label !== undefined) nextMeta.label = String(patch.label).trim().slice(0, 80) || nextMeta.label
        if (patch.writes !== undefined) nextMeta.writes = String(patch.writes).slice(0, 120)
        if (patch.pinned !== undefined) nextMeta.pinned = !!patch.pinned

        if (cur) {
            if (patch.label !== undefined) cur.label = nextMeta.label
            if (patch.writes !== undefined) cur.writes = nextMeta.writes
            if (patch.pinned !== undefined) cur.pinned = nextMeta.pinned
            writeJsonAtomic(this._file(key), cur)
        }
        idx.checkpoints[at] = nextMeta
        this._writeIndex()
        return nextMeta
    }

    /** 删除单个检查点。 */
    remove(id) {
        const key = String(id || '')
        if (!ID_RE.test(key)) throw new Error('无效的存档 ID')
        const idx = this._readIndex()
        const before = idx.checkpoints.length
        idx.checkpoints = idx.checkpoints.filter((m) => m.id !== key)
        if (idx.checkpoints.length !== before) this._writeIndex()
        let fileDeleted = false
        try {
            const f = this._file(key)
            if (existsSync(f)) {
                unlinkSync(f)
                fileDeleted = true
            }
        } catch { /* ignore */ }
        return { deleted: fileDeleted || idx.checkpoints.length !== before, id: key }
    }

    /** 清理存档（默认仅清理未置顶条目，可按文档过滤）。 */
    clear(opt = {}) {
        const idx = this._readIndex()
        const keepPinned = opt.keepPinned !== false
        const doc = String(opt.doc || '').trim()
        const kept = []
        let removed = 0

        for (const m of idx.checkpoints) {
            const docMatch = !doc || !m.doc || m.doc === doc
            if (docMatch && (!keepPinned || !m.pinned)) {
                try {
                    const f = this._file(m.id)
                    if (existsSync(f)) unlinkSync(f)
                } catch { /* ignore */ }
                removed++
            } else {
                kept.push(m)
            }
        }
        idx.checkpoints = kept
        if (removed) this._writeIndex()
        return { removed }
    }
}

export function checkpointStoreInfo(dataDir) {
    const dir = join(dataDir, 'checkpoints')
    if (!existsSync(dir)) return { dir, files: 0 }
    try {
        const files = readdirSync(dir).filter((f) => f.endsWith('.json') && f !== 'index.json').length
        return { dir, files }
    } catch {
        return { dir, files: 0 }
    }
}
