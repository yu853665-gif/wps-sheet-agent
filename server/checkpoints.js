/**
 * checkpoints.js —— 工作簿检查点（存档中心）磁盘持久化
 *
 * 与 sessions.js 同构，落在 `<DATA_DIR>/checkpoints/` 下：
 *   - `index.json`      轻量元信息索引（绝不放单元格矩阵，列表秒开）
 *   - `<id>.json`       完整工作簿快照（值 + 公式，原子写入）
 */

import {
    existsSync, mkdirSync, readdirSync, unlinkSync
} from 'node:fs'
import { join } from 'node:path'
import { writeJsonAtomic, readJson } from './utils.js'

const INDEX_VERSION = 1
const MAX_CHECKPOINTS = 40
const ID_RE = /^[A-Za-z0-9_-]{4,64}$/

function newCheckpointId() {
    const t = Date.now().toString(36)
    const r = Math.random().toString(36).slice(2, 7)
    return `cp_${t}_${r}`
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

    /** 统计快照中真实公式数量（优先使用预计算字段）。 */
    _countFormulas(cp) {
        if (Number.isFinite(Number(cp.formulaCount)) && Number(cp.formulaCount) > 0) {
            return Number(cp.formulaCount)
        }
        let n = 0
        for (const sh of (Array.isArray(cp.sheets) ? cp.sheets : [])) {
            for (const row of (Array.isArray(sh?.formulas) ? sh.formulas : [])) {
                if (!Array.isArray(row)) continue
                for (const c of row) {
                    if (typeof c === 'string' && c.startsWith('=')) n++
                }
            }
        }
        return n
    }

    /** 抽出轻量索引字段，绝不把 sheets 二维矩阵带进 index.json。 */
    _metaOf(cp) {
        const sheets = Array.isArray(cp.sheets) ? cp.sheets : []
        const names = Array.isArray(cp.sheetNames)
            ? cp.sheetNames.map((n) => String(n))
            : sheets.map((s) => String(s?.name || '')).filter(Boolean)
        return {
            id: String(cp.id),
            kind: cp.kind === 'word' ? 'word' : 'sheet',
            label: String(cp.label || '工作簿存档').slice(0, 80),
            source: ['auto', 'manual', 'pre-restore'].includes(cp.source) ? cp.source : 'manual',
            doc: String(cp.doc || '').slice(0, 120),
            activeSheet: String(cp.activeSheet || '').slice(0, 80),
            createdAt: cp.createdAt || new Date().toISOString(),
            sheetCount: Number(cp.sheetCount) || names.length,
            sheetNames: names.slice(0, 30),
            totalCells: Number(cp.totalCells) || 0,
            formulaCount: cp.kind === 'word' ? 0 : this._countFormulas(cp),
            sizeBytes: Number(cp.sizeBytes) || 0,
            paragraphs: Number(cp.paragraphs) || 0,
            words: Number(cp.words) || 0,
            ...(cp.kind === 'word' ? {
                tablesCount: Number(cp.tablesCount) || (Array.isArray(cp.tables) ? cp.tables.length : 0),
                tocsCount: Number(cp.tocCount ?? cp.tocsCount) || (Array.isArray(cp.tocs) ? cp.tocs.length : 0),
                bookmarksCount: Number(cp.bookmarksCount) || (Array.isArray(cp.bookmarks) ? cp.bookmarks.length : 0)
            } : {}),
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
     * @param {string} [kind] 可选 'sheet' | 'word'，空串返回全部
     */
    list(doc = '', kind = '') {
        const idx = this._readIndex()
        const all = idx.checkpoints
            .slice()
            .sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)))
        const k = kind === 'word' || kind === 'sheet' ? kind : ''
        const d = String(doc || '').trim()
        const checkpoints = all.filter((m) => {
            if (k && (m.kind === 'word' ? 'word' : 'sheet') !== k) return false
            if (d && m.doc && m.doc !== d) return false
            return true
        })
        let sheetCount = 0
        let wordCount = 0
        for (const m of all) {
            if (m.kind === 'word') wordCount++
            else sheetCount++
        }
        return {
            checkpoints,
            total: checkpoints.length,
            allTotal: all.length,
            counts: { total: all.length, sheet: sheetCount, word: wordCount }
        }
    }

    /** 读取完整检查点快照。 */
    get(id) {
        if (!ID_RE.test(String(id || ''))) return null
        return readJson(this._file(id))
    }

    /** 保存（新建或覆盖）一个检查点（同时支持表格 sheets 快照与 Word items 快照）。 */
    save(input) {
        const cp = input && typeof input === 'object' ? { ...input } : null
        const isWord = cp && cp.kind === 'word'
        const valid = isWord
            ? Array.isArray(cp.items)
            : (cp && Array.isArray(cp.sheets) && cp.sheets.length > 0)
        if (!valid) {
            throw new Error(isWord ? '缺少有效的文档存档快照（items）' : '缺少有效的检查点工作表快照（sheets）')
        }
        const id = ID_RE.test(String(cp.id || '')) ? String(cp.id) : newCheckpointId()
        cp.id = id
        if (!cp.createdAt) cp.createdAt = new Date().toISOString()
        if (!isWord && cp.formulaCount === undefined) cp.formulaCount = this._countFormulas(cp)
        cp.sizeBytes = Buffer.byteLength(JSON.stringify(cp), 'utf8')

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

    /** 清理存档（默认仅清理未置顶条目，可按文档与宿主类型过滤）。 */
    clear(opt = {}) {
        const idx = this._readIndex()
        const keepPinned = opt.keepPinned !== false
        const doc = String(opt.doc || '').trim()
        const kind = opt.kind === 'word' || opt.kind === 'sheet' ? opt.kind : ''
        const kept = []
        let removed = 0

        for (const m of idx.checkpoints) {
            const kindMatch = !kind || (m.kind === 'word' ? 'word' : 'sheet') === kind
            const docMatch = !doc || !m.doc || m.doc === doc
            if (kindMatch && docMatch && (!keepPinned || !m.pinned)) {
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
