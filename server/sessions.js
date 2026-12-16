/**
 * sessions.js —— 会话持久化
 *
 * 为什么放在服务端而不是面板里：
 *   面板每次打开都是新的网页上下文，sessionStorage/localStorage 都可能被清掉
 *   （WPS 换代、换端口、清缓存都会）。会话是用户的工作记录，不该跟着面板走。
 *   放进本地服务的数据目录后，重开 WPS、换文档、换面板都还在。
 *
 * 存储结构：
 *   <DATA_DIR>/sessions/index.json          索引（列表只读它，不必扫目录）
 *   <DATA_DIR>/sessions/<id>.json           单个会话的完整内容
 *
 * 写入一律「临时文件 + rename」：rename 在同一分区上是原子的，
 * 中途断电不会留下半截 JSON 把整个列表读崩。
 */

import {
    existsSync, mkdirSync, readFileSync, writeFileSync, renameSync,
    readdirSync, unlinkSync, statSync
} from 'node:fs'
import { join } from 'node:path'

/** 索引结构版本，将来改结构时用来迁移。 */
const INDEX_VERSION = 1

/** 单个会话最多保留多少条消息（含过程卡片）。 */
const MAX_MESSAGES = 400

/** 单条消息 HTML 上限，防止一次超大读取把会话文件撑爆。 */
const MAX_MESSAGE_CHARS = 120_000

/** 会话总数软上限：只清理「已归档」里最旧的，绝不动进行中的。 */
const MAX_SESSIONS = 500

/** 合法 id：只允许字母数字下划线与短横，避免路径穿越。 */
const ID_RE = /^[A-Za-z0-9_-]{4,48}$/

/**
 * 生成一个会话 id。
 * 用时间前缀保证按文件名排序时也大致有序，便于人工排查。
 */
export function newSessionId() {
    const t = Date.now().toString(36)
    const r = Math.random().toString(36).slice(2, 8)
    return `s${t}${r}`
}

/** 标题清洗：去掉换行与多余空白，超长截断。 */
export function normalizeTitle(title, fallback = '新会话') {
    const text = String(title ?? '')
        .replace(/<[^>]*>/g, '')
        .replace(/[\r\n\t]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
    if (!text) return fallback
    return text.length > 28 ? `${text.slice(0, 28)}…` : text
}

/** 原子写：先写 .tmp 再 rename。 */
function writeJsonAtomic(file, data) {
    const tmp = `${file}.tmp`
    writeFileSync(tmp, JSON.stringify(data), 'utf8')
    renameSync(tmp, file)
}

/** 安全读 JSON，坏文件返回 null 而不是抛（一个坏文件不该拖垮整个列表）。 */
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

/**
 * 会话存储。
 */
export class SessionStore {
    /**
     * @param {string} dataDir 数据目录（与 agent-config.json 同级）
     */
    constructor(dataDir) {
        this.root = join(dataDir, 'sessions')
        this.indexFile = join(this.root, 'index.json')
        this._index = null
    }

    /** 确保目录存在。 */
    _ensureDir() {
        if (!existsSync(this.root)) mkdirSync(this.root, { recursive: true })
    }

    /**
     * 读索引；缺失或损坏时按目录里的会话文件重建。
     *
     * 重建逻辑存在的意义：索引是派生数据，会话文件才是真相。
     * 手动删过 index.json、或者旧版本没有索引，都不该让用户「会话全没了」。
     */
    _readIndex() {
        if (this._index) return this._index
        this._ensureDir()

        const raw = readJson(this.indexFile)
        if (raw && Array.isArray(raw.sessions)) {
            this._index = {
                version: raw.version || INDEX_VERSION,
                activeId: typeof raw.activeId === 'string' ? raw.activeId : '',
                sessions: raw.sessions.filter((m) => m && ID_RE.test(String(m.id || '')))
            }
            return this._index
        }

        const sessions = []
        let files = []
        try {
            files = readdirSync(this.root).filter((f) => f.endsWith('.json') && f !== 'index.json')
        } catch { /* 目录读不了就当作空 */ }

        for (const f of files) {
            const id = f.replace(/\.json$/, '')
            if (!ID_RE.test(id)) continue
            const s = readJson(join(this.root, f))
            if (!s) continue
            sessions.push(this._metaOf(s))
        }
        sessions.sort((a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt)))
        this._index = { version: INDEX_VERSION, activeId: sessions[0]?.id || '', sessions }
        if (sessions.length) this._writeIndex()
        return this._index
    }

    /** 从完整会话里抽出索引需要的字段。 */
    _metaOf(session) {
        const messages = Array.isArray(session.messages) ? session.messages : []
        const lastUser = [...messages].reverse().find((m) => m && m.role === 'user')
        return {
            id: String(session.id),
            title: normalizeTitle(session.title),
            createdAt: session.createdAt || new Date().toISOString(),
            updatedAt: session.updatedAt || session.createdAt || new Date().toISOString(),
            archived: !!session.archived,
            doc: String(session.doc || '').slice(0, 80),
            count: messages.length,
            // 列表里给一句预览，方便认出「那次改排序的会话」
            preview: String(
                session.preview ||
                (lastUser && String(lastUser.html || '').replace(/<[^>]*>/g, '')) ||
                ''
            ).replace(/\s+/g, ' ').slice(0, 60)
        }
    }

    /** 写索引。 */
    _writeIndex() {
        this._ensureDir()
        writeJsonAtomic(this.indexFile, this._index)
    }

    /** 会话文件路径。 */
    _file(id) {
        return join(this.root, `${id}.json`)
    }

    /**
     * 列表。按归档状态分组返回，各自按更新时间倒序。
     * @returns {{activeId: string, sessions: Array, archived: Array}}
     */
    list() {
        const idx = this._readIndex()
        const all = [...idx.sessions]
        const byTime = (a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt))
        const sessions = all.filter((m) => !m.archived).sort(byTime)
        const archived = all.filter((m) => m.archived).sort(byTime)
        return { activeId: idx.activeId, sessions, archived, total: all.length }
    }

    /**
     * 取单个会话完整内容。
     * @param {string} id
     * @returns {object|null}
     */
    get(id) {
        if (!ID_RE.test(String(id || ''))) return null
        return readJson(this._file(id))
    }

    /**
     * 保存会话（不存在则创建）。
     *
     * 只信任调用方给的展示数据，索引字段由这里统一生成 ——
     * 面板不该有能力改写别人的标题或归档状态。
     *
     * @param {object} input
     * @returns {object} 索引条目
     */
    save(input) {
        const s = input && typeof input === 'object' ? input : {}
        const id = ID_RE.test(String(s.id || '')) ? String(s.id) : newSessionId()
        this._ensureDir()

        const old = this.get(id)
        const now = new Date().toISOString()

        const messages = (Array.isArray(s.messages) ? s.messages : [])
            .filter((m) => m && typeof m === 'object' && typeof m.html === 'string')
            .slice(-MAX_MESSAGES)
            .map((m) => ({
                role: ['user', 'assistant', 'error', 'process', 'think'].includes(m.role) ? m.role : 'assistant',
                html: m.html.length > MAX_MESSAGE_CHARS ? m.html.slice(0, MAX_MESSAGE_CHARS) : m.html,
                at: m.at || now,
                ...(m.metrics && typeof m.metrics === 'object' ? { metrics: m.metrics } : {})
            }))

        const session = {
            id,
            title: normalizeTitle(s.title || old?.title),
            // 用户手动改过标题就不再自动覆盖
            titleAuto: s.titleAuto === undefined ? (old?.titleAuto !== false) : !!s.titleAuto,
            createdAt: s.createdAt || old?.createdAt || now,
            updatedAt: s.updatedAt || now,
            archived: s.archived === undefined ? !!old?.archived : !!s.archived,
            doc: String(s.doc || old?.doc || '').slice(0, 120),
            preview: String(s.preview || '').slice(0, 120),
            messages,
            agent: (s.agent && typeof s.agent === 'object') ? s.agent : (old?.agent || {}),
            usage: (s.usage && typeof s.usage === 'object') ? s.usage : null
        }

        writeJsonAtomic(this._file(id), session)

        const idx = this._readIndex()
        const meta = this._metaOf(session)
        const at = idx.sessions.findIndex((m) => m.id === id)
        if (at >= 0) idx.sessions[at] = meta
        else idx.sessions.push(meta)
        idx.activeId = id
        this._sweep(idx)
        this._writeIndex()
        return meta
    }

    /**
     * 归档 / 取消归档。
     * @param {string} id
     * @param {boolean} archived
     */
    archive(id, archived = true) {
        const s = this.get(id)
        if (!s) throw new Error(`会话不存在：${id}`)
        s.archived = !!archived
        s.updatedAt = new Date().toISOString()
        writeJsonAtomic(this._file(id), s)
        this._syncMeta(s)
        const idx = this._readIndex()
        // 归档的当前会话要清掉 activeId，否则下次打开会落到一个归档会话上
        if (idx.activeId === id && archived) idx.activeId = ''
        this._writeIndex()
        return this._metaOf(s)
    }

    /** 重命名（手动改名后不再自动覆盖）。 */
    rename(id, title) {
        const s = this.get(id)
        if (!s) throw new Error(`会话不存在：${id}`)
        s.title = normalizeTitle(title, s.title || '会话')
        s.titleAuto = false
        s.updatedAt = new Date().toISOString()
        writeJsonAtomic(this._file(id), s)
        this._syncMeta(s)
        this._writeIndex()
        return this._metaOf(s)
    }

    /** 删除。 */
    remove(id) {
        if (!ID_RE.test(String(id || ''))) throw new Error(`非法会话 id：${id}`)
        const idx = this._readIndex()
        try {
            if (existsSync(this._file(id))) unlinkSync(this._file(id))
        } catch (e) {
            throw new Error(`删除会话文件失败：${e.message}`)
        }
        idx.sessions = idx.sessions.filter((m) => m.id !== id)
        if (idx.activeId === id) idx.activeId = ''
        this._writeIndex()
        return { removed: id, left: idx.sessions.length }
    }

    /** 记住「上次打开的是哪个会话」。 */
    setActive(id) {
        const idx = this._readIndex()
        idx.activeId = ID_RE.test(String(id || '')) ? String(id) : ''
        this._writeIndex()
        return { activeId: idx.activeId }
    }

    /** 一次性清掉全部已归档（用户在列表里点「清空归档」时才用）。 */
    purgeArchived() {
        const idx = this._readIndex()
        const victims = idx.sessions.filter((m) => m.archived).map((m) => m.id)
        let removed = 0
        for (const id of victims) {
            try {
                if (existsSync(this._file(id))) unlinkSync(this._file(id))
                removed++
            } catch { /* 单个删不掉就留着，下次再说 */ }
        }
        idx.sessions = idx.sessions.filter((m) => !m.archived)
        this._writeIndex()
        return { removed }
    }

    /** 更新索引里的单条元信息。 */
    _syncMeta(session) {
        const idx = this._readIndex()
        const meta = this._metaOf(session)
        const at = idx.sessions.findIndex((m) => m.id === session.id)
        if (at >= 0) idx.sessions[at] = meta
        else idx.sessions.push(meta)
    }

    /**
     * 容量收敛：只清理已归档里最旧的。
     *
     * 绝不按时间删进行中的会话 —— 用户没归档就是不打算扔，
     * 悄悄删掉是最不可接受的一种「帮忙」。
     */
    _sweep(idx) {
        if (idx.sessions.length <= MAX_SESSIONS) return
        const archived = idx.sessions
            .filter((m) => m.archived)
            .sort((a, b) => String(a.updatedAt).localeCompare(String(b.updatedAt)))
        let over = idx.sessions.length - MAX_SESSIONS
        const gone = new Set()
        for (const m of archived) {
            if (over <= 0) break
            try {
                if (existsSync(this._file(m.id))) unlinkSync(this._file(m.id))
            } catch { continue }
            gone.add(m.id)
            over--
        }
        if (gone.size) idx.sessions = idx.sessions.filter((m) => !gone.has(m.id))
    }
}

/**
 * 目录统计（供 /status 与排查用）。
 * @param {string} dataDir
 */
export function sessionStoreInfo(dataDir) {
    const root = join(dataDir, 'sessions')
    try {
        const files = readdirSync(root).filter((f) => f.endsWith('.json') && f !== 'index.json')
        let bytes = 0
        for (const f of files) {
            try { bytes += statSync(join(root, f)).size } catch { /* ignore */ }
        }
        return { dir: root, files: files.length, bytes }
    } catch {
        return { dir: root, files: 0, bytes: 0 }
    }
}
