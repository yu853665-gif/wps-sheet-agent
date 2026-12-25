/**
 * blocks.js —— 「工具写过哪些块」的登记簿
 *
 * 为什么需要它：
 *   多表任务里，21 张表各写一块结果，写完第 21 块时前 20 块的位置只存在于
 *   对话历史里。一旦会话压缩（上下文超限），模型就丢了「J1 是上一轮写的」这条信息，
 *   只能逐表 read_range 重新探 —— 21 次调用，还容易把旧块当数据。
 *
 * 做法：每次写块成功后落一条记录（工作簿 + 表 + 区域 + 尺寸 + 时间 + 来源工具），
 * 存 localStorage（页面内共享、刷新不丢），并提供 list_blocks 工具读回来。
 *
 * 不存单元格内容 —— 那会变成第二份数据源，且体积失控。只存位置。
 */

/** localStorage 键名。改结构时升版本号，旧数据自然失效。 */
const STORAGE_KEY = 'sheet_agent_blocks_v1'

/** 每个工作簿最多保留多少条。写得多时要淘汰最旧的，否则 localStorage 会满。 */
const MAX_PER_BOOK = 200

/** 内存副本：localStorage 不可用（无 window / 隐私模式）时的兜底。 */
let mem = null
/**
 * 内存里的这份是不是「从磁盘读出来的」。
 * false = 只在内存（本地存储为空/不可用），刷新就没了 —— 必须让调用方知道，
 * 否则「清掉 localStorage 后还能查到 8 条」会被当成持久化正常。
 */
let memFromDisk = false

function store() {
    try {
        if (typeof window !== 'undefined' && window.localStorage) return window.localStorage
    } catch { /* 取不到就回落内存 */ }
    return null
}

function load() {
    if (mem) return mem
    let parsed = null
    const ls = store()
    if (ls) {
        try { parsed = JSON.parse(ls.getItem(STORAGE_KEY) || 'null') } catch { parsed = null }
    }
    mem = parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {}
    memFromDisk = !!(parsed && typeof parsed === 'object' && Object.keys(parsed).length)
    return mem
}

function save() {
    const ls = store()
    if (!ls || !mem) return false
    /*
     * 返回是否真的落盘。
     * localStorage 满了（QuotaExceeded）以前被吞掉：写表成功、本实例查得到，
     * 一刷新归零，而任何一个返回值都没提过这件事。
     */
    try { ls.setItem(STORAGE_KEY, JSON.stringify(mem)); memFromDisk = true; return true }
    catch { return false }
}

/** 统一的工作簿标识：优先全名（含路径），其次名字。 */
function bookId(book) {
    const s = String(book || '').trim()
    return s || '（当前工作簿）'
}

/**
 * 键的清洗形式。
 *
 * 真机上工作簿名偶发被 COM 桥读成 `"���号.xlsx"`（U+FFFD 替换符）。
 * 写块时用乱码名、查块时用干净名，就会「明明写过却查不到」——
 * 实测 21 张表的块只剩 2 条。这里把替换符去掉再比对，
 * 让「序号.xlsx」和「号.xlsx」至少落在同一族里。
 */
function keyStem(book) {
    const base = String(book || '').split(/[\\/]/).pop() || ''
    return base.replace(/\uFFFD+/g, '').replace(/\.(xlsx|xlsm|xls|et)$/i, '').trim()
}

/** 地址拆成 {row1,col1,row2,col2}；兼容 A1、A1:C3 两种写法。 */
function boxOf(address) {
    const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(String(address || '').trim())
    if (!m) return null
    const col = (s) => {
        let n = 0
        for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
        return n
    }
    const c1 = col(m[1])
    const r1 = Number(m[2])
    const c2 = m[3] ? col(m[3]) : c1
    const r2 = m[4] ? Number(m[4]) : r1
    return {
        row1: Math.min(r1, r2), col1: Math.min(c1, c2),
        row2: Math.max(r1, r2), col2: Math.max(c1, c2)
    }
}

function overlap(a, b) {
    return !!a && !!b && a.row1 <= b.row2 && b.row1 <= a.row2 && a.col1 <= b.col2 && b.col1 <= a.col2
}

function inside(inner, outer) {
    return !!inner && !!outer && inner.row1 >= outer.row1 && inner.row2 <= outer.row2 &&
        inner.col1 >= outer.col1 && inner.col2 <= outer.col2
}

function ago(ms, now = Date.now()) {
    const d = Math.max(0, Math.round((now - ms) / 1000))
    if (d < 60) return `${d} 秒前`
    if (d < 3600) return `${Math.round(d / 60)} 分钟前`
    if (d < 86400) return `${Math.round(d / 3600)} 小时前`
    return `${Math.round(d / 86400)} 天前`
}

function stamp(ms) {
    const d = new Date(ms)
    const p = (n) => String(n).padStart(2, '0')
    return `${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`
}

/**
 * 记一条「这里写过一块」。
 *
 * @param {object} rec
 * @param {string} rec.book 工作簿名/全名
 * @param {string} rec.sheet 工作表名
 * @param {string} rec.address 区域地址（A1:P10）
 * @param {number} [rec.rows] 行数
 * @param {number} [rec.cols] 列数
 * @param {string} [rec.tool] 来源工具（write_range / analyze_sheet / fill_formula）
 * @param {string} [rec.label] 说明（如「按去向汇总」）
 * @param {number} [rec.at] 时间戳（测试可注入）
 */
export function recordBlock(rec = {}) {
    const book = bookId(rec.book)
    const sheet = String(rec.sheet || '').trim()
    const address = String(rec.address || '').replace(/\$/g, '').toUpperCase().trim()
    if (!sheet || !address) return null
    const box = boxOf(address)
    if (!box) return null

    const all = load()
    const list = Array.isArray(all[book]) ? all[book] : []
    const at = Number(rec.at) > 0 ? Number(rec.at) : Date.now()
    const entry = {
        id: `${sheet}!${address}`,
        sheet,
        address,
        rows: Number(rec.rows) > 0 ? Math.floor(rec.rows) : (box.row2 - box.row1 + 1),
        cols: Number(rec.cols) > 0 ? Math.floor(rec.cols) : (box.col2 - box.col1 + 1),
        tool: String(rec.tool || 'write_range'),
        ...(rec.label ? { label: String(rec.label).slice(0, 60) } : {}),
        at
    }
    /*
     * 同一张表、同一个地址再写一次 = 更新，不是新增。
     * 否则「反复调整同一块」会把清单刷成几十条同地址记录，反而看不清。
     */
    const i = list.findIndex((x) => x.id === entry.id)
    if (i >= 0) list[i] = entry
    else list.push(entry)

    list.sort((a, b) => b.at - a.at)
    all[book] = list.slice(0, MAX_PER_BOOK)
    const durable = save()
    /* 服务端再存一份：localStorage 在 WPS 的 CEF 里可能一次 reload 就没了 */
    mirrorRemote(book, entry)
    return { ...entry, durable }
}

/**
 * 查目标区域和已写块有没有重叠。
 *
 * 这是「同表混放」的护栏：用户把新块追加到 A75，而 A1:N126 是上一轮的结果，
 * 工具只报 overwritten 数字，说不清覆盖的是哪个块。这里给出具体来源与时间。
 *
 * @returns {Array<{address:string, tool:string, at:number, ago:string}>}
 */
export function overlappingBlocks({ book, sheet, address, excludeSelf = true } = {}) {
    const box = boxOf(address)
    if (!box) return []
    const all = load()
    const key = matchKey(all, bookId(book))
    const list = key && Array.isArray(all[key]) ? all[key] : []
    return list
        .filter((x) => x.sheet === sheet && (excludeSelf ? x.address !== String(address).toUpperCase() : true))
        .filter((x) => overlap(box, boxOf(x.address)))
        .slice(0, 3)
        /*
         * at 是 epoch 毫秒，块清单里却是 '12-09 15:41' 这种字符串。
         * 两个口径并存，上层按 at 排序/比较就会踩坑 —— 一并给出可读形式。
         */
        .map((x) => ({ address: `${x.sheet}!${x.address}`, tool: x.tool, at: x.at, atText: stamp(x.at), ago: ago(x.at) }))
}

/**
 * 列出写过的块。
 *
 * @param {object} opt
 * @param {string} opt.book 工作簿
 * @param {string} [opt.sheet] 只看某张表
 * @param {number} [opt.limit] 默认 40
 * @param {number} [opt.minutes] 只看最近 N 分钟
 */
/** 本机服务地址（面板由 bridge 注入）：localStorage 不可用时靠它落盘。 */
function remoteBase() {
    try {
        const v = typeof globalThis !== 'undefined' ? globalThis.__SHEET_AGENT_HTTP : ''
        return String(v || '').replace(/\/+$/, '')
    } catch { return '' }
}

/** 服务端开了 token 时，面板的 fetch 也要带上（bridge 注入）。 */
function remoteHeaders() {
    const h = { 'Content-Type': 'application/json' }
    try {
        const t = globalThis.__SHEET_AGENT_TOKEN
        if (t) h.Authorization = `Bearer ${t}`
    } catch { /* ignore */ }
    return h
}

/** 把一条登记镜像到服务端。fire-and-forget：写表成功不该被网络拖住。 */
function mirrorRemote(book, entry) {
    const base = remoteBase()
    if (!base || typeof fetch !== 'function') return
    try {
        fetch(`${base}/api/blocks/record`, {
            method: 'POST',
            headers: remoteHeaders(),
            body: JSON.stringify({ book, entry }),
            keepalive: true
        }).catch(() => { /* 服务不在就算了，本地还有一份 */ })
    } catch { /* 同上 */ }
}

/** 读服务端落盘的那份。失败就返回空数组，绝不让「找回位置」把主流程搞挂。 */
async function fetchPersisted(book) {
    const base = remoteBase()
    if (!base || typeof fetch !== 'function') return []
    try {
        const res = await fetch(`${base}/api/blocks/persisted`, {
            method: 'POST',
            headers: remoteHeaders(),
            body: JSON.stringify({ book })
        })
        const data = await res.json()
        return Array.isArray(data?.entries) ? data.entries : []
    } catch { return [] }
}

/** 本地按工作簿取记录（含乱码书名合并）。 */
/**
 * 在登记簿的键里找「用户写的这个簿名」对应的真实键。
 *
 * 三级匹配：完全相等 → 同文件名（一边带路径）→ 同词干（省略扩展名）。
 * 三个入口（查块、清块、重叠检测）必须用同一套规则，否则
 * 「写的时候查得到、清的时候清不掉」这种不对称会很难查。
 */
function matchKey(all, asked) {
    const base = (k) => String(k).split(/[\\/]/).pop()
    const stemOf = (k) => keyStem(k).toLowerCase()
    return Object.keys(all).find((k) => k === asked) ||
        Object.keys(all).find((k) => /[\\/]/.test(k) && base(k) === base(asked)) ||
        Object.keys(all).find((k) => stemOf(asked) && stemOf(k) === stemOf(asked))
}

function collectLocal(opt = {}) {
    const all = load()
    const asked = bookId(opt.book)
    /*
     * 键可能是文件名，也可能被别处写成全路径（C:/tmp/x.xlsx）。
     * 两者指的是同一本簿，按「完全相等 → 文件名相同」两级匹配，
     * 否则「明明写过却查不到」会被当成工具坏了。
     */
    const base = (k) => String(k).split(/[\\/]/).pop()
    const keys = []
    const exact = matchKey(all, asked)
    if (exact) keys.push(exact)
    /*
     * 再合并「名字被截断过」的兄弟键。
     *
     * 真机上 COM 桥偶发把 `序号.xlsx` 读成 `���号.xlsx`（U+FFFD）。
     * 那个乱码键下可能躺着 21 张表的块，而干净键下只有 2 条 ——
     * 只做「找不到才兜底」是不够的（干净键存在时就永远不会去看乱码键）。
     * 这里按族合并：词干只差替换符、长度差 ≤3、且是后缀关系。
     * 宁可在同一本簿内多并几条，也不能让用户以为写块日志丢了。
     */
    const stem = keyStem(asked)
    const siblings = Object.keys(all).filter((k) => {
        if (k === exact) return false
        const s = keyStem(k)
        if (!s || !stem || s === stem) return false
        /* 「号」是「序号」的后缀：乱码往往吃掉开头几个字，只能按后缀比 */
        if (!(stem.endsWith(s) || s.endsWith(stem))) return false
        if (Math.abs(s.length - stem.length) > 3) return false
        /*
         * 只并「真的被读坏」的键：必须带 U+FFFD。
         *
         * 之前还允许「长度不同就并」，本意是兜住被截断的名字（`号.xlsx`），
         * 但 `商学院A.xlsx` 与 `学院A.xlsx` 恰好也满足「后缀相同 + 长度差 3」——
         * 两本完全不同的簿会被合并成一份块清单。名字相近的簿在真实资料里很常见
         * （学院A/商学院A、2024级/2025级），这个代价比漏并一条截断名大得多。
         */
        return /\uFFFD/.test(k)
    })
    keys.push(...siblings)
    const matchedBy = keys.length > 1 ? 'merged' : (exact ? 'exact' : null)
    const list = []
    for (const k of keys.length ? keys : [asked]) {
        for (const x of (Array.isArray(all[k]) ? all[k] : [])) list.push(x)
    }
    const memoryOnly = !memFromDisk && Object.keys(all).length > 0
    return { list, book: keys[0] || asked, keys, matchedBy, source: 'local', memoryOnly }
}

/** 把记录列表排成回报形状。local/远端共用，保证两条路径同口径。 */
function shapeList(list, opt, meta) {
    let out = list.slice()
    const seen = new Set()
    out = out.filter((x) => {
        if (!x || !x.sheet) return false
        /* 跨簿总览时同名表会撞 id，必须把 book 也算进去 */
        const id = `${x.book || ''}|${x.sheet}!${x.address}@${x.at}`
        if (seen.has(id)) return false
        seen.add(id)
        return true
    })
    out.sort((a, b) => b.at - a.at)
    if (opt.sheet) out = out.filter((x) => x.sheet === String(opt.sheet).trim())
    if (Number(opt.minutes) > 0) {
        const since = Date.now() - Number(opt.minutes) * 60000
        out = out.filter((x) => x.at >= since)
    }
    const limit = Number(opt.limit) > 0 ? Math.min(200, Math.floor(opt.limit)) : 40
    const total = out.length
    const bySheet = new Map()
    /* 跨簿时同名表必须分开计数，否则「行管(2)」看不出是哪两本簿 */
    for (const x of out) {
        const k = x.book ? `${x.book}!${x.sheet}` : x.sheet
        bySheet.set(k, (bySheet.get(k) || 0) + 1)
    }
    return {
        book: meta.book,
        ...(meta.matchedBy && meta.matchedBy !== 'exact' ? {
            bookRepaired: true,
            bookNote: meta.matchedBy === 'merged'
                ? `登记簿里有 ${meta.keys.length} 个名字指向同一本工作簿（曾读到乱码），已合并列出。`
                : `已按「${meta.book}」匹配到同一本工作簿（名字曾被读成乱码）。`
        } : {}),
        ...(meta.source === 'merged' ? { durable: true, durableNote: '已合并本地与落盘的登记（localStorage 可能会丢）。' } : {}),
        ...(meta.memoryOnly ? {
            storage: 'memory',
            storageNote: '这份清单只在本会话内存里（本地存储为空或不可用），刷新/重开后会丢；表格里的块本身不受影响。'
        } : {}),
        total,
        ...(total ? {
            blocks: out.slice(0, limit).map((x) => ({
                ...(x.book ? { book: x.book } : {}),
                sheet: x.sheet,
                address: x.address,
                size: `${x.rows}×${x.cols}`,
                tool: x.tool,
                ...(x.label ? { label: x.label } : {}),
                at: stamp(x.at),
                ago: ago(x.at)
            })),
            sheets: [...bySheet.entries()].map(([s, n]) => `${s}(${n})`).join('、')
        } : {
            note: '还没有写过块。这个清单只记本工具写过的区域，手工编辑的不会出现。'
        }),
        ...(total > limit ? { truncated: true, note: `共 ${total} 条，只列最近 ${limit} 条；可用 minutes 或 limit 缩小范围。` } : {})
    }
}

export function listBlocks(opt = {}) {
    const local = collectLocal(opt)
    return shapeList(local.list, opt, local)
}

/**
 * 本地 + 服务端落盘合并后的清单。
 *
 * 面板侧 localStorage 在 WPS 的 CEF 里可能不可用（file:// 源、隐私模式、
 * 加载项换端口都会让它变空）。只读本地时，一次 reload 就能让 21 个块
 * 变成 2 条 —— 而这正是模型「会话压缩后最需要的清单」。
 * 有服务端时以它为准做并集。
 */
export async function listBlocksDurable(opt = {}) {
    /*
     * book:"*" = 跨簿总览。
     *
     * 多簿协同里「上一轮写到哪」往往分布在好几本文件上：主表写汇总、
     * 各分簿写明细。只查当前簿会漏掉大半，模型就会以为没写过、重写一遍。
     * 这里把本地登记与服务端落盘的所有簿合并，每条带 book 便于区分同名表。
     */
    if (String(opt.book || '').trim() === '*') {
        const local = collectAllLocal(opt)
        const remote = await fetchPersisted('*')
        const all = remote.length ? [...local.list, ...remote] : local.list
        const merged = remote.length
            ? shapeList(all, opt, { ...local, source: 'merged' })
            : shapeList(local.list, opt, local)
        /*
         * 按全集统计，不能拿 merged.blocks —— 那是 limit 截断后的前 40 条。
         * 实测 42 个块只报「总表.xlsx(40)」，用户会以为有 2 条丢了。
         */
        // 先按 (book, id) 去重并保留最新记录，再应用 minutes 窗口过滤，确保 byBook 与 shapeList 同口径
        const dedup = new Map()
        for (const x of all) {
            const b = x.book || local.book || '（未标注）'
            const k = `${b}|${x.id}`
            const prev = dedup.get(k)
            if (!prev || (Number(x.at) || 0) >= (Number(prev.at) || 0)) dedup.set(k, x)
        }
        const since = Number(opt.minutes) > 0 ? Date.now() - Number(opt.minutes) * 60000 : 0
        const scoped = [...dedup.values()].filter((x) => {
            if (since && (Number(x.at) || 0) < since) return false
            if (opt.sheet && x.sheet !== String(opt.sheet).trim()) return false
            return true
        })
        const byBook = new Map()
        for (const x of scoped) {
            const b = x.book || local.book || '（未标注）'
            byBook.set(b, (byBook.get(b) || 0) + 1)
        }
        return {
            ...merged,
            allBooks: true,
            books: [...byBook.entries()].map(([b, n]) => `${b}(${n})`),
            note: '跨簿清单：同名表在不同簿里会分别列出，看 book 字段区分。'
        }
    }
    const local = collectLocal(opt)
    const remote = await fetchPersisted(opt.book)
    /*
     * 一条都没有时，先别急着说「还没写过」。
     *
     * 簿名写错一个字（`学院A_`、`学院a`）与真的没写过，在工具层看起来一样，
     * 但后果完全不同：回「还没有写过块」会让上层以为这块是空的，重写一遍，
     * 覆盖掉已有结果。登记簿里已经有近似名字时，直接给候选。
     */
    if (!local.list.length && !remote.length) {
        const want = keyStem(opt.book).toLowerCase()
        const keys = Object.keys(load())
        const near = want
            ? keys.filter((k) => {
                const s = keyStem(k).toLowerCase()
                return !!s && (s.includes(want) || want.includes(s))
            })
            : []
        if (near.length) {
            return {
                ...shapeList([], opt, local),
                bookNotFound: true,
                candidates: near,
                note: `登记簿里没有「${opt.book}」，但有：${near.join('、')}。` +
                    '这几个名字相近，确认一下 book 是否写错了。'
            }
        }
    }
    if (!remote.length) return shapeList(local.list, opt, local)
    return shapeList([...local.list, ...remote], opt, { ...local, source: 'merged' })
}

/** 本地登记里所有簿的块，每条带上所属簿。 */
function collectAllLocal(opt = {}) {
    const all = load()
    const list = []
    for (const [book, arr] of Object.entries(all)) {
        for (const x of (Array.isArray(arr) ? arr : [])) list.push({ ...x, book })
    }
    return { list, book: '*', keys: Object.keys(all), matchedBy: null, source: 'local' }
}

/** 被清空的块要从清单里去掉，否则会显示一块已经不存在的区域。 */
export function forgetBlocks({ book, sheet, box }) {
    const all = load()
    const key = matchKey(all, bookId(book))
    if (!key) return 0
    const list = Array.isArray(all[key]) ? all[key] : []
    const b = typeof box === 'string' ? boxOf(box) : box
    if (!b) return 0
    const keep = list.filter((x) => !(x.sheet === sheet && inside(boxOf(x.address), b)))
    const removed = list.length - keep.length
    if (removed) {
        all[key] = keep
        save()
    }
    return removed
}

/** 工作表改名后，把它名下的块记录迁到新名字（否则「写过却查不到」）。 */
export function renameSheetBlocks({ book, from, to }) {
    const oldName = String(from || '').trim()
    const newName = String(to || '').trim()
    if (!oldName || !newName || oldName === newName) return 0
    const all = load()
    const key = matchKey(all, bookId(book))
    if (!key) return 0
    const list = Array.isArray(all[key]) ? all[key] : []
    let moved = 0
    for (const x of list) {
        if (x.sheet !== oldName) continue
        x.sheet = newName
        x.id = `${newName}!${x.address}`
        moved++
    }
    if (moved) save()
    return moved
}

/** 清空登记（测试/换工作簿时用）。 */
export function clearBlocks(book) {
    const all = load()
    if (book) delete all[bookId(book)]
    else for (const k of Object.keys(all)) delete all[k]
    save()
}

export const __test = { boxOf, overlap, inside, ago }
