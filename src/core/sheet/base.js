/**
 * base.js —— 底座
 *
 * 所有模块都要用的东西：簿/表解析、地址换算、读取原语、错误构造、公共常量。
 * 这一层不依赖任何上层功能（零循环依赖），改它影响面最大，动之前先想清楚。
 */


/** 破坏性操作前的自动快照工作表名前缀。 */
export const BACKUP_PREFIX = '_备份_'


/**
 * 分页/截断的统一字段。
 *
 * 以前 write/fill 用 truncated + nextAddress，read 只给 offset，
 * profile 给 sampled —— 三套说法，漏一个模型就会「以为读完了」。
 */
export function truncTail({ truncated, nextAddress, nextOffset, note }) {
    const on = !!truncated
    return {
        truncated: on,
        ...(on && nextAddress ? { nextAddress } : {}),
        ...(on && Number.isFinite(nextOffset) ? { nextOffset } : {}),
        ...(on && note ? { truncatedNote: note } : {})
    }
}


/** 获取 WPS 应用对象；未打开文档时抛出可读错误。 */
export function app() {
    const A = window.Application
    if (!A) throw new Error('WPS 应用对象不可用（window.Application 为空）')
    return A
}


/** 取当前活动工作簿，无文档时返回 null。 */
export function workbook() {
    return app().ActiveWorkbook || null
}

/**
 * 检查工作簿或工作表是否可写（非只读且非保护状态）。
 * @param {object} [wb] 工作簿对象
 * @param {object} [ws] 工作表对象
 * @returns {{ writable: boolean, reason: string }}
 */
function checkWritable(wb, ws) {
    try {
        if (wb && wb.ReadOnly) {
            return { writable: false, reason: '当前工作簿为只读状态，无法写入或修改。请先另存为可写副本。' }
        }
    } catch { /* ignore */ }
    try {
        if (ws && ws.ProtectContents) {
            const name = sheetName(ws)
            return { writable: false, reason: `工作表「${name || '当前表'}」已开启保护，无法写入或修改。请先取消工作表保护。` }
        }
    } catch { /* ignore */ }
    return { writable: true, reason: '' }
}

/** 若工作簿只读或工作表受保护，则提前抛出 EPERM 错误。 */
export function assertWritable(wb, ws) {
    const st = checkWritable(wb, ws)
    if (!st.writable) {
        throw codedError('EPERM', st.reason)
    }
}


/**
 * 所有已打开的工作簿。
 *
 * 以前所有操作都走 ActiveWorkbook，用户同时开着三个表时，
 * 模型只能看见最前面那个 —— 换个表就得手动复制数据。
 */
export function books() {
    const A = app()
    const out = []
    try {
        const col = A.Workbooks
        const n = col && col.Count ? col.Count : 0
        for (let i = 1; i <= n; i++) {
            const wb = col.Item(i)
            if (wb) out.push(wb)
        }
    } catch { /* 版本不支持 Workbooks 就退回活动簿 */ }
    if (!out.length) {
        const wb = A.ActiveWorkbook
        if (wb) out.push(wb)
    }
    return out
}


/**
 * 工作簿显示名。
 *
 * 真机上偶发读到 `"���号.xlsx"` —— COM 桥把非 ASCII 名截断成 U+FFFD。
 * 它不只是日志难看：块登记簿用这个名字当键，写块时若读到乱码，
 * 之后 list_blocks 用干净名字去查就「明明写过却查不到」（实测只剩 2 条）。
 *
 * 对策是「重读 + 两条路径 + 兜底清洗」：
 *   ① Name 连读 3 次，取第一个不含替换符的（乱码是瞬时的，重读通常就正常）
 *   ② 仍乱码就退到 FullName 的末段
 *   ③ 都乱码才保留清洗后的名字（至少不留 U+FFFD）
 */
const REPLACEMENT_CHAR = /\uFFFD/

export function bookLabel(wb) {
    if (!wb) return ''
    const read = (get) => {
        for (let i = 0; i < 3; i++) {
            try {
                const v = get()
                if (v && !REPLACEMENT_CHAR.test(String(v))) return String(v)
            } catch { /* 下一轮 */ }
        }
        return ''
    }
    const name = read(() => wb.Name)
    if (name) return name
    const full = read(() => wb.FullName)
    if (full) {
        const base = full.split(/[\\/]/).pop()
        if (base) return base
    }
    try {
        return String(wb.Name || '').replace(/\uFFFD+/g, '').trim()
    } catch { return '' }
}


/**
 * 工作簿的身份键。
 *
 * 不能用对象比较：真实 WPS 里 `Workbooks.Item(i)` 每次都返回**新的包装对象**，
 * `a === b` 永远为 false —— 拿它判断「是不是当前簿」会得出「都不是」，
 * 于是当前簿既被当成别的工作簿列一遍，`active` 标记也一个都标不上。
 * 名字是稳定的，用它比较。
 */
export function bookKey(wb) {
    try {
        const full = wb && wb.FullName ? String(wb.FullName) : ''
        const name = wb && wb.Name ? String(wb.Name) : ''
        return (full || name).toLowerCase()
    } catch { return '' }
}


/**
 * 某张工作表属于哪本工作簿。
 *
 * 备份、快照、回滚都必须落在**被操作表所在的簿**。以前一律 `workbook()`（活动簿）：
 * 对学院A 的表排序时，`_备份_行管_*` 被建进总表，用户在自己的文件里找不到；
 * 回滚又在总表里找同名表，找不到就静默跳过 —— 看起来「已回滚」，数据其实没回来。
 *
 * 优先用 `ws.Parent`（Excel/WPS 都有）；取不到时按「表名只出现在一本簿」反查。
 */
export function bookOfSheet(ws) {
    try {
        const p = ws && ws.Parent
        if (p && bookLabel(p)) return p
    } catch { /* 继续反查 */ }
    const name = (() => { try { return sheetName(ws) } catch { return '' } })()
    const hits = []
    try {
        for (const b of books()) {
            let ns = []
            try { ns = sheetNames(b) } catch { ns = [] }
            if (name && ns.includes(name)) hits.push(b)
        }
    } catch { /* 单簿 */ }
    if (hits.length === 1) return hits[0]
    return hits.find((b) => bookKey(b) === bookKey(workbook())) || hits[0] || workbook()
}


/**
 * 按名字找已打开的工作簿。
 *
 * 容错到「用户会怎么写」：完整文件名、不带扩展名、带路径都能命中 ——
 * 让人（和模型）因为少写一个 .xlsx 就失败，是没必要的摩擦。
 *
 * @param {string} name 工作簿名；空值表示当前活动簿
 */
export function bookByName(name) {
    const raw = String(name ?? '').trim()
    if (!raw) return workbook()
    const list = books()
    const strip = (s) => String(s || '').replace(/\s+/g, ' ').trim().toLowerCase()
    /*
     * 取末段再比。
     *
     * 用户/模型常把整条路径当簿名传（`C:\Users\me\桌面\学院A.xlsx`），
     * 但只有分隔符与真实 FullName 完全一致才可能命中 —— 正反斜杠、
     * 盘符大小写、路径里的短名/长名任一不同就失败，而用户看不出为什么。
     * 文件名才是身份，路径只用来区分同名文件：所以「精确全路径 → 末段」两级匹配。
     */
    const base = (s) => strip(s).replace(/^.*[\\/]/, '')
    const stem = (s) => base(s).replace(/\.[^.]+$/, '')
    const want = strip(raw)
    const wantStem = stem(raw)

    // 第一轮精确匹配 FullName / Name，避免同名 stem（如 汇总.xlsx vs 汇总.xls）被抢先命中
    for (const wb of list) {
        let full = ''
        let baseName = ''
        try { full = wb.FullName ? String(wb.FullName) : '' } catch { full = '' }
        try { baseName = wb.Name ? String(wb.Name) : '' } catch { baseName = '' }
        if (strip(full) === want || strip(baseName) === want) return wb
    }
    if (wantStem) {
        for (const wb of list) {
            let full = ''
            let baseName = ''
            try { full = wb.FullName ? String(wb.FullName) : '' } catch { full = '' }
            try { baseName = wb.Name ? String(wb.Name) : '' } catch { baseName = '' }
            if (stem(baseName) === wantStem || stem(full) === wantStem) return wb
        }
    }

    const names = list.map(bookLabel).filter(Boolean)
    /*
     * 近似候选。
     *
     * 跨簿写错文件名是常态：扩展名写成 .xls、全角括号、名字被截断。
     * 只列「当前有哪几本」等于让模型自己肉眼比对；直接给候选，
     * 它下一次调用就能改对，而不是重试同一个错名。
     */
    const near = names.filter((n) => {
        const s = stem(n)
        if (!s || !wantStem) return false
        return s.includes(wantStem) || wantStem.includes(s) ||
            (s.length > 2 && wantStem.length > 2 && (s.slice(0, 3) === wantStem.slice(0, 3)))
    })
    /*
     * 带 code 抛出。
     * 口径 define/get 也走这里：没有 code 时上层只会看到一句中文，
     * 无法区分「簿名写错」和「口径不存在」，重试策略也跟着错。
     */
    const err = new Error(
        `工作簿不存在：「${raw}」。当前打开的有：${names.join('、') || '（无）'}。` +
        (near.length ? `你是不是要找：${near.map((n) => `「${n}」`).join('、')}？` : '') +
        '跨簿引用写成 [文件名]Sheet1!A1，或给工具传 book:"文件名.xlsx"。'
    )
    err.code = 'EBADBOOK'
    err.retryable = false
    throw err
}


/**
 * 各工作簿的表名清单（3 秒缓存）。
 *
 * 跨簿歧义检查要问「别的簿里有没有同名表」，每本簿的每张表都是一次跨进程
 * 调用。一次 write 就扫 25 张表太贵，而表名在几秒内几乎不会变。
 */
let _bookNamesCache = { at: 0, sig: '', map: null }

/** 清空工作簿表名缓存（新增/删除/重命名表后调用）。 */
export function invalidateBookNamesCache() {
    _bookNamesCache = { at: 0, sig: '', map: null }
}

export function bookSheetNames() {
    const now = Date.now()
    let sig = ''
    try {
        // 签名里带上「每本簿有几张表」：新建/删除表后缓存立刻失效
        sig = books().map((b) => {
            let n = 0
            try { n = b.Sheets && b.Sheets.Count ? b.Sheets.Count : 0 } catch { n = 0 }
            return `${bookLabel(b)}:${n}`
        }).join('|')
    } catch { sig = '' }
    if (_bookNamesCache.map && _bookNamesCache.sig === sig && now - _bookNamesCache.at < 3000) {
        return _bookNamesCache.map
    }
    const map = new Map()
    try {
        for (const b of books()) {
            const label = bookLabel(b)
            if (label) map.set(label, sheetNames(b))
        }
    } catch { /* 拿不到就当单簿处理 */ }
    _bookNamesCache = { at: now, sig, map }
    return map
}


/**
 * 跨簿歧义提示。
 *
 * `汇总!A1` 不带方括号时天然有歧义，真机上曾静默落到当前活动簿。
 * ① 目标簿 ≠ 当前簿 → 警告改动落在哪个文件；
 * ② 没写 [簿名] 且别的簿也有同名表 → 点出本次用的哪本、另一本怎么写。
 */
export function bookGuards(targetBook, sheetName, hadPrefix) {
    if (!targetBook) return {}
    const out = {}
    let active = ''
    try { active = bookLabel(workbook()) } catch { active = '' }

    if (active && targetBook !== active) {
        out.notActiveBook = true
        out.bookWarning = `本次改动落在「${targetBook}」，不是当前活动簿「${active}」。` +
            '跨簿操作请再确认一次目标文件；改动前建议先保存当前簿。'
    }

    /*
     * 只有「没写 [簿名]」才存在歧义判断；显式指定了簿就没有歧义。
     * 先看数量再看表名：单簿场景只多两次极轻的调用，不会去扫 25 张表。
     */
    if (hadPrefix) return out
    let list = []
    try { list = books() } catch { list = [] }
    if (list.length < 2) return out

    const map = bookSheetNames()
    const dups = []
    for (const [label, names] of map) {
        if (label === targetBook) continue
        if (Array.isArray(names) && names.includes(sheetName)) dups.push(label)
    }
    if (!dups.length) return out

    out.ambiguousSheet = {
        sheet: sheetName,
        alsoIn: dups,
        usedBook: targetBook,
        note: `「${sheetName}」在 ${dups.map((n) => `「${n}」`).join('、')} 里也存在；` +
            `本次用的是「${targetBook}」。要操作另一本当写 [${dups[0]}]${sheetName}!A1。`
    }
    return out
}


/**
 * 一批「裸表名」在多本簿里同时存在时，一次性点名。
 *
 * 批量操作里逐表判断是不行的：writeSheets 为了省调用，第 2 张起跳过了 guards，
 * 于是「21 张表里第 1 张有歧义提示、其余悄悄落到当前簿」—— 比完全没有提示更危险。
 * 这里在批次开头统一算一次（bookSheetNames 有 3 秒缓存），结果挂到顶层。
 */
export function ambiguousSheets(names, bookArg) {
    if (bookArg) return null
    const list = (Array.isArray(names) ? names : [names])
        .map((n) => String(n === null || n === undefined ? '' : n).trim())
        .filter((n) => n && !n.startsWith('['))
    if (!list.length) return null
    let all = []
    try { all = books() } catch { all = [] }
    if (all.length < 2) return null
    const map = bookSheetNames()
    const out = []
    for (const n of list) {
        const hit = [...map.entries()]
            .filter(([, ns]) => Array.isArray(ns) && ns.includes(n))
            .map(([b]) => b)
        if (hit.length > 1) out.push({ sheet: n, books: hit })
    }
    return out.length ? out : null
}


/**
 * 写类工具回报的公共头：写进哪本簿、有没有跨簿风险。
 * fill_formula / paste_values / fill_series / clear 共用，告警字段只改一处。
 */
export function bookHead(sn, addr, book, hadBook) {
    return {
        sheet: sn,
        address: addr,
        ...(book ? { book } : {}),
        ...bookGuards(book, sn, !!hadBook)
    }
}


/**
 * 把「簿名 + 地址」拼成跨簿写法。
 *
 * 多簿协同里最常错的一步就是拼 `[学院A.xlsx]行管!A1`：少个方括号、扩展名写成
 * 全角、或者干脆忘了前缀，于是操作落到当前活动簿上 —— 写完了才发现写错文件。
 * `book` 作为结构化参数交给工具拼，比让模型手写字符串稳。
 *
 * 地址本身已带 `[..]` 时以地址为准（显式写法优先，工具不去覆盖）。
 */
export function attachBook(target, book) {
    const b = String(book === null || book === undefined ? '' : book).trim()
    const s = String(target === null || target === undefined ? '' : target).trim()
    if (!b || s.startsWith('[')) return target
    return s ? `[${b}]${s}` : `[${b}]`
}


/**
 * 把 `[簿名]表名!A1` 拆成结构化字段。
 *
 * 回报里把整串 `[学院A.xlsx]行管` 当 sheet 名，会让 perSheet 看起来像文件路径，
 * 模型也会把它再拼进公式里变成 `'[B.xlsx]甲'!A1` 之外的东西。
 * 展示层统一拆开：sheet 只留表名，book 单独给。
 */
export function splitBookSheet(raw) {
    const s = String(raw === null || raw === undefined ? '' : raw).trim()
    let book = ''
    let rest = s
    const m = /^\[([^\]]+)\](.*)$/.exec(s)
    if (m) {
        book = m[1].trim()
        rest = m[2]
    }
    const i = rest.lastIndexOf('!')
    if (i >= 0) {
        return { book, sheet: rest.slice(0, i).trim(), addr: rest.slice(i + 1).trim() }
    }
    return { book, sheet: rest.trim(), addr: '' }
}


/** 已打开的工作簿里有哪些含这张表的（用于「表名不在本簿」的救援提示）。 */
export function booksHavingSheet(name, exceptBook) {
    const out = []
    let list = []
    try { list = books() } catch { list = [] }
    const skip = exceptBook ? bookKey(exceptBook) : ''
    for (const b of list) {
        if (skip && bookKey(b) === skip) continue
        let ns = []
        try { ns = sheetNames(b) } catch { ns = [] }
        if (ns.includes(name)) out.push(bookLabel(b))
    }
    return out
}


/**
 * 取工作表对象。
 * @param {string} [name] 表名；缺省为当前活动工作表
 */
export function sheet(name) {
    return sheetIn(workbook(), name)
}


/**
 * 在指定工作簿里取工作表。
 * @param {object} wb 工作簿
 * @param {string} [name] 表名；缺省为该簿的活动工作表
 */
export function sheetIn(wb, name) {
    if (!wb) throw new Error('当前没有打开的表格文档')
    if (!name) {
        const ws = wb.ActiveSheet
        if (!ws) throw new Error(`工作簿「${bookLabel(wb)}」没有活动工作表`)
        /*
         * 活动表是工具表时回落到第一张业务表。
         *
         * `Sheets.Add()` 会把新表设为活动表，于是写一次口径定义、导出一次筛选，
         * 那本簿的 ActiveSheet 就停在 `_口径` / `_备份_*` 上。此时
         * `write_range({address:"D1", book:"学院A"})` 这种「不给表名」的调用
         * 会静默把数据写进隐藏的工具表 —— 回读时看「行管」一切正常，
         * 数据却不见了。用户视角里「当前表」绝不会是工具表。
         */
        const n = sheetName(ws)
        if (n === SPEC_SHEET || n.startsWith(BACKUP_PREFIX)) {
            const { normal } = splitBackups(sheetNames(wb))
            if (normal.length) return sheetIn(wb, normal[0])
        }
        return ws
    }
    let ws = null
    try { ws = wb.Sheets.Item(name) } catch { ws = null }
    if (!ws) {
        // 错误信息里直接给出可执行的下一步 —— 模型据此能自己纠正，不会傻等重试
        const names = sheetNames(wb)
        /*
         * 跨簿救援。
         *
         * 多簿协同最常见的错点：用户说「思政表」，模型写 `思政!A1`，
         * 而思政在「学院B.xlsx」里、当前活动簿是「主表.xlsx」。
         * 以前只说「该簿有：汇总、说明」，模型只能干瞪眼；
         * 现在直接点名哪本簿有这张表，并给出可复制的前缀写法。
         */
        const elsewhere = booksHavingSheet(name, wb)
        const hint = elsewhere.length
            ? `「${name}」在 ${elsewhere.map((x) => `「${x}」`).join('、')} 里有同名表：` +
              `把地址写成 [${elsewhere[0]}]${name}!A1，或给工具传 book:"${elsewhere[0]}"。`
            : `若确实要新建，请先调用 manage_sheet 且 action="add", name="${name}"，` +
              `或给本次调用传 createSheet=true（write_range / copy_range / filter_to_sheet 都认）。`
        /*
         * 必须带 code。
         * 文案里已经写着「工作表不存在」，但 e.code 是 undefined ——
         * 上层想按类型分支（该改表名还是该建表）只能去正则匹配中文，
         * 而这条路径恰好是最高频的错误。
         */
        throw codedError('ENOSHEET',
            `工作表不存在：「${name}」（工作簿 ${bookLabel(wb)}）。该簿有：${sheetListText(names)}。${hint}`,
            { name, book: bookLabel(wb), sheets: names })
    }
    return ws
}


/**
 * 把表名分成业务表与备份表。
 * `_备份_*` 是过程产物，任何「有哪些表」的答案都该折叠它们 ——
 * 否则 24 张表的簿变 27 张，模型还可能挑一张备份去读。
 */
export function splitBackups(names) {
    const all = (Array.isArray(names) ? names : []).filter(Boolean)
    /*
     * `_口径` 也是工具表：它装着口径定义、通常只有 1~2 行，
     * 混在业务表列表里会让「有哪些表」多出一个陌生名字，
     * 模型还可能把它当成数据表去读、去分组。单独归类、默认不展示。
     */
    const isTool = (n) => n === SPEC_SHEET
    return {
        normal: all.filter((n) => !String(n).startsWith(BACKUP_PREFIX) && !isTool(n)),
        backups: all.filter((n) => String(n).startsWith(BACKUP_PREFIX)),
        toolSheets: all.filter((n) => isTool(n))
    }
}


/**
 * 把表名清单写成一句话（报错与概览共用）。
 * 直接 join 会把 `_备份_*` 混进来：24 张表的簿列 27 个名字，费 token
 * 还把模型引向备份表 —— 折叠它们，超长时只留头部。
 */
export function sheetListText(names, max = 12) {
    const { normal, backups } = splitBackups(names)
    let head = normal.slice(0, max).join('、')
    if (normal.length > max) head += `…（共 ${normal.length} 张）`
    const tail = backups.length ? `（另有 ${backups.length} 张 _备份_* 已折叠）` : ''
    return (head || '（无）') + tail
}


/** 列出所有工作表名。 */
export function sheetNames(wb) {
    const out = []
    try {
        const count = wb.Sheets ? wb.Sheets.Count : 0
        for (let i = 1; i <= count; i++) out.push(sheetName(wb.Sheets.Item(i)))
    } catch { /* ignore */ }
    return out
}


/**
 * 取工作表，不存在则按需新建。
 *
 * @param {string} name 表名
 * @param {boolean} create 是否允许新建
 */
export function sheetOrCreate(name, create) {
    return sheetOrCreateIn(workbook(), name, create)
}


/**
 * 在指定工作簿里取表，不存在则按需新建。
 *
 * @param {object} wb 工作簿
 * @param {string} name 表名
 * @param {boolean} create 是否允许新建
 */
export function sheetOrCreateIn(wb, name, create) {
    if (!wb) throw new Error('当前没有打开的表格文档')
    if (!name) return sheetIn(wb, '')
    let ws = null
    try { ws = wb.Sheets.Item(name) } catch { ws = null }
    if (ws) return ws
    if (!create) return sheetIn(wb, name)
    /*
     * 新建表不能抢走用户的视图。
     *
     * `Sheets.Add()` 在 WPS/Excel 里会把新表设为活动表 —— 而这里的建表
     * 常常只是「写数据时顺手补一张」：写 `_口径` 定义、导出筛选结果、
     * 写分析块。于是用户正看着「行管」，一次 spec define 就把画面切到了
     * 隐藏的工具表 `_口径`，且不会自己切回来。
     * 只在当前簿上恢复（非活动簿的 Add 不该顺手激活那本簿）。
     */
    const restoring = bookKey(wb) === bookKey(workbook())
    let prev = null
    if (restoring) { try { prev = wb.ActiveSheet } catch { prev = null } }
    ws = wb.Sheets.Add()
    ws.Name = name
    if (prev) {
        try { if (sheetName(prev) !== name) prev.Activate() } catch { /* 恢复失败不影响建表 */ }
    }
    return ws
}


/**
 * 把「目标地址」解析成真正要写的那张表。
 *
 * `to` 允许带簿前缀（`[学院B.xlsx]汇总!A1`）。以前 copy/paste 只解析表名、
 * 一律落在活动簿上 —— 跨簿搬运会**静默写进当前文件的同名表**，
 * 数据看着是复制成功了，实际复制到了错误文件。
 */
export function destSheetOf(parsed, fallbackSheet, createSheet) {
    const name = parsed.sheetName || fallbackSheet
    const wb = parsed.book ? bookByName(parsed.book) : workbook()
    return { wb, ws: sheetOrCreateIn(wb, name, !!createSheet), name, book: bookLabel(wb) }
}


/**
 * 工作簿上下文摘要 —— 让模型知道有哪些表、数据到哪，不必靠猜。
 *
 * @param {object} [opt]
 * @param {number} [opt.maxSheets] 最多列出几张表
 * @returns {string} 多行文本；无文档时给出说明
 */
/**
 * 首行预览：把第一行当表头，取前 8 列、每格最多 12 字、最多 6 项。
 *
 * 为什么值得单独抽一个函数：list_sheets 的 sheetMeta.head 和 context() 里的
 * 「｜表头：…」是同一件事，两处各写一份迟早会分叉（一处取 6 列、一处取 8 列，
 * 模型就会觉得两张表的同一个表头不一样）。
 *
 * 实测动因：系统提示里原本只说「Sheet1（数据区 A1:F25，25 行 × 6 列）」——
 * 模型知道有多大，却不知道有哪几列，于是每次开工前先 read_range 摸一眼表头，
 * 白花一轮 4~5 秒。列名直接写进提示，这一轮就省了。
 *
 * @param {object} ws 工作表
 * @param {{row2:number,col2:number}} b 数据区右下角
 * @returns {string[]|null} 表头各项；取不到返回 null
 */
/**
 * 首行预览：让模型不用读表就知道每列是什么。
 *
 * 三处改动都是实测逼出来的（多表统计任务，12 张同构表、18 列）：
 *
 * ① 宽度 8 → 12。原来只看 A:H，而那张表要用的列在 I/J/K/L，
 *    模型只好一次一次读 I1:J5、I1:J22、K1:J22 去摸表头 —— 每次 20~47 秒，还越想越乱。
 * ② 不再 `.filter(Boolean)`。中间有空表头时，后面的列名会整体前移一位，
 *    模型据此建的列映射是错的，而且错得无声无息（算出来的数看着正常）。
 *    现在有空位就保留占位符并标注列字母。
 * ③ 首行只有 1 个非空值但表很宽 → 很可能是合并标题，表头在第 2 行。
 *    这个判断不需要额外读，首行数据已经在手上。
 */
const SUMMARY_ROW_RE = /^\s*(合计|总计|平均|均值|小计|汇总|备注|说明|制表|统计|最高|最低|填表人|审核人)/
const WEIGHT_LABEL_RE = /(权重|占比|比例|满分|分值|系数|配分)/
const KEY_HEADER_RE = /(姓名|学号|工号|编号|名称|代码|序号|身份证)/

function isNumLikeCell(v) {
    if (typeof v === 'number' && Number.isFinite(v)) return true
    if (typeof v === 'string') {
        const s = v.trim()
        return s !== '' && /^-?\d+(?:\.\d+)?%?$/.test(s)
    }
    return false
}

function isSubHeaderWeightRow(rowArr, cols, headerRows) {
    if (!Array.isArray(rowArr)) return false
    const trimmed = rowArr.map((v) => (v === null || v === undefined ? '' : String(v).trim()))
    const nonEmpty = trimmed.filter(Boolean)
    if (!nonEmpty.length) return true
    // 明确带权重/满分等标识词
    if (nonEmpty.some((s) => WEIGHT_LABEL_RE.test(s)) && nonEmpty.length <= cols) return true
    // 如果上方表头存在「姓名/学号/工号」等关键列，而该行对应格全空，且本行出现纯数字（如 5/20/100/0.2）或短比例标签 → 视为权重/分值副行
    const keyColIdxs = []
    for (let j = 0; j < cols; j++) {
        let joined = ''
        for (const hr of headerRows) {
            const cell = hr && hr[j] !== undefined && hr[j] !== null ? String(hr[j]).trim() : ''
            if (cell) joined += cell
        }
        if (KEY_HEADER_RE.test(joined) && !/序号/.test(joined)) keyColIdxs.push(j)
    }
    if (keyColIdxs.length > 0 && keyColIdxs.every((idx) => !trimmed[idx])) {
        const hasSmallNums = rowArr.some((v) => isNumLikeCell(v))
        const nonEmptyText = nonEmpty.filter((s) => !/^-?\d+(?:\.\d+)?%?$/.test(s))
        if (hasSmallNums || nonEmptyText.length <= 2) return true
    }
    return false
}

/**
 * 探测工作表真实结构（多行合并表头、权重/分值副行、真实数据起止行、完整列字母映射）。
 * 全程最多 2 次批量区域读取，零逐格 COM 循环。
 *
 * @param {object} ws 工作表
 * @param {{row1?:number,col1?:number,row2:number,col2:number}} [bounds]
 */
export function detectSheetStructure(ws, bounds = null) {
    const b = bounds || usedBounds(ws)
    const totalRows = Math.max(1, Number(b?.row2) || 1)
    const totalCols = Math.max(1, Number(b?.col2) || 1)
    const fallback = {
        headerRow: 1,
        headerRows: [1, 1],
        dataStartRow: Math.min(totalRows, 2),
        dataEndRow: totalRows,
        dataRowCount: Math.max(0, totalRows - 1),
        totalRows,
        totalCols,
        keyCol: null,
        columns: []
    }
    try {
        if (!ws || totalRows < 2 || totalCols < 1) return fallback
        const scanRows = Math.min(totalRows, 12)
        const scanCols = Math.min(totalCols, 60)
        const topBox = { row1: 1, col1: 1, row2: scanRows, col2: scanCols, rows: scanRows, cols: scanCols }
        const mat = readMatrix(ws, ws.Range(`A1:${cellRef(scanRows, scanCols)}`), topBox, 'value', scanRows)
        if (!mat || !mat.length) return fallback

        const rowInfo = mat.map((row, idx) => {
            const arr = (row || []).map((v) => (v === null || v === undefined ? '' : String(v).trim()))
            const nonEmpty = arr.filter(Boolean)
            const numCount = (row || []).filter((v) => isNumLikeCell(v)).length
            const idCount = nonEmpty.filter((s) => /^\d{6,}$/.test(s)).length
            const textCount = nonEmpty.length - numCount
            const uniq = new Set(nonEmpty).size
            const numRatio = nonEmpty.length ? numCount / nonEmpty.length : 0
            const isTitleLike = nonEmpty.length > 0 && nonEmpty.length <= 2 && scanCols >= 4 && numCount === 0
            const isBlank = nonEmpty.length === 0
            return { rowNum: idx + 1, raw: row || [], trimmed: arr, nonEmpty, numCount, textCount, idCount, uniq, numRatio, isTitleLike, isBlank }
        })

        // 识别表头主体行：高文本占比、无长学号/工号 ID、不是仅 1~2 格的大标题横幅
        const headerScore = (ri) => {
            if (ri.isBlank || ri.isTitleLike) return -99
            let s = (ri.nonEmpty.length / Math.max(1, scanCols)) * 3
            s += (ri.uniq / Math.max(1, ri.nonEmpty.length))
            if (ri.idCount > 0) s -= 4
            if (ri.numRatio >= 0.35) s -= 3.5
            if (ri.textCount >= Math.min(3, scanCols)) s += 1.5
            if (ri.nonEmpty.some((x) => KEY_HEADER_RE.test(x))) s += 2
            return s
        }

        // 先找第一个明显的数据行（有较多数字或长 ID，且非空格数 >= min(3, scanCols)）
        let firstDataHint = -1
        for (let i = 0; i < rowInfo.length; i++) {
            const ri = rowInfo[i]
            if (ri.isBlank || ri.isTitleLike) continue
            const hasKeyText = ri.nonEmpty.some((x) => KEY_HEADER_RE.test(x))
            if (!hasKeyText && (ri.idCount > 0 || (ri.numRatio >= 0.3 && ri.nonEmpty.length >= Math.min(3, scanCols)))) {
                // 若上方还没找到表头行，说明第 1 行就是数据（无表头）或还在标题区
                firstDataHint = i
                break
            }
        }

        let headerStartIdx = -1
        let headerEndIdx = -1
        const searchEnd = firstDataHint > 0 ? firstDataHint : rowInfo.length
        let bestIdx = 0
        let bestScore = -Infinity
        for (let i = 0; i < searchEnd; i++) {
            const sc = headerScore(rowInfo[i])
            if (sc > bestScore) { bestScore = sc; bestIdx = i }
        }
        if (bestScore > 0) {
            headerStartIdx = bestIdx
            headerEndIdx = bestIdx
            // 向上吸纳相邻的多行表头分组行（排除标题横幅与空行）
            for (let i = bestIdx - 1; i >= 0; i--) {
                const ri = rowInfo[i]
                if (ri.isBlank || ri.isTitleLike) break
                if (ri.idCount === 0 && ri.numRatio < 0.25 && ri.textCount >= 2) headerStartIdx = i
                else break
            }
            // 向下吸纳相邻的子表头行（如父表头「平时成绩」下一行是「出勤/作业/互动」）
            for (let i = bestIdx + 1; i < searchEnd; i++) {
                const ri = rowInfo[i]
                if (ri.isBlank || ri.isTitleLike) break
                if (ri.idCount === 0 && ri.numRatio < 0.25 && ri.textCount >= 2) headerEndIdx = i
                else break
            }
        } else {
            // 无明显表头时回落首行
            headerStartIdx = 0
            headerEndIdx = 0
        }

        // 跳过表头后的空行与权重/分值/空键副行，锁定真正的 dataStartRow
        const headerSlice = mat.slice(headerStartIdx, headerEndIdx + 1)
        let dataStartIdx = headerEndIdx + 1
        while (dataStartIdx < mat.length && dataStartIdx < totalRows) {
            const ri = rowInfo[dataStartIdx]
            if (ri.isBlank) { dataStartIdx++; continue }
            // 如果下方仍有数据行，且当前行是权重/满分/空键副行 → 跳过
            const hasMoreAfter = dataStartIdx + 1 < mat.length && !rowInfo[dataStartIdx + 1].isBlank
            if (hasMoreAfter && isSubHeaderWeightRow(ri.raw, scanCols, headerSlice)) {
                dataStartIdx++
                continue
            }
            break
        }
        const headerStartRow = headerStartIdx + 1
        const headerEndRow = headerEndIdx + 1
        const dataStartRow = Math.min(totalRows, dataStartIdx + 1)

        // 构建每列完整列名映射（从多行表头合并，忽略标题行）
        const columns = []
        let keyCol = null
        for (let j = 0; j < scanCols; j++) {
            const parts = []
            for (let r = headerStartIdx; r <= headerEndIdx; r++) {
                const ri = rowInfo[r]
                if (!ri || ri.isTitleLike) continue
                const txt = ri.trimmed[j]
                if (txt && !parts.includes(txt)) parts.push(txt)
            }
            const name = parts.length ? parts[parts.length - 1] : ''
            const fullName = parts.join('/')
            const colLetter = numToCol(j + 1)
            columns.push({ col: j + 1, colLetter, name, fullName })
            if (!keyCol && /(姓名|学号|工号)/.test(name)) keyCol = { col: j + 1, colLetter, name }
        }
        // 若未找到姓名/学号列，尝试找首个非序号有值文本列
        if (!keyCol) {
            const alt = columns.find((c) => c.name && KEY_HEADER_RE.test(c.name) && !/序号/.test(c.name))
            if (alt) keyCol = { col: alt.col, colLetter: alt.colLetter, name: alt.name }
        }

        // 探测 dataEndRow（跳过末尾空行与「合计/平均/统计」汇总行）
        let dataEndRow = totalRows
        if (totalRows > dataStartRow && totalRows <= 2000) {
            const probeCols = Math.min(totalCols, 10)
            const readEndCols = Math.min(scanCols, totalCols)
            const canFull = (totalRows - dataStartRow + 1) * readEndCols <= 25000
            if (canFull) {
                const tailBox = {
                    row1: dataStartRow, col1: 1, row2: totalRows, col2: readEndCols,
                    rows: totalRows - dataStartRow + 1, cols: readEndCols
                }
                const tailMat = readMatrix(ws, ws.Range(`${cellRef(dataStartRow, 1)}:${cellRef(totalRows, readEndCols)}`), tailBox, 'value', tailBox.rows)
                let endIdx = tailMat.length - 1
                while (endIdx >= 0) {
                    const row = tailMat[endIdx] || []
                    const trimmed = row.map((v) => (v === null || v === undefined ? '' : String(v).trim()))
                    const nonEmpty = trimmed.filter(Boolean)
                    if (!nonEmpty.length) { endIdx--; continue }
                    const firstText = trimmed.slice(0, Math.min(4, probeCols)).find((s) => s && !isNumLikeCell(s)) || ''
                    const keyEmpty = keyCol && keyCol.col <= trimmed.length ? !trimmed[keyCol.col - 1] : false
                    if (SUMMARY_ROW_RE.test(firstText) && (keyEmpty || !keyCol || SUMMARY_ROW_RE.test(trimmed[keyCol.col - 1] || ''))) {
                        endIdx--
                        continue
                    }
                    // 若存在明确关键列（姓名/学号），且该行关键列为空同时非空很少，视为尾部注脚/杂行
                    if (keyEmpty && nonEmpty.length <= 2) {
                        endIdx--
                        continue
                    }
                    break
                }
                dataEndRow = endIdx >= 0 ? (dataStartRow + endIdx) : dataStartRow
            }
        }

        return {
            headerRow: headerEndRow,
            headerRows: [headerStartRow, headerEndRow],
            dataStartRow,
            dataEndRow: Math.max(dataStartRow, dataEndRow),
            dataRowCount: dataEndRow >= dataStartRow ? (dataEndRow - dataStartRow + 1) : 0,
            totalRows,
            totalCols,
            keyCol,
            columns
        }
    } catch {
        return fallback
    }
}

export function headPreview(ws, b) {
    try {
        if (!b || b.row2 < 1 || b.col2 < 1) return null
        // 宽表（>12 列）或较高表（>4 行）先走多行结构探测，直接暴露尾部汇总列字母（如 AF/AG）与真实数据行区间
        if (b.col2 > 12 || b.row2 > 6) {
            const st = detectSheetStructure(ws, b)
            const cols = Array.isArray(st.columns) ? st.columns : []
            const namedCols = cols.filter((c) => c.name)
            if (b.col2 > 12 && namedCols.length > 0) {
                const fmt = (c) => {
                    const label = c.name ? (c.name.length > 10 ? `${c.name.slice(0, 10)}…` : c.name) : '（空）'
                    return `${c.colLetter}:${label}`
                }
                const headCols = cols.slice(0, Math.min(8, cols.length))
                const headPart = headCols.map(fmt)
                const tailPart = namedCols.length > 6 ? namedCols.slice(-6).map(fmt) : []
                const dedupTail = tailPart.filter((x) => !headPart.includes(x))
                const text = dedupTail.length
                    ? `${headPart.join('、')} … ${dedupTail.join('、')}`
                    : headPart.join('、')
                const notes = [`共 ${b.col2} 列`]
                if (st.headerRow > 1) notes.push(`表头行 ${st.headerRows[0] === st.headerRows[1] ? st.headerRow : `${st.headerRows[0]}~${st.headerRows[1]}`}`)
                notes.push(`数据行 ${st.dataStartRow}~${st.dataEndRow}（共 ${st.dataRowCount} 行）`)
                if (st.dataStartRow > st.headerRow + 1) {
                    notes.push(`第 ${st.headerRow + 1}~${st.dataStartRow - 1} 行为副行/权重/空行勿纳入统计`)
                }
                return { text, note: notes.join('；'), raw: cols.map((c) => c.name), headerRow: st.headerRow, structure: st }
            }
            if (st.headerRow > 2 || st.dataStartRow > st.headerRow + 1) {
                const shown = cols.slice(0, 12)
                const hasGap = shown.some((c) => !c.name)
                const text = shown.map((c) => {
                    const t = c.name ? (c.name.length > 10 ? `${c.name.slice(0, 10)}…` : c.name) : '（空）'
                    return hasGap ? `${c.colLetter}:${t}` : t
                }).join('、')
                const notes = [
                    `表头行 ${st.headerRows[0] === st.headerRows[1] ? st.headerRow : `${st.headerRows[0]}~${st.headerRows[1]}`}`,
                    `数据行 ${st.dataStartRow}~${st.dataEndRow}（共 ${st.dataRowCount} 行）`
                ]
                if (st.dataStartRow > st.headerRow + 1) {
                    notes.push(`第 ${st.headerRow + 1}~${st.dataStartRow - 1} 行为副行/权重/空行勿纳入统计`)
                }
                return { text, note: notes.join('；'), raw: cols.map((c) => c.name), headerRow: st.headerRow, structure: st }
            }
        }
        const c2 = Math.min(b.col2, 12)
        const scanRows = Math.min(b.row2, 4)
        const box = { row1: 1, col1: 1, row2: scanRows, col2: c2, rows: scanRows, cols: c2 }
        const mat = readMatrix(ws, ws.Range(`A1:${cellRef(scanRows, c2)}`), box, 'value', scanRows)
        if (!mat || !mat.length) return null
        const trimCells = (row) => {
            const arr = (row || []).map((v) => (v === null || v === undefined ? '' : String(v).trim()))
            while (arr.length && !arr[arr.length - 1]) arr.pop()
            return arr
        }
        const scoreRow = (cells, rawRow) => {
            const nonEmpty = cells.filter(Boolean)
            if (!nonEmpty.length) return -99
            const fill = nonEmpty.length / Math.max(1, c2)
            const idLike = nonEmpty.filter((s) => /^\d{6,}$/.test(s)).length
            const numLike = (rawRow || []).filter((v) => typeof v === 'number' || (typeof v === 'string' && /^-?\d+(\.\d+)?%?$/.test(v.trim()))).length
            let s = fill * 2 + (new Set(nonEmpty).size / nonEmpty.length)
            if (nonEmpty.length <= 2 && c2 >= 4) s -= 3
            if (idLike > 0) s -= 2.5
            if (numLike / nonEmpty.length >= 0.3) s -= 2.5
            return s
        }
        let bestIdx = 0
        let bestScore = -Infinity
        for (let i = 0; i < mat.length; i++) {
            const sc = scoreRow(trimCells(mat[i]), mat[i])
            if (sc > bestScore) { bestScore = sc; bestIdx = i }
        }
        const cells = trimCells(mat[bestIdx])
        if (!cells.length) return null

        const filled = cells.filter(Boolean).length
        const hasGap = filled < cells.length
        const text = cells.map((c, i) => {
            const t = c ? (c.length > 10 ? `${c.slice(0, 10)}…` : c) : '（空）'
            return hasGap ? `${numToCol(1 + i)}:${t}` : t
        }).join('、')
        const notes = []
        if (bestIdx > 0) {
            notes.push(`前 ${bestIdx} 行为标题/空行，读取请传 header:${bestIdx + 1}`)
        } else if (filled === 1 && c2 > 4) {
            notes.push('首行只有 1 个值而表很宽，可能是合并的标题行 —— 表头多半在第 2 行')
        }
        if (cells.length < c2) {
            notes.push(`${numToCol(1 + cells.length)} 列起表头为空`)
        }
        if (b.col2 > c2) notes.push(`共 ${b.col2} 列，这里只列了前 ${c2} 列`)
        return { text, note: notes.join('；'), raw: cells, headerRow: bestIdx + 1 }
    } catch { return null }
}


/**
 * 文档保存状态的一句话说明。
 * 模型常宣称「已验证通过」，而文档其实从未存盘 —— 重启后表都不在了。
 * 把状态摆在上下文最上面，它才有机会提醒「先保存」。
 */
export function savedNote(wb) {
    let saved = null
    try { if (wb && wb.Saved !== undefined) saved = !!wb.Saved } catch { return '' }
    if (saved === null) return ''
    if (saved) return ''
    let path = ''
    try { path = wb.Path ? String(wb.Path) : '' } catch { path = '' }
    return path ? '（有未保存的修改）' : '（新文档，从未保存 —— 关闭后会丢失）'
}


/** 工作表名 -> 名字。 */
export function sheetName(ws) {
    return ws && ws.Name ? String(ws.Name) : ''
}


/**
 * 地址规范化：允许 "A1" / "a1" / "$A$1" / "A1:B10"，返回大写形式。
 */
export function normAddr(addr) {
    if (typeof addr !== 'string' || !addr.trim()) {
        throw new Error(`非法单元格地址：${JSON.stringify(addr)}`)
    }
    return addr.trim().replace(/\$/g, '').toUpperCase()
}


/**
 * 解析区域地址，返回 { sheetName, addr }。
 * 支持 "Sheet2!A1:B10" 形式。
 */
export function hasSheet(wb, name) {
    if (!wb || !name) return false
    try {
        return !!wb.Sheets.Item(name)
    } catch {
        return false
    }
}

export function parseTarget(target, defaultSheet) {
    let raw = String(target ?? '').trim()
    let book = ''

    /*
     * 跨簿前缀：[文件名.xlsx]Sheet1!A1
     *
     * 用方括号而不是自定义分隔符：这是 Excel/WPS 自己的外部引用写法，
     * 模型本来就见过，用户一看也懂。也兼容 '[' + 簿 + ']表' + '!A1 的整体引号形式，
     * 以及 Excel 规范中工作表名内单引号转义为 ''（如 'O''Brien'!A1）。
     */
    const quoted = /^'\[([^\]]+)\]((?:''|[^'])*)'(!.*)?$/.exec(raw)
    if (quoted) {
        book = quoted[1].trim()
        const unescapedSheet = quoted[2].replace(/''/g, "'")
        raw = `${unescapedSheet}${quoted[3] || ''}`.trim()
    } else if (raw.startsWith('[')) {
        const close = raw.indexOf(']')
        if (close > 1) {
            book = raw.slice(1, close).trim()
            raw = raw.slice(close + 1).trim()
        }
    }

    const idx = raw.lastIndexOf('!')

    if (idx >= 0) {
        let sName = raw.slice(0, idx).trim()
        // 去掉工作表名外的引号并还原 '' 转义
        if (sName.startsWith("'") && sName.endsWith("'") && sName.length >= 2) {
            sName = sName.slice(1, -1).replace(/''/g, "'")
        }
        const rest = raw.slice(idx + 1).trim()
        // 只写了表名（"汇总!"）时地址留空，由 range() 按整张已用区域处理。
        // 之前在这里直接 normAddr('') 会抛「非法单元格地址」—— 模型拆位错时常这样写。
        const addr = rest ? normAddr(rest) : ''
        return { book, sheetName: sName || defaultSheet, addr }
    }
    // 只给了簿、没给表与地址（"read_range({book:'学院A'})" 会拼成 "[学院A]"）：
    // 空地址是合法的「整张活动表」，不能丢给 normAddr('') 报「非法单元格地址」。
    return { book, sheetName: defaultSheet, addr: raw ? normAddr(raw) : '' }
}


/**
 * 表名 -> 公式里的引用写法。
 *
 * 一律加单引号：Excel/WPS 允许给任意表名加引号，含有空格、数字开头、
 * 带中划线的表名不加引号才是错的。名字里的单引号按 Excel 规则双写。
 */
function quoteSheet(name) {
    return `'${String(name).replace(/'/g, "''")}'`
}


/**
 * 公式里尽量用不带引号的表名。
 *
 * 带引号是合法写法，但会拖慢某些引擎的解析，也让公式更难读；
 * 更重要的是假对象/第三方解析器常常只认 `表名!A1` 这种朴素形式。
 * 只在「名字里真有空格、标点、或长得像单元格地址」时才加引号 —— 与 Excel 的写法一致。
 */
export function sheetRefName(name) {
    const s = String(name)
    const safe = /^[A-Za-z_\u4e00-\u9fa5][A-Za-z0-9_.\u4e00-\u9fa5]*$/.test(s) &&
        !/^[A-Za-z]{1,3}\d+$/.test(s) &&
        !/^(R|C)\d*$/i.test(s)
    return safe ? s : quoteSheet(s)
}


/** 两个簿名是否指同一本（容忍「不带扩展名」「大小写」「路径」）。 */
export function sameBookName(a, b) {
    const stem = (s) => String(s || '').replace(/^.*[\\/]/, '').replace(/\.[^.]+$/, '').trim().toLowerCase()
    const x = stem(a)
    const y = stem(b)
    return !!x && !!y && x === y
}


/** 列号 -> 列字母（1 -> A，27 -> AA）。 */
export function numToCol(n) {    let v = Number(n) || 1
    let s = ''
    while (v > 0) {
        const m = (v - 1) % 26
        s = String.fromCharCode(65 + m) + s
        v = Math.floor((v - 1) / 26)
    }
    return s || 'A'
}


/** 列字母 -> 列号（A -> 1，AA -> 27）。 */
export function colToNum(s) {
    let n = 0
    for (const ch of String(s || '').toUpperCase()) {
        const c = ch.charCodeAt(0)
        if (c < 65 || c > 90) continue
        n = n * 26 + (c - 64)
    }
    return n
}


/** 行号 + 列号 -> 单元格地址，如 (5,2) -> "B5"。 */
export function cellRef(row, col) {
    return `${numToCol(col)}${row}`
}


/**
 * 计算区域边界。
 * ⚠ WPS 的 EtRange 没有 RowEnd / ColumnEnd（只有 Row/Column/Rows/Columns/Count）。
 * 误用会取到 undefined → NaN → 循环一次都不执行，表现为「读表格永远返回空」。
 * 必须用 Count 求边界。
 */
/**
 * 地址字符串 -> 边界对象（含 rows/cols）。
 *
 * 与 rangeBounds 的区别：那个要 Range 对象，这个只要 "A1:C3" 文本。
 * 广播写入结束后要按每张表的实际落点逐块体检，手上只有回报里的地址字符串。
 */
export function addrBox(addr) {
    const text = String(addr || '').replace(/\$/g, '').toUpperCase().trim()
    const m = /^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$/.exec(text)
    if (!m) return null
    const c1 = colToNum(m[1])
    const r1 = Number(m[2])
    const c2 = m[3] ? colToNum(m[3]) : c1
    const r2 = m[4] ? Number(m[4]) : r1
    return {
        row1: Math.min(r1, r2), col1: Math.min(c1, c2),
        row2: Math.max(r1, r2), col2: Math.max(c1, c2),
        rows: Math.abs(r2 - r1) + 1, cols: Math.abs(c2 - c1) + 1
    }
}


export function rangeBounds(r) {
    const row1 = Number(r.Row) || 1
    const col1 = Number(r.Column) || 1

    let rows = 0
    let cols = 0
    try { rows = Number(r.Rows && r.Rows.Count) || 0 } catch { rows = 0 }
    try { cols = Number(r.Columns && r.Columns.Count) || 0 } catch { cols = 0 }

    // Count 拿不到时用 Address() 兜底（形如 "$A$1:$D$20"）
    if (rows <= 0 || cols <= 0) {
        try {
            const a = String(r.Address()).replace(/\$/g, '').toUpperCase()
            const m = /([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?/.exec(a)
            if (m) {
                const c1 = colToNum(m[1])
                const r1 = Number(m[2])
                const c2 = m[3] ? colToNum(m[3]) : c1
                const r2 = m[4] ? Number(m[4]) : r1
                if (r1 > 0 && c1 > 0 && r2 >= r1 && c2 >= c1) {
                    return { row1: r1, col1: c1, row2: r2, col2: c2, rows: r2 - r1 + 1, cols: c2 - c1 + 1 }
                }
            }
        } catch { /* 忽略：完全退化为单格 */ }
    }

    if (rows <= 0) rows = 1
    if (cols <= 0) cols = 1
    return { row1, col1, row2: row1 + rows - 1, col2: col1 + cols - 1, rows, cols }
}


/**
 * 按绝对坐标取单元格。
 *
 * 刻意不用 r.Item(row, col)：其索引基准在 Range 上是「区域内相对」还是
 * 「工作表绝对」在不同实现里不一致，容易读错格子。用工作表级 Range("B5") 无歧义。
 */
export function cellAt(ws, row, col) {
    return ws.Range(cellRef(row, col))
}


/** 空白判定：null / undefined / 空串一律算空。 */
export function isBlankValue(v) {
    return v === null || v === undefined || v === ''
}


/**
 * 把「被序列化成字符串的数组」还原成数组。
 *
 * 模型经常把 ["序号"] 传成 '["序号"]'。不还原的话，这个字符串会被当成
 * 一个列名去匹配表头 —— audit_range 报「判重列不存在」，remove_duplicates 更糟：
 * resolveKeyColumns 看到不是数组就直接按全部列去重，静默算错。
 * 返回原值（非数组字符串）时调用方按单值处理。
 */
export function asArrayArg(v) {
    if (typeof v !== 'string') return v
    const t = v.trim()
    if (!t.startsWith('[')) return v
    try {
        const parsed = JSON.parse(t)
        return Array.isArray(parsed) ? parsed : v
    } catch { return v }
}


/**
 * 浮点收敛。
 *
 * 真机上 `=E1*3` 读回来是 311.90999999999997，`=0.1+0.2` 是
 * 0.30000000000000004 —— 原样回给模型，模型就会把尾差写进单元格，
 * 用户还得自己套 ROUND。默认收到 12 位有效数字：足够精确，又不带尾巴。
 */
export function roundSignificant(n, digits = 12) {
    if (typeof n !== 'number' || !Number.isFinite(n) || n === 0) return n
    const fixed = Number(n.toPrecision(digits))
    return Number.isFinite(fixed) ? fixed : n
}


/** 区域地址（A1 或 A1:C3）；单格时不给冒号形式。 */
export function boxAddr(b) {
    return (b.rows === 1 && b.cols === 1)
        ? cellRef(b.row1, b.col1)
        : `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
}


/** 行列都相同的区域。 */
export function sameBox(a, b) {
    return a.row1 === b.row1 && a.col1 === b.col1 && a.row2 === b.row2 && a.col2 === b.col2
}


/**
 * 从给定区域向外扩成「连续数据块」。
 * `sort_range B8:B11` 只排 B 列会让 A/C/D 原地不动，「组」和「值」错位。
 * 用户说「按这列排」通常不是「只排这一列」—— 先扩到连续块再整行排序。
 * 逐行/逐列看外侧是否还有非空格子，四周全空即停，隔开的表不会互相吞并。
 */
export function contiguousBlock(ws, seed) {
    let b = { ...seed }
    const hasValue = (row, col) => {
        try {
            const v = cellAt(ws, row, col).Value2
            return !isBlankValue(v)
        } catch { return false }
    }
    /** 一整列（行范围 r1..r2）里有任何非空？ */
    const rowHasValue = (row) => {
        for (let c = b.col1; c <= b.col2; c++) if (hasValue(row, c)) return true
        return false
    }
    /** 一整行（列范围 c1..c2）里有任何非空？ */
    const colHasValue = (col) => {
        for (let r = b.row1; r <= b.row2; r++) if (hasValue(r, col)) return true
        return false
    }

    // 最多扩 400 圈：足够覆盖常见表格，又不会在脏表上无限扫
    for (let guard = 0; guard < 400; guard++) {
        let changed = false
        if (b.row1 > 1 && rowHasValue(b.row1 - 1)) { b.row1--; changed = true }
        if (rowHasValue(b.row2 + 1)) { b.row2++; changed = true }
        if (b.col1 > 1 && colHasValue(b.col1 - 1)) { b.col1--; changed = true }
        if (colHasValue(b.col2 + 1)) { b.col2++; changed = true }
        if (!changed) break
    }
    return {
        ...b,
        rows: b.row2 - b.row1 + 1,
        cols: b.col2 - b.col1 + 1
    }
}


/** 公式里的单元格引用（含 $ 绝对引用）。 */
const REF_TOKEN_RE = /(\$?)([A-Z]{1,3})(\$?)(\d{1,7})/g


/**
 * 判断公式是否引用了自身（直接或落在引用的区域里）。
 *
 * 循环引用在 WPS 里不报错，直接算出 0 —— 模型只会看到「结果不对」，
 * 却不知道是自己引了自己。这里在写入前就拦住。
 */
export function referencesCell(formula, row, col, currentSheetName = '') {
    const raw = String(formula || '')
    if (!raw.startsWith('=')) return false
    // 先剥离字符串字面量，避免 ="参见 A1" 误报自引用
    const text = raw.replace(/"(?:""|[^"])*"/g, '""')
    const curSheet = String(currentSheetName || '').trim().toLowerCase()
    const isSameSheet = (rawPrefix) => {
        if (!rawPrefix) return true
        const p = rawPrefix.slice(0, -1).trim()
        if (!p) return true
        if (p.includes('[') && p.includes(']')) return false
        const unquoted = (p.startsWith("'") && p.endsWith("'"))
            ? p.slice(1, -1).replace(/''/g, "'")
            : p
        return !!curSheet && unquoted.toLowerCase() === curSheet
    }
    const prefixSrc = `(?:(?:'(?:''|[^'])+'|\\[[^\\]]+\\][^!\\s(,+\\-*/=^&<>:]+|[^\\s'"(,+\\-*/=^&<>:!]+)!)`
    // 区域：可选表名前缀 + A1:B10 或 $A$1:$B$10（不区分大小写，排除标识符前缀）
    const rangeRe = new RegExp(`(${prefixSrc})?(?<![A-Za-z0-9_.])(\\$?[A-Za-z]{1,3}\\$?\\d{1,7})\\s*:\\s*(\\$?[A-Za-z]{1,3}\\$?\\d{1,7})(?![A-Za-z0-9_(])`, 'gi')
    let m
    const spans = []
    while ((m = rangeRe.exec(text))) {
        const prefix = m[1] || ''
        const a = parseRefToken(m[2].toUpperCase())
        const b2 = parseRefToken(m[3].toUpperCase())
        if (a && b2) spans.push({ a, b: b2, text: m[0], same: isSameSheet(prefix) })
    }
    for (const s of spans) {
        if (!s.same) continue
        const r1 = Math.min(s.a.row, s.b.row)
        const r2 = Math.max(s.a.row, s.b.row)
        const c1 = Math.min(s.a.col, s.b.col)
        const c2 = Math.max(s.a.col, s.b.col)
        if (row >= r1 && row <= r2 && col >= c1 && col <= c2) return { via: s.text }
    }
    // 单格引用：先去掉区域片段，避免把区域端点当成单格；同时保留可选表名前缀识别跨表引用
    const stripped = spans.reduce((acc, s) => acc.split(s.text).join(' '), text)
    const cellWithPrefixRe = new RegExp(`(${prefixSrc})?(?<![A-Za-z0-9_.])(\\$?[A-Za-z]{1,3}\\$?\\d{1,7})(?![A-Za-z0-9_(])`, 'gi')
    let t
    while ((t = cellWithPrefixRe.exec(stripped))) {
        const prefix = t[1] || ''
        if (!isSameSheet(prefix)) continue
        const ref = parseRefToken(t[2].toUpperCase())
        if (ref && ref.row === row && ref.col === col) return { via: t[0] }
    }
    return false
}


/** "B12" / "$B$12" -> { row:12, col:2 } */
export function parseRefToken(token) {
    const m = /^\$?([A-Z]{1,3})\$?(\d{1,7})$/.exec(String(token).trim())
    if (!m) return null
    const col = colToNum(m[1])
    const row = Number(m[2])
    if (!Number.isFinite(row) || !col) return null
    return { row, col }
}


/**
 * 把公式里的相对引用锚成绝对引用（A1 → $A$1，A1:B3 → $A$1:$B$3）。
 *
 * 用于 `fill_formula` 的 anchor:true：整块下移时引用不再跟着跑，
 * 适合「每一行都要引用同一块数据」的场景。
 * 跳过字符串字面量（"..."）、带引号表名（'...'）、未加引号表名（Q1!）、
 * 函数名（LOG10(）以及科学计数法（1E5）。
 */
export function anchorRefsIn(formula) {
    const src = String(formula || '')
    return src.replace(
        /("(?:""|[^"])*")|('(?:''|[^'])*')|(\[[^\]]*\])|([^\s'"(),+\-*/^&<>=:!]+!)|(?<![A-Za-z0-9_.])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(!])/g,
        (m, strLit, quotedSheet, bookRef, sheetPrefix, cAbs, col, rAbs, row, offset) => {
            if (strLit || quotedSheet || bookRef || sheetPrefix) return m
            // 排除 1E5 科学计数法（前面紧跟数字或小数点，已在 lookbehind 排除）与超界列字母
            const colNum = colToNum(col.toUpperCase())
            const rowNum = Number(row)
            if (colNum < 1 || colNum > 16384 || rowNum < 1 || rowNum > 1048576) return m
            // 排除前面紧跟感叹号前未加引号的工作表名残留（此处 (?![...!]) 已拦截末尾 !）
            if (offset > 0 && /[0-9]/.test(src[offset - 1])) return m
            return `$${col.toUpperCase()}$${row}`
        }
    )
}


export function rangeRefsIn(formula) {
    const out = []
    const re = /(\$?[A-Z]{1,3}\$?\d{1,7})\s*:\s*(\$?[A-Z]{1,3}\$?\d{1,7})/g
    let m
    while ((m = re.exec(String(formula || '')))) {
        const a = parseRefToken(m[1])
        const b = parseRefToken(m[2])
        if (!a || !b) continue
        out.push({
            text: m[0],
            row1: Math.min(a.row, b.row),
            row2: Math.max(a.row, b.row),
            col1: Math.min(a.col, b.col),
            col2: Math.max(a.col, b.col)
        })
    }
    return out
}



/**
 * 带错误码的异常。
 *
 * 模型只看得到 message：只有「操作失败」时它只能原样重试，同一个错连撞三次。
 * 带上 code 才能据此分支，也便于 REST 调用方按码处理。
 */
export function codedError(code, message, extra = {}) {
    const err = new Error(`[${code}] ${message}${extra.hint ? `\n→ ${extra.hint}` : ''}`)
    err.code = code
    for (const [k, v] of Object.entries(extra)) {
        if (k !== 'hint') err[k] = v
    }
    return err
}


/**
 * 把「疑似数组的字符串」结构化成真数组，并补齐成矩形。
 *
 * 模型常把二维数组序列化成字符串传（value: "[[\"学院\",\"人数\"]]"）。
 * 强结构化语义：是数组直接用；是数组样子的 JSON 文本就解析并告知 normalized；
 * 解析失败直接报错，绝不退化成「把这段文本写进一格」。
 */
export function coerceMatrixInput(value, opt = {}) {
    if (opt.asText || value === null || value === undefined) return { value, normalized: null }
    if (typeof value !== 'string') return { value, normalized: null }

    const t = value.trim()
    if (!t.startsWith('[') && !t.startsWith('{')) return { value, normalized: null }

    let parsed
    try {
        parsed = JSON.parse(t)
    } catch (e) {
        throw codedError('EARRAY', `value 像是一段 JSON 文本，但解析失败：${e.message}`, {
            hint: '请直接传二维数组，例如 [["学院","人数"],["石油学院",12]]；别把数组序列化成字符串。' +
                '若确实要写这段文本本身，请加 asText=true。'
        })
    }

    let arr = null
    if (Array.isArray(parsed)) arr = parsed
    else if (parsed && Array.isArray(parsed.rows)) arr = parsed.rows
    else if (parsed && Array.isArray(parsed.data)) arr = parsed.data
    else if (parsed && Array.isArray(parsed.values)) arr = parsed.values

    if (!arr) {
        throw codedError('EARRAY', 'value 解析后不是数组', {
            hint: '支持二维数组，或 {"rows":[[...]]} 这类对象包裹；其余一律视为文本，请用 asText=true。'
        })
    }
    return { value: arr, normalized: `数组 JSON 文本已结构化（${arr.length} 行）` }
}


/**
 * 把参差的二维数组补成矩形（短行补 null）。
 *
 * 模型给的数据经常是 [[a,b,c],[d]] 这种缺列形状，
 * 直接写会只写一半、或触发整块写入的对齐错乱。
 */
export function toRect(matrix) {
    const rows = matrix.filter((r) => Array.isArray(r))
    const width = rows.reduce((m, r) => Math.max(m, r.length), 0)
    if (!width) return { matrix, padded: 0 }
    let padded = 0
    const out = rows.map((r) => {
        if (r.length === width) return r
        padded++
        return [...r, ...new Array(width - r.length).fill(null)]
    })
    return { matrix: out, padded }
}


/**
 * 找出矩阵里第一处「不该出现在格子里的东西」，精确到行列。
 *
 * 整块失败时只报「不支持写入 [object Array]」等于没说 —— 11×11 里只有
 * 一行是三维的也得整块重写。现在报到「第 3 行第 2 列（汇总!D5）」。
 * 顺带拦下「某一行不是数组」：toRect 会静默丢掉它，等于少写一整行。
 */
export function firstBadCell(matrix) {
    if (!Array.isArray(matrix)) return null
    for (let i = 0; i < matrix.length; i++) {
        const row = matrix[i]
        if (!Array.isArray(row)) {
            return { row: i + 1, col: 0, kind: 'rowNotArray', tag: typeof row }
        }
        for (let j = 0; j < row.length; j++) {
            const v = row[j]
            if (Array.isArray(v)) return { row: i + 1, col: j + 1, kind: 'array' }
            if (v && typeof v === 'object' && !(v instanceof Date)) {
                return { row: i + 1, col: j + 1, kind: 'object', tag: Object.prototype.toString.call(v) }
            }
        }
    }
    return null
}


/** 单次整块读取的格数上限。真实 WPS 跨进程传百万格会卡死，这里必须封顶。 */
export const BULK_CELL_LIMIT = 20000


/**
 * 错误值识别。
 *
 * 为什么必须单独处理：WPS 的 Range.Value2 读错误格（#DIV/0!、#N/A…）返回的是
 * null，和「空格子」完全无法区分。模型读到 null 会当成「没有数据」，接着算出
 * 一堆看似正常的数 —— 底数其实全是坏的。错误文本只存在于 Range.Text 里，
 * 所以值模式下必须补读一次 Text 才能把它们捞出来。
 */
export const ERR_RE = /^#(VALUE|NAME|REF|N\/A|DIV\/0|NUM|NULL|SPILL|CALC|GETTING_DATA)[!?]?$/


/** 部分版本会把错误直接给成负整数错误码，一并映射成文本。 */
const ERR_CODE = {
    '-2146826288': '#NULL!',
    '-2146826281': '#DIV/0!',
    '-2146826273': '#VALUE!',
    '-2146826265': '#REF!',
    '-2146826259': '#NAME?',
    '-2146826252': '#NUM!',
    '-2146826246': '#N/A'
}


/**
 * 把读取矩阵里的错误值补成文本。
 * Value2 对错误格返回 null（和空格子无法区分），只能靠 Text 反查；
 * 为此只在矩阵里确实有空格时才整块补读一次。
 */
export function patchErrorCells(ws, b, mode, matrix) {
    if (mode !== 'value' || !Array.isArray(matrix) || !matrix.length) return matrix
    const rows = matrix.length
    const cols = matrix[0].length

    let suspect = false
    for (let i = 0; i < rows; i++) {
        for (let j = 0; j < cols; j++) {
            const v = matrix[i][j]
            if (typeof v === 'number' && ERR_CODE[String(v)]) {
                matrix[i][j] = ERR_CODE[String(v)]
                continue
            }
            if (isBlankValue(v)) suspect = true
        }
    }
    if (!suspect) return matrix

    /*
     * 哪些空格子值得再查一次 Text？
     *
     * 只查「有公式」的格子（真空格子没有错误值可读）。先整块读 Formula 拿候选，
     * 再逐格读 Text —— ⚠ 不能整块读 Text：真机上多格区域的 Text 拿不到错误文本，
     * 只会得到一片空白，看起来就像「没修」。
     */
    let formulas
    try {
        const fa = (rows === 1 && cols === 1)
            ? cellRef(b.row1, b.col1)
            : `${cellRef(b.row1, b.col1)}:${cellRef(b.row1 + rows - 1, b.col1 + cols - 1)}`
        formulas = ws.Range(fa).Formula
    } catch { return matrix }

    const fAt = (i, j) => {
        if (!Array.isArray(formulas)) return (i === 0 && j === 0) ? formulas : ''
        if (Array.isArray(formulas[0])) return (formulas[i] || [])[j]
        if (cols === 1) return formulas[i]
        if (rows === 1) return formulas[j]
        return (formulas[i] || [])[j]
    }

    /** 单格读 Text 的预算：错误格子通常个位数，这里给足余量又能防病态区域。 */
    const MAX_TEXT_PROBES = 80
    let probes = 0

    for (let i = 0; i < rows; i++) {
        for (let j = 0; j < cols; j++) {
            const v = matrix[i][j]
            if (!isBlankValue(v)) continue
            const f = fAt(i, j)
            if (typeof f !== 'string' || !f.startsWith('=')) continue
            if (probes >= MAX_TEXT_PROBES) return matrix
            probes++
            try {
                const t = ws.Range(cellRef(b.row1 + i, b.col1 + j)).Text
                if (typeof t === 'string' && ERR_RE.test(t.trim())) matrix[i][j] = t.trim()
            } catch { /* 单格读失败就跳过 */ }
        }
    }
    return matrix
}


/**
 * 批量读取区域为二维数组。
 * 优先整块读 Value2 / Formula（一次跨进程调用，比逐格快一个量级），失败再逐格。
 */
export function readMatrix(ws, r, b, mode, maxRows) {
    return patchErrorCells(ws, b, mode, readMatrixRaw(ws, r, b, mode, maxRows))
}


function readMatrixRaw(ws, r, b, mode, maxRows) {
    const limit = Math.min(b.rows, Math.max(1, maxRows))
    const cols = b.cols
    /*
     * 空值口径必须统一：同一张表 A1:F8 读回 null、A1:C5 读回 "" 这种事，
     * 会让模型对「这格到底空不空」判断错，下游 COUNTA / ISBLANK 也跟着变。
     * 另外把浮点尾巴收敛掉（311.90999999999997 → 311.91）。
     */
    const normalize = (v) => {
        if (v === undefined || v === '') return null
        if (typeof v === 'number') return roundSignificant(v)
        return v
    }

    try {
        // ⚠ 只读「实际要返回的那一块」，绝不读整个区域。
        // 之前直接 r.Value2，于是 read('A:A') 哪怕只返回 3 行，
        // 也会把 104 万格跨进程搬一遍 —— 探针实测耗时 1.4 秒。
        // 注意不能用「尺寸相等就复用 r」的判断：区域被裁剪后尺寸恰好相等，
        // 但 r 仍指向原始整列，等于白裁剪。
        const subAddr = (limit === 1 && cols === 1)
            ? cellRef(b.row1, b.col1)
            : `${cellRef(b.row1, b.col1)}:${cellRef(b.row1 + limit - 1, b.col2)}`
        const sub = ws.Range(subAddr)

        const withinLimit = limit * cols <= BULK_CELL_LIMIT
        let bulk
        if (withinLimit) {
            if (mode === 'formula') {
                try { bulk = sub.Formula2 } catch { bulk = undefined }
                if (bulk === undefined || bulk === null) bulk = sub.Formula
            } else {
                bulk = sub.Value2
            }
        }
        if (bulk !== undefined && bulk !== null) {
            if (Array.isArray(bulk)) {
                if (Array.isArray(bulk[0])) {
                    const out = bulk.slice(0, limit).map((row) => {
                        const arr = (Array.isArray(row) ? row.slice(0, cols) : [row]).map(normalize)
                        while (arr.length < cols) arr.push(null)
                        return arr
                    })
                    while (out.length < limit) out.push(new Array(cols).fill(null))
                    return out
                }
                // 一维数组：单列区域按行展开，否则视为单行
                if (b.rows > 1 && b.cols === 1) return bulk.slice(0, limit).map((v) => [normalize(v)])
                const row = bulk.slice(0, cols).map(normalize)
                while (row.length < cols) row.push(null)
                return [row]
            }
            // 标量：单格区域
            return [[normalize(bulk)]]
        }
    } catch { /* 回落到分块读 */ }

    // 区域太大（一次跨进程搬不动）时按「列 × 行块」整块读。
    //
    // 早期这里是逐格读：4987 行 × 8 列 = 4 万次跨进程调用，真机上要好几秒，
    // 而且调用方（跨表复制）还会因为超时被当成失败。按列切块后通常只有几十次。
    const CHUNK = 20000
    const matrix = Array.from({ length: limit }, () => new Array(cols).fill(null))
    for (let j = 0; j < cols; j++) {
        const colNum = b.col1 + j
        for (let start = 0; start < limit; start += CHUNK) {
            const from = b.row1 + start
            const to = b.row1 + Math.min(start + CHUNK, limit) - 1
            let block
            try {
                const sub = ws.Range(from === to ? cellRef(from, colNum) : `${cellRef(from, colNum)}:${cellRef(to, colNum)}`)
                if (mode === 'formula') {
                    try { block = sub.Formula2 } catch { block = undefined }
                    if (block === undefined || block === null) block = sub.Formula
                } else {
                    block = sub.Value2
                }
            } catch {
                block = undefined
            }
            if (block === undefined || block === null) continue
            const arr = Array.isArray(block)
                ? (Array.isArray(block[0]) ? block.map((r2) => (Array.isArray(r2) ? r2[0] : r2)) : block)
                : [block]
            for (let k = 0; k < arr.length && start + k < limit; k++) {
                matrix[start + k][j] = normalize(arr[k])
            }
        }
    }
    return matrix
}


/**
 * 求工作表的实际数据区边界。
 * UsedRange 在不同版本里可能返回 Range 也可能返回数字，
 * 所以先按对象处理，失败再退化为从 A1 探测末行末列。
 */
export function usedBounds(ws) {
    /** 把可能是 Range 的对象转成边界。 */
    const asBounds = (obj) => {
        if (!obj || typeof obj !== 'object') return null
        const b = rangeBounds(obj)
        return (b.row2 >= 1 && b.col2 >= 1) ? b : null
    }

    // ① UsedRange：语义最准，但不同版本可能返回 Range 也可能返回数字
    try {
        const b = asBounds(ws.UsedRange)
        if (b) return b
    } catch { /* 下一路径 */ }

    // ② 最后一个有内容的单元格（xlCellTypeLastCell = 11）
    try {
        const b = asBounds(ws.Cells && ws.Cells.SpecialCells(11))
        if (b) return b
    } catch { /* 下一路径 */ }

    // ③ 当前连续区域
    try {
        const b = asBounds(ws.Range('A1').CurrentRegion)
        if (b) return b
    } catch { /* 下一路径 */ }

    // ④ 从 A1 向四个方向探测止境
    let row2 = 1
    let col2 = 1
    try {
        const endR = ws.Range('A1').End(4)      // xlDown
        if (endR && Number(endR.Row) > row2) row2 = Number(endR.Row)
    } catch { /* ignore */ }
    try {
        const endC = ws.Range('A1').End(2)      // xlToRight
        if (endC && Number(endC.Column) > col2) col2 = Number(endC.Column)
    } catch { /* ignore */ }

    return { row1: 1, col1: 1, row2, col2, rows: row2, cols: col2 }
}


/**
 * 解析「自动范围」：整张已用区域。
 *
 * 用户说「读一下这个表」时，模型往往给不出准确地址。
 *
 * @param {object} ws 工作表
 * @returns {string} 区域地址，如 "A1:F38"
 */
export function autoAddress(ws) {
    try {
        const b = usedBounds(ws)
        if (b.row2 >= b.row1 && b.col2 >= b.col1) {
            // 只有一格时写成 A1 而不是 A1:A1，后者在部分版本里不被接受
            if (b.row1 === b.row2 && b.col1 === b.col2) return cellRef(b.row1, b.col1)
            return `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
        }
    } catch { /* 忽略 */ }
    return 'A1:Z200'
}


/**
 * 取 Range 对象。
 * @param {string} target "A1" 或 "Sheet2!A1:B10"，或 "auto"（整张已用区域）
 */
/** 工作表最大行数 / 列数（Excel 与 WPS 一致）。 */
const MAX_ROW = 1048576

export const MAX_COL = 16384


/**
 * 把整列 "A:A" / 整行 "1:1" 展开成显式区域。
 * WPS 的整列语法极慢：真机 read("A:A") 4.2s、A:Z 9.2s，而显式区域只要 1.5ms。
 * 展开后再交给 read/fillFormula 按实际数据区裁剪。
 * @returns {string|null} 不是整列/整行时返回 null
 */
function expandAxisAddr(addr) {
    const cols = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(addr)
    if (cols) {
        const c1 = colToNum(cols[1])
        const c2 = colToNum(cols[2])
        if (c1 > 0 && c2 > 0) {
            const lo = Math.min(c1, c2)
            const hi = Math.min(MAX_COL, Math.max(c1, c2))
            return `${cellRef(1, lo)}:${cellRef(MAX_ROW, hi)}`
        }
    }
    const rows = /^(\d+):(\d+)$/.exec(addr)
    if (rows) {
        const lo = Math.max(1, Math.min(Number(rows[1]), Number(rows[2])))
        const hi = Math.min(MAX_ROW, Math.max(Number(rows[1]), Number(rows[2])))
        if (lo > 0 && hi >= lo) return `${cellRef(lo, 1)}:${cellRef(hi, MAX_COL)}`
    }
    return null
}


/** 判断一个字符串像不像单元格地址（A1 / A1:B10 / A:B / 1:2）。 */
export function looksLikeAddr(s) {
    const v = String(s || '').trim().toUpperCase()
    return /^[A-Z]{1,3}\d+$/.test(v) ||
        /^[A-Z]{1,3}\d*:[A-Z]{1,3}\d*$/.test(v) ||
        /^\d+:\d+$/.test(v)
}


/** 全角标点归一：模型常把 ! : , 。 写成中文标点，直接当表名/地址会解析失败。 */
function normalizePunct(text) {
    return String(text ?? '')
        .replace(/！/g, '!')
        .replace(/：/g, ':')
        .replace(/，|、/g, ',')
        .replace(/＄|￥/g, '$')
        .replace(/\u3000/g, ' ')
}


/**
 * 在指定工作簿里取表，容忍尾部标点。
 * @param {string} name 表名
 * @param {object} wb 工作簿
 */
function sheetTolerantIn(name, wb) {
    try {
        return sheetIn(wb, name)
    } catch (err) {
        const alt = String(name ?? '').replace(/[。．.、,，;；!！:：?？\s]+$/g, '').trim()
        if (alt && alt !== name) {
            try { return sheetIn(wb, alt) } catch { /* 仍然没有 */ }
        }
        throw err
    }
}


/** 地址是否超出工作表边界（只认 A1 / A1:B2 形式）。 */
function addrOutOfBounds(addr) {
    const m = /^\$?([A-Z]{1,3})\$?(\d{1,8})(?::\$?([A-Z]{1,3})\$?(\d{1,8}))?$/i.exec(String(addr || '').trim())
    if (!m) return null
    const cells = [[m[1], m[2]], [m[3] || m[1], m[4] || m[2]]]
    for (const [col, row] of cells) {
        const c = colToNum(String(col).toUpperCase())
        if (c > 16384) return `列 ${String(col).toUpperCase()} 超出上限 XFD`
        const n = Number(row)
        if (n > 1048576) return `行 ${n} 超出上限 1048576`
        if (n < 1) return `行 ${n} 无效`
    }
    return null
}


export function range(target, defaultSheet, opt = {}) {
    const raw = normalizePunct(String(target ?? '').trim())

    // 空地址或 auto/used/all：整张已用区域
    if (!raw || /^(auto|used|all|整表)$/i.test(raw)) {
        const ws = sheet(defaultSheet)
        const addr = autoAddress(ws)
        return {
            ws, r: ws.Range(addr), addr, sheetName: sheetName(ws), auto: true,
            book: bookLabel(workbook()), crossBook: false, hadBook: false, explicitSheet: false
        }
    }

    /*
     * 只写了表名（"Sheet1" / "汇总" / "[学院A.xlsx]行管"）：按整张已用区域处理。
     * 模型经常把表名当地址传，早期会一路走到 ws.Range("SHEET1") 然后报
     * 「无法定位区域：Sheet1」—— 用户看到的却是「读不了表」。
     *
     * 带簿前缀的也要走这里：`read_range({address:"行管", book:"学院A"})` 会被
     * 拼成 `[学院A]行管`，若因为「含 [ 」就跳过本分支，就会把表名丢给
     * ws.Range("行管") 报「非法地址」—— 而且报错完全不提「它其实是张表」。
     * 所以先剥掉簿前缀，剩下的部分再判断是不是纯表名。
     */
    const bare = raw.replace(/^'?\[[^\]]*\]/, '').replace(/'$/, '').trim()
    if (!bare.includes('!') && !looksLikeAddr(bare)) {
        const t0 = parseTarget(raw, defaultSheet)
        const wb0 = t0.book ? bookByName(t0.book) : workbook()
        const names = wb0 ? sheetNames(wb0) : []
        const trimmed = bare.replace(/[。．.、,，;；!！:：?？\s]+$/g, '').trim()
        const hit = names.find((n) => n === bare) || (trimmed && names.find((n) => n === trimmed))
        if (hit) {
            const ws = sheetIn(wb0, hit)
            const addr = autoAddress(ws)
            return {
                ws, r: ws.Range(addr), addr, sheetName: sheetName(ws), auto: true,
                book: bookLabel(wb0), crossBook: !!t0.book && bookKey(wb0) !== bookKey(workbook()),
                hadBook: !!t0.book, explicitSheet: true
            }
        }
    }

    const t = parseTarget(raw, defaultSheet)
    // 带了 [簿名] 就切到那本；没带就还是当前活动簿 —— 不改变既有行为
    const wb = t.book ? bookByName(t.book) : workbook()
    // 按名字比：真实 WPS 的 Workbooks.Item(i) 返回新包装对象，对象比较恒为 false
    const crossBook = !!t.book && bookKey(wb) !== bookKey(workbook())
    /*
     * createSheet 之前一律报 created:true，哪怕表本来就存在。
     * 「新建了表」是会被模型写进答复、被事务用来判断回滚要不要删表的，
     * 报错了就是事实性错误 —— 这里先探一次是否真的不存在。
     */
    let existed = false
    let ws
    if (opt.createSheet) {
        try { existed = !!wb.Sheets.Item(t.sheetName) } catch { existed = false }
        ws = sheetOrCreateIn(wb, t.sheetName, true)
    } else {
        ws = sheetTolerantIn(t.sheetName, wb)
    }

    // 只给了表名、没给地址（"汇总!" 或 "汇总"）时按整张已用区域处理。
    // 之前直接把空串丢给 ws.Range('')，报「非法单元格地址: ""」——
    // 而模型把表名和地址拆错位时，这种写法相当常见。
    let addr = String(t.addr || '').trim()
    let auto = false
    if (!addr) {
        addr = autoAddress(ws)
        auto = true
    }

    // 整列/整行语法先展开成显式区域（性能，见 expandAxisAddr 注释）
    const expanded = expandAxisAddr(addr)
    if (expanded) addr = expanded

    /*
     * 越界地址要当场报错。
     *
     * `A1048577` 以前不报错，直接返回一个空区域 —— 用户以为「这一行是空的」，
     * 实际是行号已经超出工作表 1048576 行。读空和越界必须分得开。
     */
    const outOfBounds = addrOutOfBounds(addr)
    if (outOfBounds) {
        throw codedError('ERANGE', `地址越界：${addr}（${outOfBounds}）`, {
            hint: '工作表最大 1048576 行 × 16384 列（XFD）。请检查行号/列字母。'
        })
    }

    /*
     * 走到这里说明「表名」这条分支没命中：要么是地址，要么是个谁也不认识的名字。
     * 直接把它丢给 ws.Range() 会把宿主的原话抛出去（真机是「无法定位区域」，
     * 假环境甚至是「假对象不支持的地址」）—— 用户看不出到底是表名写错、
     * 地址少了个列号，还是定义名称不存在。这里统一换成能照着改的说法。
     */
    let r
    try {
        r = ws.Range(addr)
    } catch (e) {
        const names = (() => { try { return sheetNames(wb) } catch { return [] } })()
        /*
         * 「像表名」还是「像坏地址」不能只看有没有数字：
         * `Q1汇总`、`2026数据`、`Sheet 1` 都带数字，但它们显然更像表名，
         * 一律报「不像合法的单元格地址」只会让人去改地址，而问题在表名。
         */
        const hasCJK = /[\u4e00-\u9fa5]/.test(addr)
        const startsLikeCell = /^\$?[A-Za-z]{1,3}\$?\d+/.test(addr)
        const looksLikeSheet = !addr.includes('!') && (hasCJK || !startsLikeCell)
        throw codedError(looksLikeSheet ? 'ENOSHEET' : 'ERANGE',
            looksLikeSheet
                ? `找不到工作表「${addr}」—— 它也可能是写坏的地址`
                : `无法定位区域「${addr}」：不像合法的单元格地址`,
            {
                hint: (names.length ? `该簿有：${sheetListText(names, 12)}。` : '当前簿里读不到工作表清单。') +
                    `若「${addr}」是表名，写成 "${addr}!A1"；若是地址，要写成 A1、A1:C3、A:A 这类形式` +
                    '（列字母与行号都不能缺）。若是定义名称，先用 list_sheets 确认它存在。' +
                    `\n原始错误：${String(e && e.message || e)}`
            })
    }
    if (!r) throw codedError('ERANGE', `无法定位区域「${addr}」`, { hint: '请检查地址写法（A1 / A1:C3 / 表名!A1）。' })
    return {
        ws, r, addr, sheetName: sheetName(ws), auto, created: !!opt.createSheet && !!t.sheetName && !existed,
        book: bookLabel(wb), crossBook, hadBook: !!t.book, explicitSheet: !!t.sheetName
    }
}


/** 正则转义，用于把用户输入的字面文本当成模式。 */
export function escapeRe(s) {
    return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}


/**
 * 按实际数据区收缩边界：右边/下边没有内容的部分一律砍掉。
 * read / fill_formula / clipToUsed 共用，避免「这里裁了、那里没裁」。
 * @returns {object|null} 收缩后的边界；没有可收缩的返回 null
 */
export function shrinkToUsed(ws, b) {
    const used = usedBounds(ws)
    const row2 = Math.min(b.row2, Math.max(used.row2, b.row1))
    const col2 = Math.min(b.col2, Math.max(used.col2, b.col1))
    if (row2 >= b.row2 && col2 >= b.col2) return null
    return { ...b, row2, col2, rows: row2 - b.row1 + 1, cols: col2 - b.col1 + 1 }
}


/**
 * 区域内（含相交）的合并块。
 *
 * 拆表头/重排版式前必须先知道「A1 是不是跨列合并」——
 * 以前只有 read_format 能看，且一次只能问一个地址；7 张表体检时
 * 哪张有合并标题看不出来，只能逐表 read_format（7 次调用）。
 */
export function mergeAreasOf(ws, b) {
    const out = []
    let known = false
    if (Array.isArray(ws._merged)) {
        known = true
        for (const a of ws._merged) {
            const bb = addrBox(String(a))
            if (!bb) continue
            if (bb.col2 < b.col1 || bb.col1 > b.col2 || bb.row2 < b.row1 || bb.row1 > b.row2) continue
            out.push(String(a))
        }
        return { areas: [...new Set(out)].slice(0, 10), known }
    }
    try {
        const r = ws.Range(boxAddr(b))
        const mc = r.MergeCells
        if (mc === false) {
            // 整块区域确定无任何合并单元格：切忌对多格未合并区域调 r.MergeArea
            // （WPS/Excel COM 在未合并多格上会返回自身，误把整张表记成一个大合并块）
            known = true
        } else if (mc === true) {
            // 整块区域完全处于同一合并块内，取左上单格的 MergeArea 最稳妥
            known = true
            const topLeft = ws.Range(cellRef(b.row1, b.col1))
            const ma = topLeft.MergeArea || r.MergeArea
            if (ma && ma.Rows && ma.Columns && (Number(ma.Rows.Count) > 1 || Number(ma.Columns.Count) > 1)) {
                const a = String(ma.Address ? ma.Address() : boxAddr(b)).replace(/\$/g, '')
                if (a) out.push(a)
            }
        } else if (mc === null || mc === undefined) {
            // mc === null 表示区域内混有部分合并格；做有界单格探测避免卡死大表
            const totalCells = b.rows * b.cols
            if (mc === null && totalCells <= 4000) {
                known = true
                const seen = new Set()
                const maxRows = Math.min(b.rows, 200)
                const maxCols = Math.min(b.cols, 40)
                for (let dr = 0; dr < maxRows && out.length < 10; dr++) {
                    for (let dc = 0; dc < maxCols && out.length < 10; dc++) {
                        try {
                            const c = ws.Range(cellRef(b.row1 + dr, b.col1 + dc))
                            if (c.MergeCells === true) {
                                const ma = c.MergeArea
                                if (ma && ma.Rows && ma.Columns && (Number(ma.Rows.Count) > 1 || Number(ma.Columns.Count) > 1)) {
                                    const a = String(ma.Address ? ma.Address() : '').replace(/\$/g, '')
                                    if (a && !seen.has(a)) {
                                        seen.add(a)
                                        out.push(a)
                                    }
                                }
                            }
                        } catch { /* ignore */ }
                    }
                }
            } else if (b.rows === 1 && b.cols === 1) {
                // 单格兜底：兼容未实现 MergeCells 但实现了 MergeArea 的环境
                const ma = r.MergeArea
                if (ma && ma.Rows && ma.Columns) {
                    known = true
                    if (Number(ma.Rows.Count) > 1 || Number(ma.Columns.Count) > 1) {
                        const a = String(ma.Address ? ma.Address() : boxAddr(b)).replace(/\$/g, '')
                        if (a) out.push(a)
                    }
                }
            }
        }
    } catch { /* 版本不支持 MergeCells/MergeArea */ }
    return { areas: [...new Set(out)].slice(0, 10), known }
}


/**
 * 表格操作层的唯一出口。
 *
 * 这里就是清单本身：新增函数时只改这一处。
 * 早期下面还跟着一份 `export { ... }` 的同名清单，两处必须手工同步，
 * `profile` 就是这么被写重了一次（后一个键静默覆盖前一个，看不出来）。
 * 需要单个函数时从默认导出取：`sheetApi.cellRef`、`sheetApi.read`。
 */
/**
 * 一站式多表分析：逐表画像 → 落块 → 写后校验 → 一行摘要。
 *
 * 为什么把它做成一个工具，而不是让模型「profile + write + read」三步拼：
 *   21 张表 × 3 步 = 63 次调用，而轮次上限只有 50 —— 任务必然在中途被截断。
 *   这三步之间没有任何需要模型判断的地方（分组列、聚合口径、输出位置都已给定），
 *   拼成一次调用就能把 63 轮压到 1 轮。
 *
 * 输出位置：
 *   out:"J1"        → 每张表都写到 J1（默认写到数据区右侧第一个空列）
 *   out:"汇总!A1"   → 所有表堆到「汇总」一张表里，首列加表名
 *
 * @param {string[]} names 目标表
 * @param {object} opt groupBy/aggs/address/header/out/outSheet/sortBy/sortDir/topN/exclude/verify
 */
/* ================================================================== *
 * 口径定义（spec）
 *
 * 为什么需要：
 *   21 张表各写一块结果时，口径是「边算边手写」的：列名、聚合方式、单位、
 *   块结构散在 21 次调用里。等补做「各专业分析」时才发现口径对不上 ——
 *   同一列一处写「合计」、一处写「人数」，占比公式按文本算，返工 3 轮。
 *
 * 做法：把口径写成工作簿里的一张真实表 `_口径`（不是隐藏配置），
 *   一行一个口径：名称 / 版本 / 分组列 / 聚合 / 输出列 / 块模板 / 单位 / 说明。
 *   之后 analyze_sheet({spec:"去向结构"}) 和 write_range({spec:"…"}) 都引用它，
 *   只替换 {sheet}；写之前还会核对「实际表头 == 口径输出列」，漂移当场报出来。
 *
 * 存在工作簿里而不是内存：换窗口、会话压缩、隔天继续，口径都还在，
 * 而且用户自己能在表里看见、能改。
 * ================================================================== */
export const SPEC_SHEET = '_口径'

/**
 * 工作簿生命周期管理（新建临时工作簿 / 列出已打开工作簿 / 安全关闭）。
 * 供真机非破坏性冒烟测试与多工作簿编排使用。
 * @param {'list'|'new'|'create'|'close'} [action='list']
 * @param {object} [opt]
 * @param {string} [opt.name] 目标工作簿名（close 必传，防止误关用户当前文档）
 * @param {boolean} [opt.save=false] close 时是否保存（默认 false，绝不弹窗/误改磁盘）
 * @param {boolean} [opt.allowActive=false] 是否允许未传 name 时关闭活动工作簿
 */
export function manageWorkbook(action = 'list', opt = {}) {
    const a = app()
    const wbs = a.Workbooks
    const act = String(action || 'list').toLowerCase()

    const listOpen = () => {
        const list = []
        let activeName = null
        try { activeName = a.ActiveWorkbook ? String(a.ActiveWorkbook.Name || '') : null } catch { activeName = null }
        const n = wbs && Number.isFinite(Number(wbs.Count)) ? Number(wbs.Count) : 0
        for (let i = 1; i <= n; i++) {
            try {
                const wb = wbs.Item(i)
                if (!wb) continue
                list.push({
                    index: i,
                    name: String(wb.Name || ''),
                    saved: wb.Saved !== false,
                    active: !!(activeName && String(wb.Name || '') === activeName)
                })
            } catch { /* ignore */ }
        }
        return { count: list.length, activeWorkbook: activeName, workbooks: list }
    }

    if (act === 'list' || act === 'list_open') {
        return listOpen()
    }

    if (act === 'new' || act === 'create') {
        if (!wbs || typeof wbs.Add !== 'function') {
            throw codedError('EUNSUPPORTED', '当前宿主不支持 Workbooks.Add 新建工作簿')
        }
        const created = wbs.Add()
        const wb = created || a.ActiveWorkbook
        const name = wb ? String(wb.Name || '') : ''
        const sheets = []
        try {
            const sc = wb && wb.Sheets ? Number(wb.Sheets.Count || 0) : 0
            for (let i = 1; i <= sc; i++) {
                try { sheets.push(String(wb.Sheets.Item(i).Name || '')) } catch { /* ignore */ }
            }
        } catch { /* ignore */ }
        let activeSheet = ''
        try { activeSheet = wb && wb.ActiveSheet ? String(wb.ActiveSheet.Name || '') : (sheets[0] || '') } catch { activeSheet = sheets[0] || '' }
        return { action: 'new', name, activeSheet, sheets }
    }

    if (act === 'close') {
        const targetName = String(opt.name || '').trim()
        if (!targetName && !opt.allowActive) {
            throw codedError('EARGS', 'close 必须指定工作簿名 name（防止误关当前用户工作簿）', {
                hint: '请先通过 list 取得工作簿名，再传 { action: "close", name: "工作簿名", save: false }'
            })
        }
        let targetWb = null
        if (targetName) {
            const n = wbs && Number.isFinite(Number(wbs.Count)) ? Number(wbs.Count) : 0
            for (let i = 1; i <= n; i++) {
                try {
                    const candidate = wbs.Item(i)
                    if (candidate && sameBookName(String(candidate.Name || ''), targetName)) {
                        targetWb = candidate
                        break
                    }
                } catch { /* ignore */ }
            }
            if (!targetWb) {
                throw codedError('ENOENT', `找不到已打开的工作簿：「${targetName}」`, {
                    hint: `当前已打开：${listOpen().workbooks.map((x) => x.name).join('、') || '(无)'}`
                })
            }
        } else {
            targetWb = a.ActiveWorkbook
        }
        if (!targetWb || typeof targetWb.Close !== 'function') {
            throw codedError('EUNSUPPORTED', '当前宿主不支持 Workbook.Close 关闭工作簿')
        }
        const closedName = String(targetWb.Name || targetName)
        const save = opt.save === true
        targetWb.Close(save)
        return { action: 'close', name: closedName, saved: save, closed: true }
    }

    throw codedError('EARGS', `未知的 manageWorkbook action：「${action}」`, {
        hint: '可用值：list / new / close'
    })
}
