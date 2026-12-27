/**
 * analyze.js —— 多表口径与一站式分析
 *
 * _口径 表的定义与读取（defineSpec / listSpecs / getSpec）以及多表批量分析（analyzeSheets）。
 */
import { overlappingBlocks } from '../blocks.js'
import {
    BACKUP_PREFIX, SPEC_SHEET, addrBox, ambiguousSheets, attachBook, bookByName, bookKey, bookLabel, books, cellRef, codedError, numToCol, parseTarget, range, readMatrix, sheet, sheetIn, sheetListText, sheetName, sheetNames, splitBookSheet, usedBounds, workbook
} from './base.js'
import {
    find, read
} from './read.js'
import {
    groupSummary
} from './profile.js'
import {
    backupSourceOf, write
} from './write.js'

const SPEC_HEAD = [
    '名称', '版本', '分组列', '聚合', '输出列', '块模板', '单位', '说明', '更新时间',
    '区域', '表头行', '输出位置'
]

const SPEC_LIMIT = 200


const AGG_LABEL_PREFIX = { sum: '合计', avg: '平均', min: '最小', max: '最大' }


/** 与 groupSummary 的默认别名保持同一套口径，避免「定义时叫 A、算出来叫 B」。 */
function specAggLabel(a) {
    const fn = String((a && a.fn) || 'count').toLowerCase()
    const col = String((a && (a.column ?? a.col)) || '').trim()
    if (a && (a.as || a.name)) return String(a.as || a.name).trim()
    if (fn === 'count') return '行数'
    if (fn === 'counta') return `${col}非空`
    return `${AGG_LABEL_PREFIX[fn] || fn}${col}`
}


function specDefaultColumns(groupBy, aggs) {
    const keys = Array.isArray(groupBy) ? groupBy : [groupBy]
    return [...keys.map(String), ...(aggs || []).map(specAggLabel)]
}


/**
 * 读 `_口径` 里的全部定义。
 *
 * 表不存在、为空、某一行 JSON 坏掉都不抛错 —— 口径表是辅助设施，
 * 不该因为它坏了就让主流程（分析/写入）整个失败。
 */
/**
 * 读一份口径表。
 *
 * `book` 允许指到别的簿：多簿协同里口径常常集中定义在一本「总表」上，
 * 各专业分簿只引用。只读当前簿会导致「口径明明定义了，换本簿就找不到」。
 */
function loadSpecs(book) {
    let rows
    try {
        const r = read(attachBook(`${SPEC_SHEET}!A1:L${SPEC_LIMIT}`, book), { maxRows: SPEC_LIMIT, noBudget: true })
        rows = r.values || []
    } catch {
        return []
    }
    if (!rows.length) return []
    const head = (rows[0] || []).map((h) => String(h ?? '').trim())
    const idx = (name, fallback) => {
        const i = head.indexOf(name)
        return i >= 0 ? i : fallback
    }
    const iName = idx('名称', 0)
    const iVer = idx('版本', 1)
    const iGroup = idx('分组列', 2)
    const iAggs = idx('聚合', 3)
    const iCols = idx('输出列', 4)
    const iBlock = idx('块模板', 5)
    const iUnit = idx('单位', 6)
    const iNote = idx('说明', 7)
    const iAt = idx('更新时间', 8)
    const iAddr = idx('区域', 9)
    const iHeader = idx('表头行', 10)
    const iOut = idx('输出位置', 11)
    const parse = (v, dflt) => {
        if (v === null || v === undefined || v === '') return dflt
        if (typeof v !== 'string') return v
        const t = v.trim()
        if (!t.startsWith('[') && !t.startsWith('{')) return v
        try { return JSON.parse(t) } catch { return dflt }
    }
    const out = []
    for (let i = 1; i < rows.length; i++) {
        const row = rows[i] || []
        const name = String(row[iName] ?? '').trim()
        if (!name) continue
        const parsedCols = parse(row[iCols], null)
        const parsedBlock = parse(row[iBlock], null)
        const derivedColumns = (Array.isArray(parsedBlock) && Array.isArray(parsedBlock[0]) && Array.isArray(parsedCols))
            ? parsedBlock[0].slice(parsedCols.length).map((x) => String(x ?? '').trim()).filter(Boolean)
            : []
        out.push({
            name,
            version: Number(row[iVer]) || 1,
            groupBy: parse(row[iGroup], null),
            aggs: parse(row[iAggs], []),
            columns: parsedCols,
            block: parsedBlock,
            ...(derivedColumns.length ? { derivedColumns } : {}),
            unit: String(row[iUnit] ?? '').trim() || undefined,
            note: String(row[iNote] ?? '').trim() || undefined,
            updatedAt: String(row[iAt] ?? '').trim() || undefined,
            address: String(row[iAddr] ?? '').trim() || undefined,
            /* 表头行允许 1 / 2 / "auto"，所以不能直接 Number() */
            ...(book ? { book: String(book) } : {}),
            header: (() => {
                const v = row[iHeader]
                if (v === null || v === undefined || String(v).trim() === '') return undefined
                if (typeof v === 'number') return v
                const s = String(v).trim()
                if (s.toLowerCase() === 'auto') return 'auto'
                if (/^\d+$/.test(s)) return Number(s)
                return undefined
            })(),
            out: String(row[iOut] ?? '').trim() || undefined,
            row: i + 1
        })
    }
    return out
}


/**
 * 找一份口径。
 *
 * 名称支持两种写法：
 *   · `"去向结构"`         —— 先找当前簿，再找其他已打开的簿（唯一定位才采用）
 *   · `"[总表.xlsx]去向结构"` —— 显式指定簿，多簿同名口径时用这个
 *
 * 多簿场景下「当前簿没有、另一本有」是常态；直接报「找不到」会让人以为
 * 口径丢了，实际是它在另一本文件里。唯一定位时采用并回报 specFrom，
 * 多于一本有时明确报歧义 —— 猜一本可能把别的专业口径套错。
 */
/**
 * 所有打开簿的口径索引（4 秒缓存）。
 *
 * 只用来回答「别的簿里有没有同名口径」：这是「当前簿命中就静默使用」
 * 之外唯一的风险点 —— 另一本里可能放着一份更新的定义。
 * 逐次全量扫代价太高，缓存 4 秒；defineSpec 之后立即失效。
 */
let _specIndexCache = { at: 0, map: null }

function specIndexAll() {
    if (_specIndexCache.map && Date.now() - _specIndexCache.at < 4000) return _specIndexCache.map
    const map = new Map()
    try {
        const active = workbook()
        for (const b of books()) {
            const label = bookLabel(b)
            if (!label) continue
            const isActive = bookKey(b) === bookKey(active)
            for (const sp of loadSpecs(isActive ? undefined : label)) {
                map.set(`${label}::${sp.name}`, { ...sp, book: label, active: isActive })
            }
        }
    } catch { /* 单簿环境 */ }
    _specIndexCache = { at: Date.now(), map }
    return map
}


export function getSpec(name) {
    const raw = String(name || '').trim()
    const ref = splitBookSheet(raw)
    const wanted = ref.sheet || raw
    const notFound = (where) => codedError('ENOENT',
        `找不到口径「${wanted}」${where ? `（工作簿 ${where}）` : ''}`, {
        hint: '用 spec({action:"list"}) 看有哪些口径（传 book:"*" 可看所有打开的工作簿）。'
    })

    if (ref.book) {
        /*
         * 回报里的 book 用「实际打开的簿名」，不是用户写进来的简写。
         * `spec({action:"get", name:"去向", book:"学院A"})` 若原样回 book:"学院A"，
         * 上层拿它去和 read_range 的 book:"学院A.xlsx" 比对会不相等，
         * 从而误判「口径和数据的簿不是同一本」—— 明明就是同一本。
         */
        const actual = (() => {
            try { return bookLabel(bookByName(ref.book)) || ref.book } catch { return ref.book }
        })()
        const hit = loadSpecs(actual).find((s) => s.name === wanted)
        if (hit) return { ...hit, book: actual, specFrom: actual }
        throw notFound(actual)
    }

    const local = loadSpecs().find((s) => s.name === wanted)
    if (local) {
        /*
         * 当前簿命中就用它，但要看一眼别的簿有没有同名定义。
         * 版本/列名/分组不一致时必须说 —— 否则「这套口径怎么和隔壁专业不一样」
         * 只能靠人肉发现，而结果本身是算得出来的、看起来完全正常。
         */
        const others = [...specIndexAll().values()]
            .filter((x) => x.name === wanted && !x.active)
            .map((x) => ({
                book: x.book, version: x.version,
                same: x.version === local.version &&
                    JSON.stringify(x.columns || null) === JSON.stringify(local.columns || null) &&
                    JSON.stringify(x.groupBy || null) === JSON.stringify(local.groupBy || null)
            }))
        const diff = others.filter((x) => !x.same)
        if (!diff.length) return local
        return {
            ...local,
            otherCopies: others.map((x) => `${x.book} v${x.version}${x.same ? '（一致）' : ''}`),
            otherCopiesNote: `口径「${wanted}」在别的簿里也有定义：${diff.map((x) => `${x.book} v${x.version}`).join('、')}。` +
                `本次用的是当前簿的 v${local.version}；要换那本就写 [${diff[0].book}]${wanted}。`
        }
    }

    /*
     * 其他簿里找。只做「唯一定位」：两本簿都有同名口径时不能替用户选 ——
     * 选错就是把 A 学院的口径套到 B 学院的数据上，而结果看起来完全正常。
     */
    const hits = []
    try {
        for (const b of books()) {
            const label = bookLabel(b)
            if (!label || bookKey(b) === bookKey(workbook())) continue
            const hit = loadSpecs(label).find((s) => s.name === wanted)
            if (hit) hits.push({ ...hit, book: label })
        }
    } catch { /* 单簿环境 */ }
    if (hits.length === 1) {
        return { ...hits[0], specFrom: hits[0].book }
    }
    if (hits.length > 1) {
        throw codedError('EAMBIG', `口径「${wanted}」在 ${hits.length} 本工作簿里都有定义`, {
            hint: `分别是：${hits.map((h) => h.book).join('、')}。` +
                `写 [${hits[0].book}]${wanted} 指定用哪一本，不要让它自己猜。`
        })
    }
    throw notFound('')
}


export function listSpecs(opt = {}) {
    const bookArg = String((opt && opt.book) || '').trim()
    /*
     * book:"*" = 跨簿总览。
     *
     * 多簿协同里最常问的是「这个口径在哪本簿定的、各簿版本一致吗」。
     * 逐本查要 N 次调用，这里一次列全，并标出同名不同版本。
     */
    if (bookArg === '*') {
        const out = []
        try {
            for (const b of books()) {
                const label = bookLabel(b)
                if (!label) continue
                for (const s of loadSpecs(label)) {
                    out.push({
                        book: label, name: s.name, version: s.version,
                        /* 冲突要比内容，不是只比版本号 —— 见下面 sig 的说明 */
                        sig: JSON.stringify([s.groupBy || null, s.aggs || [], s.columns || []])
                    })
                }
            }
        } catch { /* 单簿 */ }
        const byName = new Map()
        for (const x of out) {
            const arr = byName.get(x.name) || []
            arr.push(x)
            byName.set(x.name, arr)
        }
        /*
         * 冲突判据：版本号不同 **或** 内容指纹不同。
         * 两本簿各 define 一次同名口径（都叫 v1），一个按「状态」一个按「姓名」——
         * 只比版本号会认为「一致」，而这正是最该被点出来的一种漂移。
         */
        const conflicts = [...byName.entries()]
            .filter(([, arr]) => new Set(arr.map((x) => x.version)).size > 1 ||
                new Set(arr.map((x) => x.sig)).size > 1)
            .map(([n, arr]) => `${n}（${arr.map((x) => `${x.book} v${x.version}`).join('、')}）`)
        return {
            allBooks: true,
            books: [...new Set(out.map((x) => x.book))],
            total: out.length,
            specs: out.map(({ sig, ...x }) => x),
            ...(conflicts.length ? {
                versionConflicts: conflicts,
                versionNote: '同名口径在不同簿里版本不一致。引用时用 [簿]口径名 指定，' +
                    '否则「唯一定位」的规则在两边都定义了同名口径时会直接报歧义。'
            } : {}),
            ...(out.length ? {} : { note: '所有打开的工作簿里都还没有口径。' })
        }
    }
    const all = loadSpecs(bookArg || undefined)
    /* 同名多行（复制粘贴造成）时，define 只会更新第一行，另一行会一直陈旧 —— 点名 */
    const names = all.map((s) => s.name)
    const dup = [...new Set(names.filter((n, i) => names.indexOf(n) !== i))]
    return {
        ...(bookArg ? { book: bookArg } : {}),
        sheet: SPEC_SHEET,
        total: all.length,
        ...(dup.length ? {
            duplicates: dup,
            duplicateNote: `这些口径名有重复行：${dup.join('、')}。define 只更新第一行，其余会一直保留旧定义 —— ` +
                '删掉多余的行再改，别让两行同时存在。'
        } : {}),
        specs: all.map((s) => ({
            name: s.name,
            version: s.version,
            groupBy: Array.isArray(s.groupBy) ? s.groupBy.join('+') : s.groupBy,
            aggs: (s.aggs || []).map((a) => `${a.fn || 'count'}(${a.column ?? ''})${a.as ? `→${a.as}` : ''}`),
            columns: s.columns || specDefaultColumns(s.groupBy, s.aggs),
            ...(s.unit ? { unit: s.unit } : {}),
            ...(s.address ? { address: s.address } : {}),
            ...(s.header !== undefined ? { header: s.header } : {}),
            ...(s.out ? { out: s.out } : {}),
            ...(s.block ? { blockRows: s.block.length, blockCols: Math.max(...s.block.map((r) => (Array.isArray(r) ? r.length : 0))) } : {}),
            ...(s.note ? { note: s.note } : {}),
            ...(s.updatedAt ? { updatedAt: s.updatedAt } : {}),
            cell: `${SPEC_SHEET}!A${s.row}`
        })),
        ...(all.length ? {} : { note: `还没有定义口径。用 spec({action:"define", …}) 建第一个，之后 analyze_sheet({spec:"名称"}) 直接引用。` })
    }
}


/**
 * 定义/更新一个口径。
 *
 * 校验的是「能不能被复用」，不是「能不能写进去」：
 *   · groupBy 必填（否则引用时无从分组）
 *   · aggs 的 fn 必须是支持的几种（拼错会在 21 张表上各失败一次）
 *   · block 给了就必须和「输出列」逐列一致（块结构和口径不一致，就是漂移的起点）
 */
/**
 * 保证 `_口径` 的表头包含全部口径列，并返回**实际列序**。
 *
 * 两种真实情况：
 *   ① 表是旧版本建的，只有前 9 列（新增的「区域/表头行/输出位置」还没列），
 *      直接按 12 列写会把新字段丢掉 —— 必须先把表头补齐；
 *   ② 用户手工调整过列序 —— 按他们的顺序写，不能写死 A..L。
 * 补列只往右侧空位写，不覆盖任何已有表头。
 */
function ensureSpecHeader(book) {
    let head = []
    try {
        const probe = read(attachBook(`${SPEC_SHEET}!A1:Z1`, book), { maxRows: 1 })
        head = ((probe.values && probe.values[0]) || []).map((x) => String(x ?? '').trim())
    } catch { head = [] }
    const nonEmpty = head.filter(Boolean)
    if (!nonEmpty.length) {
        try { write(attachBook(`${SPEC_SHEET}!A1`, book), [SPEC_HEAD], { createSheet: true, noBlockRecord: true }) } catch { /* 下面重读 */ }
    } else {
        const missing = SPEC_HEAD.filter((h) => !head.includes(h))
        /*
         * 从「最后一个非空表头」的右边开始找空位。
         * readMatrix 会把行补齐到区域宽度（A1:Z1 → 26 个 null），
         * 直接用 head.length 会从 AA 列开始写，补了等于没补。
         */
        let cursor = head.reduce((last, h, i) => (String(h ?? '').trim() ? i : last), -1) + 1
        for (const h of missing) {
            let pos = cursor
            while (pos < 26 && String(head[pos] ?? '').trim() !== '') pos++
            try { write(attachBook(`${SPEC_SHEET}!${numToCol(pos + 1)}1`, book), [[h]], { noBlockRecord: true }) } catch { /* 单列失败就跳过 */ }
            while (head.length <= pos) head.push('')
            head[pos] = h
            cursor = pos + 1
        }
    }
    try {
        const probe = read(attachBook(`${SPEC_SHEET}!A1:Z1`, book), { maxRows: 1 })
        const final = ((probe.values && probe.values[0]) || []).map((x) => String(x ?? '').trim())
        if (final.some(Boolean)) return final
    } catch { /* 落到默认列序 */ }
    return SPEC_HEAD
}


export function defineSpec(name, spec = {}) {
    /* 模型会把对象序列化成字符串传（和 groupBy、二维数组一个毛病）—— 能还原就还原 */
    if (typeof spec === 'string') {
        const t = spec.trim()
        if (t.startsWith('{') || t.startsWith('[')) {
            try { spec = JSON.parse(t) } catch { /* 下面按缺字段报错 */ }
        }
    }
    if (!spec || typeof spec !== 'object' || Array.isArray(spec)) spec = {}
    /*
     * 名称可带簿前缀：`"[总表.xlsx]去向结构"` 表示把口径写进那本簿。
     * 多簿协同里口径常集中放在一本总表上，分簿只读 —— 只写当前簿等于每次都要切文件。
     */
    const nameRef = splitBookSheet(String(name || spec.name || ''))
    const specBook = nameRef.book
    const cleanName = String(nameRef.sheet || '').trim()
    if (!cleanName) {
        throw codedError('EARGS', '口径名不能为空', { hint: '如 spec({action:"define", name:"去向结构", spec:{groupBy:"去向"}})。' })
    }
    const groupByRaw = spec.groupBy
    const groupBy = Array.isArray(groupByRaw) ? groupByRaw.map(String) : (groupByRaw ? [String(groupByRaw)] : null)
    if (!groupBy || !groupBy.length) {
        throw codedError('EARGS', `口径「${cleanName}」缺少 groupBy`, {
            hint: 'groupBy 决定「按哪一列分组」，是口径的核心。如 groupBy:"去向" 或 ["学院","专业"]。'
        })
    }
    const aggs = Array.isArray(spec.aggs) ? spec.aggs : []
    for (const a of aggs) {
        const fn = String((a && a.fn) || 'count').toLowerCase()
        if (!['count', 'counta', 'sum', 'avg', 'min', 'max'].includes(fn)) {
            throw codedError('EARGS', `口径「${cleanName}」里有不支持的聚合：${fn}`, {
                hint: '可用：count、counta、sum、avg、min、max。'
            })
        }
    }
    const columns = Array.isArray(spec.columns) && spec.columns.length
        ? spec.columns.map(String)
        : specDefaultColumns(groupBy, aggs)
    if (columns.length !== groupBy.length + aggs.length) {
        throw codedError('EARGS', `口径「${cleanName}」的输出列有 ${columns.length} 个，` +
            `但分组 ${groupBy.length} + 聚合 ${aggs.length} = ${groupBy.length + aggs.length} 个`, {
            hint: `输出列要逐列对应：${specDefaultColumns(groupBy, aggs).join('、')}。`
        })
    }
    let block = null
    let derivedColumns = []
    if (Array.isArray(spec.block) && spec.block.length) {
        block = spec.block.map((r) => (Array.isArray(r) ? r : [r]))
        const head = block[0].map((x) => String(x ?? '').trim())
        /*
         * 块模板的前 N 列必须与「分组列 + 聚合列」逐个相同；后面允许跟派生列
         * （占比、排名、备注）—— 那正是块结构的意义，但不能改掉口径列。
         */
        const samePrefix = columns.every((c, i) => head[i] === c)
        if (!samePrefix) {
            throw codedError('EARGS', `口径「${cleanName}」的块模板前 ${columns.length} 列与输出列不一致`, {
                hint: `块模板首行：${head.join('、') || '（空）'}；输出列：${columns.join('、')}。` +
                    '块结构属于口径的一部分，口径列必须同名同序（派生列可以追加在后面）。'
            })
        }
        derivedColumns = head.slice(columns.length).filter(Boolean)
    }

    const existing = loadSpecs(specBook || undefined).find((s) => s.name === cleanName)
    /*
     * 没传 block 就沿用上一版的块模板。
     *
     * 真实用法：先 define 一份带 block 的口径，之后只改聚合再 define 一次
     * （很自然 —— 只想调算法，没想动块）。以前 block 直接变成 null，
     * 旧模板当场消失：`write_range({spec})` 报「没有块模板」，而 `_口径`
     * 只留一行，回滚都找不回来。要显式清空请传 block:[]。
     */
    let keptBlock = false
    if (!Array.isArray(spec.block) && existing && Array.isArray(existing.block) && existing.block.length) {
        block = existing.block
        derivedColumns = Array.isArray(existing.derivedColumns) ? existing.derivedColumns : []
        keptBlock = true
    }
    /*
     * 内容一字未改就别升版本。
     *
     * 重试一次、隔天再补一次都会走到 define，版本从 v1 涨到 v3；
     * `spec list book:"*"` 又按版本号报冲突 —— 最后「哪版才是真的变了」
     * 完全看不出来。内容相同就返回 unchanged，版本不动。
     */
    const norm = (v) => JSON.stringify(v === undefined ? null : v)
    const sameContent = !!existing &&
        norm(existing.groupBy) === norm(groupBy) &&
        norm(existing.aggs) === norm(aggs) &&
        norm(existing.columns) === norm(columns) &&
        norm(existing.block) === norm(block) &&
        norm(existing.derivedColumns || []) === norm(derivedColumns || []) &&
        String(existing.unit || '') === String(spec.unit || '') &&
        String(existing.note || '') === String(spec.note || spec.description || '') &&
        String(existing.address || '') === String(spec.address || '') &&
        String(existing.header === undefined || existing.header === null ? '' : existing.header) ===
            String(spec.header === undefined || spec.header === null ? '' : spec.header) &&
        String(existing.out || '') === String(spec.out || '')
    if (sameContent) {
        return {
            ok: true,
            ...(specBook ? { book: specBook } : {}),
            action: 'unchanged',
            name: cleanName,
            version: existing.version,
            storedAt: `${SPEC_SHEET}!A${existing.row}:L${existing.row}`,
            note: `口径「${cleanName}」v${existing.version} 内容未变，没有升版本、也没有重写。` +
                '要改结构就传新的 groupBy/columns/aggs/block。'
        }
    }
    const version = existing ? existing.version + 1 : 1
    const now = new Date()
    const p = (n) => String(n).padStart(2, '0')
    const stampText = `${now.getFullYear()}-${p(now.getMonth() + 1)}-${p(now.getDate())} ${p(now.getHours())}:${p(now.getMinutes())}`
    const values = {
        名称: cleanName,
        版本: version,
        分组列: JSON.stringify(groupBy),
        聚合: JSON.stringify(aggs),
        输出列: JSON.stringify(columns),
        块模板: block ? JSON.stringify(block) : '',
        单位: String(spec.unit || ''),
        说明: String(spec.note || spec.description || ''),
        更新时间: stampText,
        区域: String(spec.address || ''),
        表头行: spec.header === undefined || spec.header === null ? '' : spec.header,
        输出位置: String(spec.out || '')
    }
    /*
     * 目标行：已有就原地更新，否则接在「已用区域的下一行」。
     *
     * 不能写成 `已定义条数 + 2` —— 用户手工删过行、中间留空行时，
     * 那个算法会算出已经存在的那一行，把别人的口径覆盖掉。
     */
    let targetRow = existing ? existing.row : 0
    if (!targetRow) {
        let last = 0
        try { last = usedBounds(range(attachBook(`${SPEC_SHEET}!A1`, specBook)).ws).row2 } catch { last = 0 }
        targetRow = Math.max(2, last + 1)
    }
    /*
     * 按表头实际列序写：用户可能调整过 `_口径` 的列顺序，或这张表是旧版本建的
     * （少了新增列）。固定 A..L 顺序写会在那种表上把「单位」写进「说明」列，
     * 而且看不出来。ensureSpecHeader 会先补齐缺的列再给出真实顺序。
     */
    const order = ensureSpecHeader(specBook || undefined)
    const row = order.map((h) => (SPEC_HEAD.includes(h) && values[h] !== undefined ? values[h] : ''))
    write(attachBook(`${SPEC_SHEET}!A${targetRow}`, specBook), [row], { createSheet: true, noBlockRecord: true })
    /* 口径变了，跨簿索引立刻作废，别让下一次引用读到旧版本 */
    _specIndexCache = { at: 0, map: null }
    /*
     * 范围按「最后一个非空表头」算，不是 order.length。
     * readMatrix 会把 A1:Z1 补齐成 26 个空串，直接数长度会回报成 A2:Z2 ——
     * 看起来像写了 26 列，实际只有 12 列，用户核对时会以为写错了位置。
     */
    const lastIdx = order.reduce((last, h, i) => (String(h ?? '').trim() ? i : last), -1)
    const lastCol = numToCol(Math.max(1, lastIdx + 1))
    return {
        ok: true,
        ...(specBook ? { book: specBook } : {}),
        action: existing ? 'updated' : 'created',
        name: cleanName,
        version,
        spec: {
            groupBy, aggs, columns,
            ...(block ? { block } : {}),
            ...(derivedColumns.length ? { derivedColumns } : {}),
            ...(spec.unit ? { unit: String(spec.unit) } : {}),
            ...(spec.note ? { note: String(spec.note) } : {}),
            ...(spec.address ? { address: String(spec.address) } : {}),
            ...(spec.header !== undefined && spec.header !== null ? { header: spec.header } : {}),
            ...(spec.out ? { out: String(spec.out) } : {})
        },
        storedAt: `${SPEC_SHEET}!A${targetRow}:${lastCol}${targetRow}`,
        ...(keptBlock ? {
            blockKept: true,
            blockKeptNote: '本次没有传 block，已沿用上一版的块模板（要清空请显式传 block:[]）。'
        } : {}),
        note: `口径「${cleanName}」v${version} 已写入工作簿的「${SPEC_SHEET}」表。` +
            '之后 analyze_sheet({spec:"' + cleanName + '"}) 与 write_range({spec:"' + cleanName + '"}) 都引用这份定义，' +
            '不要再手写列名/聚合 —— 那正是口径漂移的来源。'
    }
}


/**
 * 把口径铺进 analyzeSheets 的参数：显式参数优先，缺的从口径补。
 * @returns {{opt:object, spec:object|null}}
 */
function withSpec(opt) {
    if (!opt.spec) return { opt, spec: null }
    const rawSpec = String(opt.spec).trim()
    /*
     * book 指定的簿里有同名口径时，优先用那一份。
     *
     * `analyze_sheet({sheets:["行管"], book:"学院A", spec:"去向结构"})` 的直觉是
     * 「用学院A 的口径算学院A 的表」。以前一律 getSpec 从**活动簿**取：
     * 总表与学院A 各有同名口径（分组列不同）时，会拿总表那份去算学院A 的数据，
     * 报「找不到列」或算出一套口径不同的结果 —— 而回报里 specFrom 也不写清楚。
     * 目标簿没有该口径时仍走原逻辑（当前簿 → 唯一别簿 → 歧义报错）。
     */
    let ref = rawSpec
    const bookArg = String(opt.book === null || opt.book === undefined ? '' : opt.book).trim()
    if (bookArg && rawSpec && !rawSpec.startsWith('[')) {
        try {
            const label = bookLabel(bookByName(bookArg))
            if (label && loadSpecs(label).some((s) => s.name === rawSpec)) {
                ref = attachBook(rawSpec, label)
            }
        } catch { /* 簿名不认就按原名查，getSpec 自己会给候选 */ }
    }
    const sp = getSpec(ref)
    const merged = {
        ...opt,
        groupBy: opt.groupBy !== undefined ? opt.groupBy : sp.groupBy,
        aggs: opt.aggs !== undefined ? opt.aggs : sp.aggs,
        /* 区域/表头/输出位置也是口径的一部分：少传一次就少漂移一次 */
        ...(opt.address === undefined && sp.address ? { address: sp.address } : {}),
        ...(opt.header === undefined && sp.header !== undefined ? { header: sp.header } : {}),
        ...(opt.out === undefined && sp.out ? { out: sp.out } : {})
    }
    return { opt: merged, spec: sp }
}


/**
 * 一段结果的头行是否和口径的输出列一致。
 * 不一致不算失败（数据已经写进去了），但要当场报出来 —— 这就是「漂移」。
 */
function specDriftOf(head, sp) {
    if (!sp || !Array.isArray(sp.columns) || !sp.columns.length) return null
    const actual = (head || []).map((h) => String(h ?? '').trim())
    /* 只比口径列（前 N 列）；块尾的派生列（占比/排名）不算漂移 */
    const prefix = actual.slice(0, sp.columns.length)
    if (prefix.length === sp.columns.length && prefix.every((h, i) => h === sp.columns[i])) return null
    return { expected: sp.columns, actual: prefix }
}


export function analyzeSheets(names, rawOpt = {}) {
    /* 口径先落地：groupBy/aggs/out 缺哪个补哪个，显式参数永远优先 */
    const { opt, spec } = withSpec(rawOpt)
    const list = (Array.isArray(names) ? names : [names])
        .map((s) => String(s === null || s === undefined ? '' : s).trim())
        .filter(Boolean)
    if (!list.length) {
        throw codedError('EARGS', '需要 sheets：要分析哪些表', {
            hint: '如 sheets:["行管","环工","环科"]；单表也要写成数组或用 address。'
        })
    }
    /*
     * 备份表不能参与分析。
     * analyze_sheet 会把结果块写到目标表上（默认 J1）——
     * 对 _备份_ 表跑一次，备份就被"分析结果"污染，再也不能原样还原了。
     */
    const backupHits = list.filter((n) => n.startsWith(BACKUP_PREFIX))
    if (backupHits.length) {
        throw codedError('EBACKUPSHEET', `「${backupHits.join('、')}」是自动备份表，不能拿来分析`, {
            hint: `备份要原样保留才能还原。分析请用原表：${backupHits.map((n) => backupSourceOf(n)).join('、')}；` +
                `要把某张备份还原回原表，用 restore_backup({backup:"${backupHits[0]}"})。`
        })
    }
    if (!opt.groupBy) {
        throw codedError('EARGS', 'analyze_sheet 需要 groupBy（按哪一列分组）', {
            hint: spec
                ? `口径「${spec.name}」里没有 groupBy —— 用 spec({action:"define"}) 补上，或这次直接传 groupBy。`
                : '如 groupBy:"去向"；要一次分多列传数组 ["学院","专业"]。'
        })
    }

    /*
     * 输出目标解析。
     * out 里带 ! 就是「堆到一张汇总表」，不带就是「每张表各写一块」。
     * 两种都是常见需求：前者给一张总表，后者保持各表自解释。
     */
    const outRaw = String(opt.out || '').trim()
    let outSheet = String(opt.outSheet || '').trim()
    let outAddr = ''
    let outBook = ''
    if (outRaw) {
        if (outRaw.includes('!')) {
            /*
             * 用 parseTarget 而不是手工切 '!'：out 也可能带 [簿] 前缀。
             * 手切会把 `[总表.xlsx]汇总` 整串当表名，拼回去时虽偶尔能对上，
             * 但回报的 out 字段无法结构化核对，且与 book 参数完全不联动。
             */
            const pt = parseTarget(outRaw)
            outBook = pt.book || ''
            outSheet = pt.sheetName || outSheet
            outAddr = pt.addr || ''
        } else {
            outAddr = outRaw
        }
    }
    /*
     * 汇总表落在哪本簿：out 显式写了 [簿] 就用它，否则跟随 book（数据簿）——
     * 在下面的 stack 写入处按 `outBook || bookArg` 决定，这里只解析出 outBook。
     */
    const stack = !!outSheet
    const verifyOn = opt.verify !== false
    /*
     * 跨簿分析：book 让「同一批表分布在几本簿里」只写一个参数。
     * sheets 里各自带 `[簿]` 的以它为准，两者可以混用。
     */
    const bookArg = String(opt.book === null || opt.book === undefined ? '' : opt.book).trim()
    /*
     * 簿名写错不能静默回落到活动簿。
     * 以前 catch 之后 wb = workbook()：`analyze_sheet({book:"不存在的.xlsx"})`
     * 会拿活动簿的表名去分析，报「找不到列」或算出一份看着正常的结果 ——
     * 用户以为分析的是那本簿。直接让 bookByName 的 EBADBOOK 抛出去。
     */
    const wb = bookArg ? bookByName(bookArg) : workbook()
    const avail = sheetNames(wb)
    /* 裸表名在多本簿里都有时，一次点名（逐表判断会漏，见 ambiguousSheets 注释） */
    const ambiguous = ambiguousSheets(list, bookArg)
    /*
     * address 带了表名（"行管!A1:G244"）时只取地址部分。
     * 模型经常把单表的完整地址直接套到多表上 —— 与其拼出「行管!行管!A1」再报错，
     * 不如按直觉处理：每张表都用这同一个区域。
     */
    const rawAddrInSheet = String(opt.address || '').trim()
    const addrInSheet = rawAddrInSheet.includes('!') ? rawAddrInSheet.split('!').pop().trim() : rawAddrInSheet
    /*
     * address 里的「簿!表」在套到多张表时必然被丢弃 —— 必须说出来。
     *
     * 口径里写 `address:"[总表.xlsx]汇总!A1:B2"` 是「这份口径是在总表汇总上定的」，
     * 但 analyze 会把它当「每张目标表都用 A1:B2」。用户看到的报错是
     * 「找不到列 X，C 列被地址切掉了 → 把 address 改成 A1:B2」——
     * 而 address 本来就是 A1:B2，真正的问题（那段区域属于另一张表）一个字没提，
     * 于是会连着改三轮地址。
     */
    let addrIgnored = null
    if (rawAddrInSheet.includes('!')) {
        const pt0 = parseTarget(rawAddrInSheet)
        const parts = []
        if (pt0.book) parts.push(`簿「${pt0.book}」`)
        if (pt0.sheetName) parts.push(`表「${pt0.sheetName}」`)
        if (parts.length) {
            addrIgnored = {
                from: rawAddrInSheet,
                ignored: parts.join(' 和 '),
                used: addrInSheet,
                note: `地址 ${rawAddrInSheet} 里的${parts.join(' 和 ')}已被忽略，` +
                    `每张目标表只用了区域「${addrInSheet}」。` +
                    '如果这段区域本来属于另一张表，换口径或在本次显式传 address。'
            }
        }
    }

    const results = []
    const failed = []
    const lines = []
    const stackRows = []
    const specDrifts = []
    let stackHead = null
    let totalRows = 0
    let totalGroups = 0
    let overwrittenTotal = 0
    let firstTable = null
    let groupHead = null
    const MAX_STACK = 5000

    for (const [k, name] of list.entries()) {
        const where = attachBook(name, bookArg)
        const split = splitBookSheet(where)
        /* 和 broadcast 同理：sheets 项里自带的区域优先于统一 address */
        const sheetRef = `${split.book ? `[${split.book}]` : ''}${split.sheet}`
        let addrFor = split.addr || addrInSheet
        /*
         * 默认区域要排除「本工具写过的块」。
         *
         * 标准打法是：数据在 A:D，分析块写右侧 R1:T4；下一轮不传 address 再分析，
         * 整表区域就把上一轮的结果块也当成了数据 —— 行数虚增、多出一个（空）组，
         * 而 ok/verifyOk 全是 true。这里把「块的最左列」当作右边界，只取左侧数据区；
         * 块从 A 列起（无法区分）时不裁，宁可原样交给调用方。
         */
        let regionTrim = null
        if (!addrFor) {
            try {
                const oneWb = split.book ? bookByName(split.book) : wb
                const label = bookLabel(oneWb)
                const ws1 = sheetIn(oneWb, split.sheet)
                const ub = usedBounds(ws1)
                const ubAddr = `${cellRef(ub.row1, ub.col1)}:${cellRef(ub.row2, ub.col2)}`
                const blocks = overlappingBlocks({ book: label, sheet: split.sheet, address: ubAddr })
                let left = Infinity
                const rightBlocks = []
                for (const x of blocks) {
                    const bx = addrBox(String(x.address).split('!').pop())
                    /* 只认「数据区右侧」的块：A 列起的那条通常是用户灌进去的原始数据本身 */
                    if (bx && bx.col1 > 1) {
                        left = Math.min(left, bx.col1)
                        rightBlocks.push(x)
                    }
                }
                if (Number.isFinite(left) && left > 2) {
                    addrFor = `A1:${numToCol(left - 1)}${ub.row2}`
                    regionTrim = {
                        excluded: rightBlocks.map((x) => x.address),
                        used: addrFor,
                        note: `默认区域已排除本工具写过的块（${rightBlocks.map((x) => x.address).join('、')}）；` +
                            `本次只统计 ${addrFor}。若那些块里也有数据，请显式传 address。`
                    }
                }
            } catch { /* 拿不到登记簿就按整表 */ }
        }
        const target = `${sheetRef}!${addrFor}`
        let g
        try {
            g = groupSummary(target, {
                groupBy: opt.groupBy, aggs: opt.aggs, sortBy: opt.sortBy, sortDir: opt.sortDir,
                topN: opt.topN, header: opt.header, exclude: opt.exclude
            })
        } catch (e) {
            const msg = e && e.message ? e.message : String(e)
            failed.push({
                ...(split.book ? { book: split.book } : {}),
                sheet: split.sheet, error: msg,
                /* 列名找不到是参数问题，不是「没有数据」—— 见下面的 fatal 分支 */
                code: /找不到列/.test(msg) ? 'EARGS' : (e && e.code),
                ...(spec && /找不到列/.test(msg) ? {
                    specDriftHint: `口径「${spec.name}」要求的列在这张表里没有；` +
                        `口径的分组是 ${JSON.stringify(spec.groupBy)}。要么这张表列名不同，要么口径该改 —— 不要临时换列名凑合。`
                } : {})
            })
            continue
        }
        const table = g.table
        if (!Array.isArray(table) || table.length < 1) {
            failed.push({ ...(split.book ? { book: split.book } : {}), sheet: split.sheet, error: '分组结果为空（区域可能没有数据行）' })
            continue
        }
        totalRows += Number(g.coverage && g.coverage.rows) || 0
        totalGroups += Number(g.groupCount) || 0

        const head = table[0] || []
        const firstRow = table[1]
        /*
         * 口径漂移：实际写出去的表头必须和口径的「输出列」一致。
         * 不一致说明这张表的列名/写法与口径不符（或口径本身要改），
         * 数据照写，但必须在回报里点名，不让它悄悄混过去。
         */
        const drift = specDriftOf(head, spec)
        const fromBook = g.book || split.book
        if (drift) specDrifts.push({ ...(fromBook ? { book: fromBook } : {}), sheet: split.sheet, ...drift })
        if (!groupHead) groupHead = g.groupBy
        if (list.length === 1 && !stack) firstTable = table
        const top = firstRow
            ? { key: String(firstRow[0]), ...(head.length > 1 ? { value: firstRow[1] } : {}) }
            : null

        if (stack) {
            if (!stackHead) stackHead = ['表', ...head]
            if (stackRows.length + table.length - 1 > MAX_STACK) {
                failed.push({ ...(split.book ? { book: split.book } : {}), sheet: split.sheet, error: `堆叠结果超过 ${MAX_STACK} 行，已跳过（改用 out:"J1" 分表写，或先 topN 缩小）` })
                continue
            }
            for (let i = 1; i < table.length; i++) {
                /*
                 * 首列写「簿!表」，不是只写表名：跨簿堆叠时两本簿都有「行管」，
                 * 只写表名等于把两个专业的数据混成一组，而且事后查不出来。
                 *
                 * 簿名必须用**实际簿名**（fromBook），不能用调用方写的简写：
                 * `book:"学院A"` 会得到 `学院A!行管`，而 `[学院A.xlsx]行管`
                 * 会得到 `学院A.xlsx!行管` —— 同一本簿在同一张汇总表里出现
                 * 两种键，之后按首列透视/去重就会被拆成两个「不同的表」。
                 */
                stackRows.push([fromBook ? `${fromBook}!${split.sheet}` : split.sheet, ...(table[i] || [])])
            }
            results.push({
                ...(fromBook ? { book: fromBook } : {}),
                sheet: split.sheet, rows: g.coverage.rows, groups: g.groupCount, out: '（堆叠到汇总表）',
                ...(g.headerRow !== undefined && g.headerRow !== null ? { headerRow: g.headerRow } : {}),
                ...(g.headerRel !== undefined ? { headerRel: g.headerRel, headerMode: g.headerMode } : {}),
                ...(g.headerWarning ? { headerWarning: g.headerWarning } : {}),
                ...(regionTrim ? { regionTrim } : {}),
                top
            })
            lines.push(`${split.sheet}：${g.coverage.rows}行→${g.groupCount}组` +
                (top ? ` 首组${top.key}${top.value === undefined ? '' : ` ${top.value}`}` : ''))
            continue
        }

        /* 每张表各写一块：默认落在数据区右侧第一个空列，避免压到原数据 */
        let dest = outAddr
        if (!dest) {
            let used = null
            try { used = usedBounds(range(sheetRef).ws) } catch { used = null }
            const col = (used && used.col2) ? used.col2 + 2 : 10
            dest = `${numToCol(col)}1`
        }
        let w
        try {
            w = write(`${sheetRef}!${dest}`, table, {
                createSheet: false, verify: verifyOn, noGuards: k > 0,
                tool: 'analyze_sheet',
                blockLabel: `按「${Array.isArray(g.groupBy) ? g.groupBy.join('+') : g.groupBy}」汇总` +
                    (spec ? ` · 口径${spec.name}v${spec.version}` : '')
            })
        } catch (e) {
            failed.push({ ...(split.book ? { book: split.book } : {}), sheet: split.sheet, error: `写入 ${dest} 失败：${e && e.message ? e.message : String(e)}` })
            continue
        }
        const ow = Number(w.overwritten) || 0
        overwrittenTotal += ow
        results.push({
            ...(fromBook ? { book: fromBook } : {}),
            sheet: split.sheet, rows: g.coverage.rows, groups: g.groupCount, out: w.address,
            written: w.written,
            ...(g.headerRow !== undefined && g.headerRow !== null ? { headerRow: g.headerRow } : {}),
            ...(g.headerRel !== undefined ? { headerRel: g.headerRel, headerMode: g.headerMode } : {}),
            ...(regionTrim ? { regionTrim } : {}),
            ...(verifyOn ? { verifyOk: !!(w.verify && w.verify.ok) } : {}),
            ...(ow ? { overwritten: ow } : {}),
            ...(g.headerWarning ? { headerWarning: g.headerWarning } : {}),
            top
        })
        lines.push(`${split.sheet}：${g.coverage.rows}行→${g.groupCount}组 写${w.address}` +
            (top ? ` 首组${top.key}${top.value === undefined ? '' : ` ${top.value}`}` : '') +
            (ow ? ` ⚠覆盖${ow}格` : ''))
    }

    if (!results.length) {
        /*
         * 参数/结构错误不能报成「没有数据」。
         *
         * 表头重名（EAMBIG）、列不在区域（EARGS）都是「改一下参数就能过」，
         * 包成 ENODATA「没有一张表成功」之后，模型会去查数据、换表、甚至得出
         * 「这些表都没数据」的结论 —— 方向完全错了。
         */
        const fatalCodes = new Set(['EAMBIG', 'EARGS', 'EBADREF'])
        const firstCode = failed[0] && failed[0].code
        if (firstCode && fatalCodes.has(firstCode) && failed.every((f) => f.code === firstCode)) {
            throw codedError(firstCode, `analyze_sheet：${failed[0].error}`, {
                hint: firstCode === 'EAMBIG'
                    ? '同一表头名出现多次，按列名无法唯一确定；把 groupBy/aggs 改成列字母（如 C）或序号。'
                    : '这是参数问题，不是数据为空；按提示改完再重试。'
            })
        }
        throw codedError('ENODATA', `analyze_sheet 没有一张表成功（共 ${list.length} 张）`, {
            hint: (spec
                ? `本次用的是口径「${spec.name}」v${spec.version}` +
                  `${spec.book ? `（定义在 ${spec.book}）` : ''}；` +
                  `口径的 header=${spec.header === undefined ? '默认 1' : spec.header}、` +
                  `分组列=${JSON.stringify(spec.groupBy)}、聚合=${JSON.stringify(spec.aggs || [])}。`
                : '') +
                failed.slice(0, 3).map((f) => `${f.sheet}：${f.error}`).join('；') +
                `。可用表名：${sheetListText(avail, 16)}`
        })
    }

    /* 堆叠模式：一次写入，避免 21 次写 */
    let stacked = null
    if (stack && stackRows.length) {
        /*
         * 汇总表落在哪本簿，必须能唯一确定。
         *
         * 优先级：out 显式 [簿] → book（数据簿）。都没有时，如果结果本来就
         * 只来自一本簿，跟随那本；来自多本则**不能猜** —— 以前会落到
         * 碰巧活动的那本，实测把「总表.汇总」的原内容整块覆盖，
         * 而数据其实全在学院A/学院B。宁可报错让调用方补一个 [簿]。
         */
        let stackBook = outBook || bookArg
        if (!stackBook) {
            const dataBooks = [...new Set(results.map((r) => r.book).filter(Boolean))]
            if (dataBooks.length === 1) stackBook = dataBooks[0]
            else if (dataBooks.length > 1) {
                throw codedError('EAMBIG',
                    `这次的结果来自 ${dataBooks.length} 本工作簿（${dataBooks.join('、')}），` +
                    `汇总写进「${outSheet}」时无法确定目标簿`, {
                    hint: `把 out 写成 "[${dataBooks[0]}]${outSheet}!${outAddr || 'A1'}" 指定其中一本，` +
                        '或给 analyze_sheet 传 book:"文件名"。不猜是为了避免覆盖另一本簿的同名汇总表。'
                })
            }
        }
        const stackTarget = attachBook(`${outSheet}!${outAddr || 'A1'}`, stackBook)
        stacked = write(stackTarget, [stackHead, ...stackRows], {
            createSheet: true, verify: verifyOn,
            tool: 'analyze_sheet', blockLabel: '多表汇总'
        })
        for (const r of results) if (r.out === '（堆叠到汇总表）') r.out = stacked.address
    }

    const bad = results.filter((r) => r.verifyOk === false)
    const trims = results.filter((r) => r.regionTrim)
    /*
     * 21 张表时逐表的 results 会把回复撑到 1.4K token —— 而 summary 里已经有
     * 「几行、几组、写到哪、首组是谁」，模型据此就能答话。
     * 超过 12 张表时只留摘要 + 异常清单，省下的 token 留给正文。
     */
    /*
     * 堆叠模式写不了派生列（占比/排名这类要按每张表单独算），必须说出来。
     * 否则用户按口径定义了 3 列、拿到 2 列的汇总表，以为工具漏了 —— 再补一轮。
     */
    const droppedDerived = (stack && spec && Array.isArray(spec.derivedColumns) && spec.derivedColumns.length)
        ? spec.derivedColumns
        : null
    const compact = list.length > 12
    return {
        ok: failed.length === 0 && bad.length === 0 && specDrifts.length === 0,
        sheets: list.length,
        done: results.length,
        groupBy: groupHead,
        totalRows,
        totalGroups,
        ...(ambiguous ? {
            ambiguousSheets: ambiguous,
            ambiguousNote: '这些表名在多本簿里都有，本次分析的是当前活动簿里的那几张。' +
                '要分析别的簿请传 book:"文件名"，或把 sheets 写成 "[簿]表名"。'
        } : {}),
        ...(trims.length ? {
            regionTrim: trims.map((r) => ({ ...(r.book ? { book: r.book } : {}), sheet: r.sheet, ...r.regionTrim })),
            regionTrimNote: '默认区域已排除本工具写过的块（典型布局：数据在左、结果块在右）。' +
                '若那块里也有需要统计的数据，请显式传 address。'
        } : {}),
        ...(addrIgnored ? { addressIgnored: addrIgnored, addressIgnoredNote: addrIgnored.note } : {}),
        ...(spec ? {
            spec: {
                name: spec.name,
                version: spec.version,
                columns: spec.columns || specDefaultColumns(spec.groupBy, spec.aggs),
                ...(spec.unit ? { unit: spec.unit } : {}),
                ...(spec.book ? { book: spec.book } : {})
            },
            ...(spec.book ? { specFrom: spec.book } : {}),
            ...(spec.otherCopies ? {
                specOtherCopies: spec.otherCopies,
                specOtherCopiesNote: spec.otherCopiesNote
            } : {}),
            specNote: `本次按口径「${spec.name}」v${spec.version} 执行；同一口径下各表的列名、聚合方式、单位完全一致。`
        } : {}),
        ...(droppedDerived ? {
            stackDroppedDerived: droppedDerived,
            stackDroppedNote: `堆叠模式只写分组列与聚合列，派生列 ${droppedDerived.join('、')} 没有生成。` +
                '需要它们就分表写块（out:"J1"），或另算一列再拼。'
        } : {}),
        ...(specDrifts.length ? {
            specDrift: specDrifts.slice(0, 8),
            specDriftNote: `有 ${specDrifts.length} 张表写出来的表头与口径「${spec ? spec.name : ''}」的输出列不一致。` +
                '数据已写入，但这一块不能和别的表横向拼 —— 先统一口径或修源表的列名。'
        } : {}),
        out: stack
            ? `${(() => {
                const b = (stacked && stacked.book) || outBook || bookArg || ''
                return b ? `[${b}]` : ''
            })()}${outSheet}!${stacked ? stacked.address : (outAddr || 'A1')}`
            : (outAddr || '各表右侧空列'),
        summary: lines,
        ...(compact ? {} : { results }),
        ...(firstTable ? { table: firstTable } : {}),
        ...(compact ? {
            compact: true,
            verifyFailed: bad.map((r) => r.sheet),
            compactNote: `${list.length} 张表只回摘要；要某张表的明细，读它那一块（summary 里写着地址）。`
        } : {}),
        ...(stacked ? {
            written: stacked.written,
            ...(verifyOn ? { verifyOk: !!(stacked.verify && stacked.verify.ok) } : {}),
            ...(stacked.overwritten ? { overwritten: stacked.overwritten } : {})
        } : {}),
        ...(overwrittenTotal ? {
            overwrittenNote: `有表的目标区原本就有内容（共覆盖 ${overwrittenTotal} 格）。` +
                '若是往已有分析块上追加，请改用另一块空区域（如 P 列起）或单独建汇总表。'
        } : {}),
        ...(failed.length ? { failed, failedNote: '这些表没处理成，按 error 只重试这几张即可。' } : {}),
        ...(results.some((r) => r.headerWarning) ? {
            headerWarnings: results.filter((r) => r.headerWarning).map((r) => `${r.sheet}：${r.headerWarning}`)
        } : {}),
        note: '结果已写入并回读校验；不要再逐表 read_range 核对，也不要重复写同一块。' +
            '需要明细时读结果块的区域即可（每张表的 out 就是区域）。'
    }
}
