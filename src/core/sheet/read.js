/**
 * read.js —— 读取与剖析
 *
 * 读一块区域、读格式、看画像、看工作簿概览。所有「先看清」的能力都在这。
 *
 * 从 sheet.js 拆出来的（只搬代码，未改逻辑）。
 */
import {
    BACKUP_PREFIX, BULK_CELL_LIMIT, ERR_RE, SPEC_SHEET, app, asArrayArg, attachBook, bookGuards, bookKey, bookLabel, books, boxAddr, cellAt, cellRef, codedError, colToNum, detectSheetStructure, headPreview, isBlankValue, mergeAreasOf, normAddr, numToCol, patchErrorCells, range, rangeBounds, readMatrix, roundSignificant, savedNote, sheet, sheetName, sheetNames, shrinkToUsed, splitBackups, truncTail, usedBounds, workbook
} from './base.js'


/** context() 的短缓存：多表时每张表都要探测数据区，跨进程调用很贵。 */
export let _ctxCache = { key: '', at: 0, text: '' }

/** 清空 context() 缓存（写入、清空或表结构变更后调用）。 */
export function invalidateCtxCache() {
    _ctxCache = { key: '', at: 0, text: '' }
}

const CTX_TTL = 3000


export function context(opt = {}) {
    const wb = workbook()
    if (!wb) return '当前没有打开的表格文档。'

    /*
     * 同时打开多个工作簿时，把清单摆出来。
     *
     * 以前上下文只描述 ActiveWorkbook，模型看不见别的簿，
     * 只好回「我看不到其他文件」并要用户复制数据过去。
     * 现在直接把已在 WPS 里打开的簿列出来，并给出跨簿地址写法。
     */
    let allBooks = []
    try { allBooks = books() } catch { allBooks = [] }
    const activeKey = bookKey(wb)
    const otherBooks = allBooks.filter((x) => bookKey(x) !== activeKey)

    /*
     * 缓存键要带「每本簿几张表」：只带簿名的话，另一本簿里新增/删除工作表后，
     * 上下文里的「学院A：行管/环工」会继续用旧清单，直到 TTL 到期 ——
     * 而那正好是多簿协同里最常变的部分。
     */
    const activeName = sheetName(wb.ActiveSheet)
    const cacheKey = `${wb.FullName || wb.Name || ''}|${activeName}|${opt.maxSheets || 20}|` +
        `${allBooks.map((b) => `${bookLabel(b)}:${(() => { try { return b.Sheets.Count || 0 } catch { return 0 } })()}`).join(',')}|` +
        `${allBooks.length}`
    if (_ctxCache.key === cacheKey && Date.now() - _ctxCache.at < CTX_TTL) {
        return _ctxCache.text
    }

    const max = Number.isFinite(opt.maxSheets) ? opt.maxSheets : 20
    const names = sheetNames(wb)
    /*
     * 备份表不进清单，只留一句数量。
     * 每张 _备份_* 都列出来，概览会被过程产物挤满，模型还会挑一张备份去读。
     */
    const { normal: visible, backups } = splitBackups(names)
    const hiddenBackups = backups.length
    const lines = []

    /*
     * 同构表只写一次表头。
     *
     * 多部门 / 多月份的工作簿里，十来张表的列结构完全一样（实测：10 张表 A:L 全同）。
     * 每张都重复一遍表头，光这一项就吃掉三四百 token，而常驻预算有硬上限。
     * 比对前先把表名从表头里抹掉：像「▍行管 就业分析」这种小标题必然各不相同，
     * 不归一化就永远合并不了。
     */
    let headSig = ''
    let headOwner = -1
    /*
     * 表清单的字符预算。
     *
     * 光有「最多列 20 张」不够：截面积会随「张数 × 列宽」双向膨胀 ——
     * 20 张、每张 20 列、表头又各不相同，实测就能吃掉 770 token，
     * 把 8000 的常驻预算顶到只剩 170。这里按字符封顶，
     * 超了就收尾成「另有 N 张」，宁可让模型多调一次 list_sheets，
     * 也不能让每一轮都背着一段超长提示词。
     */
    const LIST_CHAR_LIMIT = 900
    let listed = 0
    let chars = 0
    for (let i = 0; i < Math.min(visible.length, max); i++) {
        const name = visible[i]
        let info = '空表'
        try {
            const ws = wb.Sheets.Item(name)
            if (ws) {
                const b = usedBounds(ws)
                if (b.row2 > 1 || b.col2 > 1) {
                    const head = headPreview(ws, b)
                    const hRowNum = (head && head.headerRow) || 1
                    const sig = head
                        ? `${b.col2}|r${hRowNum}|${head.raw.map((v) => String(v).split(name).join('§')).join('\u0001')}`
                        : ''
                    let headPart = ''
                    if (head) {
                        if (sig === headSig && headOwner >= 0) {
                            headPart = `｜表头行${hRowNum}（同第 ${headOwner + 1} 张）`
                        } else {
                            headPart = `｜表头行${hRowNum}：${head.text}${head.note ? `（${head.note}）` : ''}`
                            headSig = sig
                            headOwner = i
                        }
                    }
                    /*
                     * 「A1:L38（38×12）」而不是「数据区 A1:L38，38 行 × 12 列」：
                     * 同样的信息，每行省 9 个字符。清单动辄二十行，
                     * 这一项就是一百多字符 —— 而常驻预算是按 token 卡的。
                     */
                    info = `${cellRef(1, 1)}:${cellRef(b.row2, b.col2)}（${b.row2}×${b.col2}）${headPart}`
                } else {
                    info = '仅有零星内容'
                }
            }
        } catch { /* ignore */ }
        const mark = name === activeName ? ' ← 当前' : ''
        const line = `  ${i + 1}. ${name}（${info}）${mark}`
        /* 当前表必须在列表里：用户说的「这里」全靠它 */
        if (chars + line.length > LIST_CHAR_LIMIT && !mark && listed > 0) break
        lines.push(line)
        chars += line.length
        listed++
    }
    /* 截断时可能把当前表漏在门外 —— 它是「这里」的唯一着落，必须补上 */
    if (!lines.some((l) => l.endsWith('← 当前'))) {
        const idx = visible.indexOf(activeName)
        if (idx >= 0) {
            let info = '空表'
            try {
                const ws = wb.Sheets.Item(activeName)
                if (ws) {
                    const b = usedBounds(ws)
                    info = (b.row2 > 1 || b.col2 > 1)
                        ? `${cellRef(1, 1)}:${cellRef(b.row2, b.col2)}（${b.row2}×${b.col2}）`
                        : '仅有零星内容'
                }
            } catch { /* ignore */ }
            lines.push(`  ${idx + 1}. ${activeName}（${info}） ← 当前`)
        }
    }
    if (listed < visible.length) {
        /*
         * 折叠时也要把**名字**留下。
         *
         * 只写「另有 9 张未列出」等于把「有哪些表」这个问题推给下一轮：
         * 21 张同构表要一次聚合，模型得先花一次 list_sheets 才敢写 sheets:[…]。
         * 名字本身很便宜（每张十来个字），留 16 个就够覆盖绝大多数工作簿。
         */
        const rest = visible.slice(listed)
        const shown = rest.slice(0, 16).join('、')
        lines.push(`  … 另有 ${rest.length} 张：${shown}${rest.length > 16 ? ' 等' : ''}（规模用 list_sheets）`)
    }
    if (hiddenBackups) {
        lines.push(`  …（已折叠 ${hiddenBackups} 张 _备份_* 自动备份表；确认无用可 cleanup_backups）`)
    }

    // 把当前选区也带上：用户说的「这里」「这个区域」才有着落
    let sel = ''
    try {
        const s = selection()
        if (s && s.address) {
            sel = `\n当前选区：${s.address}${s.rows > 1 || s.cols > 1 ? `（${s.rows} 行 × ${s.cols} 列）` : ''}`
        }
    } catch { /* 选区取不到不影响主流程 */ }

    /*
     * 其他簿要写**表名**，不能只写「几张贴」。
     *
     * 实测：核对社保时模型去读「社保参数.xlsx」的 Sheet1，报「工作表不存在：Sheet1。
     * 该簿有：缴费参数」。它已经知道这个簿开着，只是不知道里面叫什么 ——
     * 一次失败的试探，外加一轮纠错。多写十来个字就省掉一整轮。
     */
    const briefSheets = (b) => {
        let arr = []
        try { arr = sheetNames(b) } catch { arr = [] }
        const { normal } = splitBackups(arr)
        const shown = normal.slice(0, 6).join('/')
        return normal.length > 6 ? `${shown} 等 ${normal.length} 张` : (shown || '空')
    }

    /*
     * 跨簿用法只在「真的开着多个簿」时才展开。
     * 常驻提示词里多写 200 字，单簿用户每轮都要背；这里写则只在需要时出现，
     * 而且能给出当前这几本的实名示例 —— 模型照着改一个词就能用。
     */
    const b0 = otherBooks[0] ? bookLabel(otherBooks[0]) : ''
    const booksLine = otherBooks.length
        ? `\n同时打开的工作簿（共 ${allBooks.length} 个，★=当前）：\n` +
          `  ★ ${bookLabel(wb)}（${names.length} 张表）\n` +
          otherBooks.map((b) => `  · ${bookLabel(b)}：${briefSheets(b)}`).join('\n') +
          `\n跨簿：给工具传 book:"${b0}"（推荐），或地址写 [${b0}]表名!A1；` +
          '裸表名一律作用于当前簿。' +
          `\n批量跨簿：write_range({book:"${b0}", sheets:["表1","表2"], address:"J1", value:[…]})；` +
          '一批里可以混几本簿（sheets 里那几项写 [簿]表名）。' +
          '\n跨簿分析：analyze_sheet({book:"…", sheets:[…], groupBy:"…"})；' +
          'out 带簿前缀（[主表.xlsx]汇总!A1）可堆到指定簿。' +
          '\n公式引用别的簿会自动带 [簿]；同簿引用自动用裸表名 —— 不要手写 [本簿]表!A1，' +
          '文件改名后整块会变 #REF!。写外部引用前确认那本簿已打开，回报里的 externalRefs.missing 就是没开的。'
        : ''

    const text = `文档：${wb.Name || '未命名'}${savedNote(wb)}${booksLine}\n` +
        `工作表（共 ${visible.length} 张${hiddenBackups ? `，另有 ${hiddenBackups} 张备份表已折叠` : ''}）：\n${lines.join('\n')}${sel}`
    _ctxCache = { key: cacheKey, at: Date.now(), text }
    return text
}


/**
 * 首行像不像表头。
 *
 * 只在 header 默认 true 时用来「提醒」：用户把数据区当表头传进来，
 * 首行会被静默吃掉。判定很简单 —— 表头通常是文本，且不与下面的数据重复；
 * 如果首行全是数字、或整行每个值都能在下面找到，就八成不是表头。
 */
export function headerLikely(matrix) {
    if (!Array.isArray(matrix) || matrix.length < 2) return { likely: true, reason: '' }
    const first = matrix[0] || []
    const rest = matrix.slice(1)
    const cells = first.filter((v) => !isBlankValue(v))
    if (!cells.length) return { likely: false, reason: '首行全空' }

    const allNumeric = cells.every((v) => typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v))))
    if (allNumeric) return { likely: false, reason: '首行全是数字，不像表头' }

    const restSet = new Set()
    for (const row of rest) for (const v of row || []) if (!isBlankValue(v)) restSet.add(String(v).trim())
    const overlap = cells.filter((v) => restSet.has(String(v).trim())).length
    if (overlap === cells.length) {
        return { likely: false, reason: '首行的每个值在数据区里都出现过，更像数据行' }
    }
    return { likely: true, reason: '' }
}


/**
 * 表头行「像不像表头」的自检。
 *
 * 表头取错行时，后续所有按列名的操作都会静默错位：列名变成「资源」「559」，
 * 分组列找不到就报「找不到列」，甚至干脆按错误的列跑完还给 clean:true。
 * 这里只做两条便宜的判定（数字太多 / 列名大量重复），命中就明说，
 * 让人有机会回头改 header 参数 —— 而不是相信一份列名是数字的体检报告。
 */
/**
 * 表头名规范化：去掉所有空白（含换行、全角空格）。
 *
 * 表头常常是「人数\n(人)」或「 序号 」——用户在 groupBy 里只会写「人数(人)」。
 * 按原样比较会报「找不到列」，而错误提示里显示的表头带着换行，
 * 看起来像「列名明明对」。比较时两边都规范化，显示仍用原文。
 */
export function normHeader(s) {
    return String(s === null || s === undefined ? '' : s).replace(/[\s\u3000]+/g, '').trim()
}


export function headerSanity(headerRow, firstDataRow, width = 0) {
    const cells = (headerRow || []).filter((v) => !isBlankValue(v))
    if (!cells.length) return '表头行是空的（可能指向了合并标题行或空行）'
    const numeric = cells.filter((v) => typeof v === 'number' ||
        /^-?\d+(\.\d+)?%?$/.test(String(v).trim())).length
    if (numeric / cells.length > 0.5) {
        return `表头行有 ${numeric}/${cells.length} 格是数字，更像数据行 —— header 可能指错了行`
    }
    /*
     * 只有 1~2 格有内容、而表宽 ≥4：更像标题/副标题行，不像表头。
     * 典型场景是 `merge+2` 落到「副标题：2026 届 · 截至 9 月」那一行 ——
     * 下面按列名分组会全线找不到列，而错误只说「找不到列」。
     */
    if (width >= 4 && cells.length <= 2) {
        return `表头行只有 ${cells.length} 格有内容（表宽 ${width} 列），更像标题行；` +
            'header 可能还差一行（试试 merge+3 或直接写绝对行号）'
    }
    const distinct = new Set(cells.map((v) => String(v).trim())).size
    if (distinct < cells.length * 0.7) {
        return `表头列名重复严重（${cells.length} 格里只有 ${distinct} 个不同值）`
    }
    /*
     * 不再检查「下一行是否全是文字」：整张表都是文本（姓名/部门/城市）时
     * 这条会稳定误报，而它给出的建议（header 取早了）恰恰是错的。
     * 只保留两条高置信信号：表头是数字、列名大量重复。
     */
    return null
}


/**
 * 解析 header 参数 -> 区域内第几行是表头。
 *
 * 为什么不再用布尔：真机上「汇总」表第 1 行是合并的大标题，真正的表头在第 2 行。
 * 传 header:true 时工具把大标题当表头，列名全空 —— 分组列一个都找不到；
 * 传 header:false 又把表头当数据，多出一组「去向 / 人数」。
 * 布尔值表达不了「第 2 行」，于是有了 header:2。
 *
 * 约定：数字按**工作表绝对行号**理解（落在区域内就用它），因为它最符合「第 3 行是表头」
 * 的说法；区域从第 1 行开始时与「区域内第几行」等价。要相对行号写 "rel:2"；
 * 首行是合并大标题就写 "merge+2"（跳过标题、第 2 行是表头）。
 * 回报里同时给 headerRow（绝对）与 headerRel（区域相对），两种口径都能核对。
 *
 * @param {*} raw header 原始参数
 * @param {Array<Array>} matrix 区域矩阵（auto 检测用；可为 null）
 * @param {object} b 区域边界（含 row1）
 * @returns {{on:boolean, rel:number, abs:number|null, auto:boolean, note?:string, interpreted?:string}}
 */
export function headerSpec(raw, matrix, b) {
    const clamp = (n) => {
        const max = matrix && matrix.length ? matrix.length : (b ? b.rows : 1)
        return Math.max(1, Math.min(Math.floor(n), max))
    }
    if (raw === 'auto' || String(raw).toLowerCase() === 'auto') {
        if (!matrix || matrix.length < 2) {
            return { on: true, rel: 1, abs: b ? b.row1 : 1, auto: true, note: '数据不足 2 行，按首行表头处理' }
        }
        const hit = detectHeaderRow(matrix)
        return {
            on: true, rel: hit.rel, abs: b ? b.row1 + hit.rel - 1 : hit.rel, auto: true,
            note: hit.note
        }
    }
    if (raw === false || raw === 0 || raw === 'false' || raw === 'none') {
        return { on: false, rel: 0, abs: null, auto: false }
    }
    if (raw === undefined || raw === null || raw === true || raw === 'true') {
        return { on: true, rel: 1, abs: b ? b.row1 : 1, auto: false }
    }
    /*
     * `merge+2`：首行是合并大标题，表头在第 2 行。
     * 这是国内统计表最常见的版式（A1 跨 20 列写「XX学院 2026 届毕业生情况」，
     * 第 2/3 行才是真表头），但布尔值和数字都表达不了「跳过标题行」。
     */
    const s0 = String(raw).trim().toLowerCase()
    if (/^merge\+\d+$/.test(s0)) {
        const rel = clamp(Number(s0.slice(6)))
        return {
            on: true, rel, abs: b ? b.row1 + rel - 1 : rel, auto: false,
            mergedTitle: true, interpreted: 'merge'
        }
    }
    if (/^rel:\d+$/.test(s0)) {
        const rel = clamp(Number(s0.slice(4)))
        return {
            on: true, rel, abs: b ? b.row1 + rel - 1 : rel, auto: false,
            interpreted: 'relative'
        }
    }
    const n = Number(raw)
    if (Number.isFinite(n) && n >= 1) {
        const want = Math.floor(n)
        const rowStart = b ? b.row1 : 1
        const rowEnd = b ? b.row1 + (matrix && matrix.length ? matrix.length : b.rows) - 1 : want
        /*
         * 数字按**工作表绝对行号**理解，落在区域内就用它。
         *
         * 以前一律按「区域内第几行」：地址 A3:N23、用户说 header:3（想指第 3 行）
         * 会被算成区域第 3 行 = 工作表第 5 行 —— 表头取成数据行，列名变成「资源/559」，
         * 报告里却还是 clean:true。区域从第 1 行开始时两种解释相同，所以这个坑
         * 只在「上方有标题/说明」的表上出现，正是最需要准确的那类表。
         * 真要用相对行号就写 "rel:2"，别猜。
         */
        if (want >= rowStart && want <= rowEnd) {
            return { on: true, rel: want - rowStart + 1, abs: want, auto: false, interpreted: 'absolute' }
        }
        const rel = clamp(want)
        return {
            on: true, rel, abs: rowStart + rel - 1, auto: false, interpreted: 'relative',
            note: `header:${want} 不落在区域 ${cellRef(rowStart, b ? b.col1 : 1)}:${cellRef(rowEnd, b ? b.col2 : 1)} 内，` +
                `按区域内第 ${rel} 行（工作表第 ${rowStart + rel - 1} 行）处理`
        }
    }
    return { on: true, rel: 1, abs: b ? b.row1 : 1, auto: false }
}


/**
 * 在区域前几行里找「最像表头」的一行。
 *
 * 打分维度（都是真机上区分标题行/表头/数据行的有效信号）：
 *   · 填充率：表头通常整行都有字，合并标题行只有 1~2 格
 *   · 全文本：表头不会是纯数字
 *   · 互不相同：表头列名不会重复
 *   · 下一行含数字：表头下面紧接着就是数据
 * 合并标题行会被填充率与「格数远少于表宽」两处同时压分，不会误判。
 */
export function detectHeaderRow(matrix, maxScan = 6) {
    const limit = Math.min(Math.max(1, matrix.length - 1), maxScan)
    const width = Math.max(...matrix.slice(0, limit + 1).map((r) => (r || []).length), 1)
    let best = { rel: 1, score: -Infinity }
    for (let i = 0; i < limit; i++) {
        const row = matrix[i] || []
        const cells = row.filter((v) => !isBlankValue(v))
        if (!cells.length) continue
        const fill = cells.length / width
        const allText = cells.every((v) => typeof v === 'string')
        const distinct = new Set(cells.map((v) => String(v).trim())).size / cells.length
        const numCount = cells.filter((v) => typeof v === 'number' ||
            (typeof v === 'string' && /^-?\d+(\.\d+)?%?$/.test(v.trim()))).length
        const idLikeCount = cells.filter((v) => typeof v === 'string' && /^\d{6,}$/.test(v.trim())).length
        const noNumeric = numCount === 0
        const next = matrix[i + 1] || []
        const nextHasNumber = next.some((v) => typeof v === 'number' ||
            (typeof v === 'string' && NUMERIC_TEXT_RE.test(v.trim())))
        let score = fill * 2 + (allText ? 1.5 : 0) + distinct + (noNumeric ? 1 : 0) + (nextHasNumber ? 1.5 : 0)
        // 合并标题行：一两格字撑起一张宽表 —— 典型的大标题
        if (cells.length <= 2 && width >= 4) score -= 3
        // 数据行惩罚：含长数字编号（如学号 20260301）或数值占比 >= 30%
        if (idLikeCount > 0) score -= 2.5
        if (cells.length >= 3 && numCount / cells.length >= 0.3) score -= 2.5
        if (score > best.score) best = { rel: i + 1, score }
    }
    const rel = best.rel
    const headText = (matrix[rel - 1] || []).filter((v) => !isBlankValue(v))
        .slice(0, 4).map((v) => String(v).trim()).join('、')
    return {
        rel,
        note: `header:"auto" 判定第 ${rel} 行为表头（${headText || '空'}${headText ? '…' : ''}）`
    }
}


/**
 * 工作簿信息概览。
 *
 * saved 与 path 用来回答「我上一轮的结论还算数吗」：
 * 未保存的文档重启即丢，而未保存的修改也可能被用户直接关掉不保存 ——
 * 真机上就出现过「工具说验证通过，实际那张表已经不在了」。
 */
export function workbookInfo() {
    const wb = workbook()
    if (!wb) return { open: false, bookCount: 0, books: [] }
    const names = []
    const sheets = wb.Sheets
    const count = sheets ? sheets.Count : 0
    for (let i = 1; i <= count; i++) {
        const ws = sheets.Item(i)
        names.push(sheetName(ws))
    }

    let saved = null
    try { if (wb.Saved !== undefined) saved = !!wb.Saved } catch { saved = null }
    let readOnly = false
    try { readOnly = !!wb.ReadOnly } catch { readOnly = false }
    let sheetProtected = false
    try { sheetProtected = !!(wb.ActiveSheet && wb.ActiveSheet.ProtectContents) } catch { sheetProtected = false }
    let path = ''
    try { path = wb.Path ? String(wb.Path) : '' } catch { path = '' }

    /** 备份表与业务表分开：备份是过程产物，不该混进「有哪些表」的答案里。 */
    const { normal, backups } = splitBackups(names)

    /*
     * 每张表的规模。
     *
     * 实测：为了在 H1 建一张小表，模型先 list_sheets、再 read_range 读 50 行
     * 「看一眼」——那一整轮 350 格全没用上。used/freeFrom 直接告诉它
     * 「已用区到 G4987、H 列以后是空的」，这次读就可以省掉。
     * 只算业务表且最多 12 张：100 张表的簿没必要为了列表全扫一遍。
     */
    const META_MAX = 12
    const sheetMeta = []
    for (const n of normal.slice(0, META_MAX)) {
        let used = null
        let rows = 0
        let cols = 0
        let filterOn = false
        let head = null
        try {
            const ws = sheets.Item(n)
            const b = usedBounds(ws)
            used = `${cellRef(1, 1)}:${cellRef(b.row2, b.col2)}`
            rows = b.row2
            cols = b.col2
            try { filterOn = !!filterState(ws).on } catch { filterOn = false }
            /*
             * 首行预览用 headPreview，与 context() 的表头同源。
             *
             * 实测里模型为了搞清「哪张表是干什么的」，连着 read 了 4 张表的前 3 行 ——
             * 它要的信息其实就是表头。列表里直接给首行，这些读全省。
             */
            head = headPreview(ws, b)
        } catch { /* 取不到就只给表名 */ }
        sheetMeta.push({
            name: n,
            ...(used ? {
                used, rows, cols, filter: filterOn,
                // 已用区右侧第一个空列的首格：模型据此直接决定「从哪写」
                freeFrom: cellRef(1, cols + 1)
            } : {}),
            ...(head ? { head: head.text, ...(head.note ? { headNote: head.note } : {}) } : {})
        })
    }

    /*
     * 同时打开的工作簿清单。
     * 模型据此知道「还有别的东西可以读」，用户也不必先手动复制过来。
     */
    let list = []
    try {
        const activeKey = bookKey(wb)
        list = books().map((b) => {
            let s = null
            try { if (b.Saved !== undefined) s = !!b.Saved } catch { s = null }
            let p = ''
            try { p = b.Path ? String(b.Path) : '' } catch { p = '' }
            const ns = sheetNames(b)
            let act = ''
            try { act = sheetName(b.ActiveSheet) } catch { act = '' }
            return {
                name: bookLabel(b),
                sheets: ns,
                sheetCount: ns.length,
                ...(act ? { activeSheet: act } : {}),
                saved: s,
                path: p,
                // 按名字比，不能按对象比：Item(i) 每次都是新的包装对象
                active: bookKey(b) === activeKey
            }
        })
    } catch { list = [{ name: bookLabel(wb), sheets: names, saved, path, active: true }] }

    return {
        open: true,
        name: wb.Name ? String(wb.Name) : '',
        fullName: wb.FullName ? String(wb.FullName) : '',
        sheetCount: count,
        /*
         * 备份表折叠。
         *
         * `_备份_数学_1207-185318` 这类表是排序/去重前的自动快照，用完就该清，
         * 但它会永久留在表清单里：24 张表变 25 张，之后每次概览都多一行噪音，
         * 模型还会把它当成「一张有用的表」去读。
         * 现在 sheets 只给业务表，备份表单独归类，并在回报里提一句数量。
         */
        sheets: normal,
        allSheets: names,
        // 表名 + 规模：让模型不必为了「H 列能不能写」再读一整轮
        ...(sheetMeta.length ? {
            sheetMeta,
            ...(normal.length > sheetMeta.length ? {
                sheetMetaOmitted: normal.length - sheetMeta.length,
                sheetMetaNote2: `另有 ${normal.length - sheetMeta.length} 张表没算规模（只列前 ${sheetMeta.length} 张）；` +
                    '表名在 sheets 里是全的，要看某张表的规模单独读它即可。'
            } : {}),
            sheetMetaNote: 'used 是已用区的右下角（如 A1:G4987），freeFrom 是右侧第一个空列（从这里往下写不会覆盖），' +
                'head 是首行内容 —— 判断「这表装什么、能往哪写」看这三个就够，不必再读一遍整表。' +
                '注意：used 只反映「曾经用到过」，清空后可能不会立刻缩小；' +
                '要逐列确认有没有内容，用 profile_range（它会回 emptyCols）。'
        } : {}),
        ...(splitBackups(names).toolSheets.length ? {
            toolSheets: splitBackups(names).toolSheets,
            toolSheetsNote: `另有本工具的表：${splitBackups(names).toolSheets.join('、')}（口径定义/工具数据，不是业务表）。`
        } : {}),
        ...(backups.length ? {
            backupSheets: backups,
            backupCount: backups.length,
            backupNote: `另有 ${backups.length} 张自动备份表（_备份_*）：${backups.slice(0, 3).join('、')}` +
                `${backups.length > 3 ? ' 等' : ''}；默认不参与列表，确认无误后用 cleanup_backups 清理。`
        } : {}),
        activeSheet: sheetName(wb.ActiveSheet),
        saved,
        readOnly,
        sheetProtected,
        path,
        // 从没存过盘：关闭 WPS 就没了，任何「已验证」的结论都不可复用
        neverSaved: saved === false && !path,
        bookCount: list.length,
        books: list
    }
}


/**
 * 当前工作表的筛选状态。
 * 筛选后 Value2 仍返回全部行（含隐藏），读起来和没筛选一模一样；
 * 用户手动筛过再让 Agent 统计时，隐藏行会被算进去且不报错。
 */
export function filterState(ws) {
    const out = { on: false, filterMode: false, criteria: [] }
    try { if (ws.AutoFilterMode) out.on = true } catch { /* 版本不支持就当作没筛选 */ }
    try {
        const af = ws.AutoFilter
        if (af) {
            out.on = true
            try { out.filterMode = !!af.FilterMode } catch { /* ignore */ }
            try {
                const n = af.Filters ? (Number(af.Filters.Count) || 0) : 0
                for (let i = 1; i <= n && i <= 16; i++) {
                    const f = af.Filters.Item ? af.Filters.Item(i) : af.Filters(i)
                    if (f && f.On) out.criteria.push({ column: i, criteria: String(f.Criteria1 ?? '') })
                }
            } catch { /* 条件读不到就只报「有筛选」 */ }
        }
    } catch { /* ignore */ }
    if (out.criteria.length) out.filterMode = true
    return out
}


/**
 * 区域内每一行是否可见。
 * 首选 SpecialCells(12)（一次调用拿到所有可见块）；逐行读 Hidden 在 200 行时
 * 就是 200 次调用。抛错或版本不支持时再回落逐行。
 * @returns {boolean[]|null} 无法判断时返回 null（调用方不得假设）
 */
export function visibleRowFlags(ws, b) {
    try {
        const vis = ws.Range(boxAddr(b)).SpecialCells(12)
        const areas = vis && vis.Areas
        if (areas && Number(areas.Count) > 0) {
            const flags = new Array(b.rows).fill(false)
            for (let i = 1; i <= Number(areas.Count); i++) {
                const ab = rangeBounds(areas.Item(i))
                for (let r = Math.max(ab.row1, b.row1); r <= Math.min(ab.row2, b.row2); r++) {
                    flags[r - b.row1] = true
                }
            }
            return flags
        }
    } catch { /* 全部隐藏，或该版本不支持 SpecialCells */ }

    if (b.rows <= 400) {
        try {
            const flags = new Array(b.rows).fill(true)
            let hiddenAny = false
            for (let i = 0; i < b.rows; i++) {
                if (ws.Rows && ws.Rows(b.row1 + i).Hidden) {
                    flags[i] = false
                    hiddenAny = true
                }
            }
            if (hiddenAny) return flags
        } catch { /* ignore */ }
    }
    return null
}


/** 文本型数字：`"4.27"`、`" 12 "`、`"3e2"` 都算，`"12kg"` 不算。 */
/*
 * 文本型数字：`"3.5"`、`"88%"`、`"1,234"`。
 * 千分位那一支必须写死三位一组 —— 否则 `"1,2"`（常见于「1,2,3」这类并列值）
 * 也会被当成数字，反而把正常文本报成脏数据。
 */
export const NUMERIC_TEXT_RE = /^[+-]?(?:(?:\d{1,3}(?:,\d{3})+)(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?%?$/


/**
 * 首行是不是「合并大标题」，真表头在下一行。
 *
 * 判据刻意保守：首行最多 1 格有内容（合并标题的特征），次行至少 3 格、
 * 且六成以上是文字（数据行很少长这样）。两条都满足才认。
 *
 * 为什么值得单独判一次：默认 header:true 会把大标题当表头，
 * 于是**真表头那一行被当成数据**统计进去 —— 35 行的表报成 36 行，
 * 「学号」这个字也成了一个学号，主键去重数从 32 变成 33。
 * 列名还是空的时候，按列名做的任何判断（主键重复、同值异型）都失效。
 */
export function titleRowAhead(matrix, width) {
    if (!matrix || matrix.length < 3 || width < 3) return false
    const f1 = (matrix[0] || []).filter((v) => !isBlankValue(v)).length
    if (f1 > 1) return false
    const row2 = matrix[1] || []
    const filled2 = row2.filter((v) => !isBlankValue(v)).length
    const texts2 = row2.filter((v) => typeof v === 'string' && String(v).trim()).length
    return filled2 >= 3 && texts2 / Math.max(1, filled2) >= 0.6
}

/*
 * 主键列的行数 / 去重数对不上。
 *
 * 「三个专业各多少人」最常见的错不是算错，是**根本没算**：把数据行数当人数。
 * 表里 35 行、其中 3 行是同一人录两遍，报出来就是 35 人，而备注列写着「重复录入」。
 *
 * 实测过的现场：模型报「人数按数据行计算」，35/32/27、合计 94，
 * 然后建议改成 =COUNTA(A3:A37) 让汇总「不再过期」—— 把写死的错数升级成公式化的错数。
 * 它并不是没数据：profile_range 早就给了 filled=35、distinct=32，
 * 只是没人告诉它这两个数该相减。所以列名像主键时，直接摆出三个数。
 *
 * 只认强主键名。手机号、邮箱不进这个名单 —— 一家人共用一个号码是常态，
 * 报了反而制造假警报，而这种警报会训练出「忽略提示」的习惯。
 */
const KEY_HEADER_RE = /学号|编号|工号|员工号|身份证|证件号|卡号|单号|订单号|运单号|会员号|考号|准考证/i
const KEY_EXACT_RE = /^(id|no|code|key|sn|uuid)$/i

/** 列名看起来是不是主键（`学号（2026）` 这类后缀也认）。 */
export function looksLikeKey(head) {
    if (!head) return false
    const h = String(head).trim()
    if (!h) return false
    /* 去掉「学号（2026级）」这种后缀再比一次英文缩写 */
    const bare = h.replace(/[\s（(【\[].*$/, '')
    return KEY_HEADER_RE.test(h) || KEY_EXACT_RE.test(bare)
}

/**
 * 主键列的重复情况：行数、去重数、重复几行。
 * @returns {{rows:number, distinct:number, duplicateRows:number}|null}
 */
export function keyDupInfo(head, filled, distinct) {
    if (!looksLikeKey(head) || !(filled > 0)) return null
    const dup = filled - distinct
    return dup > 0 ? { rows: filled, distinct, duplicateRows: dup } : null
}

/** 给上面这份重复情况配一句话：把「该用哪个数」直接说出来。 */
export function keyDupNote(head, kd) {
    return `按「${head}」看：${kd.rows} 行只有 ${kd.distinct} 个不同值，${kd.duplicateRows} 行是重复的。` +
        `报人数/条数用 ${kd.distinct}，不要用行数 ${kd.rows} —— 直接用行数会把同一人算两遍。`
}

/**
 * 读出「文本型数字」的分布。
 * GPA 列存成文本时 `>=3.5` 按文本比较，可能全真或全假，而值看起来完全正常。
 * 不点名的话模型只会照着假数据继续算。
 */
function scanNumericText(matrix, b) {
    let count = 0
    let idLike = 0
    const samples = []
    for (let i = 0; i < matrix.length; i++) {
        for (let j = 0; j < (matrix[i] || []).length; j++) {
            const v = matrix[i][j]
            if (typeof v !== 'string') continue
            if (!NUMERIC_TEXT_RE.test(v.trim())) continue
            /*
             * 学号、身份证、运单号这类长数字串**本来就该是文本**。
             *
             * 以前 20260117 和 3.98 一起被算进 numericText.count，
             * 回执写着「2 个格子是文本型数字」，模型据此把学号「转成数值」——
             * 而学号一旦变数字，前导零和唯一性都没了，VLOOKUP 也匹配不上。
             * 8 位以上纯数字按标识符处理：不算脏数据，但单独报个数，不静默丢。
             */
            if (/^\d{8,}$/.test(v.trim())) { idLike++; continue }
            count++
            if (samples.length < 4) samples.push(`${cellRef(b.row1 + i, b.col1 + j)}="${v.trim()}"`)
        }
    }
    return idLike ? { count, samples, idLike } : { count, samples }
}


/**
 * 读取区域内容。
 * @param {string} target 区域地址
 * @param {object} [opt]
 * @param {boolean} [opt.formula] 是否返回公式而非计算值
 * @param {number} [opt.maxRows] 最大返回行数
 */
export function read(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, auto, book, hadBook } = range(target)
    /*
     * 默认行数不再当限制：显式区域和整表都交给**字符预算**决定。
     *
     * 以前整表只给 40 行：290 行的表，默认能装 106 行却只回 40 行，
     * 要翻 8 页；「读清楚这张表」变成 8 轮往返。行数不该是隐形的第二道限制。
     */
    const fallback = 5000
    /*
     * maxRows 传成 "2" / "ten" 时不能静默忽略。
     * 以前 `Number.isFinite("2")` 是 false → 当成没传 → 返回全部行、truncated:false，
     * 调用方以为「已经按 2 行截断了」，实际拿到 8 行。
     * 能当数字用的字符串照收，真不是数字就报出来。
     */
    const coercePositive = (v, name) => {
        if (v === undefined || v === null || v === '') return null
        const n = typeof v === 'string' ? Number(v.trim()) : v
        if (Number.isFinite(n) && n > 0) return Math.floor(n)
        throw codedError('EARGS', `${name} 要是个正整数，收到「${v}」`, {
            hint: `如 ${name}:100；不传则按字符预算自动定。`
        })
    }
    const maxRowsOpt = coercePositive(opt.maxRows, 'maxRows')
    const explicitRows = maxRowsOpt !== null
    let maxRows = explicitRows ? maxRowsOpt : fallback
    let limitedBy = 'maxRows'

    let b = rangeBounds(r)
    /*
     * 先按「列数 × 粗估每格 3 字符」把 maxRows 收到预算附近，再去读。
     *
     * 不然读一张 10 万行的表会先把 5000 行 × 20 列（10 万格）搬进内存，
     * 再由字符预算砍到 150 行 —— 真机上这一下就是几秒到十几秒。
     * 只是粗估，最终仍由字符预算精确裁；估少了会由 budgetCut 补足分页。
     */
    if (!explicitRows && !opt.noBudget) {
        const hintChars = Number.isFinite(opt.maxChars) && opt.maxChars > 0 ? opt.maxChars : 12000
        /* 预估算列数时用「实际用到的列」：A1:AZ1000 里 AZ 之后全是空列，不该按 52 列估 */
        let estCols = b.cols
        try {
            const u0 = usedBounds(ws)
            if (u0 && u0.col2 >= b.col1) estCols = Math.min(b.cols, u0.col2 - b.col1 + 1)
        } catch { /* 取不到就按请求列数 */ }
        const estRows = Math.ceil(hintChars / Math.max(1, estCols * 3))
        maxRows = Math.min(maxRows, Math.max(40, estRows))
    }
    let totalRows = b.rows
    /*
     * 显式给了预算（maxCells / maxChars）就不要再被默认的 200 行挡住。
     *
     * 实测：`maxChars:30000` 仍然只回 200 行 —— 用户以为「我给了更大的预算」，
     * 实际是默认 maxRows 先封顶，预算参数等于没生效。给了预算就让它按预算走。
     */
    if (!explicitRows && (Number.isFinite(opt.maxCells) || Number.isFinite(opt.maxChars))) {
        maxRows = Math.min(Math.max(maxRows, 5000), Math.max(1, totalRows))
    }
    /*
     * maxCells：按「格数」而不是「行数」给预算。
     * 20 列宽表和 3 列窄表同样 50 行，体积差 6 倍 —— 用行数当预算必然一边浪费一边截断。
     */
    if (Number.isFinite(opt.maxCells) && opt.maxCells > 0) {
        const byCells = Math.max(1, Math.floor(opt.maxCells / Math.max(1, b.cols)))
        if (byCells < maxRows) { maxRows = byCells; limitedBy = 'maxCells' }
    }
    let clipped = null

    // 整列/整行这类超大区域（A:A 是 104 万行、1:1 是 16384 列）：
    // 裁剪到实际数据区，否则会把满屏 null 塞进上下文，白烧 token。
    if (b.rows > 5000 || b.cols > 200) {
        const nb = shrinkToUsed(ws, b)
        if (nb) {
            b = nb
            /* 收缩后 totalRows 必须跟着改：A:A 的「共 1048576 行」会让人计划翻 4000 页 */
            totalRows = b.rows
            clipped = `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
        }
    }

    /*
     * 数据区到哪。
     *
     * `A1:T3000` 的 totalRows 是 3000，但表里只有 290 行 —— 按 3000 计划翻页，
     * 翻到第 3 页就会拿到一行 null，而 `empty:true` 的文案会让人以为「表是空的」。
     * 这里把「请求区域」和「真实数据区」分开：totalRows 仍是请求行数，
     * dataRows / dataEndsAt 说明数据到哪，翻页也以数据区为界。
     */
    let dataRows = totalRows
    let dataEndsAt = ''
    try {
        const used = usedBounds(ws)
        const hit = used.row2 >= b.row1 && used.col2 >= b.col1
        dataRows = hit ? Math.max(0, Math.min(b.row2, used.row2) - b.row1 + 1) : 0
        dataEndsAt = `${sn}!${cellRef(Math.max(1, used.row2), Math.max(1, used.col2))}`
    } catch { /* 取不到就按请求区域算 */ }

    /*
     * 筛选状态 + 分页。
     *
     * 顺序很重要：先按 offset 定位到「真正要读的那一段」，再判断这一段里
     * 哪些行被隐藏 —— 否则隐藏行的计数会算到别的窗口上。
     */
    const filter = filterState(ws)
    /*
     * offset 既认数字也认数字字符串。
     * 模型/JSON 经常把 150 写成 "150"；以前会被当成 0，于是「翻到第二页」
     * 实际又回了第一页，而且看起来完全正常。
     */
    const offsetNum = Number(opt.offset)
    const offset = Number.isFinite(offsetNum) && offsetNum > 0 ? Math.floor(offsetNum) : 0
    /* 负数以前静默当 0：等于悄悄重读第一页，还看不出来 */
    const offsetNegative = Number.isFinite(offsetNum) && offsetNum < 0
    /*
     * 翻页以**数据区**为界，不以请求区域为界。
     * `A1:T3000` 里只有 290 行，offset:295 不该回「一行 null + 空表」。
     */
    const pageLimit = Math.min(b.rows, dataRows || b.rows)
    /* offset:0 读空表要回 empty，不是「offset 越界」 */
    if (offset > 0 && offset >= pageLimit) {
        const beyondData = dataRows > 0 && offset >= dataRows && dataRows < b.rows
        return {
            sheet: sn, address: addr, rows: 0, cols: b.cols, totalRows,
            offset, truncated: false, hasMore: false,
            ...(dataRows < totalRows ? { dataRows, dataEndsAt } : {}),
            offsetBeyond: true,
            offsetBeyondNote: beyondData
                ? `offset:${offset} 已超出数据区（${dataEndsAt}，共 ${dataRows} 行）；` +
                  `请求区域到第 ${b.rows} 行，但后面是空白。要重读请传 offset:0。`
                : `offset:${offset} 已超过区域行数（共 ${b.rows} 行），没有可返回的行；要重读请传 offset:0。`,
            ...(offsetNegative ? { offsetNote: `offset:${Number(opt.offset)} 为负数，已按 0 处理。` } : {}),
            ...(filter.on ? { filter } : {}),
            values: []
        }
    }
    if (offset > 0) {
        b = { ...b, row1: b.row1 + offset, rows: b.rows - offset }
    }

    /*
     * 可见性只判断一次，两种用途分开：
     *   - 报数（hiddenRows）需要知道有多少行被隐藏；
     *   - 过滤只在「有筛选且没显式要全部」时生效。
     * visibleOnly:false 是明确的「我就是要连隐藏行一起看」，
     * 不能因为检测到筛选就把行吞掉 —— 那会让全量核对变成不可能。
     */
    let visible = null
    if (filter.on || opt.visibleOnly) visible = visibleRowFlags(ws, b)
    const dropHidden = !!visible && opt.visibleOnly !== false

    const values = readMatrix(ws, r, b, opt.formula ? 'formula' : 'value', maxRows)

    // 裁掉尾部整行/整列都为空的「假数据」。
    //
    // 原因：WPS 的 UsedRange 会把「只设过格式」的空行也算进数据区。
    // 用户那张表 A1:G1000 里其实只有 2 行有内容，剩下 998 行全是空串，
    // 原样返回等于把 998 行噪音塞进上下文（还以为是真实数据）。
    //
    // 只在「区域是我们自己扩出来的」时才裁：auto（整表）或 clipped（整列/整行收缩）。
    // 用户明确要 A1:A20 就老老实实返回 20 行 —— 否则「读一下看看空了没」这种
    // 检查会被裁得看不出结论。
    let keepRows = values.length
    let keepCols = values.length ? values[0].length : 0
    /*
     * 尾部整行/整列空白只在「整表/整列收缩」或较大范围稀疏区域（>400 格，或 ≥50 行且 ≥150 格，非公式模式）时裁掉；
     * 小范围显式读取（如 A1:A3、K1:K3 核对公式）按请求尺寸原样返回，避免吞掉未重算的公式行。
     */
    if (auto || clipped || (!opt.formula && (b.rows * b.cols > 400 || (b.rows >= 50 && b.rows * b.cols >= 150)))) {
        while (keepRows > 1 && values[keepRows - 1].every(isBlankValue)) keepRows--
        while (keepCols > 1 && values.slice(0, keepRows).every((row) => isBlankValue(row[keepCols - 1]))) keepCols--
    }

    /*
     * 布尔值保持布尔，不转成 "TRUE"/"FALSE" 文本。
     *
     * 曾经为了和 replace_cells / find_cells 的文本匹配对齐，把 true/false
     * 统一成字符串。结果是模型拿到 "FALSE" 这类字符串塞进 IF/比较式，
     * 一律按文本处理，判断直接反了 —— 这比匹配不上严重得多。
     * 现在返回 JSON 布尔：下游 IF、>=、COUNTIF 全部按逻辑值处理，
     * 需要文本时模型自己会加引号。查找/替换侧则同时认布尔与文本。
     */
    let boolCells = 0
    const normBool = (v) => {
        if (v === true || v === false) { boolCells++; return v }
        return v
    }
    const sliced = values.slice(0, keepRows)
    /*
     * 可见性过滤：out 只装可见行，rowMap 记住每行原本落在哪。
     * 报错地址必须用 rowMap —— 直接用 i 偏移会在筛选后指到隐藏行上。
     */
    const rowMap = []
    for (let i = 0; i < sliced.length; i++) {
        if (dropHidden && !visible[i]) continue
        rowMap.push(b.row1 + i)
    }
    const out = rowMap.map((absRow) => sliced[absRow - b.row1].slice(0, keepCols).map(normBool))

    /*
     * 读取预算。
     *
     * 以前只有 maxRows（默认 200）—— 但结果还要过一遍 3000 字符的传输裁剪，
     * 于是「A75:N126 共 52 行」实际只回来 3 行，而 rows/totalRows 都写着 52，
     * valuesTruncated 又不说为什么。用户只能 offset 一页页翻，52 行要 6~7 轮。
     *
     * 现在读取自己在**行数 × 字符**双预算内裁到「一次能装下」，并把原因写清楚。
     * 默认 12000 字符（约 3~4K token）—— 足够 50 行 × 20 列的常规表，
     * 又不至于一次读 500 行把上下文吃光。要更多就显式给 maxCells / maxChars。
     */
    const READ_CHAR_BUDGET = 12000
    const budgetChars = Number.isFinite(opt.maxChars) && opt.maxChars > 0
        ? Math.min(Math.floor(opt.maxChars), 40000)
        : READ_CHAR_BUDGET
    const allRowMap = rowMap.slice()
    let budgetCut = 0
    let usedChars = 0
    if (!opt.noBudget) {
        let keepRow = 0
        for (; keepRow < out.length; keepRow++) {
            let len = 2
            try { len = JSON.stringify(out[keepRow]).length + 2 } catch { len = 40 }
            /* 至少给一行：单行超预算也让它出来，否则调用方永远拿不到这一行 */
            if (keepRow > 0 && usedChars + len > budgetChars - 900) break
            usedChars += len
        }
        if (keepRow < out.length) {
            budgetCut = out.length - keepRow
            out.length = keepRow
            rowMap.length = keepRow
        }
    }
    const budgetReason = budgetCut
        ? `本次只返回 ${out.length} 行（预算 ${budgetChars} 字符）；继续读传 offset:${
            (offset + (rowMap.length ? rowMap[rowMap.length - 1] - b.row1 + 1 : 0))}`
        : ''

    const hiddenInWindow = visible ? visible.slice(0, sliced.length).filter((f) => !f).length : 0
    const omittedRows = values.length - keepRows
    const omittedCols = (values[0] ? values[0].length : 0) - keepCols

    // 错误值扫描：读到 #REF! / #N/A 时模型容易当成普通文本继续算下去，
    // 结果是「算出了一个数」但其实底数是坏的。这里明确点名。
    // 用全局 ERR_RE —— 错误值已由 patchErrorCells 从 null 补成文本，这里只负责点名。
    const errorCells = []
    for (let i = 0; i < out.length && errorCells.length < 6; i++) {
        for (let j = 0; j < (out[i] || []).length; j++) {
            const v = out[i][j]
            if (typeof v === 'string' && ERR_RE.test(v.trim())) {
                errorCells.push(`${cellRef(rowMap[i], b.col1 + j)}=${v.trim()}`)
            }
        }
    }

    /*
     * 公式表读回空值 —— 必须给出诊断，否则模型会断言「这一列没有数据」。
     *
     * 两种触发方式：
     *   ① opt.verify=true：主动读一次公式，逐格比对「有公式但值空」；
     *   ② 整块读回全空：自动做一次公式探测（只多一次跨进程调用），
     *      这是最容易被误判成「表是空的」的场景。
     */
    let verify = null
    const allBlank = out.length > 0 && out.every((row) => row.every(isBlankValue))
    const needProbe = !!opt.verify || allBlank
    if (needProbe) {
        try {
            // 诊断始终针对「窗口内的原始行」（sliced），与返回的可见行解耦：
            // 否则筛选后 out 比 sliced 短，公式和值会错行。
            const probeRows = Math.min(b.rows, sliced.length)
            const formulas = readMatrix(ws, r, { ...b, rows: probeRows }, 'formula', probeRows)
            let withFormula = 0
            const blanks = []
            for (let i = 0; i < formulas.length; i++) {
                for (let j = 0; j < (formulas[i] || []).length; j++) {
                    const f = formulas[i][j]
                    if (typeof f !== 'string' || !f.startsWith('=')) continue
                    withFormula++
                    const v = (sliced[i] || [])[j]
                    if (isBlankValue(v) && blanks.length < 8) blanks.push(cellRef(b.row1 + i, b.col1 + j))
                }
            }
            if (withFormula) {
                verify = {
                    formulas: withFormula,
                    blankResults: (() => {
                        let n = 0
                        for (let i = 0; i < formulas.length; i++) {
                            for (let j = 0; j < (formulas[i] || []).length; j++) {
                                const f = formulas[i][j]
                                if (typeof f === 'string' && f.startsWith('=') && isBlankValue((sliced[i] || [])[j])) n++
                            }
                        }
                        return n
                    })(),
                    ...(blanks.length ? { samples: blanks } : {})
                }
            }
        } catch { /* 探测失败不影响读取结果 */ }
    }

    const numText = scanNumericText(out, { row1: rowMap[0] ?? b.row1, col1: b.col1 })
    const returnedRows = out.length
    /*
     * 游标按「已经看过的行」推进，而不是按返回行数：
     * 否则尾部整段被隐藏时 consumed 会变成 0，下一页原地打转。
     * 因预算截断时，只看真正返回到的最后一行 —— 否则会跳过没读的行。
     */
    const examined = budgetCut
        ? (returnedRows ? allRowMap[returnedRows - 1] - b.row1 + 1 : 0)
        /*
         * 用 values.length（读完的窗口行数），不是 sliced.length（裁掉尾部空白后）。
         * 否则 A1:A100 里只有 10 行有字时，会回 hasMore:true、nextOffset:10，
         * 让人对着 90 行空白一直翻页。
         */
        : values.length
    const hasMore = offset + examined < Math.min(totalRows, dataRows || totalRows)

    /*
     * 空表要明确说「是空的」。
     *
     * `Sheet1` 被拆空之后 read_range 返回 values: []，
     * 和「读取失败」在文本上完全一样 —— 模型会继续沿用上一轮的结论，
     * 或者换着地址反复重读。这里给一个可判定的空标记。
     */
    const noContent = !out.some((row) => row.some((v) => !isBlankValue(v)))

    /*
     * 跨簿歧义：不带 [簿名] 的地址在多簿环境下可能读错表。
     * 读取不改数据，所以给的是提示而不是警告 —— 但结论同样会串台。
     */
    const guards = bookGuards(book, sn, !!hadBook)

    return {
        sheet: sn,
        address: addr,
        // 跨簿读的时候必须说明数据来自哪本，否则多簿并行时结论会串台
        ...(book ? { book } : {}),
        rows: returnedRows,
        cols: keepCols,
        totalRows,
        // 分页字段统一口径：truncated / nextOffset / nextAddress / truncatedNote（见 truncTail）
        ...(offset ? { offset } : {}),
        ...(offsetNegative ? { offsetNote: `offset:${Number(opt.offset)} 为负数，已按 0 处理。` } : {}),
        ...(budgetCut ? {
            budget: {
                rows: returnedRows,
                chars: usedChars,
                maxChars: budgetChars,
                droppedRows: budgetCut
            },
            truncatedReason: 'budget',
            budgetNote: budgetReason +
                `。这是「一次能安全装下」的上限，不是数据边界：要更多传 maxChars:${budgetChars * 2}（上限 40000）或 maxCells；` +
                '整表统计请用 profile_range / analyze_sheet，不要靠翻页累加。'
        } : {}),
        /*
         * 另两种「预算相关」的情况也要带 budget：
         *   - maxCells 先封顶（字符还没用完）：不给 budget 的话，回执里只有
         *     truncatedWhy:'maxCells'，调用方得换一套字段才知道为什么只给 20 行；
         *   - 单行本身就超预算：droppedRows=0 不是「没算」，而是「整行都给了」。
         */
        ...(hasMore && limitedBy === 'maxCells' && !budgetCut ? {
            budget: {
                rows: returnedRows, chars: usedChars, maxChars: budgetChars,
                droppedRows: Math.max(0, Math.min(totalRows, dataRows || totalRows) - returnedRows),
                limitBy: 'maxCells'
            },
            truncatedReason: 'maxCells',
            budgetNote: `按 maxCells 收窄到 ${returnedRows} 行（${b.cols} 列）。` +
                '要更多传更大的 maxCells，或直接不传、让字符预算决定。'
        } : {}),
        ...(!budgetCut && usedChars > budgetChars ? {
            overBudget: true,
            budget: { rows: returnedRows, chars: usedChars, maxChars: budgetChars, droppedRows: 0 },
            budgetNote: `这一行本身就有 ${usedChars} 字符，超过预算 ${budgetChars}；` +
                '为保证整行完整，没有拆行。需要更小就别按整行读（换列范围或 maxRows）。'
        } : {}),
        ...truncTail({
            truncated: hasMore || budgetCut,
            nextOffset: offset + examined,
            nextAddress: `${sn}!${cellRef(b.row1 + examined, b.col1)}:${cellRef(b.row2, b.col2)}`,
            note: `已返回第 ${offset + 1}~${offset + examined} 行（共 ${totalRows} 行），` +
                `还剩 ${totalRows - offset - examined} 行；继续读传 offset:${offset + examined}。`
        }),
        hasMore,
        ...(hasMore && budgetCut ? { truncatedWhy: 'both' }
            : hasMore ? { truncatedWhy: limitedBy === 'maxCells' ? 'maxCells' : 'rows' }
            : budgetCut ? { truncatedWhy: 'budget' } : {}),
        /*
         * 空表 / 空区域必须说「是空的」。
         *
         * `Sheet1` 被拆空后 read_range 只回 values: []，和「读取失败」在文本上
         * 一模一样 —— 模型会沿用上一轮的结论，或者换着地址反复重读。
         * 给一个可判定的 empty 标记，并说清是哪一种空。
         */
        ...(noContent ? {
            empty: true,
            emptyNote: (auto || clipped)
                ? `空表：${addr} 没有已用内容（整块都是空白）。不要沿用上一轮的数据结论；` +
                  '如果是刚被拆空的，请重新确认目标表是否写错。'
                : `空区域：${addr} 全部为空白（不是读取失败）。不要据此沿用上一轮的数据结论。`
        } : {}),
        ...guards,
        ...(filter.on ? { filter } : {}),
        /*
         * 有筛选却读不到可见性时，必须明说。
         * 静默退回「读全部」正是这条缺陷最危险的地方：结果看起来正常，
         * 统计里却混进了本来被用户隐藏掉的行。
         */
        ...(filter.on && filter.filterMode && !visible ? {
            visibilityUnknown: true,
            // 不叫 warning：同一个返回对象里还有「错误值」的 warning，会被后面的键覆盖掉
            visibilityWarning: '该表开启了筛选，但当前版本读不到行的隐藏状态，本次结果可能包含被隐藏的行。' +
                '做统计前先请用户取消筛选，或改用「筛选→导出新表」再统计。'
        } : {}),
        ...(hiddenInWindow ? {
            hiddenRows: hiddenInWindow,
            hiddenNote: dropHidden
                ? `本区域有 ${hiddenInWindow} 行被筛选隐藏，本次没有返回；要做全量统计传 visibleOnly:false。`
                : `本区域有 ${hiddenInWindow} 行被筛选隐藏，但按 visibleOnly:false 已包含在结果里。`
        } : {}),
        ...(clipped ? { clippedTo: clipped } : {}),
        ...(dataRows < totalRows ? {
            dataRows,
            dataEndsAt,
            dataNote: `请求区域到第 ${b.row1 + totalRows - 1} 行，但数据只到 ${dataEndsAt}（${dataRows} 行）；` +
                '翻页以数据区为界，不会返回尾部空白。'
        } : {}),
        // 别换着窗口重读：这一段就是按预算算好的，按 nextOffset 续读最省轮次。
        ...(hasMore
            ? { hint: `本次返回第 ${offset + 1}~${offset + examined} 行（共 ${totalRows} 行）。继续读用 offset:${offset + examined}；做去重/计数/求均值请改用 profile_range；做筛选导出、多表合并去重或按列拆分成多张分表请直接用 filter_to_sheet（支持 sources/splitBy/dedupeBy），切勿分页搬运全表！` }
            : {}),
        ...(omittedRows || omittedCols
            ? { blankTrailing: `${omittedRows} 行 × ${omittedCols} 列尾部空白已省略` }
            : {}),
        ...(boolCells ? {
            booleanCells: boolCells,
            booleanNote: `${boolCells} 个逻辑值返回为 JSON 布尔（true/false，不是文本 "TRUE"/"FALSE"）。` +
                '可直接用于 IF、>=、COUNTIF 等判断；写回时原样传 true/false 即可。'
        } : {}),
        ...(numText.count || numText.idLike ? {
            numericText: {
                count: numText.count,
                samples: numText.samples,
                ...(numText.idLike ? { idLike: numText.idLike } : {})
            },
            ...(numText.count ? {
                numericTextNote: `${numText.count} 个格子是「文本型数字」（如 ${numText.samples.join('、')}）。` +
                    '它们在公式里按文本比较，`>=3.5` 这类判断会得出错误结果；' +
                    '需要数值化时用 =VALUE(单元格) 或整列转成数值后再算。'
            } : {}),
            /* 学号这类长数字串不是脏数据：反过来，转成数值才是错 */
            ...(numText.idLike ? {
                idLikeNote: `另有 ${numText.idLike} 个长数字串（学号/身份证/单号这类）本来就是文本，` +
                    '不算脏数据，也不要转成数值 —— 转了会丢前导零、破坏唯一性。'
            } : {})
        } : {}),
        ...(errorCells.length ? { errorCells, warning: `区域内有错误值（${errorCells.join('、')}），这些格子的数不能直接参与计算。用 read_range 的 formula:true 可看到出错的公式原文。` } : {}),
        ...(verify && verify.blankResults
            ? {
                verify,
                warning: `${verify.blankResults} 个有公式的格子读回空值（如 ${(verify.samples || []).slice(0, 3).join('、') || '—'}）。` +
                    '可能是公式未重算、被引用区域为空、或数组公式没生效 —— 不要据此判定「数据缺失」。' +
                    '下一步：调用 recalculate（full:true 可强制全量重算），再用 read_range 复查；' +
                    '若仍为空，用 formula:true 读出公式原文核对引用地址。'
            }
            : verify ? { verify } : {}),
        ...(() => {
            const conds = Array.isArray(opt.where) ? opt.where : (opt.where && typeof opt.where === 'object' ? [opt.where] : [])
            if (!conds.length || !out.length) return { values: out }
            const hsR = headerSpec(opt.header, out, b)
            const hRow = hsR.on ? (out[hsR.rel - 1] || []) : []
            const startData = hsR.on ? hsR.rel : 0
            const resolveReadCol = (spec) => {
                const raw = String(spec ?? '').trim()
                if (hsR.on) {
                    const want = normHeader(raw)
                    const hit = hRow.findIndex((x) => normHeader(x) === want)
                    if (hit >= 0) return hit
                }
                if (/^\d+$/.test(raw)) {
                    const n = Number(raw) - 1
                    if (n >= 0 && n < b.cols) return n
                }
                if (/^[A-Za-z]{1,3}$/.test(raw)) {
                    const rel = colToNum(raw.toUpperCase()) - b.col1
                    if (rel >= 0 && rel < b.cols) return rel
                }
                throw codedError('ENOENT', `where 条件找不到列「${raw}」`, {
                    hint: `可用表头：${hRow.slice(0, 12).filter(Boolean).join('、') || '（无）'}（也可传列字母或序号）。`
                })
            }
            const parsed = conds.map((c) => ({ colIdx: resolveReadCol(c.column ?? c.col), op: c.op, value: c.value }))
            const headerSlice = out.slice(0, startData)
            const dataRowsFiltered = out.slice(startData).filter((row) => parsed.every((c) => evalCondition(row[c.colIdx], c.op, c.value)))
            return {
                filtered: true,
                whereApplied: true,
                where: conds,
                totalDataRows: Math.max(0, out.length - startData),
                matchedRows: dataRowsFiltered.length,
                values: [...headerSlice, ...dataRowsFiltered]
            }
        })()
    }
}

/** 统一条件求值器，供 read(where) 与 groupSummary(where / countif / sumif / avgif) 复用。 */
export function evalCondition(val, rawOp, target) {
    const op = String(rawOp || '=').trim().toLowerCase()
    if (op === 'empty') return isBlankValue(val)
    if (op === 'not_empty') return !isBlankValue(val)
    if (op === 'contains') return String(val ?? '').toLowerCase().includes(String(target ?? '').toLowerCase())
    if (op === 'not_contains') return !String(val ?? '').toLowerCase().includes(String(target ?? '').toLowerCase())
    if (op === 'in') {
        const list = Array.isArray(target) ? target : String(target ?? '').split(/[,，;；]/).map((x) => x.trim())
        const vs = String(val ?? '').trim()
        return list.some((x) => String(x ?? '').trim() === vs)
    }
    const nv = toNumberish(val)
    const nt = toNumberish(target)
    if (op === '>' || op === '>=' || op === '<' || op === '<=') {
        if (isBlankValue(val)) return false
        if (nt !== null && nv === null) return false
    }
    if (nv !== null && nt !== null) {
        if (op === '=' || op === '==') return nv === nt
        if (op === '!=' || op === '<>') return nv !== nt
        if (op === '>') return nv > nt
        if (op === '>=') return nv >= nt
        if (op === '<') return nv < nt
        if (op === '<=') return nv <= nt
    }
    const sv = String(val ?? '').trim()
    const st = String(target ?? '').trim()
    if (op === '=' || op === '==') return sv === st
    if (op === '!=' || op === '<>') return sv !== st
    if (op === '>') return sv > st
    if (op === '>=') return sv >= st
    if (op === '<') return sv < st
    if (op === '<=') return sv <= st
    return false
}


/** 当前活动工作表名（拿不到就返回空串）。 */
export function activeSheetName(wbArg) {
    try {
        /*
         * 必须能问「指定簿的活动表」。
         * manage_sheet({action:"list", book:"学院A"}) 以前一律回报活动簿的活动表：
         * 列的是学院A 的表，activeSheet 却是总表的「汇总」—— 用户据此判断
         * 「当前在哪张表」会完全错位。
         */
        const wb = wbArg || workbook()
        if (!wb) return ''
        const ws = wb.ActiveSheet
        const n = sheetName(ws)
        /*
         * 工具表不能当「当前表」回报。
         *
         * `Sheets.Add()` 会把新表设为活动表，而 `_口径`、`_备份_*` 都是工具
         * 顺手建的过程表。写一次口径定义后，`manage_sheet list` 就会说
         * 「表有：行管、环工、汇总；当前表：_口径」—— 列表里根本没有 `_口径`
         * （被折叠了），自相矛盾，用户也不知道自己什么时候切过去的。
         * 落在工具表上时回落到第一张业务表。
         */
        if (n === SPEC_SHEET || n.startsWith(BACKUP_PREFIX)) {
            const { normal } = splitBackups(sheetNames(wb))
            return normal[0] || n
        }
        return n
    } catch { return '' }
}


/**
 * 当前选区信息。
 * 必须带表名与「几个区域」：用户说「把这块改成红色」时，模型要知道是哪张表的哪块；
 * 多区域（A1:B2,D4:E2）不能当一块读值，地址里的逗号也要保留。
 * 只做 3~4 次 JSAPI 调用；读值留给 selectionSnapshot()。
 */
export function selection() {
    const A = app()
    const sel = A.Selection
    if (!sel) return null

    let address = ''
    try { address = sel.Address ? String(sel.Address()) : '' } catch { address = '' }

    const b = rangeBounds(sel)
    const raw = address.replace(/\$/g, '')
    const areas = raw ? raw.split(',').length : 1

    return {
        sheet: activeSheetName(),
        address: raw,
        row: b.row1,
        column: b.col1,
        rows: b.rows,
        cols: b.cols,
        cells: b.rows * b.cols,
        areas
    }
}


/**
 * 选区的「可直接进提示词」快照：地址 + 尺寸 + 前几行内容。
 * 只在真要发消息时调一次 —— 每选一次就读整块会拖慢 WPS 的 JS 线程。
 * @param {number} [opt.maxRows] 预览行数上限，默认 3
 */
export function selectionSnapshot(opt = {}) {
    const sel = selection()
    if (!sel || !sel.address) return null

    const out = { ...sel }
    const maxRows = Math.min(Math.max(Number(opt.maxRows) || 3, 1), 10)

    /*
     * 多区域与超大选区只给地址。
     *
     * 多区域读回来是一个「按首区域裁剪」的矩阵，行列会骗人；
     * 上万个格子读一遍更没必要 —— 地址本身已经足够模型定位。
     */
    if (sel.areas > 1 || sel.cells > 20000) {
        out.previewSkipped = sel.areas > 1 ? 'multiArea' : 'tooLarge'
        return out
    }

    try {
        const got = read(sel.address, { maxRows })
        out.preview = got.values
        out.previewRows = got.rows
        out.hasMoreRows = !!(got.hasMore || (got.totalRows && got.totalRows > got.rows))
        if (got.hiddenRows) out.hiddenRows = got.hiddenRows
    } catch {
        // 读不到内容不影响定位：地址照样能交给模型
        out.previewSkipped = 'readFailed'
    }
    return out
}


/** 定位到最后一行（xlDown = 4）。 */
export function lastRow(target = 'A1', sheetRef) {
    const { r } = range(target, sheetRef)
    const end = r.End(4)
    return { row: end ? end.Row : r.Row }
}


/** 定位到最后一列（xlRight = 2）。 */
export function lastColumn(target = 'A1', sheetRef) {
    const { r } = range(target, sheetRef)
    const end = r.End(2)
    return { column: end ? end.Column : r.Column }
}


/**
 * 整表概览。
 *
 * 早期实现就是「大号 read_range」：把 A1:J11 的原始值整块吐回来。
 * 行一多就被 maxRows 裁断，模型看到的只是前 N 行数据，既不知道每列是什么，
 * 也不知道哪列有空、哪列是分类。现在改为逐列摘要：表头名、类型、空值数、
 * 去重数、样本值 —— 这才是「这表长什么样」该回答的问题。
 */
export function sheetSnapshot(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    const maxRows = Number.isFinite(opt.maxRows) && opt.maxRows > 0 ? Math.floor(opt.maxRows) : 500
    const headerOpt = opt.header === undefined ? true : !!opt.header
    const b = rangeBounds(r)
    const values = readMatrix(ws, r, b, 'value', maxRows)

    const headerIdx = (headerOpt && values.length > 1) ? 0 : -1
    /* 首行是合并大标题时真表头在下一行：不改的话真表头会当成数据统计进去 */
    const titleSkipped = headerIdx === 0 && titleRowAhead(values, b.cols)
    const headIdx = titleSkipped ? 1 : headerIdx
    const headerRow = headIdx >= 0 ? (values[headIdx] || []) : []
    const data = headIdx >= 0 ? values.slice(headIdx + 1) : values

    const columns = []
    for (let j = 0; j < b.cols; j++) {
        let blanks = 0
        let nums = 0
        let texts = 0
        const distinct = new Set()
        const sample = []
        for (const row of data) {
            const v = row ? row[j] : null
            if (isBlankValue(v)) { blanks++; continue }
            if (typeof v === 'number') nums++
            else texts++
            const key = typeof v === 'number' ? `n:${roundSignificant(v)}` : `s:${String(v).trim()}`
            distinct.add(key)
            if (sample.length < 3) sample.push(v)
        }
        const filled = nums + texts
        const headName = headIdx >= 0 ? (isBlankValue(headerRow[j]) ? null : String(headerRow[j]).slice(0, 40)) : null
        const keyDup = keyDupInfo(headName, filled, distinct.size)
        columns.push({
            col: numToCol(b.col1 + j),
            header: headName,
            type: !filled ? 'empty' : (nums && texts ? 'mixed' : (nums ? 'number' : 'text')),
            filled,
            blanks,
            distinct: distinct.size,
            /* 主键列把「几行 / 几个值 / 重复几行」并排给：只给 filled 和 distinct，模型不会去减 */
            ...(keyDup ? {
                keyRows: keyDup.rows,
                keyDistinct: keyDup.distinct,
                duplicateRows: keyDup.duplicateRows
            } : {}),
            ...(sample.length ? { sample } : {})
        })
    }

    /* 已经自己识别出大标题了，就别再按首行报「表头可疑」 */
    const hdrCheck = (headerOpt && !titleSkipped) ? headerLikely(values) : { likely: true, reason: '' }
    /* 被表头吃掉的不是固定 1 行：跳过大标题时是 2 行 */
    const dataTotal = Math.max(0, b.rows - (headIdx >= 0 ? headIdx + 1 : 0))
    const sampled = dataTotal > data.length
    /*
     * 主键冲突提到顶层。
     * 放在 columns 里要模型自己扫一遍才看得到，而这一条直接推翻「本表有多少人」这个结论 ——
     * 结论级的信息不该埋在列级字段里。
     */
    const keyConflicts = columns.filter((c) => c.duplicateRows > 0)
    // 整张表实际用到第几行：只给了小区域时也能看出「表比看到的大」
    let sheetRows = null
    let structure = null
    try {
        const ub = usedBounds(ws)
        sheetRows = ub.row2
        const st = detectSheetStructure(ws, ub)
        structure = {
            headerRow: st.headerRow,
            headerRows: st.headerRows,
            dataStartRow: st.dataStartRow,
            dataEndRow: st.dataEndRow,
            dataRowCount: st.dataRowCount,
            keyCol: st.keyCol,
            columnMap: (st.columns || []).filter((c) => c.name).map((c) => `${c.colLetter}:${c.name}`)
        }
    } catch { /* ignore */ }
    return {
        sheet: sn,
        address: addr,
        ...(structure ? { structure } : {}),
        rows: data.length,          // 实际参与统计的行数（样本行数）
        // 抽样必须写在明面上：早期只返回 29 行，用户据此以为「表不大」，
        // 于是直接对 4986 行做了不可逆排序。
        sampleRows: data.length,
        dataRows: dataTotal,
        sampled,
        cols: b.cols,
        totalRows: b.rows,
        // 与 read_range/write_range 同一套截断字段：truncated + nextAddress + truncatedNote
        ...truncTail({
            truncated: sampled,
            nextAddress: `${sn}!${cellRef(b.row1 + data.length + (headIdx >= 0 ? headIdx + 1 : 0), b.col1)}:` +
                `${cellRef(b.row2, b.col2)}`,
            note: `统计只用到前 ${data.length} 行样本（全表 ${dataTotal} 行数据）；` +
                `要统计剩下的行请对 ${sn}!${cellRef(b.row1 + data.length + (headIdx >= 0 ? headIdx + 1 : 0), b.col1)} 起的区域再调用一次。`
        }),
        ...(sheetRows && sheetRows > b.row2 ? {
            sheetRows,
            sheetNote: `该工作表实际用到第 ${sheetRows} 行，本次只覆盖到第 ${b.row2} 行 —— 表比这份样本大得多。`
        } : {}),
        ...(sampled ? {
            note: `统计只基于前 ${data.length} 行样本（全表 ${dataTotal} 行，共 ${b.rows} 行含表头）。` +
                '要判断表有多大或做汇总，请用 profile_range，不要据此认定「表不大」。'
        } : {}),
        ...(headIdx >= 0 ? { headerRow: b.row1 + headIdx } : { headerRow: null }),
        ...(titleSkipped ? {
            titleRowSkipped: true,
            titleRowNote: `第 1 行是合并大标题，已把第 ${b.row1 + 1} 行当表头（列名来自它），数据从第 ${b.row1 + 2} 行起。`
        } : {}),
        ...(keyConflicts.length ? {
            keyConflict: keyConflicts.map((c) => ({
                col: c.col,
                header: c.header,
                rows: c.filled,
                distinct: c.distinct,
                duplicateRows: c.duplicateRows
            })),
            keyConflictNote: keyConflicts
                .map((c) => keyDupNote(c.header, { rows: c.filled, distinct: c.distinct, duplicateRows: c.duplicateRows }))
                .join(' ')
        } : {}),
        ...(hdrCheck.likely === false ? {
            headerSuspect: true,
            headerNote: `首行可能不是表头（${hdrCheck.reason}）；如需按数据处理请传 header=false。`
        } : {}),
        columns
    }
}


/** 在表格中查找文本。 */
export function find(target, what, opt = {}) {
    const { r, sheetName: sn } = range(target)
    const found = r.Find(what)
    if (!found) return { sheet: sn, found: false, matches: [] }
    const matches = []
    const max = Number.isFinite(opt.max) ? opt.max : 50
    const firstAddr = String(found.Address()).replace(/\$/g, '')
    const seen = new Set()
    let cur = found
    let hasMore = false
    while (cur) {
        const addr = String(cur.Address()).replace(/\$/g, '')
        if (seen.has(addr)) break
        if (matches.length >= max) {
            hasMore = true
            break
        }
        seen.add(addr)
        // 地址去掉 $：与 read_range / selection 的地址风格一致，
        // 模型直接拿它去 write_range 时不用再猜要不要带 $
        matches.push({
            address: addr,
            row: cur.Row,
            column: cur.Column
        })
        // 真实 WPS/Excel COM 中 Range.Next 是右侧相邻格而非下一个查找命中，必须优先用 r.FindNext(cur)
        let next = null
        try {
            if (typeof r.FindNext === 'function') next = r.FindNext(cur)
            else next = cur.Next
        } catch { next = null }
        if (!next) break
        const nextAddr = String(next.Address()).replace(/\$/g, '')
        if (nextAddr === firstAddr || seen.has(nextAddr)) break
        cur = next
    }
    /*
     * 到上限时必须说「还有」。
     *
     * 1 万行的表里「甲院」有 3333 个，以前只回 50 条、字段里毫无迹象 ——
     * 模型会当成「一共就 50 个」，据此算比例、做去重，结论直接错一个量级。
     * 这正是之前 read_range 上修过的「静默截断」，find 是漏掉的另一半。
     */
    const truncated = hasMore
    return {
        sheet: sn, found: true, matches,
        truncated,
        ...(truncated
            ? {
                shown: matches.length,
                // 与其他工具同一套字段名：truncated + truncatedNote
                truncatedNote: `只返回前 ${matches.length} 个匹配（后面还有）；要精确计数请用 profile_range，` +
                    '要缩小范围请传更精确的 what 或更小的区域。'
            }
            : {})
    }
}

/**
 * 把单元格值转成数值；转不了返回 null。
 *
 * 千分位、百分号、全角符号都要处理 —— 从教务系统导出的表里
 * "1,234"、"85%" 很常见，直接 parseFloat 会得到 NaN。
 */
export function toNumberish(v) {
    if (typeof v === 'number') return Number.isFinite(v) ? v : null
    if (typeof v !== 'string') return null
    const raw = v.trim()
    const isPct = /[%％]$/.test(raw)
    const t = raw.replace(/[,，\s]/g, '').replace(/[%％]$/, '')
    if (!t) return null
    const n = Number(t)
    if (!Number.isFinite(n)) return null
    return isPct ? n / 100 : n
}
