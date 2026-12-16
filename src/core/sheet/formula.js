/**
 * formula.js —— 公式血缘
 *
 * 谁引用了谁、引用是否错位、动态地址有哪些候选。
 *
 * 从 sheet.js 拆出来的（只搬代码，未改逻辑）。
 */
import {
    ERR_RE, attachBook, bookByName, bookLabel, books, boxAddr, cellRef, codedError, isBlankValue, numToCol, parseRefToken, range, rangeBounds, readMatrix, sameBookName, sheet, sheetIn, sheetName, sheetNames, shrinkToUsed, usedBounds, workbook
} from './base.js'
import {
    find, profile, read
} from './read.js'


/**
 * 易失函数识别。
 *
 * 汇总表里 21×11 个 INDIRECT 会让全簿重算明显变慢。写公式时不提一句，
 * 用户只能怪「表格卡」，模型也想不到该换成直接引用。
 */
export const VOLATILE_FN_RE = /\b(INDIRECT|OFFSET|RAND|RANDBETWEEN|NOW|TODAY|CELL|INFO|RTD)\s*\(/gi


/**
 * 统计公式里的易失函数。
 * @param {Array} matrix 值矩阵
 * @returns {{count:number, names:string[]}} 易失函数出现次数与种类
 */
export function volatileIn(matrix) {
    let count = 0
    const names = new Set()
    for (const row of matrix || []) {
        if (!Array.isArray(row)) continue
        for (const v of row) {
            if (typeof v !== 'string' || !v.startsWith('=')) continue
            VOLATILE_FN_RE.lastIndex = 0
            let m
            while ((m = VOLATILE_FN_RE.exec(v))) {
                count++
                names.add(m[1].toUpperCase())
            }
        }
    }
    return { count, names: [...names] }
}


/**
 * 易失函数提示（写值 / 填公式共用）。
 * 几十个 INDIRECT 会让全簿重算明显变慢，回报里要说一句。
 */
export function volatileTailOf(vol) {
    if (!vol || !vol.count) return {}
    return {
        volatile: { count: vol.count, names: vol.names },
        volatileNote: `本区域含 ${vol.count} 个易失函数（${vol.names.join('、')}）：每次重算都会重新求值，` +
            '全簿重算会明显变慢；能改成直接引用（如 Sheet1!A1:A10）就改。'
    }
}


/** 分页/截断的统一字段由 base.js 提供。 */


/**
 * 写入值或公式。
 *
 * 字符串以 "=" 开头按公式写，否则按字面值；formula:true 强制按公式；
 * 传二维数组按行批量写入。
 */
/**
 * 公式体检：写完之后整块回读，逐格核对。
 *
 * 为什么必须共用一份：`write_range` 早就有了，`fill_formula` 没有 ——
 * 于是模型填完 60 个公式后拿不到「算出来了吗、有没有 #NAME?」的结论，
 * 只好连着 read + recalculate + 再 read 自己验证（实测一次任务里读了 5 遍），
 * 甚至跑到旁边的空列写 =IF(1=1,"A","B") 去试函数能不能用。
 *
 * 早期只探左上角 3×3，错误公式不在角落就一个错都发现不了。现在全量核对，
 * 并在同一次回读里区分四种病：
 *   ① 算出错误值；② 有公式但结果为空（没重算）；
 *   ③ 值仍是公式原文（单元格是文本格式，「写错公式只得 0」的来源）；
 *   ④ #NAME?（环境不认识这个函数，不是用户的表有问题）。
 *
 * @param {object} ws 工作表
 * @param {{row1,col1,row2,col2,rows,cols}} pb 探测区域
 * @param {number} [totalRows] 实际写入行数（大于探测行数时标记 sampled）
 * @returns {{settled: object|null, warnings: string[]}}
 */
export function probeFormulaHealth(ws, pb, totalRows = 0) {
    const probeRows = pb.rows
    const probeCols = pb.cols
    const probeAddr = (probeRows === 1 && probeCols === 1)
        ? cellRef(pb.row1, pb.col1)
        : `${cellRef(pb.row1, pb.col1)}:${cellRef(pb.row2, pb.col2)}`

    let settled = null
    try {
        const probe = readMatrix(ws, ws.Range(probeAddr), pb, 'value', probeRows)
        const formulasProbe = readMatrix(ws, ws.Range(probeAddr), pb, 'formula', probeRows)
        let blank = 0
        let formulaCells = 0
        let errorCount = 0
        let storedAsText = 0
        const errs = []
        const textSamples = []
        /** 有公式但算完是空的地址：和「本来就没写」是两件事，要能指出来 */
        const blankSamples = []
        /** 命中 #NAME? 的函数名：多半是环境不支持，不是用户的表有问题 */
        const unsupported = new Set()
        for (let i = 0; i < probe.length; i++) {
            for (let j = 0; j < (probe[i] || []).length; j++) {
                const f = (formulasProbe[i] || [])[j]
                if (typeof f !== 'string' || !f.startsWith('=')) continue
                formulaCells++
                const v = probe[i][j]
                const at = cellRef(pb.row1 + i, pb.col1 + j)
                if (typeof v === 'string' && ERR_RE.test(v.trim())) {
                    errorCount++
                    if (errs.length < 5) errs.push({ cell: at, formula: f, error: v.trim() })
                    // #NAME? 几乎只有一种原因：当前引擎不认识这个函数
                    if (v.trim() === '#NAME?') {
                        for (const fn of String(f).toUpperCase().match(/[A-Z][A-Z0-9.]*(?=\()/g) || []) {
                            unsupported.add(fn)
                        }
                    }
                } else if (isBlankValue(v)) {
                    blank++
                    if (blankSamples.length < 5) blankSamples.push(at)
                } else if (typeof v === 'string' && v.trim().startsWith('=')) {
                    storedAsText++
                    if (textSamples.length < 3) textSamples.push(at)
                }
            }
        }
        settled = {
            probed: probeRows * probeCols,
            formulaCells,
            blankAfterCalc: blank,
            ...(blank ? { blankFormulaCells: { count: blank, samples: blankSamples } } : {}),
            ...(storedAsText ? { storedAsText, storedAsTextSamples: textSamples } : {}),
            ...(errorCount ? { errorCount, errors: errs } : {}),
            ...(unsupported.size ? { unsupportedFunctions: [...unsupported].slice(0, 6) } : {}),
            ...(totalRows > probeRows ? { sampled: true, sampledRows: probeRows } : {})
        }
    } catch { /* 探测失败不影响写入结果 */ }

    if (!settled) return { settled: null, warnings: [] }

    /* 体检结论必须写进 warning：只放在 settled 里，模型很容易整段略过。 */
    const warnings = []
    if (settled.errorCount) {
        warnings.push(
            `${settled.errorCount} 个公式算出错误值（${settled.errors.map((e) => `${e.cell}=${e.error}`).join('、')}` +
            `${settled.errorCount > settled.errors.length ? ' 等' : ''}），这些格子的数不能当结果用`
        )
    }
    if (settled.storedAsText) {
        warnings.push(
            `${settled.storedAsText} 个格子把公式存成了文本（如 ${settled.storedAsTextSamples.join('、')}）：` +
            '目标区域可能是「文本」格式，公式不会计算。改用 format_range 把数字格式设为 General 后重写，' +
            '或先清空该区域再写'
        )
    }
    /*
     * 「公式算了但结果是空」和「环境不认识这个函数」必须分开说，并且明确
     * 「这不是用户的表有问题」。
     *
     * 实测里模型遇到这种情况会：① 反复 recalculate + 回读；② 留下一行空公式；
     * ③ 手填一个估计值（3000）并在回答里说「你的表算不出」。
     * 三种都不可接受 —— 尤其是把环境限制说成用户数据的问题。
     */
    if (settled.unsupportedFunctions) {
        warnings.push(
            `本运行环境不认识这些函数：${settled.unsupportedFunctions.join('、')}（#NAME?）。` +
            '**这不代表用户的表格有问题**：不要留下空公式、不要用估计值填充、' +
            '也不要向用户描述成「你的表算不出」。' +
            '按维度汇总请改用 profile_range({groupBy,aggs}) 算好再 write_range 写静态值。'
        )
    }
    if (settled.blankFormulaCells && !settled.errorCount) {
        warnings.push(
            `${settled.blankFormulaCells.count} 个公式算完是空（如 ${settled.blankFormulaCells.samples.join('、')}）：` +
            '可能是环境不支持其中的函数，或需要手动重算。' +
            '不要据此填估计值；分组统计改用 profile_range({groupBy,aggs})，写完不要再回读验证。'
        )
    }
    return { settled, warnings }
}


/**
 * 公式里指向别的簿的引用（`=[学院A.xlsx]行管!A1`）体检。
 *
 * 多簿协同里最容易悄悄坏掉的一类：写的时候另一本簿没打开，
 * WPS 会把它算成 #REF!，或者下次打开时弹「更新链接」并把值定住。
 * 工具本身不该替用户打开文件，但必须当场说清「这条公式依赖哪本簿、开没开」。
 */
export const EXTERNAL_REF_RE = /\[([^\[\]]+\.(?:xlsx|xlsm|xlsb|xls|et|csv))\]/gi

/**
 * @param {Array<Array>} matrix 待写入的二维数据
 * @param {object} [opt]
 * @param {boolean} [opt.deep] 深检：已打开的簿里，被引用的表和区域到底存不存在
 */
export function externalRefAudit(matrix, opt = {}) {
    const found = new Map()
    const refs = []
    for (const row of (matrix || [])) {
        for (const v of (row || [])) {
            if (typeof v !== 'string' || !v.trimStart().startsWith('=')) continue
            for (const m of v.matchAll(EXTERNAL_REF_RE)) {
                const name = String(m[1])
                found.set(name, (found.get(name) || 0) + 1)
            }
            for (const ref of formulaRefs(v, '')) if (ref.book) refs.push(ref)
        }
    }
    if (!found.size) return null
    const open = []
    const missing = []
    let list = []
    try { list = books() } catch { list = [] }
    const byName = new Map()
    for (const b of list) byName.set(bookLabel(b), b)
    for (const [name, count] of found) {
        const hit = list.find((b) => sameBookName(bookLabel(b), name))
        ;(hit ? open : missing).push({ book: name, refs: count })
    }

    /*
     * 深检：簿开着不代表引用能成立。
     *
     * 「工作簿1 已打开但为空」时写 `=[工作簿1.xlsx]汇总!A1`，以前只在写完后
     * 回一个 externalRefs.missing（而那本簿明明开着），公式已经变成 #REF!。
     * 写入前把「表在不在、区域有没有内容」查清，才能拦住这一类。
     */
    const badSheets = []
    const emptyRefs = []
    if (opt.deep) {
        const seen = new Set()
        for (const ref of refs) {
            const target = list.find((b) => sameBookName(bookLabel(b), ref.book))
            if (!target) continue
            const key = `${bookLabel(target)}|${ref.sheet}|${ref.addr}`
            if (seen.has(key)) continue
            seen.add(key)
            let ns = []
            try { ns = sheetNames(target) } catch { ns = [] }
            if (ref.sheet && !ns.includes(ref.sheet)) {
                badSheets.push({ book: bookLabel(target), sheet: ref.sheet, ref: ref.raw, available: ns.slice(0, 8) })
                continue
            }
            try {
                const ws2 = sheetIn(target, ref.sheet || '')
                const b2 = {
                    row1: ref.row1, col1: ref.col1, row2: ref.row2, col2: ref.col2,
                    rows: ref.row2 - ref.row1 + 1, cols: ref.col2 - ref.col1 + 1
                }
                const r2 = ws2.Range(boxAddr(b2))
                const vals = readMatrix(ws2, r2, b2, 'value', b2.rows)
                const has = vals.some((row) => (row || []).some((v) => !isBlankValue(v)))
                if (!has) emptyRefs.push({ book: bookLabel(target), sheet: ref.sheet || sheetName(ws2), ref: ref.addr })
            } catch { /* 读不到就不下结论 */ }
        }
    }
    return { books: [...found.keys()], open, missing, badSheets, emptyRefs }
}


export const REF_CELL = '\\$?[A-Z]{1,3}\\$?\\d{1,7}'


/**
 * 解析公式里的引用。
 *
 * 返回的每一项都带「簿 / 表 / 区域」三层归属，且区分「本表裸引用」和
 * 「显式跨表引用」—— 后者正是排序插行后最容易静默错位的那类。
 *
 * 限制：只认 A1 表示法，不认命名区域、不认 INDIRECT/OFFSET 里的动态地址。
 * 这已经覆盖真实表格的绝大多数写法；认不出的部分会在 note 里写明，
 * 而不是假装「没有依赖」。
 */
export function formulaRefs(formula, defaultSheet = '') {
    const text = String(formula || '')
    if (!text.trimStart().startsWith('=')) return []
    /* 去掉字符串字面量：`="A1"` 不是引用 */
    const clean = text.replace(/"(?:[^"]|"")*"/g, '""')
    const re = new RegExp(
        `(?:\\[([^\\]]+)\\])?\\s*(?:'([^']+)'|([^'!"\\[\\],()=+\\-*/^&<>%\\s:!]+))!\\s*(${REF_CELL})(?::(${REF_CELL}))?` +
        `|(${REF_CELL})(?::(${REF_CELL}))?`,
        'g'
    )
    const out = []
    let m
    while ((m = re.exec(clean))) {
        const qualified = !!(m[4] || m[5])
        /*
         * 裸引用要排除「函数名 / 名称的一部分」。
         *
         * `=LOG10(A1)` 里的 LOG10 长得像「LOG 列第 10 行」，会被解成前驱；
         * `=价格1` 这类定义名同理。判断依据是前后字符：前面不能紧跟字母数字，
         * 后面不能是 `(`（函数调用）或字母数字（更长的名字）。
         */
        if (!qualified) {
            const at = m.index
            const prev = clean[at - 1] || ''
            const next = clean[at + m[0].length] || ''
            if (/[A-Za-z0-9_.]/.test(prev)) continue
            if (next === '(' || /[A-Za-z0-9_]/.test(next)) continue
        }
        const aTok = qualified ? m[4] : m[6]
        const bTok = qualified ? m[5] : m[7]
        const a = parseRefToken(aTok)
        if (!a) continue
        const b = bTok ? parseRefToken(bTok) : null
        const sheet = qualified ? String(m[2] || m[3] || '') : defaultSheet
        out.push({
            raw: m[0].trim(),
            book: qualified ? String(m[1] || '') : '',
            sheet,
            sameSheet: !qualified || (!!defaultSheet && sheet === defaultSheet),
            /* 统一成不带 $ 的 A1 记法：下游按 address 去重/回填时才不会把 $D$2 与 D2 当两处 */
            addr: (b ? `${aTok}:${bTok}` : aTok).replace(/\$/g, ''),
            row1: Math.min(a.row, b ? b.row : a.row),
            row2: Math.max(a.row, b ? b.row : a.row),
            col1: Math.min(a.col, b ? b.col : a.col),
            col2: Math.max(a.col, b ? b.col : a.col)
        })
    }
    return out
}


/** 引用是否落在某个区域内（同一张表才算）。 */
export function refHitsBox(ref, box, boxSheet, refSheet, targetBook, formulaBook) {
    if (String(refSheet || '') !== String(boxSheet || '')) return false
    /*
     * 裸 `汇总!A3`（没写簿名）指的是**公式所在簿**的汇总，不是目标簿的。
     * 跨簿全扫时若只看见「表名相同」就算命中，会把「总表.前驱 引用 总表.汇总」
     * 误报成「引用 学院A.汇总」—— 血缘查询里这类假阳性会让人白改。
     */
    const effectiveBook = ref.book || formulaBook || ''
    if (targetBook && effectiveBook && !sameBookName(effectiveBook, targetBook)) return false
    return !(ref.row2 < box.row1 || ref.row1 > box.row2 || ref.col2 < box.col1 || ref.col1 > box.col2)
}


/** 前驱：这个格子依赖谁。 */
export function precedentsOf(ws, b, ctx) {
    const formulas = readMatrix(ws, ws.Range(boxAddr(b)), b, 'formula', Math.min(b.rows, 200))
    const cells = []
    const refs = new Map()
    for (let i = 0; i < formulas.length; i++) {
        for (let j = 0; j < (formulas[i] || []).length; j++) {
            const f = formulas[i][j]
            if (typeof f !== 'string' || !f.trimStart().startsWith('=')) continue
            const cell = cellRef(b.row1 + i, b.col1 + j)
            const parsed = formulaRefs(f, ctx.sheet)
            cells.push({ cell, formula: f, refs: parsed.length })
            for (const ref of parsed) {
                const key = `${ref.book}|${ref.sheet}|${ref.addr}`
                if (!refs.has(key)) {
                    refs.set(key, {
                        ref: ref.raw,
                        ...(ref.book ? { book: ref.book } : {}),
                        sheet: ref.sheet,
                        address: ref.addr,
                        sameSheet: ref.sameSheet,
                        crossSheet: !ref.sameSheet,
                        cells: []
                    })
                }
                const hit = refs.get(key)
                if (hit.cells.length < 6 && !hit.cells.includes(cell)) hit.cells.push(cell)
            }
        }
    }
    const list = [...refs.values()]
    return {
        mode: 'precedents',
        book: ctx.book, sheet: ctx.sheet, address: ctx.addr,
        formulas: cells.length,
        cells: cells.slice(0, 40),
        refs: list.slice(0, 100),
        refCount: list.length,
        crossSheetRefs: list.filter((x) => x.crossSheet).length,
        externalRefs: list.filter((x) => x.book).length,
        ...(list.length > 100 ? { refsTruncated: true } : {}),
        ...(cells.length > 40 ? { cellsTruncated: true } : {}),
        note: cells.length
            ? 'precedents 只解公式里的直接引用（A1 表示法），不含命名区域、INDIRECT/OFFSET 的动态地址。'
            : '这个区域没有公式（都是常量），没有前驱。'
    }
}


/** 后继：谁引用了这个区域。 */
export function dependentsOf(b, ctx) {
    /*
     * 默认 all：dependents 回答的是「改这张表会波及谁」，跨簿引用恰恰是主战场。
     * 只扫目标簿时，另一本簿里的 `=SUM([本簿]汇总!…)` 会整条漏掉，而回执看起来
     * 像「就这些」。要限定范围传 scope:"book"。
     */
    const scope = String(ctx.scope || 'all').toLowerCase()
    const sheets = Array.isArray(ctx.sheets) && ctx.sheets.length
        ? ctx.sheets.map(String)
        : (scope === 'sheet' ? [ctx.sheet] : null)
    let wb = workbook()
    try { if (ctx.book) wb = bookByName(ctx.book) } catch { /* 保持活动簿 */ }
    const names = sheets || sheetNames(wb)
    /*
     * scope:"all" —— 所有打开的簿都扫。
     *
     * 默认只扫目标所在的簿：跨簿引用（`=SUM([学院乙.xlsx]汇总!B2:B9)` 写在主表）
     * 在默认口径下永远查不到，而「改学院乙的汇总会影响谁」恰恰是多簿场景的核心问题。
     * 全扫代价大，所以不默认开，但要把「还有几本簿没扫」说出来。
     */
    const allBooks = scope === 'all' ? (() => { try { return books() } catch { return [wb] } })() : [wb]
    const skippedSheets = []
    const seenSheets = new Set()
    const maxScan = Number.isFinite(ctx.maxScan) && ctx.maxScan > 0 ? Math.floor(ctx.maxScan) : 120000
    let scanned = 0
    let truncated = false
    let rowsCapped = false
    const hits = []
    const fragile = new Map()
    let otherColumnHits = 0
    let sameSheetHits = 0
    /* INDIRECT：运行时才拼出来的地址，只能给候选 */
    let indirectFormulas = 0
    const indirectCandidates = []
    const indirectCache = new Map()
    for (const curWb of allBooks) {
    const curBookLabel = (() => { try { return bookLabel(curWb) } catch { return '' } })()
    const curNames = sheets
        ? (() => {
            let have = []
            try { have = sheetNames(curWb) } catch { have = [] }
            const hit = sheets.filter((n) => have.includes(n))
            for (const n of sheets) {
                if (!have.includes(n) && !skippedSheets.some((x) => x.sheet === n)) {
                    skippedSheets.push({ book: curBookLabel, sheet: n })
                }
            }
            return hit
        })()
        : (() => { try { return sheetNames(curWb) } catch { return [] } })()
    for (const name of curNames) {
        if (scanned >= maxScan) { truncated = true; break }
        let ws = null
        try { ws = sheetIn(curWb, name) } catch { ws = null }
        if (!ws) continue
        seenSheets.add(name)
        let ub = null
        try { ub = usedBounds(ws) } catch { ub = null }
        if (!ub || (ub.row2 < 1 && ub.col2 < 1)) continue
        /*
         * 每张表只读到「剩余预算」为止。
         * 25 张表、每张 2000×80 全读一遍是 400 万格 —— 真机会直接卡住，
         * 而血缘查询要的是「有没有」，不是把整本簿搬进内存。
         */
        const cols = Math.min(ub.col2, 80)
        const roomRows = Math.max(1, Math.floor((maxScan - scanned) / Math.max(1, cols)))
        const box = {
            row1: 1, col1: 1,
            row2: Math.min(ub.row2, 2000, roomRows), col2: cols,
            rows: Math.min(ub.row2, 2000, roomRows), cols
        }
        if (box.row2 < ub.row2) rowsCapped = true
        let formulas = []
        try { formulas = readMatrix(ws, ws.Range(boxAddr(box)), box, 'formula', box.rows) } catch { continue }
        for (let i = 0; i < formulas.length; i++) {
            if (scanned >= maxScan) { truncated = true; break }
            for (let j = 0; j < (formulas[i] || []).length; j++) {
                scanned++
                const f = formulas[i][j]
                if (typeof f !== 'string' || !f.trimStart().startsWith('=')) continue
                const parsed = formulaRefs(f, name)
                /*
                 * 「同行其它列」的引用要单独计数。
                 *
                 * 查 `汇总!D1:D7` 只得到 5 条，而查 `汇总!A1:G7` 有 31 条 ——
                 * 用户问「改汇总会波及谁」时，按单列查会漏掉 84%，回执却只说 5 条。
                 * 这里把「行重叠、列不重叠」的公式数报出来，并给出扩成整块的建议。
                 */
                const rowOverlap = parsed.some((ref) => String(ref.sheet || '') === String(ctx.sheet || '') &&
                    !(ref.row2 < b.row1 || ref.row1 > b.row2) && (ref.col2 < b.col1 || ref.col1 > b.col2))
                if (rowOverlap) otherColumnHits++

                /*
                 * INDIRECT：把「拼表名的那一格」读出来，给出候选目标。
                 *
                 * `汇总!B3 = COUNTA(INDIRECT("'"&$A3&"'!A:A"))-1` 这类写法里，
                 * 表名来自 A3 的值 —— 静态引用解析看不到任何指向「数学」的痕迹，
                 * 所以查 数学!A1:A5 的 dependents 永远 0 命中。
                 * 这里不假装它是命中：只报「A3 的值 = 数学，公式想取它的 A:A」。
                 */
                if (/INDIRECT\s*\(/i.test(f)) {
                    indirectFormulas++
                    for (const ind of indirectInfo(f)) {
                        for (const rf of ind.refs) {
                            const key = `${name}!${rf.text}`
                            let val = indirectCache.get(key)
                            if (val === undefined) {
                                try { val = String(ws.Range(rf.text).Value2 ?? '').trim() } catch { val = '' }
                                indirectCache.set(key, val)
                            }
                            if (!val || val !== String(ctx.sheet || '')) continue
                            const cAddr = cellRef(i + 1, j + 1)
                            if (indirectCandidates.some((x) => x.address === cAddr && x.viaCell === `${name}!${rf.text}`)) continue
                            indirectCandidates.push({
                                ...(curBookLabel ? { book: curBookLabel } : {}),
                                sheet: name,
                                address: cAddr,
                                formula: String(f).slice(0, 160),
                                viaCell: `${name}!${rf.text}`,
                                resolvedSheet: val,
                                ...(ind.tail ? { resolvedRange: ind.tail } : {}),
                                confidence: 'candidate'
                            })
                        }
                    }
                }

                const via = parsed.find((ref) => refHitsBox(ref, b, ctx.sheet, ref.sheet, ctx.book, curBookLabel))
                if (!via) continue
                if (name === ctx.sheet) sameSheetHits++
                const addr = cellRef(i + 1, j + 1)
                hits.push({
                    ...(curBookLabel ? { book: curBookLabel } : {}),
                    sheet: name, address: addr, formula: f, via: via.raw,
                    source: `${via.sheet}!${via.addr}`
                })
                /* 纯引用公式（=汇总!A3）才可能构成「逐行硬对齐」 */
                const pure = /^=\s*(?:\[[^\]]+\])?\s*(?:'[^']+'|[^'!()+*/^&<>=,\s]+)!\s*\$?[A-Z]{1,3}\$?\d+\s*$/.test(f.trim())
                if (pure) {
                    const key = `${name}|${numToCol(j + 1)}|${via.sheet}|${numToCol(via.col1)}`
                    const g = fragile.get(key) || {
                        target: `${name}!${numToCol(j + 1)}`,
                        source: `${via.sheet}!${numToCol(via.col1)}`,
                        rows: []
                    }
                    g.rows.push({ to: i + 1, from: via.row1 })
                    fragile.set(key, g)
                }
            }
        }
    }
    }
    if (rowsCapped) truncated = true
    const alignments = []
    for (const g of fragile.values()) {
        if (g.rows.length < 5) continue
        let mono = true
        for (let i = 1; i < g.rows.length; i++) {
            if (g.rows[i].to - g.rows[i - 1].to !== 1 || g.rows[i].from - g.rows[i - 1].from !== 1) { mono = false; break }
        }
        if (!mono) continue
        alignments.push({
            targetCol: g.target, sourceCol: g.source, rows: g.rows.length,
            first: `${g.target}${g.rows[0].to}`, last: `${g.target}${g.rows[g.rows.length - 1].to}`,
            note: `这 ${g.rows.length} 个格子逐行硬对齐 ${g.source} 的行序：源表一旦排序/插行，数值就会错位且不报错。` +
                '建议改成按专业名 VLOOKUP/INDEX-MATCH。'
        })
    }
    return {
        mode: 'dependents',
        book: ctx.book, sheet: ctx.sheet, address: ctx.addr,
        hits: hits.slice(0, 60),
        hitCount: hits.length,
        scope: scope === 'all' ? `全部打开的簿（${allBooks.length} 本）`
            : (sheets ? sheets.slice(0, 10) : `整本（${names.length} 张表）`),
        scanned,
        booksScanned: allBooks.length,
        ...(sameSheetHits ? { sameSheetHits } : {}),
        ...(otherColumnHits ? {
            otherColumnHits,
            otherColumnNote: `另有 ${otherColumnHits} 条公式引用了同批行的**其它列**（` +
                `本次只查 ${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}）。` +
                '要评估「改整块」的波及面，把 address 扩到整张表或 A1:… 再查一次。'
        } : {}),
        ...(scope !== 'all' && (() => { try { return books().length } catch { return 1 } })() > 1 ? {
            otherBooksNote: `只扫了目标所在簿；还有别的簿没扫 —— 跨簿引用要传 scope:"all"。`
        } : {}),
        ...(truncated ? {
            scanTruncated: true,
            scanNote: `只扫了 ${scanned} 格（每表最多前 2000 行 / 80 列，或已到 maxScan）；` +
                '更全请缩小范围、用 sheets 限定，或调大 maxScan。'
        } : {}),
        ...(alignments.length ? {
            fragileAlignment: alignments,
            fragileNote: `发现 ${alignments.length} 组「逐行硬对齐」—— 这是排序/插行后静默错位的典型结构。`
        } : {}),
        ...((() => {
            const real = skippedSheets.filter((x) => !seenSheets.has(x.sheet))
            return real.length ? {
                skippedSheets: real,
                skippedNote: '这些表名在所有被扫的簿里都不存在，已跳过；确认表名或传 scope:"all"。'
            } : {}
        })()),
        ...(indirectFormulas ? {
            indirect: {
                formulas: indirectFormulas,
                candidates: indirectCandidates.slice(0, 20),
                candidateCount: indirectCandidates.length,
                note: 'INDIRECT 的地址是运行时拼出来的：candidates 只说明「拼表名的那一格 = 本表名」，' +
                    '不确认具体区域，也不计入 hits。要确认口径，把这些公式改成直接引用或加校验列。'
            }
        } : {}),
        note: hits.length
            ? '按公式文本判断直接引用；INDIRECT/OFFSET 的动态地址查不到（见 indirect.candidates）。'
            : (indirectCandidates.length
                ? `静态直接引用 0 处，但有 ${indirectCandidates.length} 处 INDIRECT 拼出的表名 = 本表` +
                  '（见 indirect.candidates）。这只能当候选：运行时地址没法确认到具体区域。'
                : (truncated
                ? `预算内没找到引用（已扫 ${scanned} 格，可能还有更多）；调大 maxScan 或缩小 sheets 再试，` +
                  '不要据此判断「没有依赖」。'
                : '没有公式引用这个区域（可能是常量区，或被动态函数引用）。'))
    }
}


export function traceFormula(target, opt = {}) {
    const mode = String(opt.mode || 'precedents').toLowerCase()
    /*
     * 给了 book 却没写表名：会落到那本簿的**活动表**。
     * 活动表是界面状态，工具猜不到；血缘查错表等于答非所问，还看不出错。
     */
    const rawTarget = String(target === null || target === undefined ? '' : target).trim()
    if (opt.book && !rawTarget.includes('!')) {
        const bare = rawTarget.replace(/^\[[^\]]*\]/, '').trim()
        if (/^\$?[A-Z]{1,3}\$?\d/.test(bare.toUpperCase())) {
            throw codedError('EARGS', `trace_formula 给了 book 但地址没有工作表名：${rawTarget}`, {
                hint: `写成 "表名!${rawTarget}"（如 "行管!A1:A9"）。跨簿且没写表名时会落到该簿的活动表，查出来是错的。`
            })
        }
    }
    const { ws, r, addr, sheetName: sn, book } = range(attachBook(target, opt.book))
    const b = rangeBounds(r)
    /*
     * 标题行/合计行常被误当成「一个格子」。这里不裁剪 —— 调用方要看的就是
     * 它指定的那块；真给了整表才按已用区收一次，免得扫 100 万行。
     */
    let box = b
    if (b.rows > 5000) {
        const nb = shrinkToUsed(ws, b)
        if (nb) box = { ...nb, rows: nb.row2 - nb.row1 + 1, cols: nb.col2 - nb.col1 + 1 }
    }
    return mode.startsWith('dep')
        ? dependentsOf(box, { ...opt, book, sheet: sn, addr })
        : precedentsOf(ws, box, { ...opt, book, sheet: sn, addr })
}


/**
 * 拆 `INDIRECT` 的第一个实参。
 *
 * 典型写法：`COUNTA(INDIRECT("'"&$A3&"'!A:A"))-1` —— 表名由 A3 的值拼出来，
 * 静态解析永远看不到「数学!A:A」这个结果。这里只做两件事：
 *   ① 找出参与拼接的单元格（$A3），调用方去读它的值；
 *   ② 找出字面量里的区域尾巴（A:A），说明候选覆盖哪一列。
 * 不做字符串求值，也不假装这就是命中。
 */
export function indirectInfo(formula) {
    const out = []
    const text = String(formula || '')
    const re = /INDIRECT\s*\(/gi
    let m
    while ((m = re.exec(text))) {
        const from = m.index + m[0].length
        let depth = 1
        let i = from
        let inStr = false
        for (; i < text.length && depth > 0; i++) {
            const ch = text[i]
            if (ch === '"') inStr = !inStr
            if (inStr) continue
            if (ch === '(') depth++
            else if (ch === ')') depth--
        }
        if (depth !== 0) continue
        const inner = text.slice(from, i - 1)
        let cut = inner.length
        let d2 = 0
        let q = false
        for (let k = 0; k < inner.length; k++) {
            const ch = inner[k]
            if (ch === '"') q = !q
            if (q) continue
            if (ch === '(') d2++
            else if (ch === ')') d2--
            else if (ch === ',' && d2 === 0) { cut = k; break }
        }
        const expr = inner.slice(0, cut)
        const noStr = expr.replace(/"(?:[^"]|"")*"/g, '""')
        const refs = []
        for (const rm of noStr.matchAll(/\$?([A-Z]{1,3})\$?(\d{1,7})/g)) {
            refs.push({ text: `${rm[1]}${rm[2]}`, col: rm[1], row: Number(rm[2]) })
        }
        const literals = [...expr.matchAll(/"([^"]*)"/g)].map((x) => x[1]).join('')
        const tail = (literals.match(/!([^!]*)$/) || [])[1] || ''
        if (refs.length) out.push({ expr, refs: refs.slice(0, 4), tail })
    }
    return out
}
