/**
 * write.js —— 写入与改动
 *
 * 写值、套公式、填充、格式化、排序、插删、以及改之前的备份与还原。
 *
 * 从 sheet.js 拆出来的（只搬代码，未改逻辑）。
 */
import { recordBlock, overlappingBlocks, forgetBlocks, renameSheetBlocks } from '../blocks.js'
import {
    BACKUP_PREFIX, MAX_COL, addrBox, ambiguousSheets, anchorRefsIn, app, assertWritable, attachBook, bookByName, bookGuards, bookHead, bookKey, bookLabel, bookOfSheet, bookSheetNames, books, boxAddr, cellAt, cellRef, codedError, coerceMatrixInput, colToNum, contiguousBlock, destSheetOf, escapeRe, firstBadCell, hasSheet, invalidateBookNamesCache, isBlankValue, mergeAreasOf, numToCol, parseTarget, range, rangeBounds, rangeRefsIn, readMatrix, referencesCell, roundSignificant, sameBookName, sameBox, sheet, sheetIn, sheetListText, sheetName, sheetNames, sheetOrCreateIn, sheetRefName, shrinkToUsed, splitBackups, splitBookSheet, toRect, truncTail, usedBounds, workbook
} from './base.js'
import {
    activeSheetName, find, headerLikely, invalidateCtxCache, read
} from './read.js'
import {
    externalRefAudit, formulaRefs, probeFormulaHealth, volatileIn, volatileTailOf
} from './formula.js'
import {
    hasDynamicArrayFn, setCellFormulaSmart, getCellFormulaSmart, clipToUsed,
    snapshotRange, maybeBackup, captureCells, restoreCells, backupSourceOf,
    cleanupBackups, backupMetaOf, restoreBackup, boxHasContent
} from './backup.js'
import { autoQuoteSheetNamesInFormula, validateFormulaSyntax } from '../tool-normalize.js'
import {
    format, toBgr, merge, autoFit, freezePanes, applyBorder, applyConditional
} from './format.js'

export {
    hasDynamicArrayFn, setCellFormulaSmart, getCellFormulaSmart, clipToUsed,
    snapshotRange, maybeBackup, captureCells, restoreCells, backupSourceOf,
    cleanupBackups, backupMetaOf, restoreBackup, boxHasContent,
    format, toBgr, merge, autoFit, freezePanes, applyBorder, applyConditional
}



/**
 * 覆盖统计：目标区里有多少格已经有内容。
 * 静默覆盖是「我的数据怎么没了」最常见的来源，写值/填公式都必须先数一遍。
 * @param {number} [sampleLimit] 采样几个地址（0 = 只要总数）
 */
function countOccupied(ws, r, b, sampleLimit = 0) {
    const out = { count: 0, samples: [] }
    try {
        const before = readMatrix(ws, r, b, 'value', b.rows)
        for (let i = 0; i < before.length; i++) {
            const row = before[i] || []
            for (let j = 0; j < row.length; j++) {
                if (isBlankValue(row[j])) continue
                out.count++
                if (out.samples.length < sampleLimit) out.samples.push(cellRef(b.row1 + i, b.col1 + j))
            }
        }
    } catch { /* 读不到就不报 */ }
    return out
}


/**
 * 被覆盖的格子里有多少是**公式**。
 *
 * countOccupied 只数「有内容」，但覆盖一个值和覆盖一个公式不是一回事：
 * 值被覆盖只丢一个数，公式被覆盖会连带切断下游所有引用 —— 而回执上
 * 两者都只写「覆盖了 3 格」。用户看到这个数字根本意识不到有 3 张汇总表
 * 正引用着这几格。所以公式要单独数、并给出样例（哪一格、原来是什么公式）。
 *
 * @param {number} [limit] 保留几条公式样例
 * @returns {{count:number, samples:Array<{cell:string,formula:string}>}}
 */
function formulasIn(ws, r, b, limit = 4) {
    const out = { count: 0, samples: [] }
    try {
        const m = readMatrix(ws, r, b, 'formula', b.rows)
        for (let i = 0; i < m.length; i++) {
            const row = m[i] || []
            for (let j = 0; j < row.length; j++) {
                const f = row[j]
                /* 公式模式读回来的常量就是常量本身，只有以 = 开头的才是公式 */
                if (typeof f !== 'string' || !f.trimStart().startsWith('=')) continue
                out.count++
                if (out.samples.length < limit) {
                    out.samples.push({ cell: cellRef(b.row1 + i, b.col1 + j), formula: f })
                }
            }
        }
    } catch { /* 读不到公式就不报，不能因此拦住写入 */ }
    return out
}


/** 日期/时间格式判定：含 y/m/d（排除纯数字与百分比格式）。 */
function isDateFormat(fmt) {
    const s = String(fmt || '')
    if (!s || s === 'General') return false
    /* 纯数字/千分位/百分比/科学计数：都不是日期 */
    if (!/[ymd]/i.test(s)) return false
    if (/^[#0,.%\s]+$/.test(s)) return false
    return true
}


/** Excel 序列值 → 日期文本（1900 日期系统，含 1900-02-29 的历史偏移）。 */
function serialToDateText(n) {
    const ms = (Number(n) - 25569) * 86400000
    if (!Number.isFinite(ms)) return null
    const d = new Date(ms)
    if (!Number.isFinite(d.getTime()) || d.getUTCFullYear() < 1900 || d.getUTCFullYear() > 9999) return null
    const p = (x) => String(x).padStart(2, '0')
    return `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`
}


/** 按百分比格式估算显示值（只为让提示具体，不追求与 WPS 逐位一致）。 */
function percentText(v, fmt) {
    const m = /0\.(0+)%/.exec(String(fmt || ''))
    const dec = m ? m[1].length : 0
    return `${(Number(v) * 100).toFixed(dec)}%`
}


/**
 * 写前扫一遍目标格的数字格式，找出「写进去会显示成另一个数」的格子。
 *
 * 只采样首行/次行/中点/末行（大块写入不可能逐格读，那是几十次跨进程调用），
 * 命中一条就够提醒了 —— 用户要的是「这列是百分比」这句话，不是全部清单。
 *
 * @returns {null|{kind:string,cells:Array,count:number,note:string}}
 */
function formatRiskOf(ws, b, matrix, opt = {}) {
    if (opt.noFormatProbe) return null
    const rows = matrix.length
    if (!rows) return null
    const cols = Math.min(Math.max(1, ...matrix.map((row) => (row || []).length)), 24)
    const idx = new Set([0, rows - 1])
    if (rows > 2) idx.add(Math.floor((rows - 1) / 2))
    if (rows > 4) idx.add(1)

    const hits = []
    for (const i of idx) {
        if (i < 0 || i >= rows) continue
        const row = matrix[i] || []
        for (let j = 0; j < cols; j++) {
            const v = row[j]
            if (typeof v !== 'number' || !Number.isFinite(v)) continue
            let fmt = 'General'
            try { fmt = String(ws.Range(cellRef(b.row1 + i, b.col1 + j)).NumberFormat ?? 'General') } catch { continue }
            if (!fmt || fmt === 'General' || fmt === '@') continue
            if (fmt.includes('%')) {
                if (Math.abs(v) > 1) {
                    hits.push({
                        cell: cellRef(b.row1 + i, b.col1 + j), format: fmt,
                        value: v, wouldShow: percentText(v, fmt), kind: 'percent'
                    })
                }
                continue
            }
            if (isDateFormat(fmt) && v >= 0 && v <= 2958465) {
                const shown = serialToDateText(v)
                if (shown) {
                    hits.push({
                        cell: cellRef(b.row1 + i, b.col1 + j), format: fmt,
                        value: v, wouldShow: shown, kind: 'date'
                    })
                }
            }
        }
        if (hits.length >= 8) break
    }
    if (!hits.length) return null

    const head = hits[0]
    return {
        kind: head.kind,
        count: hits.length,
        cells: hits.slice(0, 5),
        note: head.kind === 'percent'
            ? `目标格是百分比格式（${head.format}），写 ${head.value} 会显示成 ${head.wouldShow}。` +
              `若你的意思是 ${head.value}%，请改写成 ${Number((head.value / 100).toFixed(10))}；` +
              '若确实要显示这个倍数，先用 format_range 把该列改成常规。'
            : `目标格是日期格式（${head.format}），写 ${head.value} 会被当成日期序列值，显示成 ${head.wouldShow}。` +
              '要写日期请传 "2024-09-01" 这样的文本，或先用 format_range 把该列改成常规。'
    }
}


export function write(target, value, opt = {}) {
    /*
     * 广播写入：同一份数据一次写进多张同构表。
     *
     * 实测痛点：21 张专业表都要在 J1 写同一块「结果表头 + 公式」，
     * 逐表 write_range 就是 21 次调用、21 轮往返 —— 模型的实际瓶颈是轮次，不是准确度。
     * 现在 write_range({sheets:["行管","环工",…], address:"J1", value:[…]}) 一次完成。
     */
    if (Array.isArray(opt.sheets) && opt.sheets.length) {
        return writeSheets(opt.sheets, target, value, opt)
    }
    const { ws, r: r0, addr: addr0, sheetName: sn, created, book, hadBook, crossBook, explicitSheet } =
        range(target, undefined, { createSheet: !!opt.createSheet })
    assertWritable(book ? bookByName(book) : workbook(), ws)
    /*
     * 备份表只能读，不能写。
     * 往 _备份_ 表里写一个值，这张备份就再也还原不回原样了 ——
     * 而它存在的唯一意义就是「原样」。写错表时给出原表名，直接改地址即可。
     */
    if (String(sn).startsWith(BACKUP_PREFIX)) {
        throw codedError('EBACKUPSHEET', `「${sn}」是自动备份表，不能往里写`, {
            hint: `备份必须保持原样才能还原。要改数据请写原表「${backupSourceOf(sn)}」；` +
                `要把这份备份写回原表，用 restore_backup({backup:"${sn}"})。`
        })
    }
    /*
     * 跨簿写入必须写表名。
     *
     * `write_range({address:"D1", book:"学院A"})` 会落到那本簿的**活动表** ——
     * 而活动表是用户界面的隐藏状态（还可能被 `_口径` 这类工具表占过），
     * 工具无法知道用户以为在写哪张表。写错表和写错文件一样不可回收，
     * 所以读可以宽松、写必须明确。
     */
    if (hadBook && crossBook && !explicitSheet) {
        let hint = ''
        try {
            hint = `该簿有：${sheetListText(sheetNames(bookByName(book)), 8)}。把地址写成 "表名!${addr0}"。`
        } catch { hint = `把地址写成 "表名!${addr0}"。` }
        throw codedError('EARGS', `跨簿写入缺少工作表名：book 指向「${book}」，地址只有「${addr0}」`, { hint })
    }
    const forceFormula = !!opt.formula
    let r = r0
    let addr = addr0
    let b = rangeBounds(r)
    /** 单格写数组时自动扩区的记录（文档说「数组会自动定方向」，不能反过来报 ERANGE）。 */
    let expandedFrom = null
    /** 被清空的格子数：清空不是写入，混在 affected 里会让这个数字失去意义。 */
    let cleared = 0
    /* 写前备份放在「扩区之后」——见下面 bakFields 的注释 */
    let bakFields = null

    // 模型偶尔会把数组序列化成字符串再传：value: "[[\"学院\",\"人数\"]]"。
    // 直接写进去只会得到一格文本 —— 真机上表头和统计结果都这么被毁过。
    // 现在走强结构化：能解析就用真数组，解析不了直接报错，绝不静默降级成文本。
    const coerced = coerceMatrixInput(value, { asText: !!opt.asText })
    value = coerced.value
    const normalized = coerced.normalized

    // asText 显式要求「按文本写」：写在公式说明、以 = 开头的字面文本时必须用到
    const isFormulaText = (v) => {
        if (opt.asText) return false
        if (forceFormula) return true
        return typeof v === 'string' && v.trimStart().startsWith('=')
    }

    // 写前拦住传统 CSE 数组公式（如 SMALL(IF(...))），并做未加引号表名自动修复 + 语法配平预检
    const healAndValidateFormula = (f) => {
        let out = f
        try {
            const wbSheets = sheetNames(book ? bookByName(book) : workbook())
            out = autoQuoteSheetNamesInFormula(out, wbSheets)
        } catch { /* ignore */ }
        const syn = validateFormulaSyntax(out)
        if (!syn.ok) {
            throw codedError('EFORMULA_SYNTAX', `公式语法错误：${syn.reason}（${out.slice(0, 80)}）`, {
                hint: '请检查公式括号配对、双引号与单引号表名闭合后再写入。'
            })
        }
        if (!opt.allowArrayFormula) {
            assertNoLegacyCseArrayFormula(out)
            assertNoMonsterCrossSheetFormula(out)
        }
        return out
    }
    if (!opt.asText) {
        if (Array.isArray(value)) {
            value = value.map((item) => Array.isArray(item)
                ? item.map((v) => (typeof v === 'string' && (forceFormula || v.trimStart().startsWith('=')) ? healAndValidateFormula(v) : v))
                : (typeof item === 'string' && (forceFormula || item.trimStart().startsWith('=')) ? healAndValidateFormula(item) : item))
        } else if (typeof value === 'string' && (forceFormula || value.trimStart().startsWith('='))) {
            value = healAndValidateFormula(value)
        }
    }

    const setCell = (row, col, v) => {
        const cell = cellAt(ws, row, col)
        if (v === null || v === undefined) {
            if (typeof cell.ClearContents === 'function') cell.ClearContents()
            else cell.Value2 = ''
            return
        }
        // 对象/数组塞进单元格只会得到 [object Object]，必须明确拒绝
        if (typeof v === 'object' && !(v instanceof Date)) {
            throw new Error(
                `不支持写入 ${Object.prototype.toString.call(v)} 类型。` +
                `请先转成字符串、数字或日期。`
            )
        }
        // 想写字面 "=..." 时，仅靠分支绕不过去：
        // Excel/WPS 里给 Value2 赋 "=..." 同样会被当公式解析，
        // 前导单引号才是「强制成文本」的可靠写法。
        if (opt.asText) {
            try { cell.Formula = `'${v}` } catch { cell.Value2 = String(v) }
            return
        }
        if (isFormulaText(v)) setCellFormulaSmart(cell, v)
        else cell.Value2 = v
    }

    // 归一化成二维矩阵。
    //
    // 一维数组的方向跟着目标区域形状走：目标是竖的（J1:J3）就竖着填，
    // 是横的（A1:C1）就横着填。早期版本一律横向写，于是给 J1:J3 配
    // ['一','二','三'] 会写到 J1、K1、L1 去 —— 与用户和模型的直觉都不符。
    let matrix
    if (Array.isArray(value) && Array.isArray(value[0])) {
        matrix = value
    } else if (Array.isArray(value)) {
        const vertical = b.rows > 1 && b.rows >= b.cols
        matrix = vertical ? value.map((v) => [v]) : [value]
    } else {
        matrix = [[value]]
    }

    /*
     * 形状预检：格子里不能再是数组/对象，且每一行都必须是数组。
     *
     * 以前这里直接进 toRect：三维数据会在 setCell 里抛
     * 「不支持写入 [object Array]」—— 不说哪一行；而非数组的「行」会被
     * toRect 静默丢掉，少写一整行却看不出来。两种都要在动手前拦下来，
     * 并精确到行列与单元格地址，模型改那一行就行，不用整块重写。
     */
    const badCell = firstBadCell(matrix)
    if (badCell) {
        const at = badCell.col
            ? `${sn}!${cellRef(b.row1 + badCell.row - 1, b.col1 + badCell.col - 1)}`
            : `${sn} 第 ${badCell.row} 行`
        const detail = badCell.kind === 'array'
            ? `第 ${badCell.row} 行第 ${badCell.col} 列是数组（数据是三维的）`
            : badCell.kind === 'rowNotArray'
                ? `第 ${badCell.row} 行不是数组（收到 ${badCell.tag}）`
                : `第 ${badCell.row} 行第 ${badCell.col} 列是对象（${badCell.tag}）`
        const rowLen = Array.isArray(matrix[badCell.row - 1]) ? matrix[badCell.row - 1].length : null
        throw codedError('ESHAPE',
            `数据形状不对：期望 ${b.rows} 行 × ${b.cols} 列的二维数组，实际${detail}（位置 ${at}）。`, {
            hint: '每个格子里只能是字符串、数字、布尔或日期。' +
                (badCell.kind === 'array'
                    ? '三维数据请先摊平：把内层数组展开成同一行里的若干列。'
                    : badCell.kind === 'rowNotArray'
                        ? '每一行都必须用 [] 包起来，例如 [["a","b"],["c","d"]]。'
                        : '对象请先取字段，或用 JSON.stringify 转成字符串。') +
                `\n本次共收到 ${matrix.length} 行` +
                (rowLen !== null ? `，第 ${badCell.row} 行有 ${rowLen} 项。` : '。')
        })
    }

    // 参差行补成矩形：[[a,b,c],[d]] 直接写只会写一半
    const rect = toRect(matrix)
    matrix = rect.matrix

    /*
     * 广播时的 {sheet} 占位符：块内公式按目标表名替换。
     *
     * 21 张表各自引用「本表的 B2:B244」，模板只能写一次：
     *   =SUMIF($C$2:$C$244,"机关",{sheet}!$D$2:$D$244)
     * 公式里的表名加引号（WPS 认），普通文本里的表名保持原样 —— 那通常是给人看的。
     */
    if (opt.sheetToken || opt.sheetTokenFromTarget) {
        /*
         * 单表用 spec 写块模板时，tools 层不知道目标表名（地址可能只有 "D1"），
         * 于是传 sheetTokenFromTarget:true，由这里用**实际落点**的 sn/book 补上。
         * 否则 block 里的 `{sheet}` 会被原样写成文本：公式变成
         * `=SUM({sheet}!B2:B2)`，WPS 报 #NAME?，而文本格直接显示 `{sheet}`。
         */
        const token = String(opt.sheetToken || sn)
        const tokenBook = String(opt.sheetTokenBook || (opt.sheetTokenFromTarget ? book : '') || '').trim()
        /*
         * 同簿引用不要写成 `'[簿.xlsx]表'!A1`。
         *
         * 外部引用在 Excel/WPS 里是合法的，但用在「自己引用自己这张表」上：
         *   · 文件改名/移动后整块公式集体 #REF!
         *   · 打开时会多一条外部链接提示
         *   · 某些版本对「自引用外部链接」直接算成 #NAME?
         * 所以按写入目标所在簿决定写法：同簿用裸表名，跨簿才加 [簿]。
         */
        const sameBook = !tokenBook || !book || sameBookName(tokenBook, book)
        /*
         * 跨簿的外部引用必须带**真实文件名**。
         * 调用方常写 `sheets:["[学院A]行管"]`（省略扩展名，工具内部能认），
         * 但把它原样放进公式就成了 `'[学院A]行管'!D2` —— WPS 找的是名为
         * 「学院A」（无扩展名）的文件，结果是 #REF! 且提示「源文件未找到」。
         */
        const crossName = (() => {
            if (sameBook) return ''
            try { return bookLabel(bookByName(tokenBook)) || tokenBook } catch { return tokenBook }
        })()
        const ref = sameBook ? sheetRefName(token) : sheetRefName(`[${crossName}]${token}`)
        const literal = sameBook ? token : `[${crossName}]${token}`
        /*
         * 列/行占位：{col:n} = 块内第 n 列在实际落点上的列字母，{row:n} 同理。
         *
         * 块模板最坑的一点是「公式按原表列写、块却落在右边」：
         *   占比写成 =B2/SUM($B$2:$B$9)，块落到 J1:L5 后引用的是 B 列（姓名），
         *   算出来 0.25 看着还挺像 —— 静默错。
         * 现在模板写 `={col:2}2/SUM({col:2}$2:{col:2}$9)`，落 J 列时自动变成 K 列。
         */
        const colAt = (n) => numToCol(b.col1 + (n ? Math.max(0, Number(n) - 1) : 0))
        const rowAt = (n) => String(b.row1 + (n ? Math.max(0, Number(n) - 1) : 0))
        matrix = matrix.map((row) => (row || []).map((v) => {
            if (typeof v !== 'string') return v
            let out = v
            if (out.includes('{sheet}')) out = out.replace(/\{sheet\}/g, out.trimStart().startsWith('=') ? ref : literal)
            if (out.includes('{col')) out = out.replace(/\{col(?::(\d+))?\}/g, (m, n) => colAt(n))
            if (out.includes('{row')) out = out.replace(/\{row(?::(\d+))?\}/g, (m, n) => rowAt(n))
            return out
        }))
    }

    /*
     * 外部引用预检（写之前，且放在占位符替换之后，避免 {sheet} 被误检）。
     *
     * 引用一本**已打开**的簿、但那本簿里没有这张表 —— 公式必然 #REF!。
     * 等到写完再回报 externalRefs 已经太晚：值已经落表，还得再改一次。
     */
    const extAudit = externalRefAudit(matrix, { deep: true })
    if (extAudit && extAudit.badSheets.length) {
        const bad = extAudit.badSheets[0]
        throw codedError('EBADREF',
            `公式引用了「${bad.book}」里不存在的表「${bad.sheet}」（${bad.ref}）`, {
            hint: `该簿有：${bad.available.join('、') || '（无）'}。` +
                '要么改公式里的表名，要么先把那张表建出来；本次没有写入任何内容。'
        })
    }

    // 越界校验：数组数据不能超出目标区域，否则会静默写到区域外的单元格
    if (Array.isArray(value)) {
        const needRows = matrix.length
        const needCols = matrix.reduce((m, row) => Math.max(m, (row || []).length), 0)
        if (needRows > b.rows || needCols > b.cols) {
            // 单格 + 数组：按数组形状自动扩区。
            // 文档一直写「数组会自动定方向」，实现却报 ERANGE，属于自相矛盾。
            if (b.rows === 1 && b.cols === 1 && needRows >= 1 && needCols >= 1) {
                const from = addr
                const row2 = b.row1 + needRows - 1
                const col2 = b.col1 + needCols - 1
                r = ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(row2, col2)}`)
                b = { ...b, row2, col2, rows: needRows, cols: needCols }
                addr = `${cellRef(b.row1, b.col1)}:${cellRef(row2, col2)}`
                expandedFrom = from
            } else {
                throw codedError('ERANGE', `数据尺寸超出目标区域：${addr} 只有 ${b.rows} 行 × ${b.cols} 列，` +
                    `但提供了 ${needRows} 行 × ${needCols} 列。`, {
                    hint: `请扩大地址（例如 ${cellRef(b.row1, b.col1)}:${cellRef(b.row1 + needRows - 1, b.col1 + needCols - 1)}）或精简数据。` +
                        (normalized ? `\n注：${normalized}。若本意是写这段 JSON 文本本身，请加 asText=true。` : '')
                })
            }
        }
    }

    /*
     * 写前备份（显式 backup:true）。
     *
     * 必须放在扩区之后：`address:"A1"` + 5×3 矩阵会扩到 A1:C5，
     * 以前在扩区前备份，只存了 A1 一格 —— 回执写着 backup.cells:1，
     * 而源表 15 格已被覆盖，还原时 B1:C5 拿不回旧值（静默数据丢失）。
     */
    if (opt.backup === true) {
        const bk = maybeBackup(ws, b, {}, '写入前')
        bakFields = bk && bk.fields ? bk.fields : null
    }

    const flat = matrix.flat()
    const blankInMatrix = flat.filter(isBlankValue).length

    /*
     * 跨簿歧义 + 易失函数：两件事都决定「这次到底改了什么」。
     * guards 在只开一本簿时只做一次 cheap 判断，不影响单簿场景性能。
     *
     * noGuards：广播写入时只查第一张表。21 张表查 21 次 books()/bookSheetNames()
     * 是几十次跨进程调用，而目标簿与歧义判断对整批是同一次结论。
     */
    const guards = opt.noGuards ? {} : bookGuards(book, sn, !!hadBook)
    const volatileTail = volatileTailOf(volatileIn(matrix))

    /*
     * 覆盖统计：写之前先看目标区里有几格是有内容的。
     * 静默覆盖是「我的数据怎么没了」最常见的来源，回报里必须有个数字。
     * 抽样 3 格连旧内容一起读回来 —— 只说「覆盖了 3 格」，
     * 用户既没法核对也没法手抄回去；带上旧值/旧公式才叫交代清楚。
     */
    const occupied = b.rows * b.cols <= 20000 ? countOccupied(ws, r, b, 3) : { count: 0, samples: [] }
    const overwritten = occupied.count
    const overwrittenBefore = occupied.samples.map((a) => {
        try { return { cell: a, before: String(ws.Range(a).Formula ?? '') } } catch { return null }
    }).filter(Boolean)
    /*
     * 里面有没有公式，要单独数。
     * 覆盖一个值只丢一个数；覆盖一个公式会切断它下游的所有引用，
     * 而回执上两者都只显示「覆盖了 3 格」—— 用户不会想到另有 3 处汇总已经错了。
     */
    const overwrittenF = (overwritten > 0 && b.rows * b.cols <= 20000)
        ? formulasIn(ws, r, b)
        : { count: 0, samples: [] }

    const allPlain = flat.length > 0 && flat.every(
        (v) => v !== null && v !== undefined && v !== '' && !isFormulaText(v)
    )
    const sameShape = matrix.length === b.rows &&
        (matrix[0] ? matrix[0].length : 0) === b.cols

    /*
     * 数字格式预警：百分比列里写 53.43、日期列里写 2024 ——
     * 值写进去了，显示出来却是 5343.00% 和 1905-07-13。
     * 这类「写成功、看错数」只能靠读一次 NumberFormat 才说得破。
     */
    const fmtRisk = formatRiskOf(ws, b, matrix, opt)

    /*
     * 合并区风险：写进合并区只有左上角能存值，其余格子会被 WPS 丢掉。
     * 这类「写了 6 格、只留下 1 格」在回执上完全看不出来（affected 还是 6）。
     */
    const mergeRisk = (() => {
        if (b.rows * b.cols > 4000) return null
        const mi = mergeAreasOf(ws, b)
        if (!mi.known || !mi.areas.length) return null
        const norm = (s) => String(s).replace(/\$/g, '').replace(/\s+/g, '').toUpperCase()
        const topLeftOf = (a) => {
            const m = /^([A-Z]+)(\d+)/.exec(norm(a))
            return m ? `${m[1]}${m[2]}` : ''
        }
        const box = norm(boxAddr(b))
        const exact = mi.areas.filter((a) => norm(a) === box)
        /*
         * 单格写进合并区的**左上角**是正常操作（写标题），其余都算风险：
         *   · 单格写进合并区的非左上角 → 真机上值会落进左上角，你以为写的是别的格；
         *   · 多格写进合并区（哪怕正好等于合并区）→ 报错或只留左上角。
         */
        const single = b.rows === 1 && b.cols === 1
        const others = mi.areas.filter((a) => {
            if (norm(a) === box) return false
            if (single && topLeftOf(a) === box) return false
            return true
        })
        const cells = matrix.length * ((matrix[0] && matrix[0].length) || 1)
        const exactMulti = exact.length && cells > 1
        if (!others.length && !exactMulti) return null
        const all = [...others, ...(exactMulti ? exact : [])]
        return {
            kind: exactMulti && !others.length ? 'exact' : 'partial',
            areas: all.slice(0, 4),
            count: all.length,
            note: (exactMulti && !others.length)
                ? `目标区 ${boxAddr(b)} 正好是一块合并单元格，而你写的是 ${matrix.length}×${matrix[0].length} 的矩阵：` +
                  '合并区里只有左上角能存值，真机上多格写入会报错或只留左上角。' +
                  '要么先 merge_cells({on:false}) 取消合并再写，要么把数据写到合并区之外。'
                : `目标区与合并单元格相交（${all.slice(0, 3).join('、')}）：合并区里只有左上角能存值，` +
                  '写到其余格子会被 WPS 丢弃或直接报错。要么整块写到左上角，要么先 merge_cells 取消合并。'
        }
    })()

    /*
     * asText 写「=…」时要说破：它落进去是字面文本，不参与计算。
     * 回执只写 affected:1，用户看不出自己写的是公式还是文本。
     */
    const asTextFormulas = opt.asText
        ? flat.filter((v) => typeof v === 'string' && v.trimStart().startsWith('=')).length
        : 0

    const colSpan = b.col1 === b.col2 ? numToCol(b.col1) : `${numToCol(b.col1)}:${numToCol(b.col2)}`
    const nonBlankSamples = []
    let nonBlankTotal = 0
    for (let i = 0; i < flat.length; i++) {
        const v = flat[i]
        if (v === null || v === undefined || v === '') continue
        nonBlankTotal++
        if (nonBlankSamples.length < 3) {
            const s = String(v).replace(/\s+/g, ' ').trim()
            nonBlankSamples.push(s.length > 24 ? `${s.slice(0, 24)}…` : s)
        }
    }
    const valuePreview = nonBlankSamples.length
        ? `${nonBlankSamples.join(', ')}${nonBlankTotal > nonBlankSamples.length ? '…' : ''}`.slice(0, 72)
        : ''

    const tail = {
        columns: colSpan,
        ...(valuePreview ? { valuePreview } : {}),
        ...(normalized ? { normalized } : {}),
        ...(rect.padded ? { paddedRows: rect.padded } : {}),
        ...(expandedFrom ? { expandedFrom, expandNote: `地址从 ${expandedFrom} 自动扩到 ${addr}（按数组形状）` } : {}),
        ...(fmtRisk ? { formatRisk: fmtRisk, formatRiskNote: fmtRisk.note } : {}),
        ...(mergeRisk ? { mergeRisk, mergeRiskNote: mergeRisk.note } : {}),
        ...(asTextFormulas ? {
            storedAsText: asTextFormulas,
            storedAsTextNote: `${asTextFormulas} 个以 "=" 开头的值按**文本**写入（asText:true），它们不会计算。` +
                '要让它变成真公式，去掉 asText 重写这几格即可。'
        } : {})
    }

    /*
     * 覆盖回报：快路径（整块 Value2）和慢路径（逐格）必须说同一句话。
     * 以前只在慢路径拼了公式提示，于是 5 格以上的整块写入恰好是**最危险**的那次，
     * 回执却只有一句「覆盖了 6 格」。
     */
    const overwriteFields = overwritten ? {
        ...(overwrittenF.count ? { overwrittenFormulas: overwrittenF } : {}),
        ...(overwrittenBefore.length ? {
            overwrittenBefore,
            ...(overwritten > overwrittenBefore.length ? {
                overwrittenBeforeNote: `只取样了前 ${overwrittenBefore.length} 格（共覆盖 ${overwritten} 格）—— ` +
                    '要看全部旧内容得在写之前传 backup:true，或者改前先 read_range。'
            } : {})
        } : {}),
        overwritten,
        overwriteNote: `覆盖了 ${overwritten} 个原本有内容的格子` +
            (overwrittenF.count
                ? `，其中 ${overwrittenF.count} 格是公式（${overwrittenF.samples.map((x) => x.cell).join('、')}` +
                  `${overwrittenF.count > overwrittenF.samples.length ? ' 等' : ''}）—— 这些公式已被值替换，` +
                  `引用它们的地方会跟着变；确认影响面用 trace_formula({mode:"dependents",address:"${sn}!${overwrittenF.samples[0].cell}"})`
                : '') +
            (opt.backup === true ? '' : '；本次未备份，要可回退请传 backup:true')
    } : {}

    /*
     * 收尾：写后自校验 + 块登记。
     *
     * 必须做成两条返回路径共用的收尾 —— 整块快路径以前直接 return，
     * 于是大于 4 格的写入既没有 verify 也没进块清单：analyze_sheet 每次都说
     * verifyOk:false，list_blocks 里也找不到这些块。表现像「工具不支持」，
     * 实际是快路径绕过了收尾。
     */
    /*
     * 用口径写块时，核对目标表首行是否真是「口径的输出列」。
     *
     * analyze 早就有 specDrift 检查，write_range({spec}) 却什么都不看：
     * 块被写进列义完全不同的表（比如写进「说明」表），照样 ok:true，
     * 只有几个公式 #DIV/0! 算是隐约的提示。这里写前读一次首行，
     * 不一致就带 headerMismatch 回报（数据照写，不阻断）。
     */
    let headerMismatch = null
    if (Array.isArray(opt.specColumns) && opt.specColumns.length && b.row1 > 1) {
        try {
            const need = opt.specColumns.length
            const hb = { row1: 1, col1: 1, row2: 1, col2: need, rows: 1, cols: need }
            const row0 = (readMatrix(ws, ws.Range(`A1:${numToCol(need)}1`), hb, 'value', 1)[0] || [])
            const actual = row0.map((x) => String(x === null || x === undefined ? '' : x).trim())
            const expected = opt.specColumns.map(String)
            if (!expected.every((c, i) => actual[i] === c)) {
                headerMismatch = {
                    expected, actual,
                    note: `目标表 ${sn} 的首行是 ${JSON.stringify(actual)}，与口径输出列 ` +
                        `${JSON.stringify(expected)} 不一致。块已写入，但这块不能和按口径产出的其他表横向拼。`
                }
            }
        } catch { /* 读不到首行就不拦 */ }
    }

    const finalize = (out) => {
        const rows = matrix.length
        const cols = matrix.reduce((m, row) => Math.max(m, (row || []).length), 0)
        const v = opt.verify ? verifyWrittenBlock(ws, b, matrix, opt) : null
        /*
         * verify.ok 和 formulaErrors 是两件事，但摆在一起会被读成一句话。
         * 「ok:true」旁边挂着「1 个公式 #DIV/0!」时，得说清 ok 只对字面值负责，
         * 否则模型会拿 ok:true 当「这块写对了」交差。
         */
        if (v && v.ok && Number(out.formulaErrors) > 0) {
            v.formulaErrors = Number(out.formulaErrors)
            v.note = `字面值逐格一致，但有 ${out.formulaErrors} 个公式算出错误值（见 formulaErrors）；` +
                'ok:true 只代表写进去的字面值对得上，不代表这块结果可用。'
        }
        let extra = null
        if (rows * cols >= 2 && !opt.noBlockRecord) {
            const bookName = book || bookLabel(workbook())
            const overlaps = overlappingBlocks({ book: bookName, sheet: sn, address: addr })
            if (overlaps.length) {
                extra = {
                    overlapsPrev: overlaps,
                    overlapNote: `目标区与之前写过的块重叠：${overlaps.map((x) => `${x.address}（${x.tool}，${x.ago}）`).join('、')}；` +
                        '若非有意覆盖，请换一块空区域。'
                }
            }
            const rec = recordBlock({
                book: bookName, sheet: sn, address: addr,
                rows, cols, tool: opt.tool || 'write_range', label: opt.blockLabel
            })
            /* 登记没落盘要说出来：数据在表里，但「写到哪」的清单刷新后会丢 */
            if (rec && rec.durable === false) {
                extra = {
                    ...(extra || {}),
                    blockDurable: false,
                    blockDurableNote: '块登记没能写进本地存储（可能已满），刷新后这份清单会丢；结果本身已经写进表里。'
                }
            }
        }
        const ext = extAudit
        let layoutHint = ''
        if (rows >= 2 && cols >= 2) {
            let maxDispWidth = 0
            for (const row of matrix) {
                if (!Array.isArray(row)) continue
                for (const cell of row) {
                    if (typeof cell !== 'string') continue
                    const s = cell.trim()
                    if (!s || s.startsWith('=')) continue
                    let w = 0
                    for (let i = 0; i < s.length; i++) w += s.charCodeAt(i) > 127 ? 2 : 1
                    if (w > maxDispWidth) maxDispWidth = w
                    if (maxDispWidth >= 12) break
                }
                if (maxDispWidth >= 12) break
            }
            if (maxDispWidth >= 12) {
                layoutHint = '写入区域包含较长中文/文本标签，建议随后调用 auto_fit({ address }) 避免列宽不足导致文字被遮挡。'
            }
        }
        return {
            ...out,
            /*
             * book 在收尾处统一补，而不是让每条路径各写一次。
             * 整块快路径（>4 格纯值）曾经漏掉这个字段：写进另一本簿时
             * 只有一句中文告警，`r.book` 是 undefined —— 上层 agent 无法
             * 用结构化字段核对落点，只能去正则匹配告警文案。
             */
            ...(book ? { book } : {}),
            ...(bakFields || {}),
            ...(v ? { verify: v } : {}),
            ...(headerMismatch ? { headerMismatch, headerMismatchNote: headerMismatch.note } : {}),
            ...(layoutHint ? { layoutHint } : {}),
            ...(extra || {}),
            ...(ext ? {
                externalRefs: {
                    books: ext.books,
                    ...(ext.open.length ? { open: ext.open.map((x) => x.book) } : {}),
                    ...(ext.missing.length ? {
                        missing: ext.missing,
                        missingNote: '这些工作簿没有打开：外部引用会算成 #REF! 或弹「更新链接」。' +
                            '先把文件打开再写，或改用静态值（paste_values）。'
                    } : {}),
                    ...(ext.emptyRefs && ext.emptyRefs.length ? {
                        empty: ext.emptyRefs.slice(0, 6),
                        emptyNote: '这些引用指向已打开簿里的空区域：公式现在会算成 0/空。' +
                            '如果对方的数据还没填，先确认再继续。'
                    } : {})
                }
            } : {})
        }
    }

    // 整块写入：形状一致且全是字面值时，一次跨进程调用完成。
    //
    // ⚠ asText 必须排除在这条快路径之外：整块 `Range.Value2 = "=1+1"` 同样会被
    // 当成公式解析，前导单引号的写法只能逐格给 Formula。早期没有这个判断，
    // 于是 asText:true 只在「格子少」时生效，一旦超过 4 格就悄悄退回公式语义。
    if (allPlain && sameShape && flat.length > 4 && !opt.asText) {
        try {
            r.Value2 = flat.length === 1 ? flat[0] : matrix
            return finalize({
                sheet: sn, address: addr, affected: flat.length, createdSheet: !!created,
                written: { rows: matrix.length, cols: matrix[0].length, cells: flat.length },
                ...overwriteFields,
                shape: `${matrix.length}×${matrix[0].length}`,
                ...guards, ...volatileTail, ...tail
            })
        } catch { /* 回落到逐格写入 */ }
    }

    let writtenCells = 0
    let formulaCount = 0
    for (let i = 0; i < matrix.length; i++) {
        const row = matrix[i] || []
        for (let j = 0; j < row.length; j++) {
            const v = row[j]
            /*
             * null / 空串要**真的清空**，不能只计数。
             * 以前这里 `cleared++; continue` —— 回报说「碰过 6 格、清了 6 格」，
             * 实际一个格子都没动：`setCell` 的 null 分支才是 ClearContents。
             * 于是「写一版全空模板覆盖旧数据」会静默失败，旧值原样留着。
             */
            if (isBlankValue(v)) { setCell(b.row1 + i, b.col1 + j, null); cleared++; continue }
            if (isFormulaText(v) && typeof v === 'string') formulaCount++
            setCell(b.row1 + i, b.col1 + j, v)
            writtenCells++
        }
    }
    /** 本次调用实际触及的格数（写入 + 清空）—— 与「写了几个非空值」是两件事 */
    const touched = matrix.length * (matrix.reduce((m, row) => Math.max(m, (row || []).length), 1))

    // 写完公式立刻重算并回读，让「写入 → 读值」在同一轮里闭环。
    //
    // 之前 write 不重算：fill_formula 恰好因为自带的计算开关切换而能读到值，
    // write_range 批量写公式却要等下一轮才有数 —— 同一种操作两种时序，
    // 模型只能靠试错摸清，白白烧掉轮次。
    let recalced = null
    let settled = null
    /** 公式体检的结论（由 probeFormulaHealth 生成，文案已是人话） */
    let formulaWarnings = []
    if (formulaCount > 0 && !opt.noProbe) {
        /*
         * noCalc：广播写入时不要每张表各触发一次全簿重算。
         * 21 张表 = 21 次 Calculate，在几千个公式的簿上就是十几秒；
         * 调用方（writeSheets）会在全部写完后统算一次，再逐块体检。
         */
        if (!opt.noCalc) {
            try {
                app().Calculate()
                recalced = true
            } catch {
                recalced = false
            }
        }
        /*
         * 写后体检：整块回读，逐格核对公式。
         *
         * 不再就地展开，是因为 fill_formula 也要用同一条体检 —— 它以前没有，
         * 模型填完公式拿不到结论，只能自己 read + recalculate 反复确认。
         * 大区域只探前 200 行：全量核对会让一次写入变成几十次跨进程读取。
         */
        const writtenArea = matrix.length * (matrix[0] ? matrix[0].length : 1)
        const probeRows = writtenArea <= 20000 ? matrix.length : Math.min(matrix.length, 200)
        const probeCols = matrix[0] ? matrix[0].length : 1
        const health = probeFormulaHealth(ws, {
            row1: b.row1, col1: b.col1,
            row2: b.row1 + probeRows - 1, col2: b.col1 + probeCols - 1,
            rows: probeRows, cols: probeCols
        }, matrix.length)
        settled = health.settled
        formulaWarnings = health.warnings
    }

    const writtenRows = matrix.length
    const writtenCols = matrix.reduce((m, row) => Math.max(m, (row || []).length), 0)

    return finalize({
        sheet: sn, address: addr,
        // 写进哪本簿必须回报：多簿并行时，用户和模型都要知道改动落在哪个文件
        ...(book ? { book } : {}),
        /*
         * affected = 这次调用「碰过」多少格，包含被清空的格。
         *
         * 以前 affected 只数非空格：清空 12 格回 affected:0，
         * 看起来像「什么都没写进去」，实际上表被改了。要判断真正写了多少看 written.cells。
         */
        affected: touched,
        createdSheet: !!created,
        // 请求 / 实际 / 截断：写类工具统一口径，模型不用猜有没有被截
        requested: { rows: writtenRows, cols: writtenCols, cells: writtenRows * writtenCols },
        written: { rows: writtenRows, cols: writtenCols, cells: writtenCells },
        truncated: false,
        // 清空不是写入：把两者分开报，affected 才读得出「真的写了多少」
        ...(cleared ? {
            cleared,
            clearedNote: `${cleared} 个格子被清空（写入的是空值）。affected=${touched} 已包含这些格；` +
                'written.cells 只统计真正写入了值的格。'
        } : {}),
        ...overwriteFields,
        ...(formulaCount ? { formulasWritten: formulaCount } : {}),
        ...(recalced === null ? {} : { recalced }),
        ...(settled ? {
            settled,
            // 与 batch 的 formulaCheck 同口径：一处看公式有没有算出来
            formulaCheck: {
                cells: Number(settled.formulaCells) || 0,
                errors: Number(settled.errorCount) || 0,
                empty: Number(settled.blankAfterCalc) || 0,
                textStored: Number(settled.storedAsText) || 0
            },
            /* 最常看的两项提到顶层：回报里一眼能读到「0 错 0 空」 */
            formulaErrors: Number(settled.errorCount) || 0,
            formulaEmpty: Number(settled.blankAfterCalc) || 0
        } : {}),
        ...(formulaWarnings.length ? { warning: formulaWarnings.join('；') } : {}),
        ...(blankInMatrix && !cleared ? { blankInMatrix } : {}),
        ...guards, ...volatileTail, ...tail
    })
}


/**
 * 写后自校验：读回首行与末行，和期望值逐格比对。
 *
 * 只比字面值。公式格不比 —— 它算出来的值由 probeFormulaHealth 负责，
 * 拿「期望的公式文本」和「算出来的数」比只会报假差异。
 *
 * @returns {{ok:boolean, rows:number, checked:number, mismatches?:Array}}
 */
function verifyWrittenBlock(ws, b, matrix, opt = {}) {
    const rows = matrix.length
    const cols = Math.max(1, ...matrix.map((row) => (row || []).length))
    /*
     * 抽样行：首行、次行、25%、中点、75%、末行。
     * 以前只比首行和末行 —— 40 行的写入回执写着 ok:true，实际只核了 2 行，
     * 中间 38 行哪怕整列写歪也看不见。现在多抽几行，并把「核了几行」摊开说，
     * 别让 ok:true 读起来像「全部都核过了」。
     */
    const idxs = [...new Set(
        rows <= 6
            ? Array.from({ length: rows }, (_, i) => i)
            : [0, 1, Math.floor((rows - 1) * 0.25), Math.floor((rows - 1) * 0.5), Math.floor((rows - 1) * 0.75), rows - 1]
    )].filter((i) => i >= 0 && i < rows).sort((a, b2) => a - b2)
    const mismatches = []
    let checked = 0
    for (const i of idxs) {
        const box = {
            row1: b.row1 + i, col1: b.col1,
            row2: b.row1 + i, col2: b.col1 + cols - 1,
            rows: 1, cols
        }
        const addr = `${cellRef(box.row1, box.col1)}:${cellRef(box.row2, box.col2)}`
        let got = []
        try {
            const m = readMatrix(ws, ws.Range(addr), box, 'value', 1)
            got = (m && m[0]) || []
        } catch { /* 读不回来就当作没校验，不在这里抛错 */ }
        const exp = matrix[i] || []
        for (let j = 0; j < cols; j++) {
            const e = exp[j]
            if (e === null || e === undefined || e === '') continue
            if (typeof e === 'string' && e.trimStart().startsWith('=') && !opt.asText) continue
            checked++
            const a = got[j]
            const same = (typeof e === 'number' || typeof a === 'number')
                ? Number(e) === Number(a)
                : String(e).trim() === String(a === null || a === undefined ? '' : a).trim()
            if (!same && mismatches.length < 5) {
                mismatches.push({ cell: cellRef(box.row1, box.col1 + j), expected: e, actual: a === undefined ? null : a })
            }
        }
    }
    /*
     * checked===0 时不能回 ok:true。
     * 整块都是公式（或文本格式把公式存成了文本）时，一个字面值都没比 ——
     * 回个 true 等于替这次写入背书，而它其实什么都没验。
     */
    if (!checked) {
        return {
            ok: null,
            unchecked: true,
            uncheckedNote: '这次没有可比对的字面值（写进去的全是公式格，或公式被存成了文本），所以没做逐格核对。' +
                '公式算得对不对看 formulaCheck / formulaErrors。',
            rows: idxs.length,
            rowsWritten: rows
        }
    }
    return {
        ok: mismatches.length === 0,
        rows: idxs.length,
        /* 写了多少行 vs 核了多少行 —— ok:true 只对核过的那几行负责 */
        rowsWritten: rows,
        ...(idxs.length < rows ? {
            sampled: true,
            sampledNote: `抽查了 ${idxs.length} 行（共 ${rows} 行）：首末行 + 25%/50%/75%。` +
                'ok:true 代表这几行逐格一致，不代表所有行都核过。'
        } : {}),
        checked,
        ...(mismatches.length ? {
            mismatches,
            note: '写进去的值和读回来的不一致。先确认目标格是不是文本格式（文本格式下公式会存成文本），再检查是否有合并单元格。'
        } : {})
    }
}


/**
 * 广播写入：同一份二维数组一次写进多张同构表。
 *
 * 为什么值得单开一个实现而不是让模型循环：
 *   21 张表 × (write + 回读) 就是 42 次工具调用；轮次上限 50，一半预算花在重复动作上。
 *   这里一次调用内部循环，调用方只花 1 轮。
 *
 * 语义与单表 write 完全一致（公式语义、自动扩区、体检、块登记都走同一条路），
 * 只是外面套一层循环并按表名替换 {sheet} 占位符。
 *
 * @param {string[]} sheets 目标表名（不存在时按 createSheet 决定新建或报错）
 * @param {string} target 地址（不含表名；含 ! 会报错并给出正确写法）
 * @param {*} value 值/公式/二维数组
 * @param {object} opt 其余选项（createSheet/verify/asText/formula/sheetToken…）
 */
export function writeSheets(sheets, target, value, opt = {}) {
    const names = (Array.isArray(sheets) ? sheets : [sheets])
        .map((s) => String(s === null || s === undefined ? '' : s).trim())
        .filter(Boolean)
    if (!names.length) {
        throw codedError('EARGS', 'sheets 是空数组', {
            hint: '传目标表名清单，如 sheets:["行管","环工","环科"]。'
        })
    }
    /*
     * 按表给不同数据：values = {"行管":[…], "环工":[…]}，可用 "*" 作默认。
     *
     * 用户实测：21 张表的结果块结构相同、数值不同，广播只能写同一份，
     * 于是又退回逐表 21 次调用 —— 轮次照样不够。values 补的就是这一档。
     */
    const valueMap = (opt.values && typeof opt.values === 'object' && !Array.isArray(opt.values))
        ? opt.values
        : null
    if (valueMap && value !== undefined && value !== null) {
        throw codedError('EARGS', 'value 与 values 只能给一个', {
            hint: '所有表数据相同时用 value；每张表不同时用 values:{"表名":二维数组}（可加 "*" 作默认）。'
        })
    }
    if (!valueMap && (value === undefined || value === null)) {
        throw codedError('EARGS', 'write_range 缺少 value（或 values）', {
            hint: '所有表相同传 value:[[…]]；每张表不同传 values:{"行管":[[…]],"环工":[[…]]}。'
        })
    }
    const rawAddr = String(target || '').trim()
    if (rawAddr.includes('!')) {
        throw codedError('EARGS',
            `广播写入时 address 不要带表名：收到「${rawAddr}」，表名由 sheets 决定。`, {
            hint: `改成 address:"${rawAddr.split('!').pop() || 'A1'}"，并在 sheets 里列出所有目标表。`
        })
    }
    /*
     * 跨簿广播：book 是结构化参数，比让模型给每张表手写 `[簿]表` 稳。
     * sheets 里已带 `[簿]` 的以它为准（同一批里可以混几本簿）。
     */
    const bookArg = String(opt.book === null || opt.book === undefined ? '' : opt.book).trim()
    const results = []
    const failed = []
    for (const [k, name] of names.entries()) {
        /*
         * sheets 里可能混进完整地址（`行管!J1`）—— 模型常把「表名 + 落点」写在一起。
         * 直接把 `行管!J1` 再拼 `!J1` 会得到 `行管!J1!J1`，四张表全失败。
         * 这里只取表名部分；地址由 address 决定。
         */
        const split = splitBookSheet(name)
        const where = `${split.book || bookArg ? `[${split.book || bookArg}]` : ''}${split.sheet}`
        /* 每张表取自己的数据；没给就用 "*" / "default" 兜底，再没有就记失败 */
        let payload = value
        if (valueMap) {
            const keys = [name, where, split.sheet]
            const hit = keys.find((key) => key && valueMap[key] !== undefined)
            payload = hit ? valueMap[hit]
                : (valueMap['*'] !== undefined ? valueMap['*'] : valueMap.default)
            if (payload === undefined) {
                failed.push({
                    ...(split.book ? { book: split.book } : {}),
                    sheet: split.sheet,
                    error: `values 里没有「${name}」的数据（可加 "*" 作默认）`
                })
                continue
            }
        }
        try {
            /*
             * 表名不加引号：parseTarget 按最后一个 ! 切分，名字里的空格、单引号、
             * 甚至 ! 都能原样保留；反而加引号后，名字自带的引号会被写成两个。
             */
            const out = write(`${where}!${rawAddr || 'A1'}`, payload, {
                ...opt,
                book: undefined,
                sheets: undefined,
                sheetToken: split.sheet,
                sheetTokenBook: split.book || bookArg,
                /*
                 * 每张表都不重算、不体检：全写完统算一次，再逐块体检。
                 * 21 次全簿 Calculate 在公式多的簿上是十几秒，而结果完全一样。
                 */
                noCalc: true,
                noProbe: true,
                noGuards: k > 0,
                // 每张表的块各自登记，label 里带表名便于 list_blocks 定位
                tool: opt.tool || 'write_range'
            })
            results.push({
                // 统一拆开展示：sheet 只留表名，book 单独给，避免回报像一堆文件路径
                ...(out.book ? { book: out.book } : (split.book ? { book: split.book } : {})),
                sheet: split.sheet,
                address: out.address,
                affected: out.affected,
                written: out.written,
                createdSheet: !!out.createdSheet,
                ...(out.formulasWritten ? { formulasWritten: out.formulasWritten } : {}),
                ...(out.verify ? { verify: out.verify } : {}),
                ...(out.externalRefs ? { externalRefs: out.externalRefs } : {}),
                ...(out.overlapsPrev ? { overlapsPrev: out.overlapsPrev } : {})
            })
        } catch (e) {
            failed.push({
                ...(split.book ? { book: split.book } : {}),
                sheet: split.sheet,
                error: e && e.message ? e.message : String(e)
            })
        }
    }

    const first = results[0] || null
    /*
     * 统一重算 + 逐块体检。
     *
     * 只在真的写过公式时做：全是值的时候一次 Calculate 都是白花。
     * 体检按每张表回报里的实际落点（addrBox）逐块读，不整簿扫。
     */
    let recalced = null
    if (results.some((r) => r.formulasWritten > 0)) {
        try {
            app().Calculate()
            recalced = true
        } catch { recalced = false }
        /* 当前簿的对象取一次就够：单簿场景别为每张表多跑一次跨进程解析 */
        const activeLabel = (() => { try { return bookLabel(workbook()) } catch { return '' } })()
        for (const r of results) {
            if (!r.formulasWritten) continue
            const box = addrBox(r.address)
            if (!box) continue
            try {
                /*
                 * 必须按「写进哪本簿」取工作表。
                 * 以前用 sheet(r.sheet)，跨簿广播时拿到的是当前活动簿里的同名表 ——
                 * 要么报「工作表不存在」，要么在**另一本簿的同名表**上体检，
                 * 于是 formulaErrors 永远 0，看起来一切正常。
                 */
                const ws = (r.book && !sameBookName(r.book, activeLabel))
                    ? range(`[${r.book}]${r.sheet}!A1`).ws
                    : sheet(r.sheet)
                const health = probeFormulaHealth(ws, box, box.rows)
                r.formulaErrors = Number(health.settled?.errorCount) || 0
                r.formulaEmpty = Number(health.settled?.blankAfterCalc) || 0
                if (health.warnings.length) r.warning = health.warnings.join('；')
            } catch { /* 单块体检失败不影响整批 */ }
        }
    }

    /*
     * 全军覆没时抛错而不是返回空结果：
     * 21 张表一张都没写成，返回 ok:false 的「成功响应」会让模型以为写完了。
     */
    if (!results.length) {
        throw codedError('EWRITE', `广播写入失败：${names.length} 张表一张都没写成功。`, {
            hint: failed.slice(0, 3).map((f) => `${f.sheet}：${f.error}`).join('；') +
                `。可用表名：${sheetListText(sheetNames(workbook()), 16)}`
        })
    }

    const badVerify = results.filter((r) => r.verify && r.verify.ok === false)
    /*
     * 公式错 ≠ 写入失败。
     * 数据已经落表、verify 也通过，只是模板里的公式算出 #DIV/0! ——
     * 以前把这种也算进 ok:false，上层会当成「没写成功」整块重写，
     * 而真正该做的是改公式引用。两件事分开报：ok 管写入，formulaClean 管公式。
     */
    const badFormula = results.filter((r) => r.formulaErrors > 0 || r.formulaEmpty > 0)
    const shapes = [...new Set(results.map((r) => `${r.written.rows}×${r.written.cols}`))]
    const booksTouched = [...new Set(results.map((r) => r.book).filter(Boolean))]
    const ambiguous = ambiguousSheets(names, bookArg)
    const label = (r) => (r.book ? `${r.book}!${r.sheet}` : r.sheet)
    return {
        ok: failed.length === 0 && badVerify.length === 0,
        ...(badFormula.length ? {
            formulaClean: false,
            formulaIssues: badFormula.map((r) => ({
                ...(r.book ? { book: r.book } : {}), sheet: r.sheet,
                errorCount: r.formulaErrors || 0, emptyCount: r.formulaEmpty || 0
            })),
            formulaIssueNote: `这 ${badFormula.length} 张表的块已经写进去了（verify 也通过），但公式算出了错误值/空值。` +
                '不要重写，先看公式里的引用（如分母为空、跨表名写错）。'
        } : { formulaClean: true }),
        sheets: results.length,
        address: first ? first.address : rawAddr,
        ...(booksTouched.length > 1 ? {
            books: booksTouched.length,
            bookList: booksTouched,
            bookNote: `这批写到了 ${booksTouched.length} 本工作簿：${booksTouched.join('、')}；改动不在一本文件里，保存时注意逐本确认。`
        } : {}),
        ...(first && first.createdSheet ? { createdSheet: true } : {}),
        written: {
            action: 'broadcast',
            sheets: results.length,
            ...(first && first.written ? { perSheet: first.written, rows: first.written.rows, cols: first.written.cols } : {}),
            cells: results.reduce((s, r) => s + (Number(r.affected) || 0), 0),
            ...(shapes.length > 1 ? { shapes, shapesNote: '各表数据尺寸不同（values 按表给值），以 perSheet 为准。' } : {})
        },
        perSheet: results,
        ...(ambiguous ? {
            ambiguousSheets: ambiguous,
            ambiguousNote: '这些表名在不止一本工作簿里存在，本批用的是当前活动簿。' +
                '要写别的簿请给 book:"文件名"，或把 sheets 里那几项写成 "[簿]表名"。'
        } : {}),
        ...(recalced === null ? {} : { recalced }),
        ...(badFormula.length ? {
            formulaFailed: badFormula.map((r) => `${label(r)}（错 ${r.formulaErrors || 0} / 空 ${r.formulaEmpty || 0}）`),
            formulaNote: '这些表的块内公式没有全部算出值，先看 perSheet[].warning；不要直接当成结果用。'
        } : {}),
        ...(failed.length ? { failed, failedNote: '这些表没写成，按 error 修正后只重试这几张即可（列表里已成功的不要重写）。' } : {}),
        ...(badVerify.length ? {
            verifyFailed: badVerify.map(label),
            verifyNote: '这些表的回读值和写入值不一致，先看 perSheet[].verify.mismatches。'
        } : {}),
        note: `已写入 ${results.length} 张表的 ${first ? first.address : rawAddr}；` +
            (valueMap ? '每张表用的是 values 里它自己的数据；' : '所有表用的是同一份数据；') +
            '块内 {sheet} 已按表名替换。不需要再逐表回读。'
    }
}


/**
 * 按 Excel 填充直觉平移公式里的相对引用。
 * 给 "=A2*B2" 填 C2:C100 时应像拖填充柄那样逐行递增，而不是复制 99 次同一串。
 * 只平移相对引用（$ 绝对引用不动）；跳过字符串字面量（"..."）、带引号表名（'...'）、
 * 未加引号表名（Q1! / Sheet1!）、函数名（LOG10(）、科学计数法（1E5），并兼容小写单元格引用。
 */
export function shiftRelativeRefs(template, dRow, dCol) {
    if (!dRow && !dCol) return template
    const src = String(template || '')
    return src.replace(
        /("(?:""|[^"])*")|('(?:''|[^'])*')|(\[[^\]]*\])|([^\s'"(),+\-*/^&<>=:!]+!)|(?<![A-Za-z0-9_.])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(!])/g,
        (whole, literal, quotedSheet, bookRef, sheetPrefix, colAbs, col, rowAbs, row) => {
            if (literal || quotedSheet || bookRef || sheetPrefix) return whole
            const upCol = col.toUpperCase()
            const colN = colToNum(upCol)
            const rowN = Number(row)
            if (colN < 1 || colN > MAX_COL || rowN < 1 || rowN > 1048576) return whole
            let nextCol = upCol
            let nextRow = rowN
            if (!colAbs && dCol) nextCol = numToCol(Math.max(1, colN + dCol))
            if (!rowAbs && dRow) nextRow = Math.max(1, nextRow + dRow)
            return `${colAbs}${nextCol}${rowAbs}${nextRow}`
        }
    )
}


/** 公式模板里出现任意占位符时，走显式替换而不是相对平移。 */
const PLACEHOLDER_RE = /\{(?:row|col|colLetter)(?:Abs)?(?:[+-]\d+)?\}|\{cell\}/


/**
 * 列字母占位符：{colLetter} / {colLetterAbs} / {colLetter+1} / {colLetterAbs-1}
 *
 * 为什么支持偏移：横向按列取数时，「目标 B 列取源 B 列」是 {colLetter}，
 * 但「目标 A 列（序号）取源 B 列」就没法表达 —— 只能拆成两次填充。
 * 加个 ±n 就让一列模板能覆盖整行。
 */
const COL_TOKEN_RE = /\{colLetter(Abs)?([+-]\d+)?\}/g

const COLNUM_TOKEN_RE = /\{col(Abs)?([+-]\d+)?\}/g


/** 单次批量填充的格数上限。整列是 104 万格，无脑填会写出天量公式。 */
const MAX_FILL_CELLS = 20000


/**
 * 拦住「{colLetter} 单独出现」这种必然写出非法引用的模板。
 * 真机上 =B{row}*{colLetter} 填出 =B2*F（B2 乘以名称 F），WPS 不报错，
 * 只是全算成空值。规则：{colLetter} 后必须紧跟 {row}/{rowAbs}、数字或 $。
 */
function assertColLetterUsable(template) {
    const RE = /\{colLetter(?:Abs)?(?:[+-]\d+)?\}/g
    let m
    while ((m = RE.exec(template))) {
        const after = template.slice(m.index + m[0].length)
        // 合法：后接行占位符、行号数字、或绝对引用符号（如 {colLetter}$2）
        if (/^(?:\{row|\{rowAbs|\$?\d)/.test(after)) continue
        throw codedError('EFORMULA',
            `模板里的 {colLetter} 只展开成列字母，不含行号，会写出非法引用（如 =B2*F）。`, {
            hint: '本行本列请直接用 {cell}（如 F2）；要引用本列其他行，请在 {colLetter} 后显式带行号（如 {colLetter}$2 或 {colLetter}{row}）。' +
                `\n当前模板：${template}`
        })
    }
}


/**
 * 拦截传统 CSE 数组公式（SMALL(IF(...)) / LARGE(IF(...)) / INDEX(...,MATCH(1,(...)*(...),0))）。
 *
 * 血泪教训（真机 390 消息卡死事故）：
 * 通过普通 Range.Formula 写入 SMALL(IF(团队报名!$E$2:$E$1791="新疆",ROW(...)),ROW()-1) 在 WPS 里
 * 不会按数组公式（CSE）求值，不仅会导致跨行串省错数（把河南/陕西算进新疆表），
 * 铺满 30 张表 × 229 行 × 9 列（61,830 格）后，任意增删表都会触发上亿次全簿重算直接把 WPS 卡死。
 */
function assertNoLegacyCseArrayFormula(formula) {
    const f = String(formula || '')
    if (!f) return
    const cseSmallLarge = /\b(?:SMALL|LARGE)\s*\(\s*IF\s*\(/i.test(f)
    const cseIndexMatch = /\bINDEX\s*\([^()]*,\s*MATCH\s*\(\s*1\s*,\s*\([^)]*=\s*[^)]*\)\s*\*/i.test(f)
    const cseAggIf = /\b(?:MAX|MIN|AVERAGE|MEDIAN|SUM|STDEV(?:\.[SP])?)\s*\(\s*IF\s*\(/i.test(f)
    if (!cseSmallLarge && !cseIndexMatch && !cseAggIf) return
    const pattern = cseSmallLarge
        ? 'SMALL/LARGE(IF(...))'
        : (cseIndexMatch ? 'INDEX(..., MATCH(1, (条件1)*(条件2), 0))' : 'MAX/MIN/AVERAGE/MEDIAN/SUM(IF(...))')
    throw codedError('ECSE_ARRAY',
        `已拦截传统 CSE 数组公式写法（${pattern}）：通过普通公式接口写入 WPS 不会按数组公式求值，在老版 WPS/Excel 上必然静默错数或返回 #VALUE!，且批量填充会引发全簿重算卡死 WPS。`, {
        hint: cseAggIf
            ? '条件最值/均值/求和请改用原生非数组函数：MAXIFS / MINIFS / AVERAGEIFS / SUMIFS，或直接用 link_formulas({ mode:"group_metrics" }) / profile_range({ groupBy, aggs })。'
            : ('请勿用数组公式提取/拆表！改用 filter_to_sheet 一次完成：\n' +
                '· 纯值拆分/合并去重：filter_to_sheet({ sources:["团队报名!A1:H1791","个人报名!A1:H220"], splitBy:"省份", dedupeBy:["学号","姓名"], sourceColumn:"报名类型" })\n' +
                '· 动态联动（总表→各分表，每表仅 1 个 FILTER 格）：加 linkMode:"filter", target:"总表"\n' +
                '· 按条件导出到单张新表：filter_to_sheet({ source:"Sheet1!A1:H100", filter:"省份=\\"新疆\\"", target:"新疆" })'),
        formula: f.slice(0, 160)
    })
}

/**
 * 拦截「多层跨表嵌套 IFERROR / 超长跨表公式 / 跨表扫描 ≥5 万行」的怪物公式炸弹。
 *
 * 真机事故（2026-12-24 30 省联动）：模型往总表写入 2,692 字符、30 层嵌套
 * `IFERROR(IF('山东'!A2="","",INDEX('山东'!A$2:A$100000,ROW()-1)), ...)` ——
 * 不仅每层都用 ROW()-1 逻辑全错（永远只取首省），而且每格扫描 30 表 × 10 万行导致严重卡顿。
 */
function assertNoMonsterCrossSheetFormula(formula) {
    const f = String(formula || '').trim()
    if (!f) return

    const isModernDynamic = /^=\s*(?:LET|VSTACK|HSTACK|FILTER|CHOOSECOLS|SORT|UNIQUE)\s*\(/i.test(f)
    const sheetRefs = (f.match(/!/g) || []).length
    const ifErrorCount = (f.match(/\bIFERROR\s*\(/gi) || []).length

    // 1) 多层跨表嵌套 IFERROR（>= 5 层且涉及 >= 4 个跨表引用）
    if (ifErrorCount >= 5 && sheetRefs >= 4) {
        throw codedError('EFORMULA_MONSTER',
            `已拦截跨表多层嵌套怪物公式（含 ${ifErrorCount} 层 IFERROR 与 ${sheetRefs} 处跨表引用，长 ${f.length} 字符）：这种写法既极易逻辑串行，又会拖慢全簿重算。`, {
            hint: '请勿手搓多层 IFERROR/INDEX 跨表联动！直接一步调用 filter_to_sheet：\n' +
                '· 总表 → 各分表动态联动（最推荐，每分表仅 1 个 =FILTER 公式格）：filter_to_sheet({ sources:[...], dedupeBy:[...], splitBy:"省份", target:"总表", linkMode:"filter" })（若已有总表直接传 source:"总表!A1:J2005", splitBy:"省份", linkMode:"filter"）\n' +
                '· 各分表 → 总表动态联动（总表仅 1 个 =LET+VSTACK 公式格）：filter_to_sheet({ sources:["山东","河南",...], target:"总表", linkMode:"vstack" })\n' +
                '· 纯值一键同步（老版 WPS 100% 兼容）：省略 linkMode 直接调用 filter_to_sheet。',
            formula: f.slice(0, 160)
        })
    }

    // 2) 非现代动态数组的超长跨表公式（> 900 字符且涉及 >= 4 处跨表引用）
    if (!isModernDynamic && f.length > 900 && sheetRefs >= 4) {
        throw codedError('EFORMULA_MONSTER',
            `已拦截超长跨表公式（长 ${f.length} 字符，含 ${sheetRefs} 处跨表引用）：请勿手拼几十张表的巨型公式。`, {
            hint: '多表联动请直接调用 filter_to_sheet({ linkMode:"filter" | "vstack", ... }) 一步生成标准单格动态数组公式，或省略 linkMode 做纯值一键同步。',
            formula: f.slice(0, 160)
        })
    }

    // 3) 跨表引用硬写超大行数跨度（>= 50,000 行，如 '山东'!A$2:A$100000）
    const hugeRe = /!\$?[A-Za-z]{1,3}\$?(\d+):\$?[A-Za-z]{1,3}\$?(\d+)/g
    let m
    while ((m = hugeRe.exec(f))) {
        const span = Math.abs(Number(m[2]) - Number(m[1]))
        if (span >= 50000) {
            throw codedError('EFORMULA_HUGE_RANGE',
                `已拦截跨表超大行数公式引用（${m[0]}，跨度 ${span + 1} 行）：跨表扫描数万到十万行会引发严重卡顿。`, {
                hint: '请按实际数据行数加合理余量（如实际行数 + 300~500 行），或直接调用 filter_to_sheet({ linkMode:"filter" | "vstack", ... }) 由工具自动计算安全范围并生成联动公式。',
                formula: f.slice(0, 160)
            })
        }
    }
}

/**
 * 在「关掉自动重算 + 暂停屏幕刷新」的状态下执行 fn。
 * WPS 每写一个公式都会重算：批量填 5000 个公式或删建多张表时时间几乎全花在这上面。
 * 临时切手动、写完按 opt.recalc 决定是否统一算一次（纯值写入/删建表传 recalc:false，避免触发无关大公式重算卡死）。
 * 这些开关各版本差异大，全部 try 兜住，拿不到就退化成什么都不改。
 */
export function withCalcOff(fn, opt = {}) {
    const A = app()
    const doRecalc = opt.recalc !== false
    let prevCalc
    let prevScreen
    let manual = false

    const CALC_MANUAL = -4135
    try {
        prevCalc = A.Calculation
        if (prevCalc !== CALC_MANUAL) {
            A.Calculation = CALC_MANUAL
            manual = A.Calculation === CALC_MANUAL
        }
    } catch { /* 该版本不支持，忽略 */ }

    try {
        prevScreen = A.ScreenUpdating
        A.ScreenUpdating = false
    } catch { /* 同上 */ }

    try {
        return fn()
    } finally {
        if (prevScreen !== undefined) {
            try { A.ScreenUpdating = prevScreen } catch { /* ignore */ }
        }
        if (manual) {
            try { A.Calculation = prevCalc } catch { /* ignore */ }
        }
        if (doRecalc && (manual || prevCalc === CALC_MANUAL)) {
            try { A.Calculate() } catch { /* ignore */ }
        }
    }
}


/**
 * 批量设置公式。
 *
 * 两种写法：占位符 "=A{row}*B{row}"（C2→=A2*B2）或平移法 "=A2*B2"
 * 直接填 C2:C100（按相对引用逐行递增）。
 */
export function fillFormula(target, formulaTemplate, opt = {}) {
    const { ws, r, addr, sheetName: sn, book, hadBook } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    if (typeof formulaTemplate !== 'string' || !formulaTemplate) {
        throw codedError('EARGS', '公式模板必须是非空字符串', { hint: '示例："=A{row}*B{row}" 或 "=SUM(B2:D2)"。' })
    }

    let b = rangeBounds(r)
    // 请求规模：模型据此判断「是不是只做了一部分」，不用靠猜着切段
    const requested = { rows: b.rows, cols: b.cols, cells: b.rows * b.cols }
    let clipped = false
    let truncatedByLimit = false

    // 整列/整行换算成格数是天文数字（A:A = 1048576 格）。
    // 按实际数据区收缩 —— 「整列填公式」的真实意图就是「有数据的地方都填上」。
    if (b.rows * b.cols > MAX_FILL_CELLS) {
        const nb = shrinkToUsed(ws, b)
        if (nb) {
            clipped = true
            b = nb
        }
        /*
         * 收缩后仍然过大：不再直接报错，而是填到上限为止并把「还剩多少行、
         * 从哪一格接着填」一并回报。
         *
         * 以前这里抛错，用户只能自己猜着切段（实测切了 118 行 + 66 行两段），
         * 既不知道上限是多少，也不知道切得对不对。
         */
        const capped = capToFillLimit(b)
        if (capped) {
            b = capped
            truncatedByLimit = true
        }
    }

    const usePlaceholder = PLACEHOLDER_RE.test(formulaTemplate)
    const baseRow = Number.isFinite(opt.baseRow) ? opt.baseRow : b.row1
    const baseCol = Number.isFinite(opt.baseCol) ? opt.baseCol : b.col1

    try {
        const wbSheets = sheetNames(book ? bookByName(book) : workbook())
        formulaTemplate = autoQuoteSheetNamesInFormula(formulaTemplate, wbSheets)
    } catch { /* ignore */ }
    const tmplSyn = validateFormulaSyntax(formulaTemplate)
    if (!tmplSyn.ok) {
        throw codedError('EFORMULA_SYNTAX', `公式模板语法错误：${tmplSyn.reason}（${formulaTemplate.slice(0, 80)}）`, {
            hint: '请检查公式模板的括号配对、双引号与单引号表名闭合后再填充。'
        })
    }
    assertColLetterUsable(formulaTemplate)
    if (!opt.allowArrayFormula) {
        assertNoLegacyCseArrayFormula(formulaTemplate)
        assertNoMonsterCrossSheetFormula(formulaTemplate)
    }

    /*
     * 相对填充会把公式里的相对引用整体平移（这是 Excel 语义，本身没错），
     * 但 `=SUM(C2:C5)` 填到第 5 行会变成 SUM(C6:C9) —— 底下没数据，结果恒为 0。
     * 默认只提示；传 anchor:true 会先把引用锚成绝对地址再填，避免整块漂移。
     */
    const fillTemplate = (!usePlaceholder && opt.anchor) ? anchorRefsIn(formulaTemplate) : formulaTemplate

    /** 生成某一格的公式文本。 */
    const buildFormula = (row, col) => {
        if (!usePlaceholder) return shiftRelativeRefs(fillTemplate, row - baseRow, col - baseCol)
        return formulaTemplate
            .replace(/\{row\}/g, String(row))
            .replace(/\{rowAbs\}/g, `$${row}`)
            // 列字母 / 列号都支持带偏移：{colLetter}→本列，{colLetter+1}→右一列
            .replace(COL_TOKEN_RE, (m, abs, off) => {
                const base = Math.min(MAX_COL, Math.max(1, col + (off ? Number(off) : 0)))
                return abs ? `$${numToCol(base)}` : numToCol(base)
            })
            .replace(COLNUM_TOKEN_RE, (m, abs, off) => {
                const base = Math.min(MAX_COL, Math.max(1, col + (off ? Number(off) : 0)))
                return abs ? `$${base}` : String(base)
            })
            .replace(/\{cell\}/g, cellRef(row, col))
    }

    /*
     * 先算出整块公式再落盘：自引用要在写入前拦住。
     * 以前是边算边写，循环引用会静默算出 0，ok 还是 true。
     */
    const allRows = []
    for (let row = b.row1; row <= b.row2; row++) {
        const line = []
        for (let col = b.col1; col <= b.col2; col++) {
            const f = buildFormula(row, col)
            const self = referencesCell(f, row, col, sn)
            if (self) {
                /*
                 * 自引用最常见的成因不是「想算自己」，而是**想跨表取数却忘了写表名**。
                 *
                 * 实测：模型往 _tmp!A 列填公式，写的是 =A2（想取 2 月的 A2），
                 * 于是 A2 引用自己 → 连撞三列、三次 EFORMULA，触发熔断整个任务作废。
                 * 只让它「指向别的列」等于没说；直接点出「跨表要带表名」才救得回来。
                 */
                throw codedError('EFORMULA',
                    `公式引用了自身单元格 ${cellRef(row, col)}（${self.via}），会形成循环引用，结果恒为 0。`, {
                    hint: `如果是要**跨表取数**，公式必须带表名：='2月'!${cellRef(row, col)} 或 [工资表.xlsx]2月!${cellRef(row, col)}；` +
                        `单独写 =${cellRef(row, col)} 就是在引用自己。\n` +
                        `如果确实要算本行别的列，指向别的列即可（如 =B${row}），或改用 {colLetter+1} / {cell} 占位符。`,
                    cell: cellRef(row, col),
                    formula: f
                })
            }
            line.push(f)
        }
        allRows.push(line)
    }

    // 覆盖统计：填公式会盖掉已有的值/公式，必须回报，不能只给 filled
    const occupied = countOccupied(ws, ws.Range(boxAddr(b)), b, 3)
    const overwritten = occupied.count
    const overwrittenSamples = occupied.samples
    /*
     * 覆盖前的原公式。
     *
     * 只回「覆盖了 5 格（如 N4/N5/N6）」等于让人自己去猜旧公式是什么；
     * 要恢复只能改前多读一次或开 backup。这里把抽样的 3 格原文一起给出，
     * 成本是 3 次单格读，换来的是「覆盖后可核对、可还原」。
     */
    const overwrittenBefore = overwrittenSamples.map((a) => {
        try { return { cell: a, formula: String(ws.Range(a).Formula ?? '') } } catch { return { cell: a, formula: '' } }
    }).filter((x) => x.formula)

    // 区域引用漂移：同一模板填到不同行，引用的区域会不会整块挪走
    let shiftInfo = null
    if (!usePlaceholder && (b.rows > 1 || b.cols > 1)) {
        const firstF = buildFormula(b.row1, b.col1)
        const lastF = buildFormula(b.row2, b.col1)
        const fr = rangeRefsIn(firstF)
        const lr = rangeRefsIn(lastF)
        if (fr.length && lr.length && (fr[0].row1 !== lr[0].row1 || fr[0].row2 !== lr[0].row2)) {
            let usedRow2 = b.row2
            try { usedRow2 = usedBounds(ws).row2 } catch { /* ignore */ }
            const beyond = lr.filter((x) => x.row2 > usedRow2)
            shiftInfo = {
                from: fr[0].text,
                to: lr[0].text,
                note: `区域引用会随填充下移：${cellRef(b.row1, b.col1)} 是 ${fr[0].text}，` +
                    `${cellRef(b.row2, b.col1)} 变成 ${lr[0].text}。`,
                ...(beyond.length ? {
                    beyondData: beyond.map((x) => x.text),
                    warning: `末尾几行引用的区域（${beyond.map((x) => x.text).join('、')}）已超出数据末行 ${usedRow2}，这些行很可能算成 0。` +
                        '若本意是「整列都引用同一块数据」，请传 anchor:true，或把引用写成 $C$2:$C$5。'
                } : {})
            }
        }
    }

    const chunkRows = Math.max(1, Math.floor(4000 / Math.max(1, b.cols)))
    let count = 0
    let usedBulkWrite = true

    withCalcOff(() => {
    for (let rowStart = b.row1; rowStart <= b.row2; rowStart += chunkRows) {
        const rowEnd = Math.min(b.row2, rowStart + chunkRows - 1)
        const block = allRows.slice(rowStart - b.row1, rowEnd - b.row1 + 1)
        const cellCount = (rowEnd - rowStart + 1) * b.cols
        if (cellCount === 1) {
            // 单格必须传标量，传 [[x]] 在部分版本上会写不进去；现代动态数组走 Formula2
            setCellFormulaSmart(ws.Range(cellRef(rowStart, b.col1)), block[0][0])
        } else {
            const sub = ws.Range(`${cellRef(rowStart, b.col1)}:${cellRef(rowEnd, b.col2)}`)
            const needFormula2 = block.some((row) => row.some((f) => hasDynamicArrayFn(f)))
            try {
                if (needFormula2 && 'Formula2' in sub) sub.Formula2 = block
                else sub.Formula = block
            } catch {
                // 极少数版本对数组赋值支持不完整：退回逐格，但只在这一块内
                usedBulkWrite = false
                for (let i = 0; i < block.length; i++) {
                    for (let j = 0; j < block[i].length; j++) {
                        setCellFormulaSmart(cellAt(ws, rowStart + i, b.col1 + j), block[i][j])
                    }
                }
            }
        }
        count += cellCount
    }
    })

    // 逐列回报首行公式：横向填充最容易出错的就是「列字母没跟着走」，
    // 让模型/用户不用再读一遍整块就能核对列映射。
    const previewCols = []
    for (let col = b.col1; col <= Math.min(b.col2, b.col1 + 3); col++) {
        previewCols.push({ cell: cellRef(b.row1, col), formula: buildFormula(b.row1, col) })
    }

    const vol = volatileIn(allRows)

    /*
     * 填完就体检，和 write_range 走同一条路。
     *
     * 以前这一步只在 write_range 里做，fill_formula 的回报里只有
     * filled/actualRange —— 模型不知道这 60 个公式算出来没有、有没有 #NAME?，
     * 于是自己 read → recalculate → 再 read（实测一次任务里读了 5 遍），
     * 还跑到旁边的空列写 =IF(1=1,"A","B") 去试函数能不能用。
     */
    try { app().Calculate() } catch { /* 个别版本不支持整体重算，读回时是上次的值 */ }
    const health = probeFormulaHealth(ws, b, b.rows)

    // 把重算后的实际值附到 preview / previewRows：小模型直接看到计算结果，不必再白跑 read_range + recalculate
    const readCellVal = (rIdx, cIdx) => {
        try {
            const v = cellAt(ws, rIdx, cIdx).Value2
            return v === undefined ? null : v
        } catch { return null }
    }
    for (const p of previewCols) {
        const m = /^([A-Z]+)(\d+)$/.exec(p.cell)
        if (m) p.value = readCellVal(Number(m[2]), colToNum(m[1]))
    }
    const previewRowsOut = b.rows > 1 ? [
        { cell: cellRef(b.row1, b.col1), formula: buildFormula(b.row1, b.col1), value: readCellVal(b.row1, b.col1) },
        { cell: cellRef(b.row2, b.col1), formula: buildFormula(b.row2, b.col1), value: readCellVal(b.row2, b.col1) }
    ] : null

    // 检测「填了新公式列但忘了写表头」（如 A1:E9 写了表头与数据，再填 F2:F9 却漏了 F1）
    let missingHeaderWarning = ''
    if (b.row1 >= 2 && b.row1 <= 3 && b.cols === 1 && b.col1 > 1) {
        try {
            const above = readCellVal(b.row1 - 1, b.col1)
            const leftHead = readCellVal(b.row1 - 1, b.col1 - 1)
            if (isBlankValue(above) && !isBlankValue(leftHead)) {
                const headCell = cellRef(b.row1 - 1, b.col1)
                const leftCell = cellRef(b.row1 - 1, b.col1 - 1)
                missingHeaderWarning = `注意：你在 ${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)} 填了公式列，但上方表头格 ${headCell} 当前为空（左邻 ${leftCell} 为「${String(leftHead).slice(0, 20)}」），别忘了用 write_range 给 ${headCell} 补写列标题。`
            }
        } catch { /* ignore */ }
    }

    // 检测「填了新公式列但上方留了一大片空行」（如表头在 A1，A2:A7 全空却从 A8 起填）
    let leadingBlankGapWarning = ''
    if (b.row1 >= 4) {
        try {
            const topHead = readCellVal(1, b.col1)
            if (!isBlankValue(topHead)) {
                let allBlankBetween = true
                const gapEnd = Math.min(b.row1 - 1, 20)
                for (let rr = 2; rr <= gapEnd; rr++) {
                    if (!isBlankValue(readCellVal(rr, b.col1))) { allBlankBetween = false; break }
                }
                if (allBlankBetween) {
                    leadingBlankGapWarning = `注意：${cellRef(b.row1, b.col1)} 上方的 ${cellRef(2, b.col1)}:${cellRef(b.row1 - 1, b.col1)} 均为空白，表头在 ${cellRef(1, b.col1)}（${String(topHead).slice(0, 16)}），请核对是否行号写偏（多半应从第 2 行起填）。`
                }
            }
        } catch { /* ignore */ }
    }

    /* 填公式也是写块：登记后 list_blocks 才能回答「这块公式是什么时候填的」 */
    try {
        recordBlock({
            book: book || bookLabel(workbook()), sheet: sn,
            address: `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`,
            rows: b.rows, cols: b.cols, tool: 'fill_formula',
            label: String(formulaTemplate).slice(0, 40)
        })
    } catch { /* 登记失败不影响填充 */ }

    return {
        ...bookHead(sn, addr, book, hadBook),
        filled: count,
        // 请求 / 实际 / 截断：模型不用再猜「上限是多少、我切得对不对」
        requested,
        written: { rows: b.rows, cols: b.cols, cells: count },
        ...fillLimitTail(sn, b, requested, truncatedByLimit, { hintNext: true }),
        actualRange: `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`,
        mode: usePlaceholder ? 'placeholder' : 'relative',
        sample: previewCols[0].formula,
        preview: previewCols,
        /* 竖向填充只看首行不够：末行公式是否跟着行号走，是「拖拽填充」最容易错的地方 */
        ...(previewRowsOut ? { previewRows: previewRowsOut } : {}),
        ...(missingHeaderWarning ? { headerWarning: missingHeaderWarning } : {}),
        ...(leadingBlankGapWarning ? { leadingBlankGapWarning } : {}),
        // 覆盖了多少非空格：静默覆盖是「数据莫名其妙没了」的典型来源
        ...(overwritten ? {
            overwritten,
            overwrittenSamples,
            ...(overwrittenBefore.length ? { overwrittenBefore } : {}),
            overwriteNote: `覆盖了 ${overwritten} 个原本有内容的格子` +
                (overwrittenSamples.length ? `（如 ${overwrittenSamples.join('、')}）` : '') + '。' +
                (overwrittenBefore.length ? '覆盖前的公式见 overwrittenBefore。' : '')
        } : {}),
        ...(shiftInfo ? { rangeShift: shiftInfo } : {}),
        /*
         * 体检结论优先走 warning（模型更容易注意到），结构化的 settled 同时给出，
         * 便于 batch 汇总成 formulaCheck。
         */
        ...(shiftInfo?.warning || leadingBlankGapWarning || health.warnings.length ? {
            warning: [shiftInfo?.warning, leadingBlankGapWarning, ...health.warnings].filter(Boolean).join('；')
        } : {}),
        ...(health.settled ? {
            settled: health.settled,
            ...(health.settled.formulaCells && !health.warnings.length
                /*
                 * 把「下一步不用做什么」说全。
                 *
                 * 只写「不必再读一遍」时，模型会换个方式验证 ——
                 * 实测它在旁边的空列 J1:J4 写公式试语法，试完再清空，
                 * 三次调用白花，还在表上留下了肉眼可见的中间状态。
                 */
                ? { settledNote: `${health.settled.formulaCells} 个公式已重算，无错误值 —— 不必再读一遍验证，也不要另找空列做公式试验；要核对写法看上面的 preview/sample 就够。` }
                : {})
        } : {}),
        ...(usedBulkWrite ? {} : { note: '当前 WPS 不支持整块写入公式，已退回逐格写入（较慢）' }),
        // 整列填充被收缩到数据区时告知模型，避免它以为真的填满了整列
        ...volatileTailOf(vol),
        ...(clipped ? { clipped: true, actualRange: `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}` } : {})
    }
}


/**
 * 把区域内的公式固化成静态值（等价于「复制 → 选择性粘贴为值」）。
 * 动态公式表没法安全排序：LARGE/INDEX 取第 n 名时，排序会改变「第 n 名」
 * 的含义，行与名次互相错位。正确姿势是先固化值、再排值、最后写名次。
 */
export function pasteValues(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book, hadBook } = range(target)
    if (!opt.to) assertWritable(book ? bookByName(book) : workbook(), ws)
    const rawB = rangeBounds(r)
    const c = clipToUsed(ws, r, rawB)
    const b = c.b

    const formulas = readMatrix(ws, c.r, b, 'formula', b.rows)
    const values = readMatrix(ws, c.r, b, 'value', b.rows)

    // 数一下有多少格真是公式：这个数字要如实回报，
    // 因为它代表「这一步之后不可逆地失去了公式」。
    let formulaCells = 0
    let errorCells = 0
    for (let i = 0; i < formulas.length; i++) {
        for (let j = 0; j < (formulas[i] || []).length; j++) {
            const f = formulas[i][j]
            const v = (values[i] || [])[j]
            if (typeof f === 'string' && f.startsWith('=')) {
                formulaCells++
                if (typeof v === 'string' && /^#(VALUE|NAME|REF|N\/A|DIV\/0|NUM|NULL)/.test(v)) errorCells++
            }
        }
    }

    let wrote = addr
    let createdTarget = false
    /** 备份信息：原地固化备份源区，跨表粘贴备份目标区（有内容才备）。 */
    let backupFields = {}

    /*
     * 真空必须保持真空。
     *
     * Value2 写 "" 会落成一个「空文本」单元格，读回来不是 blank ——
     * COUNTA / ISBLANK / 筛选结果全跟着变。复制粘贴后统计口径悄悄变了，
     * 用户根本查不出来。空值一律写 null（真正的清空）。
     */
    let blankCells = 0
    const paste = values.map((row) => (row || []).map((v) => {
        if (isBlankValue(v)) { blankCells++; return null }
        return v
    }))

    if (opt.to) {
        const dst = parseTarget(opt.to, sn)
        const dwb = dst.book ? bookByName(dst.book) : workbook()
        const existed = !!(dwb && dst.sheetName && hasSheet(dwb, dst.sheetName))
        // 目标表不存在且没开 createSheet：明确说清楚，而不是抛一句「工作表不存在」
        if (dst.sheetName && !existed && !opt.createSheet) {
            throw codedError('ENOENT', `目标工作表不存在：「${dst.sheetName}」` +
                `${dst.book ? `（工作簿 ${bookLabel(dwb)}）` : ''}`, {
                hint: '传入 createSheet:true 可自动新建，或先 manage_sheet add。' +
                    `\n现有表：${sheetListText(sheetNames(dwb))}`
            })
        }
        const ds = sheetOrCreateIn(dwb, dst.sheetName, !!opt.createSheet)
        assertWritable(dwb, ds)
        createdTarget = !existed && !!dst.sheetName
        const da = String(dst.addr || '').trim() || 'A1'
        const dr = ds.Range(da)
        const box = (b.rows === 1 && b.cols === 1)
            ? dr
            : ds.Range(`${cellRef(dr.Row, dr.Column)}:${cellRef(dr.Row + b.rows - 1, dr.Column + b.cols - 1)}`)

        const dstBox = {
            row1: dr.Row, col1: dr.Column,
            row2: dr.Row + b.rows - 1, col2: dr.Column + b.cols - 1,
            rows: b.rows, cols: b.cols
        }
        if (opt.backup === false) {
            backupFields = {
                backupSkipped: true,
                backupNote: '已按 backup:false 跳过目标区域备份。'
            }
        } else if (!createdTarget && boxHasContent(ds, dstBox)) {
            // 目标区原本就有内容：覆盖前先备份，否则粘贴一次就找不回来了
            const info = snapshotRange(ds, dstBox)
            backupFields = {
                backup: info,
                backupNote: `目标区域原有内容已备份到「${info.sheet}」的 ${info.address}。`
            }
        }

        box.Value2 = (b.rows === 1 && b.cols === 1) ? paste[0][0] : paste
        wrote = `${dst.book ? `[${bookLabel(dwb)}]` : ''}${sheetName(ds)}!${da}`
    } else {
        // 原地：写入值即覆盖公式（Range.Value2 赋值会替换公式）
        backupFields = maybeBackup(ws, c.b, opt, '把公式固化成值').fields
        c.r.Value2 = (b.rows === 1 && b.cols === 1) ? paste[0][0] : paste
    }

    return {
        ...bookHead(sn, addr, book, hadBook),
        wroteTo: wrote,
        ...backupFields,
        // 请求 / 实际 / 是否截断：模型据此判断「是不是只做了一部分」
        requested: { rows: rawB.rows, cols: rawB.cols, cells: rawB.rows * rawB.cols },
        written: { rows: b.rows, cols: b.cols, cells: b.rows * b.cols - blankCells },
        truncated: b.rows < rawB.rows || b.cols < rawB.cols,
        // 只数真正写了内容的格：把空值算进 cells 只会让这个数字失去意义
        cells: b.rows * b.cols - blankCells,
        ...(blankCells ? { blankCells, blankNote: `${blankCells} 个空格保持为空（写的是真空值，不是空文本）` } : {}),
        ...(formulaCells ? { formulasFrozen: formulaCells } : {}),
        ...(createdTarget ? { createdSheet: true } : {}),
        ...(errorCells ? { formulaErrors: errorCells } : {}),
        ...(c.clipped ? { clippedTo: c.clipped } : {}),
        ...(formulaCells ? { note: '公式已替换为计算结果（静态值），不可撤销地失去公式；如需保留公式请先备份。' } : {})
    }
}


/**
 * 填充数字序列（1、2、3… 或任意等差数列）。
 * 比 fill_formula 的 =ROW()-1 更稳：不依赖重算，也不会被后续排序/删行带偏。
 */
export function fillSeries(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book, hadBook } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    let b = rangeBounds(r)
    const requested = { rows: b.rows, cols: b.cols, cells: b.rows * b.cols }
    let truncated = false

    // 超过单次上限时截断并回报剩余，而不是让调用方自己猜边界
    const capped = capToFillLimit(b)
    if (capped) {
        b = capped
        truncated = true
    }
    const start = Number.isFinite(Number(opt.start)) ? Number(opt.start) : 1
    const step = Number.isFinite(Number(opt.step)) ? Number(opt.step) : 1
    const right = String(opt.direction || 'down').toLowerCase().startsWith('right')

    const matrix = []
    for (let i = 0; i < b.rows; i++) {
        const line = []
        for (let j = 0; j < b.cols; j++) {
            line.push(start + step * (right ? j : i))
        }
        matrix.push(line)
    }

    withCalcOff(() => {
        if (b.rows === 1 && b.cols === 1) ws.Range(cellRef(b.row1, b.col1)).Value2 = matrix[0][0]
        else ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`).Value2 = matrix
    })

    return {
        ...bookHead(sn, addr, book, hadBook),
        cells: b.rows * b.cols,
        requested,
        written: { rows: b.rows, cols: b.cols, cells: b.rows * b.cols },
        ...fillLimitTail(sn, b, requested, truncated),
        start, step, direction: right ? 'right' : 'down',
        first: matrix[0][0], last: matrix[b.rows - 1][b.cols - 1]
    }
}


/** 填充类工具被上限截断时的回报尾。
 * 两个工具的字段必须同名同义，否则模型要记两套规则。
 * @param {boolean} [opt.hintNext] 是否附「从哪继续」
 */
function fillLimitTail(sn, b, requested, truncated, opt = {}) {
    if (!truncated) return { truncated: false }
    const remaining = Math.max(0, requested.rows - b.rows)
    const next = `${sn}!${cellRef(b.row2 + 1, b.col1)}:${cellRef(b.row2 + remaining, b.col2)}`
    return {
        truncated: true,
        remainingRows: remaining,
        nextAddress: next,
        truncatedNote: `本次只填了 ${b.rows} 行（上限 ${MAX_FILL_CELLS} 格），还剩 ${remaining} 行。` +
            (opt.hintNext ? `从 ${sn}!${cellRef(b.row2 + 1, b.col1)} 继续调用即可。` : '')
    }
}


/**
 * 单次填充的格数上限：超了就按列数换算成能填几行。
 * fill_formula 与 fill_series 的上限和截法必须一致，只在实现里写一次。
 */
function capToFillLimit(b) {
    if (b.rows * b.cols <= MAX_FILL_CELLS) return null
    const maxRows = Math.max(1, Math.floor(MAX_FILL_CELLS / Math.max(1, b.cols)))
    const row2 = Math.min(b.row2, b.row1 + maxRows - 1)
    /*
     * 只要进来过就返回边界（哪怕行数没变）：调用方据此置 truncated。
     * 这里「不返回 null」是刻意的 —— 与改动前的行为逐字一致。
     */
    return { ...b, row2, rows: row2 - b.row1 + 1 }
}


/** 清空区域内容（保留格式）。 */
export function clear(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book, hadBook } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const c = clipToUsed(ws, r, rangeBounds(r))
    if (opt.formats) c.r.ClearFormats()
    else c.r.ClearContents()
    /* 清掉的块要从「写过哪些块」里移除，否则 list_blocks 会指向已经不存在的区域 */
    if (!opt.formats) {
        try { forgetBlocks({ book: book || bookLabel(workbook()), sheet: sn, box: rangeBounds(c.r) }) } catch { /* 登记簿失败不影响清空 */ }
    }
    return {
        ...bookHead(sn, addr, book, hadBook),
        ...(c.clipped ? { clippedTo: c.clipped } : {})
    }
}


/** 校验工作表名，返回规范化后的名字。 */
function checkSheetName(name) {
    const n = String(name ?? '').trim()
    if (!n) return n
    if (n.length > 31) {
        throw codedError('ENAME', `工作表名「${n}」有 ${n.length} 个字符，超过上限 31。`, {
            hint: `请缩短，例如「${n.slice(0, 28)}」。`
        })
    }
    if (/[\[\]:*?/\\]/.test(n)) {
        throw codedError('ENAME', `工作表名「${n}」含非法字符（[ ] : * ? / \\ 都不允许）。`, {
            hint: '请去掉这些符号，例如把「2025/软工」改成「2025 软工」。'
        })
    }
    if (n.startsWith("'") || n.endsWith("'")) {
        throw codedError('ENAME', `工作表名「${n}」不能以单引号开头或结尾。`)
    }
    return n
}


/** 把 WPS 抛出的原始错误翻译成带码的错误。 */
function translateSheetError(err, ctx) {
    const msg = String(err?.message || err)
    if (err?.code) return err
    if (/已存在|exist|重名|同名/i.test(msg)) {
        return codedError('EEXIST', `${ctx}：名称已被占用（${msg}）`, {
            hint: '换一个名字，或先用 list_sheets 看现有表名。'
        })
    }
    if (/保护|protected|权限|permission|只读|readonly/i.test(msg)) {
        return codedError('EPERM', `${ctx}：工作表受保护或无权限（${msg}）`, {
            hint: '需要先在 WPS 里撤销工作表保护，或改用其它工作表。'
        })
    }
    if (/引用|reference|依赖|depend/i.test(msg)) {
        return codedError('EREF', `${ctx}：被其它对象引用，无法完成（${msg}）`, {
            hint: '检查是否有透视表、图表或公式引用了该表。'
        })
    }
    return codedError('ESHEET', `${ctx}：${msg}`)
}


/**
 * 扫描「有哪些公式引用了指定工作表」。
 * 删掉 `数据源` 后汇总表 300 个 VLOOKUP 全变 #REF!，删之前必须把引用数点出来。
 * 只扫含公式的格子（SpecialCells(-4123)），全量读会把删表拖成几秒。
 */
function scanSheetRefs(wb, targetName) {
    const out = { total: 0, sheets: [], scanned: 0, truncated: false }
    const escTarget = escapeRe(targetName)
    const escQuotedTarget = escapeRe(String(targetName).replace(/'/g, "''"))
    // 严格按边界匹配表名（含 '' 转义），避免 "1!" 误匹配 "Sheet1!"
    const refRe = new RegExp(`(?:'(?:\\[[^\\]]+\\])?${escQuotedTarget}'|(?<![A-Za-z0-9_\\u4e00-\\u9fa5'])${escTarget})!`)
    const LIMIT = 20000
    const names = sheetNames(wb)

    for (let i = 0; i < names.length; i++) {
        const nm = names[i]
        if (nm === targetName) continue
        let ws
        try { ws = wb.Sheets.Item(i + 1) } catch { continue }
        if (!ws) continue

        let formulas
        try {
            const used = usedBounds(ws)
            if (!boxHasContent(ws, used)) continue
            const area = (used.row1 === used.row2 && used.col1 === used.col2)
                ? ws.Range(cellRef(used.row1, used.col1))
                : ws.Range(`${cellRef(used.row1, used.col1)}:${cellRef(used.row2, used.col2)}`)
            // xlCellTypeFormulas = -4123；没有公式时 WPS 会抛错，跳过即可
            formulas = area.SpecialCells(-4123)
        } catch { continue }
        if (!formulas) continue

        let cells = 0
        const samples = []
        const scanBlock = (block, baseRow, baseCol) => {
            const visits = []
            if (Array.isArray(block)) {
                if (Array.isArray(block[0])) {
                    for (let r = 0; r < block.length; r++) {
                        for (let c = 0; c < (block[r] || []).length; c++) visits.push([block[r][c], baseRow + r, baseCol + c])
                    }
                } else {
                    for (let c = 0; c < block.length; c++) visits.push([block[c], baseRow, baseCol + c])
                }
            } else {
                visits.push([block, baseRow, baseCol])
            }
            for (const [f, row, col] of visits) {
                if (out.scanned >= LIMIT) { out.truncated = true; return }
                out.scanned++
                if (typeof f !== 'string' || !f.includes('!')) continue
                const stripped = f.replace(/"(?:""|[^"])*"/g, '""')
                if (!refRe.test(stripped)) continue
                cells++
                if (samples.length < 3) samples.push(`${cellRef(row, col)}: ${f.length > 80 ? `${f.slice(0, 80)}…` : f}`)
            }
        }

        try {
            const areas = formulas.Areas
            const n = areas ? Number(areas.Count) || 1 : 1
            for (let k = 1; k <= n; k++) {
                const a = areas && areas.Item ? areas.Item(k) : formulas
                if (!a) continue
                const ab = rangeBounds(a)
                if (ab.rows * ab.cols > LIMIT * 2) { out.truncated = true; continue }
                scanBlock(a.Formula, ab.row1, ab.col1)
            }
        } catch { /* 单张表读失败不影响其它表 */ }

        if (cells) {
            out.total += cells
            out.sheets.push({ sheet: nm, cells, samples })
        }
    }
    return out
}


/**
 * 待删表里有多少数据（给「删表确认」用）。
 *
 * @param {object} ws 工作表
 * @returns {{rows:number, cols:number, nonBlank:number, used:string}}
 */
function sheetDataStats(ws) {
    try {
        const used = usedBounds(ws)
        if (!boxHasContent(ws, used)) return { rows: 0, cols: 0, nonBlank: 0, used: '' }
        return {
            rows: used.row2 - used.row1 + 1,
            cols: used.col2 - used.col1 + 1,
            nonBlank: used.rows * used.cols - countBlanks(ws, used),
            used: `${cellRef(used.row1, used.col1)}:${cellRef(used.row2, used.col2)}`
        }
    } catch {
        return { rows: 0, cols: 0, nonBlank: 0, used: '' }
    }
}


/** 统计区域内空格数（只在删表确认这种低频路径上用）。 */
function countBlanks(ws, b) {
    try {
        const area = `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
        const bl = ws.Range(area).SpecialCells(4)   // xlCellTypeBlanks
        if (!bl) return 0
        const areas = bl.Areas
        const n = areas ? Number(areas.Count) || 1 : 1
        let total = 0
        for (let k = 1; k <= n; k++) {
            const a = areas && areas.Item ? areas.Item(k) : bl
            if (!a) continue
            const ab = rangeBounds(a)
            total += ab.rows * ab.cols
        }
        return total
    } catch {
        // 没有空格时 SpecialCells(4) 会抛错，就是 0
        return 0
    }
}


/**
 * 统一的工作表管理入口。
 *
 * 以前 add 失败只会抛一句「重试未成功」，模型拿不到任何可行动信息，
 * 于是连撞三次同样的错。现在：先做本地预检（重名/非法名/不存在），
 * 再翻译 WPS 的原始报错，并附上现有表名与可选新名。
 */
export function manageSheet(action, name, newName, opt = {}) {
    const act = String(action || '').toLowerCase()
    /*
     * 跨簿建表/删表：多簿协同里「在学院A 里加一张汇总表」很常见。
     * 只操作活动簿时，模型只能先让用户手动切文件 —— 一步能做对的事变成两步。
     */
    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    const names = sheetNames(wb)

    if (act === 'list') {
        // 备份表不混进主清单：它们只是过程产物，列出来只会稀释「有哪些业务表」
        const { normal, backups } = splitBackups(names)
        return {
            action: 'list',
            book: bookLabel(wb),
            sheets: normal,
            count: normal.length,
            ...(backups.length ? {
                backupSheets: backups,
                backupCount: backups.length,
                backupNote: `${backups.length} 张 _备份_* 自动备份表已折叠；确认无用可 cleanup_backups`
            } : {}),
            allSheets: names,
            /* 指定了 book 就必须报那本簿的活动表，不能拿活动簿的来凑 */
            activeSheet: activeSheetName(wb)
        }
    }

    if (act === 'add') {
        assertWritable(wb)
        const n = checkSheetName(name)
        if (n && names.includes(n)) {
            // 给出可用的替代名，模型不用再猜
            let i = 2
            while (names.includes(`${n}${i}`)) i++
            throw codedError('EEXIST', `工作表「${n}」已存在。`, {
                hint: `可改用「${n}${i}」，或对已有表执行 rename。现有表：${sheetListText(names)}`,
                candidates: [`${n}${i}`]
            })
        }
        try {
            const out = addSheet(n, wb)
            invalidateBookNamesCache()
            invalidateCtxCache()
            // activate 默认 false：新建表不抢当前视图，避免用户正在看的表被切走。
            // 但这件事必须明说 —— 早期不回报，模型以为建完就在新表上，接着写数据全写错地方。
            let activated = false
            if (opt.activate) {
                try { wb.Sheets.Item(out.name).Activate(); activated = true } catch { /* 忽略 */ }
            }
            const fresh = sheetNames(wb)
            return {
                ...out, action: 'add',
                book: bookLabel(wb),
                sheets: splitBackups(fresh).normal,
                allSheets: fresh,
                activated,
                activeSheet: activeSheetName(wb),
                note: activated ? '已切换到新表' : '新表已创建但未切换；后续写数据请带表名前缀（如 表名!A1）'
            }
        } catch (err) {
            throw translateSheetError(err, `新建工作表「${n || '(自动命名)'}」`)
        }
    }

    if (act === 'delete') {
        if (!name) throw codedError('EARGS', 'delete 需要 name', { hint: '先用 list_sheets 确认表名。' })
        if (!names.includes(name)) {
            throw codedError('ENOENT', `工作表不存在：「${name}」。`, { hint: `现有表：${sheetListText(names)}` })
        }
        if (names.length <= 1) {
            throw codedError('EREF', '不能删除最后一张工作表。', { hint: '至少需要保留一张。' })
        }

        /*
         * 删表前的体检 + 二次确认。
         *
         * 以前 delete 直接执行，既不报「有多少行数据」，也不报「被几个公式引用」——
         * 删完才发现汇总表全是 #REF!，而且不可撤销。
         * 现在：先算出数据规模与引用数，没传 confirm:true 就不删。
         * 这是唯一一个「不可逆且影响跨表」的操作，值得多要一次确认。
         */
        const targetWs = wb.Sheets.Item(name)
        assertWritable(wb, targetWs)
        const stats = sheetDataStats(targetWs)
        let refs = null
        try { refs = scanSheetRefs(wb, name) } catch { refs = null }

        const affected = {
            dataRows: stats.rows,
            dataCells: stats.nonBlank,
            usedRange: stats.used,
            ...(refs ? {
                formulaRefs: refs.total,
                referencingSheets: refs.sheets.map((s) => s.sheet),
                ...(refs.sheets.length ? { refSamples: refs.sheets[0].samples } : {}),
                ...(refs.truncated ? { refsTruncated: true } : {})
            } : {})
        }

        if (opt.confirm !== true) {
            const warnings = []
            if (stats.nonBlank) warnings.push(`「${name}」有 ${stats.nonBlank} 个非空格（${stats.used}）`)
            if (refs && refs.total) {
                warnings.push(`${refs.total} 个公式引用了它（在 ${refs.sheets.map((s) => s.sheet).join('、')}），删掉后会变成 #REF!`)
            }
            return {
                action: 'delete',
                deleted: false,
                needsConfirm: true,
                sheet: name,
                ...affected,
                ...(warnings.length ? { warning: `尚未删除。${warnings.join('；')}。` } : {
                    warning: `尚未删除。「${name}」是空表，确认无影响后传 confirm:true 即可删除。`
                }),
                hint: '确认要删就再调一次，带 confirm:true；想保留数据先复制到新表。'
            }
        }

        // 删表是最彻底的一种破坏：先把整张已用区域留一份快照。
        // 但删「备份表」本身不再备份 —— 否则会造出 _备份__备份_… 的套娃。
        let backupFields = {}
        const isBackupSheet = String(name).startsWith(BACKUP_PREFIX)
        if (opt.backup === false || isBackupSheet) {
            if (isBackupSheet && opt.backup !== false) {
                backupFields = { backupNote: '这是备份表，删除时不再生成新的备份。' }
            } else {
                backupFields = {
                    backupSkipped: true,
                    backupNote: '已按 backup:false 跳过备份 —— 删表不可撤销。'
                }
            }
        } else {
            try {
                const used = usedBounds(targetWs)
                if (boxHasContent(targetWs, used)) {
                    const info = snapshotRange(targetWs, used)
                    backupFields = {
                        backup: info,
                        backupNote: `删除前已把「${name}」的 ${info.address} 备份到「${info.sheet}」；` +
                            `需要恢复原表时可直接调用 restore_backup({sheet:"${name}"}) 一键重建并还原。`
                    }
                } else {
                    backupFields = { backupNote: '该表没有内容，未生成备份。' }
                }
            } catch (err) {
                // 备份失败就不能删：宁可报错，也不要「删了才发现没备份」
                if (err && err.code === 'EBACKUP') throw err
                throw codedError('EBACKUP', `删除前备份失败：${String(err?.message || err)}`, {
                    hint: '确认数据另有备份后可传 backup:false 跳过（不建议）。'
                })
            }
        }

        try {
            const out = deleteSheet(name, wb)
            invalidateBookNamesCache()
            invalidateCtxCache()
            /*
             * 表没了，它的块记录也必须消失。
             * 否则 `list_blocks` 一直报「思政!J1 写过」，下一轮按它去读/追加，
             * 只会得到「工作表不存在」—— 而这条记录看起来还像是有效线索。
             */
            if (!out.deferred) {
                try { forgetBlocks({ book: bookLabel(wb), sheet: name, box: 'A1:ZZ1048576' }) } catch { /* 登记簿失败不影响删表 */ }
            }
            const active = activeSheetName(wb)
            const fresh = out.deferred ? names : sheetNames(wb)
            return {
                ...out, action: 'delete',
                book: bookLabel(wb),
                sheets: splitBackups(fresh).normal,
                allSheets: fresh,
                activeSheet: active,
                ...backupFields,
                note: `已删除「${name}」；当前活动表是「${active}」` +
                    (active === name ? '（删除未生效，该表仍在）' : '')
            }
        } catch (err) {
            throw translateSheetError(err, `删除工作表「${name}」`)
        }
    }

    if (act === 'rename') {
        if (!name || !newName) {
            throw codedError('EARGS', 'rename 需要 name 与 newName', { hint: '如 {"action":"rename","name":"Sheet1","newName":"汇总"}' })
        }
        if (!names.includes(name)) {
            throw codedError('ENOENT', `工作表不存在：「${name}」。`, { hint: `现有表：${sheetListText(names)}` })
        }
        const nn = checkSheetName(newName)
        if (nn !== name && names.includes(nn)) {
            throw codedError('EEXIST', `已有名为「${nn}」的工作表。`, { hint: '换一个名字。' })
        }
        try {
            const wasActive = activeSheetName(wb) === name
            assertWritable(wb, wb.Sheets.Item(name))
            renameSheet(name, nn, wb)
            invalidateBookNamesCache()
            invalidateCtxCache()
            /* 块记录跟着改表名，不然「改名后原来写过的块」就再也查不到 */
            try { renameSheetBlocks({ book: bookLabel(wb), from: name, to: nn }) } catch { /* 登记簿失败不影响改名 */ }
            const fresh = sheetNames(wb)
            return {
                action: 'rename', from: name, to: nn,
                book: bookLabel(wb),
                sheets: splitBackups(fresh).normal,
                allSheets: fresh,
                activeSheet: activeSheetName(wb),
                ...(wasActive ? { note: `原活动表已改名为「${nn}」，活动表随之更新` } : {})
            }
        } catch (err) {
            throw translateSheetError(err, `重命名「${name}」→「${nn}」`)
        }
    }

    throw codedError('EARGS', `未知的工作表操作：${action}`, {
        hint: '可用 add / delete / rename / list。'
    })
}


/** 新增工作表（关闭自动重算与刷新，防止公式大工作簿建表触发全簿重算卡死）。 */
export function addSheet(name, wbOverride) {
    const wb = wbOverride || workbook()
    if (!wb) throw new Error('当前没有打开的表格文档')
    return withCalcOff(() => {
        const prev = sheetName(wb.ActiveSheet)

        const ws = wb.Sheets.Add()
        if (name) {
            try {
                ws.Name = name
            } catch (err) {
                // 名字冲突时不留垃圾表：先删掉再抛，否则每次重试都多一张 SheetN
                try { ws.Delete() } catch { /* ignore */ }
                throw err
            }
        }
        const created = sheetName(ws)

        // 新建后把活动表切回原来那张。
        //
        // Sheets.Add() 会把新表设为活动表，于是后面不带表名的操作（freeze_panes、
        // 无地址的 read_range）全都落到这张空表上 —— 真机出现过「冻结窗格冻到
        // 了刚建的空表」这种诡异现象。要把数据写进新表，用「表名!地址」即可。
        let active = prev
        try {
            if (prev && wb.Sheets.Item(prev)) {
                wb.Sheets.Item(prev).Activate()
                active = sheetName(wb.ActiveSheet)
            }
        } catch { /* 激活失败不影响建表结果 */ }

        return { name: created, activeSheet: active, activated: active === created }
    }, { recalc: false })
}


/** 删除工作表（至少保留一个；关闭自动重算避免公式大工作簿删表卡死）。 */
export function deleteSheet(name, wbOverride) {
    const wb = wbOverride || workbook()
    if (!wb) throw new Error('当前没有打开的表格文档')
    if (wb.Sheets.Count <= 1) throw new Error('至少需要保留一个工作表')
    const ws = wb.Sheets.Item(name)
    if (!ws) throw new Error(`工作表不存在：${name}`)

    // 删除工作表时 WPS 会弹「确定要删除吗？」模态框，它会**阻塞加载项的 JS 线程**：
    // 请求一直等到用户点掉对话框才返回，10 秒后就是一个莫名其妙的超时错误。
    // 真机上 WPS 的 Application 没有 DisplayAlerts 可写，所以分两步：
    //   ① 能关提示就先关（Excel 兼容层有，WPS 多数版本没有，取不到就跳过）；
    //   ② 关不掉就先把结果返回，再异步删 —— 至少不会把整条请求卡死。
    const A = app()
    let alertsOff = false
    let prevAlerts
    try {
        prevAlerts = A.DisplayAlerts
        A.DisplayAlerts = false
        alertsOff = A.DisplayAlerts === false
    } catch {
        alertsOff = false
    }

    if (!alertsOff) {
        if (typeof setTimeout === 'function') {
            setTimeout(() => {
                try { withCalcOff(() => ws.Delete(), { recalc: false }) } catch { /* 用户点了取消就算了 */ }
            }, 50)
            return {
                deleted: name,
                deferred: true,
                note: 'WPS 会弹「确认删除」对话框阻塞界面，已先返回结果；请在弹出的框上点确定完成删除。'
            }
        }
        withCalcOff(() => ws.Delete(), { recalc: false })
        return { deleted: name, deferred: false }
    }

    try {
        withCalcOff(() => ws.Delete(), { recalc: false })
    } finally {
        if (prevAlerts !== undefined) {
            try { A.DisplayAlerts = prevAlerts } catch { /* ignore */ }
        } else {
            try { A.DisplayAlerts = true } catch { /* ignore */ }
        }
    }

    // 校验：有的版本 Delete 静默失败（例如被保护的工作表）
    let stillExists = false
    try { stillExists = !!wb.Sheets.Item(name) } catch { stillExists = false }
    if (stillExists) {
        throw new Error(`删除「${name}」没有生效：该表可能受保护，或被其它数据透视表引用。`)
    }
    return { deleted: name, deferred: false }
}


/** 重命名工作表。 */
export function renameSheet(oldName, newName, wbOverride) {
    const ws = wbOverride ? sheetIn(wbOverride, oldName) : sheet(oldName)
    ws.Name = newName
    return { name: newName, ...(wbOverride ? { book: bookLabel(wbOverride) } : {}) }
}


/** 触发重算。 */
export function recalculate(full = false) {
    const A = app()
    if (full) A.CalculateFull()
    else A.Calculate()
    return { recalculated: true, full: !!full, at: new Date().toISOString() }
}


/** WPS 常量：排序方向、删除/插入位移、粘贴类型。 */
const XL = {
    ascending: 1,
    descending: 2,
    headerYes: 1,
    headerNo: 2,
    shiftDown: -4121,
    shiftRight: -4161,
    shiftUp: -4162,
    shiftLeft: -4159,
    pasteValues: -4163
}


/**
 * 把排序键规范化为工作表绝对列号。
 *
 * 接受三种写法，模型不用记约定：
 *   - 数字 1..N：区域内相对列序号（1 = 区域第一列）
 *   - 字母 "B"：工作表绝对列
 *   - 字符串 "2"：同数字
 */
function resolveSortColumn(b, spec, ws, header) {
    if (spec === undefined || spec === null || spec === '') return b.col1
    if (typeof spec === 'number' && Number.isFinite(spec)) return b.col1 + Math.max(0, spec - 1)

    const s = String(spec).trim()
    // 优先匹配表头名，防止 GPA / ID / NO 等短字母表头被误解析为列字母
    if (header && ws) {
        try {
            const hb = { row1: b.row1, col1: b.col1, row2: b.row1, col2: b.col2, rows: 1, cols: b.cols }
            const hr = (readMatrix(ws, ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(b.row1, b.col2)}`), hb, 'value', 1)[0] || [])
            const idx = hr.findIndex((h) => String(h === null || h === undefined ? '' : h).trim() === s)
            if (idx >= 0) return b.col1 + idx
        } catch { /* 读不到表头就继续按列字母/序号解析 */ }
    }
    if (/^[A-Za-z]+$/.test(s)) return colToNum(s.toUpperCase())
    if (/^\d+$/.test(s)) return b.col1 + Number(s) - 1
    throw codedError('EARGS', `无法识别的排序列：${spec}`, { hint: '可用表头名（如「人数」）、区域内列序号（1、2）或列字母（如 B）。' })
}


/**
 * 对区域排序。
 *
 * 不用 WPS 原生 Range.Sort：它不稳定（并列行序无保证）、不告诉我们并列了几行、
 * 真机上还会对含公式的整行重算引用，看起来「排了但没排对」。
 * 改成「读值 → JS 稳定排序（ES2019 起保证稳定）→ 整块写回 → 回读校验」。
 * 代价是区域内公式被固化成值，如实回报在 formulasFrozen 里。
 *
 * @param {Array} [opt.keys] 多键：[{ column: 2, order: 'desc' }]，最多 3 个
 * @param {number|string} [opt.column] 单键简写
 */
export function sortRange(target, opt = {}) {
    const { ws, r: rawRange, addr: reqAddr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const rawBounds = rangeBounds(rawRange)

    /*
     * 区域完整性守卫。
     *
     * 用户说「按 B 列排」，给的常是 B8:B11；只排这一列会把相邻的 A/C/D 留在原地，
     * 排完「组」和「值」就错位了 —— 而且原来还回报 verified:true。
     * 这里把区域扩到所在连续数据块，并按整行排序，同时回报扩了什么。
     */
    const block = contiguousBlock(ws, rawBounds)
    const b = (block.rows > rawBounds.rows || block.cols > rawBounds.cols) ? block : rawBounds
    const expanded = !sameBox(b, rawBounds)
    const r = expanded ? ws.Range(boxAddr(b)) : rawRange
    const addr = expanded ? boxAddr(b) : reqAddr
    const header = opt.header === undefined ? true : !!opt.header

    let specs = Array.isArray(opt.keys) ? opt.keys.filter(Boolean).slice(0, 3) : []
    if (!specs.length) {
        const col = opt.column ?? opt.by ?? opt.col
        if (col === undefined) {
            throw codedError('EARGS', '排序需要指定列表头：column="C" 或 keys=[{column:3,order:"desc"}]', { hint: '支持列字母（"C"）、表头名或 1-based 列序号。' })
        }
        specs = [{ column: col, order: opt.order, tieBreak: opt.tieBreak }]
    }

    const keys = specs.map((k) => ({
        col: resolveSortColumn(b, k.column ?? k.by ?? k.col, ws, header),
        _raw: k.column ?? k.by ?? k.col,
        // 默认升序：和 Excel/WPS 的排序直觉一致。
        // 以前默认降序，传了 column 却没给 order 时会得到完全相反的结果，
        // 用户只会觉得「排错了」，而回报里看不出方向被谁改过。
        desc: String(k.order ?? 'asc').toLowerCase().startsWith('desc')
    }))
    /*
     * 列必须在区域内。
     * `column:"CZ"` 这种绝对列会被 colToNum 认下来，但落在区域外 ——
     * 逐行取值全是 undefined，比较器认为全部并列，于是「原序返回 + ok:true」，
     * 模型以为排好了，其实一格没动。这种事不能靠 tiedRows 让人自己看出来。
     */
    for (const k of keys) {
        if (k.col < b.col1 || k.col > b.col2) {
            throw codedError('EARGS',
                `排序列「${k._raw}」不在排序区域 ${addr} 内（本区是 ${numToCol(b.col1)}:${numToCol(b.col2)}）`, {
                hint: 'column 可以传表头名、区域内序号 1..N，或区域内的列字母。'
            })
        }
    }
    for (const k of keys) delete k._raw

    // 排序键必须落在数据行内：有表头则从第二行开始，否则首行也算数据
    const firstDataRow = header ? b.row1 + 1 : b.row1
    if (firstDataRow > b.row2) {
        throw codedError('ERANGE', `区域 ${addr} 只有表头一行，没有可排序的数据。`, {
            hint: '若首行本身就是数据，请传 header=false。'
        })
    }

    // 排序会重排数据、并把区域内公式固化成值 —— 动手前先留快照
    const bk = maybeBackup(ws, b, opt, '排序')

    if (opt.native) {
        const at = (col) => ws.Range(cellRef(firstDataRow, col))
        const argOf = (k) => (k.desc ? XL.descending : XL.ascending)
        const args = [at(keys[0].col), argOf(keys[0])]
        if (keys[1]) args.push(at(keys[1].col), undefined, argOf(keys[1]))
        if (keys[2]) args.push(at(keys[2].col), argOf(keys[2]))
        while (args.length < 7) args.push(undefined)
        args.push(header ? XL.headerYes : XL.headerNo)
        r.Sort(...args)
        return {
            sheet: sn, ...(book ? { book } : {}), address: addr, keys, header, mode: 'native',
            ...bk.fields,
            warning: '原生排序不稳定，并列行顺序不保证'
        }
    }

    // 一次性读出整块的值与公式。两块都不大（排序区通常几千格），
    // 但公式块只用来统计副作用，不再参与排序。
    const values = readMatrix(ws, r, b, 'value', b.rows)
    const formulas = readMatrix(ws, r, b, 'formula', b.rows)

    const dataStart = header ? 1 : 0
    const data = values.slice(dataStart)
    if (!data.length) throw codedError('ERANGE', '没有可排序的数据行')

    /** 数值化：纯数字（含数字字符串）按数值比，其余按文本比。 */
    const asNum = (v) => {
        if (typeof v === 'number') return Number.isFinite(v) ? v : null
        if (typeof v === 'string') {
            const t = v.trim()
            if (!t) return null
            const n = Number(t)
            return Number.isFinite(n) ? n : null
        }
        return null
    }

    // 比较器：多键 → 结束按原始行序兜底（这正是「稳定」的来源）
    const idx = data.map((_, i) => i)
    idx.sort((ia, ib) => {
        const ra = data[ia]
        const rb = data[ib]
        for (const k of keys) {
            const ci = k.col - b.col1
            const va = ra[ci]
            const vb = rb[ci]
            // 空值永远排在最后（升序降序都一样），否则空串会把整列顶到最前
            const ea = isBlankValue(va)
            const eb = isBlankValue(vb)
            if (ea || eb) {
                if (ea && eb) continue
                return ea ? 1 : -1
            }
            const na = asNum(va)
            const nb = asNum(vb)
            const numA = na !== null
            const numB = nb !== null
            // 数值与非数值严格分区：无论升序降序，数值始终排在前面，非数值文本排在后面（严格弱序）
            if (numA !== numB) return numA ? -1 : 1
            const d = (numA && numB) ? na - nb : String(va).localeCompare(String(vb), 'zh-Hans-CN')
            if (d) return k.desc ? -d : d
        }
        return ia - ib
    })

    const sorted = idx.map((i) => data[i])

    // 副作用统计：有多少格公式会被值覆盖
    let formulaCells = 0
    for (let i = dataStart; i < formulas.length; i++) {
        for (const f of formulas[i] || []) {
            if (typeof f === 'string' && f.startsWith('=')) formulaCells++
        }
    }

    // 整块写回（表头行不动）
    const dataRows = b.row2 - firstDataRow + 1
    const dataRange = (dataRows === 1 && b.cols === 1)
        ? ws.Range(cellRef(firstDataRow, b.col1))
        : ws.Range(`${cellRef(firstDataRow, b.col1)}:${cellRef(b.row2, b.col2)}`)
    withCalcOff(() => {
        dataRange.Value2 = (dataRows === 1 && b.cols === 1) ? sorted[0][0] : sorted
    })

    /*
     * 回读校验：真机上出现过「写进去了但顺序还是旧的」，只有回读能发现。
     *
     * 早期只校验第一个键 —— 多键排序时第二、三键是否真的生效完全看不出来，
     * 模型只能「信任」结果。现在按全部键做一次「字典序非递减」检查：
     * 前一个键相等时必须继续比下一个键，这正是排错时最难人工发现的部分。
     */
    const readCol = (colNum) => {
        try {
            const raw = ws.Range(`${cellRef(firstDataRow, colNum)}:${cellRef(b.row2, colNum)}`).Value2
            return Array.isArray(raw) ? raw.map((row) => (Array.isArray(row) ? row[0] : row)) : [raw]
        } catch { return [] }
    }

    const keyCol = keys[0].col
    const checkCols = keys.map((k) => readCol(k.col))
    const canVerify = checkCols.every((arr) => arr.length === data.length)

    let ordered = null
    let firstBreak = null
    if (canVerify && data.length > 1) {
        ordered = true
        for (let i = 1; i < data.length && ordered; i++) {
            for (let ki = 0; ki < keys.length; ki++) {
                const prev = checkCols[ki][i - 1]
                const cur = checkCols[ki][i]
                const pe = isBlankValue(prev)
                const ce = isBlankValue(cur)
                if (pe || ce) {
                    // 空值约定排最后：前一格空、当前非空 → 顺序错了
                    if (pe && !ce) { ordered = false; firstBreak = { row: firstDataRow + i, key: keys[ki] } }
                    break
                }
                const np = asNum(prev)
                const nc = asNum(cur)
                const d = (np !== null && nc !== null)
                    ? np - nc
                    : String(prev).localeCompare(String(cur), 'zh-Hans-CN')
                if (d === 0) continue            // 该键并列 → 交给下一个键判断
                if (keys[ki].desc ? d < 0 : d > 0) {
                    ordered = false
                    firstBreak = { row: firstDataRow + i, key: keys[ki] }
                }
                break
            }
        }
    }

    /*
     * 行完整性校验。
     *
     * 只检查「按键有序」是不够的：只排一列也能排成有序，但整行的对应关系
     * 已经错了 —— 这正是用户遇到的情况（组和值互相错位），而当时还回报
     * verified:true。这里比对排序前后「每一行的值组合」多重集，一致才算过。
     */
    let rowSetOk = null
    try {
        const afterBounds = {
            row1: firstDataRow, col1: b.col1, row2: b.row2, col2: b.col2,
            rows: data.length, cols: b.cols
        }
        const after = readMatrix(
            ws,
            ws.Range(`${cellRef(firstDataRow, b.col1)}:${cellRef(b.row2, b.col2)}`),
            afterBounds, 'value', data.length
        )
        const sig = (row) => (row || []).map((v) => {
            if (isBlankValue(v)) return '~'
            if (typeof v === 'number') return 'n' + roundSignificant(v)
            return 's' + String(v).trim()
        }).join('\u0001')
        const before = data.map(sig).sort()
        const got = after.map(sig).sort()
        rowSetOk = before.length === got.length && before.every((s, i) => s === got[i])
    } catch { rowSetOk = null }

    const valuesOfKey = data.map((row) => row[keyCol - b.col1])
    const keyCounts = new Map()
    for (const v of valuesOfKey) {
        const k = isBlankValue(v) ? '\u0000' : String(v)
        keyCounts.set(k, (keyCounts.get(k) || 0) + 1)
    }
    // 并列行数 = 所有「该键值出现不止一次」的行数。
    // 旧版只叫 tiedRows，用户看到 4965 以为「只排了 4965 行」，这里补上 distinctKeys 与解释。
    let dupCount = 0
    for (const [, n] of keyCounts) if (n > 1) dupCount += n
    const distinctKeys = keyCounts.size

    /*
     * 样本：给出前 5 行在「所有排序键」上的取值 —— 也就是一行一个组合。
     *
     * 只给首末值时，多键排序的中间段是否正确完全不可验证；
     * 按行给出键组合，模型能直接看出「主键降序、次键升序」有没有真的生效。
     */
    const headN = Math.min(5, sorted.length)
    const sampleHead = []
    for (let i = 0; i < headN; i++) {
        const row = {}
        keys.forEach((k, ki) => { row[numToCol(k.col)] = sorted[i] ? sorted[i][k.col - b.col1] : null })
        sampleHead.push(row)
    }
    const tailRow = sorted.length
        ? (() => {
            const row = {}
            keys.forEach((k) => { row[numToCol(k.col)] = sorted[sorted.length - 1][k.col - b.col1] })
            return row
        })()
        : null

    // 表头推断：header 默认 true，但首行若明显是数据，要提示而不是静默吞掉
    const headerCheck = header ? headerLikely(values) : { likely: true, reason: '' }

    const warnParts = []
    if (headerCheck.likely === false) {
        warnParts.push(`首行可能不是表头（${headerCheck.reason}），但 header 默认 true 已把它排除在排序之外。` +
            '若首行本身是数据，请传 header=false 重排。')
    }
    if (rowSetOk === false) {
        warnParts.push('排序后回读发现「行与值的对应关系」发生了变化 —— 数据很可能已错位，请撤销后重试。')
    } else if (ordered === false) {
        warnParts.push(`排序后回读发现第 ${firstBreak ? firstBreak.row : '?'} 行起顺序与预期不符` +
            (firstBreak ? `（键 ${numToCol(firstBreak.key.col)}）` : '') +
            '，请检查是否有多处合并单元格或受保护区域。')
    }

    return {
        sheet: sn,
        address: addr,
        // 用户给的区域与实际排序的区域不一致时，必须说清楚扩了什么
        ...(expanded ? {
            requested: reqAddr,
            expandedTo: addr,
            expandNote: `区域已从 ${reqAddr} 扩到 ${addr}（连续数据块），按整行排序，避免只排一列导致整行错位。`
        } : {}),
        ...(book ? { book } : {}),
        rows: data.length,
        cols: b.cols,
        header,
        ...(headerCheck.likely === false ? { headerSuspect: true } : {}),
        mode: 'stable',
        // sorted 是旧字段名，容易被读成「排了几行」；rowsSorted 才是行数
        sorted: keys.length,
        sortKeys: keys.length,
        rowsSorted: data.length,
        cellsMoved: data.length * b.cols,
        keys: keys.map((k) => ({ column: numToCol(k.col), order: k.desc ? 'desc' : 'asc' })),
        distinctKeys,
        // 并列行数：让模型知道「有 N 行的键值相同」，这是稳定排序的价值所在
        ...(dupCount ? {
            tiedRows: dupCount,
            tieBreak: '并列按原行序（稳定）',
            tiedNote: `${distinctKeys} 个不同的主键值中有并列，涉及 ${dupCount} 行；` +
                '它们保持操作前的先后顺序。tiedRows 不是「排序行数」。'
        } : {}),
        ...bk.fields,
        ...(formulaCells ? {
            formulasFrozen: formulaCells,
            note: `排序把 ${formulaCells} 个公式固化成了值。若要保留公式，请先复制一份再排序。`
        } : {}),
        // verified 必须同时满足「按键有序」和「行值集合未变」，否则宁可不给
        ...(ordered === null || rowSetOk === null ? {} : { verified: ordered && rowSetOk }),
        ...(warnParts.length ? { warning: warnParts.join(' ') } : {}),
        sample: {
            head: sampleHead,
            tail: tailRow,
            first: sorted[0] ? sorted[0][keyCol - b.col1] : null,
            last: sorted.length ? sorted[sorted.length - 1][keyCol - b.col1] : null
        }
    }
}


/**
 * 插入或删除整行 / 整列。
 *
 * @param {string} target 定位基准区域
 * @param {object} opt
 * @param {'insert'|'delete'} [opt.action] 默认 insert
 * @param {'row'|'col'} [opt.axis] 默认 row
 * @param {number} [opt.count] 数量，默认 1
 */
export function shiftRows(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const b = rangeBounds(r)
    const action = String(opt.action || 'insert').toLowerCase()
    const axisRaw = String(opt.axis || opt.direction || 'row').toLowerCase()
    const isCol = axisRaw.startsWith('col') || axisRaw === '列'
    const count = Math.max(1, Math.floor(Number(opt.count) || 1))

    // Insert/Delete 的作用次数由区域尺寸决定，所以把起点扩成 count 份
    // count=1 时写成单格（A5），不要生成 A5:A5 这种冗余区域
    const span = (r1, c1, r2, c2) => (r1 === r2 && c1 === c2)
        ? cellRef(r1, c1)
        : `${cellRef(r1, c1)}:${cellRef(r2, c2)}`

    let block
    if (isCol) {
        block = ws.Range(span(1, b.col1, 1, b.col1 + count - 1)).EntireColumn
    } else {
        block = ws.Range(span(b.row1, 1, b.row1 + count - 1, 1)).EntireRow
    }

    const deleting = action.startsWith('del')
    /*
     * 边界防护：删/插的行列数必须落在工作表内，且要让人知道「删过头了」。
     *
     * 真机上 count:9999 打到一张 5 行的表，不会报错 —— 它会老老实实删掉
     * 9999 行，把下方所有内容一起移走，回报里只有一句 count=9999。
     * 备份能救，但没人会想到要救，因为回报看起来完全正常。
     */
    const used = usedBounds(ws)
    const hasData = boxHasContent(ws, used)
    const limit = isCol ? 16384 : 1048576
    const start = isCol ? b.col1 : b.row1
    if (count > limit - start + 1) {
        throw codedError(
            'ERANGE',
            `要${deleting ? '删除' : '插入'} ${count} ${isCol ? '列' : '行'}，但从第 ${start} ${isCol ? '列' : '行'}起只剩 ${limit - start + 1} ${isCol ? '列' : '行'}，超出工作表边界。`,
            { hint: `工作表最多 ${limit} ${isCol ? '列' : '行'}；请减小 count 或换一个起始位置。` }
        )
    }
    /** 起始位置之后真正有数据的行列数（删除时的「有效范围」） */
    const dataCount = Math.max(0, (isCol ? used.col2 : used.row2) - start + 1)
    const overrun = hasData && count > dataCount

    let backupFields = {}
    if (deleting) {
        /*
         * 删行/删列会把下方数据整体上移，只备份目标那几行没有意义 ——
         * 要留就得留整张已用区域，否则「还原」还原不出原来的行序。
         */
        if (opt.backup === false) {
            backupFields = {
                backupSkipped: true,
                backupNote: '已按 backup:false 跳过备份 —— 删除行列不可撤销。'
            }
        } else {
            if (hasData) {
                const info = snapshotRange(ws, used)
                backupFields = {
                    backup: info,
                    backupNote: `删除前已把整张「${sn}」的 ${info.address} 备份到「${info.sheet}」。`
                }
            }
        }
        block.Delete(isCol ? XL.shiftLeft : XL.shiftUp)
    } else {
        block.Insert(isCol ? XL.shiftRight : XL.shiftDown)
    }
    return {
        sheet: sn, ...(book ? { book } : {}), address: addr, action: deleting ? 'delete' : 'insert',
        axis: isCol ? 'col' : 'row', count,
        ...(overrun
            ? {
                overrun: true,
                countNote: deleting
                    ? `要删除 ${count} ${isCol ? '列' : '行'}，但第 ${start} ${isCol ? '列' : '行'}之后只有 ${dataCount} ${isCol ? '列' : '行'}有数据 —— 多删的 ${count - dataCount} ${isCol ? '列' : '行'}是空行，不会丢内容，但会让有效区域变小`
                    : `要插入 ${count} ${isCol ? '列' : '行'}，超过数据区范围（${dataCount} ${isCol ? '列' : '行'}），新${isCol ? '列' : '行'}会落在数据下方`
            }
            : {}),
        ...backupFields
    }
}


/**
 * 复制区域到另一处（可跨表）。
 * 默认连格式一起复制；onlyValues=true 只搬数值/公式结果，不把配色带过去。
 */
export function copyRange(from, to, opt = {}) {
    const src = range(from)
    const dst = parseTarget(to, src.sheetName)
    // 目标只给了表名（"汇总!"）时从 A1 开始，别把空串丢给 Range()
    const dstAddr = String(dst.addr || '').trim() || 'A1'
    const dest = destSheetOf(dst, src.sheetName, !!opt.createSheet)
    const ds = dest.ws
    assertWritable(dest.wb || (dest.book ? bookByName(dest.book) : workbook()), ds)
    const dr = ds.Range(dstAddr)
    if (!dr) throw new Error(`无法定位目标区域：${to}`)

    let size = null
    if (opt.onlyValues) {
        const b = rangeBounds(src.r)
        const matrix = readMatrix(src.ws, src.r, b, 'value', b.rows)
        // 目标必须按源尺寸展开再写。
        // 早期直接 dr.Value2 = matrix，而 dr 只是「左上角那一格」——
        // 4978 行 × 8 列只写进 A1 一格，调用方还以为复制成功了。
        const isSingle = b.rows === 1 && b.cols === 1
        const target = isSingle
            ? dr
            : ds.Range(`${cellRef(dr.Row, dr.Column)}:${cellRef(dr.Row + b.rows - 1, dr.Column + b.cols - 1)}`)
        target.Value2 = isSingle ? (matrix[0] ? matrix[0][0] : null) : matrix
        size = { rows: b.rows, cols: b.cols }
    } else {
        src.r.Copy(dr)
    }

    /*
     * 落点必须能核对。
     *
     * `to:"汇总!A12"` 不带簿前缀时，destSheetOf 会落到活动簿；而多簿场景下
     * 「汇总」可能在两本簿里都有 —— 以前返回 `to:"汇总!A12"` 原样回显，
     * 用户/模型完全看不出数据进了哪本文件，只能靠肉眼比对两本簿才发现复制错。
     * 现在 to 一律带 [簿名]，并把「同名表也在别处」的歧义一并报出来。
     */
    const dstBook = dest.book
    const guards = bookGuards(dstBook, sheetName(ds), !!dst.book)
    /*
     * 从备份表整块搬回去是最容易踩的坑：备份**保留原坐标**，
     * 原区域在 B2:F30 时备份表 A1 是空的，从 A1 复制就会整体下移/右移，
     * 表头被空行顶掉，而 copy_range 回执照旧「成功」。
     * 这里不拦（搬到别处也许是故意的），但必须说清正确姿势是 restore_backup。
     */
    const fromBackup = String(src.sheetName || '').startsWith(BACKUP_PREFIX)
    return {
        from: `[${src.book}]${src.sheetName}!${src.addr}`,
        to: `[${dstBook}]${sheetName(ds)}!${dstAddr}`,
        onlyValues: !!opt.onlyValues,
        ...(src.book ? { sourceBook: src.book } : {}),
        ...(dstBook ? { targetBook: dstBook } : {}),
        ...guards,
        ...(size ? size : {}),
        ...(fromBackup ? {
            fromBackup: true,
            fromBackupNote: `源是备份表「${src.sheetName}」。备份按**原坐标**存放（原区域不在 A1 时，备份表 A1 是空的），` +
                '整块复制到别的起点会整体位移。要还原原表请用 restore_backup({backup:"' + src.sheetName + '"})；' +
                '确实要挪位置时，先把 to 的起点对齐到备份里的实际地址。'
        } : {})
    }
}


/**
 * 查找替换。
 * 不用 Range.Replace：它只回 boolean（说不清替换了几处），还会把公式里的
 * 文本一起改掉。这里逐格只改「值」、跳过公式格，并给出精确的替换处数。
 * @param {string} what 字面文本（不是正则）；to 传空串即删除
 */
export function replace(target, what, to, opt = {}) {
    const needle = String(what ?? '')
    if (!needle) throw codedError('EARGS', '要找的内容不能为空', { hint: '请提供非空字面文本 what（删除匹配内容可将 to 设为空串）。' })
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const c = clipToUsed(ws, r, rangeBounds(r))
    const b = c.b
    const target0 = c.r

    const matchCase = !!opt.matchCase
    const whole = !!opt.wholeCell
    const flags = matchCase ? 'g' : 'gi'
    const pattern = new RegExp(whole ? `^${escapeRe(needle)}$` : escapeRe(needle), flags)
    const value = String(to ?? '')

    const matrix = readMatrix(ws, target0, b, 'value', b.rows)
    let count = 0
    let skippedFormula = 0

    for (let i = 0; i < matrix.length; i++) {
        for (let j = 0; j < matrix[i].length; j++) {
            const v = matrix[i][j]
            if (isBlankValue(v)) continue
            const text = typeof v === 'string' ? v : String(v)
            pattern.lastIndex = 0
            if (!pattern.test(text)) continue

            const row = b.row1 + i
            const col = b.col1 + j
            const cell = cellAt(ws, row, col)
            // 公式格不动：改它的文本会让公式失效，属于"看起来替换成功了，实际毁了表"
            const f = String(cell.Formula ?? '')
            if (f.startsWith('=')) { skippedFormula++; continue }

            pattern.lastIndex = 0
            const next = whole ? value : text.replace(pattern, value)
            cell.Value2 = next
            count++
        }
    }

    return {
        sheet: sn,
        ...(book ? { book } : {}),
        address: addr,
        replaced: count,
        ...(skippedFormula ? { skippedFormula, note: `${skippedFormula} 个公式格未改动` } : {}),
        ...(c.clipped ? { clippedTo: c.clipped } : {})
    }
}
