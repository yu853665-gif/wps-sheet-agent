/**
 * write.js —— 写入与改动
 *
 * 写值、套公式、填充、格式化、排序、插删、以及改之前的备份与还原。
 *
 * 从 sheet.js 拆出来的（只搬代码，未改逻辑）。
 */
import { recordBlock, overlappingBlocks, forgetBlocks, renameSheetBlocks } from '../blocks.js'
import {
    BACKUP_PREFIX, MAX_COL, addrBox, ambiguousSheets, anchorRefsIn, app, assertWritable, bookByName, bookGuards, bookHead, bookKey, bookLabel, bookOfSheet, bookSheetNames, books, boxAddr, cellAt, cellRef, codedError, coerceMatrixInput, colToNum, contiguousBlock, destSheetOf, escapeRe, firstBadCell, isBlankValue, mergeAreasOf, numToCol, parseTarget, range, rangeBounds, rangeRefsIn, readMatrix, referencesCell, roundSignificant, sameBookName, sameBox, sheet, sheetIn, sheetListText, sheetName, sheetNames, sheetOrCreateIn, sheetRefName, shrinkToUsed, splitBackups, splitBookSheet, toRect, truncTail, usedBounds, workbook
} from './base.js'
import {
    activeSheetName, find, headerLikely, read
} from './read.js'
import {
    externalRefAudit, formulaRefs, probeFormulaHealth, volatileIn, volatileTailOf
} from './formula.js'


/**
 * 覆盖统计：目标区里有多少格已经有内容。
 * 静默覆盖是「我的数据怎么没了」最常见的来源，写值/填公式都必须先数一遍。
 * @param {number} [sampleLimit] 采样几个地址（0 = 只要总数）
 */
export function countOccupied(ws, r, b, sampleLimit = 0) {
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
export function formulasIn(ws, r, b, limit = 4) {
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
export function isDateFormat(fmt) {
    const s = String(fmt || '')
    if (!s || s === 'General') return false
    /* 纯数字/千分位/百分比/科学计数：都不是日期 */
    if (!/[ymd]/i.test(s)) return false
    if (/^[#0,.%\s]+$/.test(s)) return false
    return true
}


/** Excel 序列值 → 日期文本（1900 日期系统，含 1900-02-29 的历史偏移）。 */
export function serialToDateText(n) {
    const ms = (Number(n) - 25569) * 86400000
    if (!Number.isFinite(ms)) return null
    const d = new Date(ms)
    if (!Number.isFinite(d.getTime()) || d.getUTCFullYear() < 1900 || d.getUTCFullYear() > 9999) return null
    const p = (x) => String(x).padStart(2, '0')
    return `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`
}


/** 按百分比格式估算显示值（只为让提示具体，不追求与 WPS 逐位一致）。 */
export function percentText(v, fmt) {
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
export function formatRiskOf(ws, b, matrix, opt = {}) {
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
        return typeof v === 'string' && v.startsWith('=')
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
        if (isFormulaText(v)) cell.Formula = v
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
     * 外部引用预检（写之前）。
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
        (v) => v !== null && v !== undefined && !isFormulaText(v)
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

    const tail = {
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
export function verifyWrittenBlock(ws, b, matrix, opt = {}) {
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
 * 只平移相对引用（$ 绝对引用不动），双引号内的字面量不处理。
 */
export function shiftRelativeRefs(template, dRow, dCol) {
    if (!dRow && !dCol) return template
    return template.replace(
        /("[^"]*")|(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Z0-9(])/g,
        (whole, literal, colAbs, col, rowAbs, row) => {
            if (literal) return literal
            let nextCol = col
            let nextRow = Number(row)
            if (!colAbs && dCol) nextCol = numToCol(Math.max(1, colToNum(col) + dCol))
            if (!rowAbs && dRow) nextRow = Math.max(1, nextRow + dRow)
            return `${colAbs}${nextCol}${rowAbs}${nextRow}`
        }
    )
}


/** 公式模板里出现任意占位符时，走显式替换而不是相对平移。 */
export const PLACEHOLDER_RE = /\{(?:row|col|colLetter)(?:Abs)?(?:[+-]\d+)?\}|\{cell\}/


/**
 * 列字母占位符：{colLetter} / {colLetterAbs} / {colLetter+1} / {colLetterAbs-1}
 *
 * 为什么支持偏移：横向按列取数时，「目标 B 列取源 B 列」是 {colLetter}，
 * 但「目标 A 列（序号）取源 B 列」就没法表达 —— 只能拆成两次填充。
 * 加个 ±n 就让一列模板能覆盖整行。
 */
export const COL_TOKEN_RE = /\{colLetter(Abs)?([+-]\d+)?\}/g

export const COLNUM_TOKEN_RE = /\{col(Abs)?([+-]\d+)?\}/g


/** 单次批量填充的格数上限。整列是 104 万格，无脑填会写出天量公式。 */
export const MAX_FILL_CELLS = 20000


/**
 * 拦住「{colLetter} 单独出现」这种必然写出非法引用的模板。
 * 真机上 =B{row}*{colLetter} 填出 =B2*F（B2 乘以名称 F），WPS 不报错，
 * 只是全算成空值。规则：{colLetter} 后必须紧跟 {row}/{rowAbs}、数字或 $。
 */
export function assertColLetterUsable(template) {
    const RE = /\{colLetter(?:Abs)?(?:[+-]\d+)?\}/g
    let m
    while ((m = RE.exec(template))) {
        const after = template.slice(m.index + m[0].length)
        // 合法：后接行占位符、行号数字、或绝对引用符号（如 {colLetter}$2）
        if (/^(?:\{row|\{rowAbs|\$?\d)/.test(after)) continue
        throw codedError('EFORMULA',
            `模板里的 {colLetter} 只展开成列字母，不含行号，会写出非法引用（如 =B2*F）。`, {
            hint: '要行号就显式带上：=B{row}*{colLetter}{row}，或用 {cell} 直接得到完整地址（如 F2）。' +
                `\n当前模板：${template}`
        })
    }
}


/**
 * 在「关掉自动重算 + 暂停屏幕刷新」的状态下执行 fn。
 * WPS 每写一个公式都会重算：批量填 5000 个公式时时间几乎全花在这上面
 * （实测 4.5 秒）。临时切手动、写完统一算一次能省掉绝大部分。
 * 这些开关各版本差异大，全部 try 兜住，拿不到就退化成什么都不改。
 */
export function withCalcOff(fn) {
    const A = app()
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
        throw new Error('公式模板必须是非空字符串')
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

    assertColLetterUsable(formulaTemplate)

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
            const self = referencesCell(f, row, col)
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
            // 单格必须传标量，传 [[x]] 在部分版本上会写不进去
            ws.Range(cellRef(rowStart, b.col1)).Formula = block[0][0]
        } else {
            const sub = ws.Range(`${cellRef(rowStart, b.col1)}:${cellRef(rowEnd, b.col2)}`)
            try {
                sub.Formula = block
            } catch {
                // 极少数版本对数组赋值支持不完整：退回逐格，但只在这一块内
                usedBulkWrite = false
                for (let i = 0; i < block.length; i++) {
                    for (let j = 0; j < block[i].length; j++) {
                        cellAt(ws, rowStart + i, b.col1 + j).Formula = block[i][j]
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
        ...(b.rows > 1 ? {
            previewRows: [
                { cell: cellRef(b.row1, b.col1), formula: buildFormula(b.row1, b.col1) },
                { cell: cellRef(b.row2, b.col1), formula: buildFormula(b.row2, b.col1) }
            ]
        } : {}),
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
        ...(shiftInfo?.warning || health.warnings.length ? {
            warning: [shiftInfo?.warning, ...health.warnings].filter(Boolean).join('；')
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
        const existed = !!(dwb && dst.sheetName && dwb.Sheets.Item(dst.sheetName))
        // 目标表不存在且没开 createSheet：明确说清楚，而不是抛一句「工作表不存在」
        if (dst.sheetName && !existed && !opt.createSheet) {
            throw codedError('ENOENT', `目标工作表不存在：「${dst.sheetName}」` +
                `${dst.book ? `（工作簿 ${bookLabel(dwb)}）` : ''}`, {
                hint: '传入 createSheet:true 可自动新建，或先 manage_sheet add。' +
                    `\n现有表：${sheetListText(sheetNames(dwb))}`
            })
        }
        const ds = sheetOrCreateIn(dwb, dst.sheetName, !!opt.createSheet)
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
export function fillLimitTail(sn, b, requested, truncated, opt = {}) {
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
export function capToFillLimit(b) {
    if (b.rows * b.cols <= MAX_FILL_CELLS) return null
    const maxRows = Math.max(1, Math.floor(MAX_FILL_CELLS / Math.max(1, b.cols)))
    const row2 = Math.min(b.row2, b.row1 + maxRows - 1)
    /*
     * 只要进来过就返回边界（哪怕行数没变）：调用方据此置 truncated。
     * 这里「不返回 null」是刻意的 —— 与改动前的行为逐字一致。
     */
    return { ...b, row2, rows: row2 - b.row1 + 1 }
}


/**
 * 把超大区域收缩到实际数据区。
 *
 * clear / format 这类操作会逐格生效，对「整列」这种 104 万格的区域直接下手
 * 会把 WPS 卡住几十秒。收缩到真实数据范围，语义上也正是用户想要的
 * （「把这一列清空」= 把有内容的部分清空）。
 */
export function clipToUsed(ws, r, b, limit = 200000) {
    if (b.rows * b.cols <= limit) return { r, b, clipped: false }
    const nb = shrinkToUsed(ws, b)
    if (!nb) return { r, b, clipped: false }
    const addr = `${cellRef(nb.row1, nb.col1)}:${cellRef(nb.row2, nb.col2)}`
    return { r: ws.Range(addr), b: nb, clipped: addr }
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


/**
 * 格式化区域。
 * 支持 numberFormat / bold / size / color / bgColor / align / wrapText /
 * columnWidth / rowHeight，以及 border 与 conditional。
 */
export function format(target, fmt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    /* 备份表只读：设个格式也会让「原样还原」变味，直接拦下并指向原表 */
    if (String(sn).startsWith(BACKUP_PREFIX)) {
        throw codedError('EBACKUPSHEET', `「${sn}」是自动备份表，不能改格式`, {
            hint: `备份必须保持原样。要给原表设格式请写「${backupSourceOf(sn)}」。`
        })
    }
    // 整列设格式前先收缩到数据区，否则给 104 万格逐个刷格式会卡住 WPS
    const c = clipToUsed(ws, r, rangeBounds(r))
    const t = c.r

    /*
     * 逐项回报「哪些真的做了、哪些没认出来」。
     * 以前只回 {border:"thin"}，另外四项落没落地完全无法核对 ——
     * 用户只能靠眼睛看，模型也只能瞎猜。
     */
    const applied = []
    const skipped = []
    const known = ['numberFormat', 'bold', 'italic', 'size', 'fontName', 'color',
        'bgColor', 'align', 'wrapText', 'columnWidth', 'rowHeight', 'border', 'conditional']
    for (const k of Object.keys(fmt || {})) if (!known.includes(k)) skipped.push(k)

    if (fmt.numberFormat !== undefined) { t.NumberFormat = fmt.numberFormat; applied.push('numberFormat') }
    if (fmt.bold !== undefined) { t.Font.Bold = !!fmt.bold; applied.push('bold') }
    if (fmt.italic !== undefined) { t.Font.Italic = !!fmt.italic; applied.push('italic') }
    if (fmt.size !== undefined) { t.Font.Size = Number(fmt.size); applied.push('size') }
    if (fmt.fontName !== undefined) { t.Font.Name = fmt.fontName; applied.push('fontName') }
    if (fmt.color !== undefined) { t.Font.Color = toBgr(fmt.color); applied.push('color') }
    if (fmt.bgColor !== undefined) { t.Interior.Color = toBgr(fmt.bgColor); applied.push('bgColor') }
    if (fmt.align !== undefined) {
        const map = { left: -4131, center: -4108, right: -4152 }
        t.HorizontalAlignment = map[String(fmt.align).toLowerCase()] ?? -4108
        applied.push('align')
    }
    if (fmt.wrapText !== undefined) { t.WrapText = !!fmt.wrapText; applied.push('wrapText') }
    if (fmt.columnWidth !== undefined) { t.ColumnWidth = Number(fmt.columnWidth); applied.push('columnWidth') }
    if (fmt.rowHeight !== undefined) { t.RowHeight = Number(fmt.rowHeight); applied.push('rowHeight') }

    const extra = {}
    if (fmt.border !== undefined) {
        extra.border = applyBorder(t, fmt.border)
        applied.push('border')
    }
    if (fmt.conditional !== undefined) {
        const n = applyConditional(t, fmt.conditional)
        // 回规则原文，而不是只回一个数字
        extra.conditional = {
            rules: n,
            rule: typeof fmt.conditional === 'string'
                ? fmt.conditional
                : (fmt.conditional && (fmt.conditional.formula || JSON.stringify(fmt.conditional)))
        }
        applied.push('conditional')
    }

    return {
        sheet: sn,
        /* 跨簿设格式后要能核对落在哪本簿 */
        ...(book ? { book } : {}),
        address: addr,
        /*
         * 格式类工具与读/写用同一套截断字段：
         * 整列设格式会被收缩到数据区，这同样属于「只做了一部分」，
         * 不能只有 clippedTo 一个私有字段，否则模型要记第二套规则。
         */
        ...truncTail({
            truncated: !!c.clipped,
            // 这里不给 nextAddress：收缩后「做完的区域」就是 c.clipped，
            // 把它当「下一段」会指回已经做完的地方
            note: c.clipped
                ? `整列/整行已收缩到数据区 ${c.clipped}（避免给百万空格外刷格式），只有该区域被设了格式。`
                : ''
        }),
        applied,
        ...(skipped.length ? {
            skipped,
            skippedNote: `这些格式项不认识，已原样忽略：${skipped.join('、')}。可用项：${known.join('、')}`
        } : {}),
        ...extra,
        ...(c.clipped ? { clippedTo: c.clipped } : {})
    }
}


/**
 * 十六进制 RGB -> WPS 使用的 BGR 数值。
 * WPS/Excel 的 Color 属性为 BGR 顺序：0xBBGGRR
 */
export function toBgr(hex) {
    if (typeof hex === 'number') return hex
    const s = String(hex).replace('#', '').trim()
    if (!/^[0-9a-fA-F]{6}$/.test(s)) {
        throw new Error(`非法颜色值：${hex}（应为 6 位十六进制，如 FF0000）`)
    }
    const r = parseInt(s.slice(0, 2), 16)
    const g = parseInt(s.slice(2, 4), 16)
    const b = parseInt(s.slice(4, 6), 16)
    return (b << 16) | (g << 8) | r
}


/** 合并 / 取消合并单元格。 */
export function merge(target, on = true) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)

    // 单格合并：真机 WPS 允许（等于空操作），不再拦截。
    // 之前加的「至少两格」校验属于过度防御 —— 模型先合并 A1:C1 再合并 A1
    // 这种写法会直接报错，反而打断正常流程。
    if (on) r.Merge()
    else r.UnMerge()
    return { sheet: sn, ...(book ? { book } : {}), address: addr, merged: !!on }
}


/** 校验工作表名，返回规范化后的名字。 */
export function checkSheetName(name) {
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
export function translateSheetError(err, ctx) {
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
export function scanSheetRefs(wb, targetName) {
    const out = { total: 0, sheets: [], scanned: 0, truncated: false }
    const plain = `${targetName}!`
    const quoted = `'${targetName}'!`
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
                if (!f.includes(plain) && !f.includes(quoted)) continue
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
export function sheetDataStats(ws) {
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
export function countBlanks(ws, b) {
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
                            '需要时可以从这张表把数据复制回来。'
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
            renameSheet(name, nn, wb)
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


/** 新增工作表。 */
export function addSheet(name, wbOverride) {
    const wb = wbOverride || workbook()
    if (!wb) throw new Error('当前没有打开的表格文档')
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
}


/** 删除工作表（至少保留一个）。 */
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
                try { ws.Delete() } catch { /* 用户点了取消就算了 */ }
            }, 50)
            return {
                deleted: name,
                deferred: true,
                note: 'WPS 会弹「确认删除」对话框阻塞界面，已先返回结果；请在弹出的框上点确定完成删除。'
            }
        }
        ws.Delete()
        return { deleted: name, deferred: false }
    }

    try {
        ws.Delete()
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
export const XL = {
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
 * 破坏性操作前的自动快照。
 *
 * 真机上在 4986 行的表上直接排序，公式被固化、原行序丢失，而回报里只有
 * 一句 formulasFrozen —— 事后提示没有意义，动手前必须留可还原的副本。
 * 做法：原生 Copy 到 `_备份_<表名>_<月日-时分秒>`（快，且保留公式与格式）；
 * 每表最多 3 份，删不掉就留着，绝不弹对话框卡住请求。
 */
/** 备份前缀 BACKUP_PREFIX 由 base.js 提供。 */


/** 每张源表保留几份快照。 */
export const BACKUP_KEEP = 3


/** 生成快照表名（≤31 字符，去掉工作表名非法字符）。 */
/**
 * 本会话内已经发出去的备份名。
 *
 * 只比对「当前存在的表」不够：prune 删掉旧备份后，腾出的名字会在同一秒内
 * 被新备份复用 —— 用户按第 1 次回执里的名字去恢复，拿到的是第 5 次的内容。
 * 发过的名字不再发第二次，回执就始终指向它当时代表的那张表。
 */
export const ISSUED_BACKUPS = new Set()


export function backupNameFor(sourceName, names) {
    const d = new Date()
    const p = (n) => String(n).padStart(2, '0')
    const stamp = `${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`
    const base = `${BACKUP_PREFIX}${sourceName}_${stamp}`
        .replace(/[\\/:*?"<>|[\]]/g, '_')
        .slice(0, 31)
    let name = base
    let i = 2
    while (names.includes(name) || ISSUED_BACKUPS.has(name)) {
        const suffix = `_${i++}`
        if (i > 500) break
        name = `${base.slice(0, 31 - suffix.length)}${suffix}`
    }
    ISSUED_BACKUPS.add(name)
    return name
}


/**
 * 静默删除旧快照。
 *
 * 删除工作表在 WPS 上会弹模态框并阻塞 JS 线程，所以只在能关掉提示时做；
 * 关不掉就直接放弃清理 —— 宁可多几张备份表，也不能让一次排序卡死。
 */
export function pruneBackups(wb, sourceName) {
    let names = []
    try {
        names = sheetNames(wb).filter((n) => n.startsWith(`${BACKUP_PREFIX}${sourceName}_`)).sort()
    } catch { return 0 }
    if (names.length < BACKUP_KEEP) return 0

    const A = app()
    let prev
    let ok = false
    try {
        prev = A.DisplayAlerts
        A.DisplayAlerts = false
        ok = A.DisplayAlerts === false
    } catch { ok = false }
    if (!ok) return 0

    let removed = 0
    try {
        for (const n of names.slice(0, Math.max(0, names.length - BACKUP_KEEP + 1))) {
            try { wb.Sheets.Item(n).Delete(); removed++ } catch { /* 受保护就留着 */ }
        }
    } finally {
        try { A.DisplayAlerts = prev === undefined ? true : prev } catch { /* ignore */ }
    }
    return removed
}


/**
 * 给一块区域留快照。
 *
 * @param {object} ws 源工作表
 * @param {object} b 边界 { row1, col1, row2, col2, rows, cols }
 * @returns {{sheet:string,address:string,rows:number,cols:number,cells:number}}
 */
export function snapshotRange(ws, b) {
    /* 备份表必须建在「被备份的表」所在簿，不能建到碰巧活动的那本 */
    const wb = bookOfSheet(ws)
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    const src = sheetName(ws)
    /*
     * 先定名字，再清理旧备份。
     *
     * 反过来做过：prune 先删掉一张，腾出的名字在同秒内立刻被新备份复用，
     * 于是「第 1 次回执里的备份名」在创建第 4 次后指向了新内容 ——
     * 用户照着早先的回执去恢复，拿到的是更晚的版本。
     */
    const name = backupNameFor(src, (() => { try { return sheetNames(wb) } catch { return [] } })())
    pruneBackups(wb, src)

    /*
     * 建备份表会把新表设为活动表（WPS / Excel 都是这个行为）。
     * 不还原活动表的话，紧接着任何「不带表名」的读写都会落到备份表上 ——
     * e2e 里就表现为「排序完读 G1:H4 全是 null」，其实数据好好的，
     * 只是活动表被悄悄换成了 _备份_*。
     */
    const A = app()
    let prevActive = null
    try { prevActive = A.ActiveSheet } catch { prevActive = null }
    const restoreActive = () => {
        try {
            if (prevActive && sheetName(prevActive) !== name) prevActive.Activate()
        } catch { /* 还原失败不影响操作本身 */ }
    }

    let bk = null
    let copied = false
    try {
        bk = wb.Sheets.Add(null, wb.Sheets.Item(wb.Sheets.Count))
        if (!bk) throw new Error('新建工作表返回空')
        bk.Name = name

        const srcRange = ws.Range(boxAddr(b))
        /*
         * 备份**落在同一个绝对地址**（源 B2:F30 → 备份表 B2:F30）。
         *
         * 以前一律搬到 A1。这看着更整齐，却踩了复制粘贴的底层规则：
         * `Range.Copy` 会**按位移调整相对引用** —— 源 C2 的 `=B2-100` 复制到
         * 备份 C1 就变成 `=B1-100`。于是「备份里的公式」和原公式不是同一条，
         * 再复制回原地址又偏一次，还原出来的数就是错的。
         * 同地址复制位移为 0，相对引用一个字都不动，备份才真的「原样」。
         */
        const dstRange = (b.rows === 1 && b.cols === 1)
            ? bk.Range(cellRef(b.row1, b.col1))
            : bk.Range(boxAddr(b))

        try {
            // 原生复制：几千行一次调用完成，公式与格式都保留
            srcRange.Copy(dstRange)
            copied = true
        } catch {
            const vals = readMatrix(ws, srcRange, b, 'value', b.rows)
            dstRange.Value2 = (b.rows === 1 && b.cols === 1) ? vals[0][0] : vals
            copied = true
        }
        try { A.CutCopyMode = false } catch { /* 部分版本没有这个属性 */ }
    } catch (e) {
        try { if (bk) bk.Delete() } catch { /* ignore */ }
        restoreActive()
        throw codedError('EBACKUP', `建立备份失败：${String(e?.message || e)}`, {
            hint: '该表可能受保护，或工作簿已到工作表数量上限。' +
                '确认源数据另有备份后可传 backup:false 跳过（不建议）。'
        })
    }

    if (!copied) {
        try { bk.Delete() } catch { /* ignore */ }
        restoreActive()
        throw codedError('EBACKUP', '备份写入失败，已中止操作以保护原数据。', {
            hint: '可传 backup:false 明确跳过备份（不建议）。'
        })
    }

    restoreActive()
    /*
     * 备份会一直留在簿里。
     *
     * `_备份_数学_1207-185318` 这类表是免死金牌，但也让表清单越来越长：
     * 用户看不见它什么时候该清，工具也从没提过。攒到 2 张以上就在每次备份的
     * 回执里带一句 —— 不提就等于让用户的工作簿慢慢变成垃圾场。
     */
    let backupTotal = 0
    try { backupTotal = splitBackups(sheetNames(wb)).backups.length } catch { backupTotal = 0 }
    /*
     * 登记「这张备份是哪张表的哪一块」。
     * 备份表里的数据永远从 A1 开始，位置信息只能记在这里 ——
     * 没有它，restore_backup 就只能要求用户背出原地址。
     */
    recordBackupMeta({ sheet: name, sourceSheet: src, address: boxAddr(b), rows: b.rows, cols: b.cols, layout: 'same' })
    return {
        /* sheet 是备份表名；sourceSheet 才是被备份的原表 */
        sheet: name,
        ...(bookLabel(wb) ? { book: bookLabel(wb) } : {}),
        sourceSheet: src,
        address: boxAddr(b),
        /* 备份里的数据就在同地址（旧版本备份从 A1 起，restore 两种都认） */
        layout: 'same',
        /* 原区域地址：备份表自己看不出这块是从哪来的，回执里带上才还原得回去 */
        originAddress: `${src}!${boxAddr(b)}`,
        rows: b.rows,
        cols: b.cols,
        cells: b.rows * b.cols,
        /*
         * 有备份就提一次。
         * 以前要攒到 2 张才提：只写坏过一次的簿永远等不到提醒，
         * 而 _备份_数学_1207-185318 这种表会一直留在标签栏里。
         */
        ...(backupTotal >= 1 ? {
            backupSheets: backupTotal,
            backupTip: `这本簿已有 ${backupTotal} 张 _备份_*；确认结果无误后用 cleanup_backups({keep:1}) 清掉旧的` +
                '（默认 dryRun 只预览，传 dryRun:false 才删）。'
        } : {})
    }
}


/**
 * 按开关决定是否备份，并统一成回报字段。
 *
 * @param {object} ws
 * @param {object} b
 * @param {object} opt 工具参数（backup=false 时跳过）
 * @param {string} action 供提示文案使用
 */
export function maybeBackup(ws, b, opt = {}, action = '该操作') {
    if (opt.backup === false) {
        return {
            skip: true,
            fields: {
                backupSkipped: true,
                backupNote: `已按 backup:false 跳过备份 —— ${action}不可撤销，请确认确实不需要还原。`
            }
        }
    }
    /*
     * 目标区本来就是空的，不必备份。
     * 往空白区写 200 行也建一张 _备份_ 表的话，簿里会堆出一串空备份表：
     * 既占标签页，又让 cleanup_backups 的「保留几份」失去意义 ——
     * 备份的价值全在「里面还有旧数据」，没有旧数据就没有备份。
     */
    if (!boxHasContent(ws, b)) {
        return {
            skip: true,
            fields: {
                backupSkipped: true,
                backupSkipReason: 'empty',
                backupNote: `目标区 ${boxAddr(b)} 原本是空的，无需备份（不会覆盖任何内容）。`
            }
        }
    }
    const info = snapshotRange(ws, b)
    return {
        skip: false,
        fields: {
            backup: info,
            backupNote: `操作前的原区域已备份到「${info.sheet}」的 ${info.address}；` +
                `需要还原时调 restore_backup({backup:"${info.sheet}"}) 就能原样写回（每张表最多保留 3 份，` +
                '更早的自动轮换；要回收全部备份用 cleanup_backups）。\n' +
                '注意：备份**保留原坐标**（原区域不在 A1 时，备份表的 A1 就是空的），' +
                '所以不要用 copy_range 把备份整块搬回去 —— 那样会整体位移、表头被空行顶掉；只用 restore_backup。'
        }
    }
}


/**
 * 抓取一块区域的「值 + 公式」快照（内存内，不建表）。
 *
 * batch 事务回滚的基础：每步动手前抓一份，失败时按相反顺序写回。
 * 只抓值与公式，不抓格式 —— 格式不参与「算错数」，且逐个属性读太贵。
 *
 * @param {string} target 区域地址
 * @returns {{sheet:string,address:string,box:object,values:Array,formulas:Array}}
 */
export function captureCells(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    let b = rangeBounds(r)
    /*
     * 单格地址 + 二维数组写入时，write() 会自己扩区（R1 → R1:S2）。
     * 抓快照必须用扩区后的真实范围，否则回滚只还原左上角，
     * 右边和下边留在表上 —— 这是最像「回滚成功」的假成功。
     */
    const rows = Number(opt.rows) > 0 ? Math.floor(opt.rows) : 0
    const cols = Number(opt.cols) > 0 ? Math.floor(opt.cols) : 0
    if ((rows > 1 || cols > 1) && b.rows === 1 && b.cols === 1) {
        b = {
            ...b,
            row2: b.row1 + rows - 1,
            col2: b.col1 + cols - 1,
            rows,
            cols
        }
    }
    return {
        sheet: sn,
        ...(book ? { book } : {}),
        address: addr,
        box: { ...b },
        values: readMatrix(ws, r, b, 'value', b.rows),
        formulas: readMatrix(ws, r, b, 'formula', b.rows)
    }
}


/**
 * 把 captureCells 的快照写回原处。
 * 先整块写值（公式格写 null，等于清掉），再按「连续公式段」补回公式：
 * 逐格写公式在几千格时是几千次跨进程调用，按段通常每列一次就够。
 */
export function restoreCells(cap) {
    if (!cap || !cap.box) throw codedError('EARGS', '回滚快照无效')
    /*
     * 按快照里记的簿定位：跨簿写入的回滚必须回到原来那本簿。
     * 用 sheet(cap.sheet) 会在活动簿里找同名表 —— 同名表很常见，
     * 于是「回滚」把另一本簿的同名表改了，源表一点没动。
     */
    const ws = cap.book ? sheetIn(bookByName(cap.book), cap.sheet) : sheet(cap.sheet)
    const b = cap.box
    const valueMatrix = []
    const runs = []
    for (let i = 0; i < b.rows; i++) {
        const row = []
        let run = null
        for (let j = 0; j < b.cols; j++) {
            const f = (cap.formulas[i] || [])[j]
            const v = (cap.values[i] || [])[j]
            /*
             * 只有「真公式」才按公式还原。
             * 文本格式下被存成文本的公式，Formula 和 Value2 读回来是同一串 ——
             * 当成公式写回去会把它变成会计算的真公式，等于回滚改变了原始语义。
             */
            const realFormula = typeof f === 'string' && f.startsWith('=') && String(v ?? '') !== f
            if (realFormula) {
                row.push(null)
                if (!run) {
                    run = { row: i, start: j, vals: [] }
                    runs.push(run)
                }
                run.vals.push(f)
            } else {
                row.push(v === undefined ? null : v)
                run = null
            }
        }
        valueMatrix.push(row)
    }

    const single = b.rows === 1 && b.cols === 1
    const area = single
        ? ws.Range(cellRef(b.row1, b.col1))
        : ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`)
    area.Value2 = single ? valueMatrix[0][0] : valueMatrix

    let formulas = 0
    for (const run of runs) {
        const rowNum = b.row1 + run.row
        const c1 = b.col1 + run.start
        const c2 = c1 + run.vals.length - 1
        const addr2 = run.vals.length === 1
            ? cellRef(rowNum, c1)
            : `${cellRef(rowNum, c1)}:${cellRef(rowNum, c2)}`
        ws.Range(addr2).Formula = run.vals.length === 1 ? run.vals[0] : [run.vals]
        formulas += run.vals.length
    }
    try { app().Calculate() } catch { /* 重算失败不影响回滚结果 */ }
    return { restored: b.rows * b.cols, formulas }
}


/** 从备份表名还原源表名：`_备份_Sheet1_1206-185937` → `Sheet1`。 */
export function backupSourceOf(name) {
    return String(name || '')
        .replace(new RegExp(`^${BACKUP_PREFIX}`), '')
        .replace(/_\d{4}-\d{6}(?:_\d+)?$/, '')
}


/**
 * 列出 / 清理备份表。
 * 备份自动生成又不能删，排几次序工作簿里就全是 `_备份_*`，必须有清理口子。
 * @param {number} [opt.keep] 每张源表保留最新几份，默认 1
 * @param {boolean} [opt.dryRun] 只列出不删除（默认 true）
 */
export function cleanupBackups(opt = {}) {
    const wb = workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    const keep = Number.isFinite(opt.keep) && opt.keep >= 0 ? Math.floor(opt.keep) : 1
    const dryRun = opt.dryRun === undefined ? true : !!opt.dryRun
    const only = opt.sheet ? String(opt.sheet) : null

    let names = []
    try {
        names = sheetNames(wb).filter((n) => String(n).startsWith(BACKUP_PREFIX))
    } catch { names = [] }

    const groups = new Map()
    for (const n of names) {
        const src = backupSourceOf(n)
        if (only && src !== only) continue
        if (!groups.has(src)) groups.set(src, [])
        groups.get(src).push(n)
    }

    const kept = []
    const victims = []
    for (const [src, list] of groups) {
        // 表名里的时间戳是 MMDD-HHMMSS，同一年内字典序即时间序
        const sorted = list.slice().sort()
        // keep=0 是「全删」：slice(-0) 会返回整段，必须单独处理，否则一张都删不掉
        const keepList = keep > 0 ? sorted.slice(-keep) : []
        kept.push(...keepList)
        victims.push(...sorted.slice(0, Math.max(0, sorted.length - keep)))
    }

    let deleted = []
    let blocked = false
    if (!dryRun && victims.length) {
        const A = app()
        let prev
        let canSilent = false
        try {
            prev = A.DisplayAlerts
            A.DisplayAlerts = false
            canSilent = A.DisplayAlerts === false
        } catch { canSilent = false }
        if (!canSilent) {
            // 关不掉确认框就绝不删：删表会弹模态框并把 JS 线程卡死
            blocked = true
        } else {
            try {
                for (const n of victims) {
                    try { wb.Sheets.Item(n).Delete(); deleted.push(n) } catch { /* 受保护就跳过 */ }
                }
            } finally {
                try { A.DisplayAlerts = prev === undefined ? true : prev } catch { /* ignore */ }
            }
        }
    }

    return {
        scanned: names.length,
        dryRun,
        keep,
        ...(only ? { sheet: only } : {}),
        kept,
        ...(dryRun
            ? { wouldDelete: victims }
            : { deleted, ...(blocked ? { blocked: true, blockedNote: '无法静默删表（DisplayAlerts 关不掉），未删除任何表；请手动删除' } : {}) }),
        ...(victims.length || kept.length
            ? { note: `备份表共 ${names.length} 张，每张源表保留最新 ${keep} 份` }
            : { note: '没有发现 _备份_* 工作表' })
    }
}


/** 备份登记簿：备份表名 → 原表/原地址/形状。localStorage 一份，内存一份兜底。 */
export const BACKUP_META_KEY = 'sheet_agent_backups_v1'

export let backupMetaMem = null


export function backupMetaStore() {
    try {
        if (typeof window !== 'undefined' && window.localStorage) return window.localStorage
    } catch { /* 取不到就只用内存 */ }
    return null
}


export function loadBackupMeta() {
    if (backupMetaMem) return backupMetaMem
    let parsed = null
    const ls = backupMetaStore()
    if (ls) {
        try { parsed = JSON.parse(ls.getItem(BACKUP_META_KEY) || 'null') } catch { parsed = null }
    }
    backupMetaMem = parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {}
    return backupMetaMem
}


export function saveBackupMeta() {
    const ls = backupMetaStore()
    if (!ls || !backupMetaMem) return false
    try {
        /*
         * 只留最近 60 条：备份表本身每张源表最多 3 份，
         * 登记簿不清理的话，改过一百次的工作簿会把这个键撑爆，
         * 而写入失败被 catch 吞掉后，还原就悄悄退化成「请传 to」。
         */
        const keys = Object.keys(backupMetaMem)
        if (keys.length > 60) {
            const sorted = keys.sort((a, b) => (backupMetaMem[a].at || 0) - (backupMetaMem[b].at || 0))
            for (const k of sorted.slice(0, keys.length - 60)) delete backupMetaMem[k]
        }
        ls.setItem(BACKUP_META_KEY, JSON.stringify(backupMetaMem))
        return true
    } catch { return false }
}


export function recordBackupMeta(rec) {
    if (!rec || !rec.sheet) return
    const m = loadBackupMeta()
    m[rec.sheet] = {
        sourceSheet: rec.sourceSheet,
        address: rec.address,
        rows: rec.rows,
        cols: rec.cols,
        layout: rec.layout || 'same',
        at: Date.now()
    }
    saveBackupMeta()
}


export function backupMetaOf(name) {
    const m = loadBackupMeta()
    return m[String(name || '')] || null
}


/**
 * 把一份备份原样写回原区域。
 *
 * @param {object} opt
 * @param {string} [opt.backup] 备份表名；省略则按 sheet 取最新一份，两者都给不出就问
 * @param {string} [opt.sheet] 源表名（备份表名里也解析得出来）
 * @param {string} [opt.to] 还原到哪；省略时用登记簿里的原地址
 * @returns {object}
 */
export function restoreBackup(opt = {}) {
    const wb = bookByName(opt.book) || workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')

    /*
     * 先验表存在。
     * 只报「没有 _备份_*」会把「表名打错」和「真的没备份」混成一句话 ——
     * 前者该改地址，后者该换个思路，两件事不能用同一条建议。
     */
    if (opt.sheet) {
        let all = []
        try { all = sheetNames(wb) } catch { all = [] }
        if (all.length && !all.includes(String(opt.sheet))) {
            throw codedError('ENOSHEET', `工作表不存在：「${opt.sheet}」`, {
                hint: `该簿有：${sheetListText(all, 12)}。若要还原某张备份，也可以直接传 backup:"_备份_…"（表名要一字不差）。`
            })
        }
    }

    let names = []
    try { names = sheetNames(wb).filter((n) => String(n).startsWith(BACKUP_PREFIX)) } catch { names = [] }
    if (!names.length) {
        throw codedError('ENOBACKUP', '这本簿里没有 _备份_* 工作表，没有可还原的东西', {
            hint: '备份只在写入类工具带 backup:true 时生成。若数据已被改动而没备份，只能按你的说明重写。'
        })
    }

    const describe = (n) => {
        const meta = backupMetaOf(n)
        return {
            backup: n,
            sourceSheet: meta ? meta.sourceSheet : backupSourceOf(n),
            ...(meta ? { address: meta.address, rows: meta.rows, cols: meta.cols } : {}),
            ...(meta ? { atText: new Date(meta.at).toISOString().slice(5, 16).replace('T', ' ') } : {})
        }
    }

    let name = opt.backup == null || opt.backup === '' ? null : String(opt.backup).trim()
    if (name && !names.includes(name)) {
        throw codedError('ENOBACKUP', `找不到备份表「${name}」`, {
            hint: `现有备份：${names.slice(-5).join('、')}。名字要一字不差（含时间戳）。`
        })
    }
    if (!name) {
        const src = opt.sheet ? String(opt.sheet) : null
        const pool = src ? names.filter((n) => backupSourceOf(n) === src) : names
        if (!pool.length) {
            const owners = [...new Set(names.map((n) => backupSourceOf(n)))]
            throw codedError('ENOBACKUP', `「${src}」没有备份表`, {
                hint: `有备份的是：${owners.join('、')}。`
            })
        }
        if (!src && pool.length > 1) {
            /* 多张备份时不猜：还原错表比不还原更糟 */
            return {
                needChoice: true,
                backups: pool.slice().sort().reverse().slice(0, 6).map(describe),
                note: '这本簿有多份备份，请指明 backup（备份表名）或 sheet（源表名，取最新一份）。'
            }
        }
        name = pool.slice().sort().pop()
    }

    const meta = backupMetaOf(name)
    const srcSheet = meta ? meta.sourceSheet : backupSourceOf(name)
    const toExplicit = opt.to != null && String(opt.to).trim() !== ''
    const to = toExplicit ? String(opt.to).trim() : (meta ? `${srcSheet}!${meta.address}` : null)
    if (!to) {
        throw codedError('EARGS', `「${name}」没有登记原区域地址（可能是上一次会话留下的备份）`, {
            hint: `请显式传 to:"${srcSheet}!原区域地址"，例如 to:"${srcSheet}!B2:F30"。` +
                '备份表里只有数据本身，位置信息在会话登记簿里。'
        })
    }

    const bk = wb.Sheets.Item(name)
    /* 备份表的数据固定从 A1 开始；形状优先用登记簿（UsedRange 会漏掉纯公式算空的格子） */
    let sRows = meta && meta.rows > 0 ? meta.rows : 0
    let sCols = meta && meta.cols > 0 ? meta.cols : 0
    if (!sRows || !sCols) {
        try {
            const ur = bk.UsedRange
            sRows = ur.Rows.Count
            sCols = ur.Columns.Count
        } catch { /* 读不到就下面报错 */ }
    }
    if (!sRows || !sCols) {
        throw codedError('EBACKUP', `读不出备份「${name}」的范围`, {
            hint: '这张备份表可能是空的或被改过；也可以直接用 read_range 看看它有什么。'
        })
    }

    const t = range(to)
    const tb = rangeBounds(t.r)
    if (tb.rows !== sRows || tb.cols !== sCols) {
        throw codedError('ERANGE',
            `还原尺寸对不上：备份「${name}」是 ${sRows} 行 × ${sCols} 列，目标 ${to} 是 ${tb.rows} 行 × ${tb.cols} 列`, {
            hint: `把 to 写成 ${srcSheet}!${cellRef(tb.row1, tb.col1)}:${cellRef(tb.row1 + sRows - 1, tb.col1 + sCols - 1)}，` +
                '或者确认这次要还原的是不是另一份备份。'
        })
    }

    /*
     * 备份里数据的摆法有两种：
     *   · 同地址（新版：源 B2:F30 → 备份表 B2:F30，相对引用零位移）
     *   · 从 A1 起（旧版：源 B2:F30 → 备份表 A1:E29）
     * 先看同地址有没有内容，没有再退回 A1。
     * 直接读 A1 是危险的：旧版备份读 A1 正常，新版的 A1 是空的 ——
     * 拿空值去写目标区，等于用空白把用户的数据抹掉。
     */
    const sameAddr = (sRows === 1 && sCols === 1) ? cellRef(tb.row1, tb.col1) : boxAddr(tb)
    const a1Addr = (sRows === 1 && sCols === 1) ? 'A1' : `A1:${cellRef(sRows, sCols)}`
    const dstRange = t.ws.Range(t.addr)
    const nonBlankCount = (m) => (m || []).reduce(
        (n, row) => n + (row || []).filter((v) => !isBlankValue(v)).length, 0
    )
    let srcAddr = sameAddr
    let srcBox = { ...tb }
    let layoutUsed = (meta && meta.layout) || 'same'
    let after = null
    try { after = readMatrix(bk, bk.Range(sameAddr), srcBox, 'value', sRows) } catch { after = null }
    if (!after || nonBlankCount(after) === 0) {
        const a1Box = { row1: 1, col1: 1, row2: sRows, col2: sCols, rows: sRows, cols: sCols }
        let a1Vals = null
        try { a1Vals = readMatrix(bk, bk.Range(a1Addr), a1Box, 'value', sRows) } catch { a1Vals = null }
        if (a1Vals && nonBlankCount(a1Vals) > 0) {
            srcAddr = a1Addr
            srcBox = a1Box
            after = a1Vals
            layoutUsed = 'a1'
        }
    }
    const srcRange = bk.Range(srcAddr)
    /* 公式原文：还原后要按「公式是否一字不差」核对，不能拿算出来的值比公式 */
    let srcForms = null
    try { srcForms = readMatrix(bk, srcRange, srcBox, 'formula', sRows) } catch { srcForms = null }

    /* 还原前的现状：还原之后要能说出「刚才那几格被改回去了」 */
    let before = null
    try { before = readMatrix(t.ws, dstRange, tb, 'value', tb.rows) } catch { before = null }

    let copied = false
    let copyError = null
    try {
        srcRange.Copy(dstRange)
        copied = true
    } catch (e) {
        copyError = String(e?.message || e)
    }
    try { app().CutCopyMode = false } catch { /* 部分版本没有这个属性 */ }
    if (!copied) {
        throw codedError('EBACKUP', `还原失败：${copyError}`, {
            hint: '目标区域可能被保护、或与合并单元格冲突。先用 read_format 看目标区有没有合并。'
        })
    }

    /* 回读核对：复制成功不等于写对了 */
    let verified = null
    try {
        const got = readMatrix(t.ws, dstRange, tb, 'value', tb.rows)
        let gotF = null
        try { gotF = readMatrix(t.ws, dstRange, tb, 'formula', tb.rows) } catch { gotF = null }
        let diff = 0
        let formulaChecked = 0
        const samples = []
        for (let i = 0; i < sRows; i++) {
            for (let j = 0; j < sCols; j++) {
                const ef = srcForms && srcForms[i] ? srcForms[i][j] : null
                const isFormula = typeof ef === 'string' && ef.trimStart().startsWith('=')
                let same
                let expected
                let actual
                if (isFormula && gotF) {
                    formulaChecked++
                    expected = ef
                    actual = gotF[i] ? gotF[i][j] : null
                    same = String(expected).replace(/\s+/g, '') === String(actual ?? '').replace(/\s+/g, '')
                } else {
                    expected = after && after[i] ? after[i][j] : null
                    actual = got[i] ? got[i][j] : null
                    same = (typeof expected === 'number' || typeof actual === 'number')
                        ? Number(expected) === Number(actual)
                        : String(expected ?? '').trim() === String(actual ?? '').trim()
                }
                if (!same && diff < 5) {
                    samples.push({ cell: cellRef(tb.row1 + i, tb.col1 + j), expected: expected ?? null, actual: actual ?? null })
                }
                if (!same) diff++
            }
        }
        verified = {
            ok: diff === 0,
            checked: sRows * sCols,
            ...(formulaChecked ? { formulaChecked } : {}),
            ...(diff ? {
                mismatches: diff,
                samples,
                note: '备份里的内容和还原后读回来的不一致。公式格比的是公式原文（不是算出来的值），' +
                    '所以出现差异说明复制过程改了引用，请手工核对 samples 这几格。'
            } : {})
        }
    } catch { verified = null }

    /* 还原前被改动的格数：只做统计，不阻断 */
    let changedBack = 0
    if (before && after) {
        let beforeF = null
        try { beforeF = readMatrix(t.ws, dstRange, tb, 'formula', tb.rows) } catch { beforeF = null }
        for (let i = 0; i < sRows; i++) {
            for (let j = 0; j < sCols; j++) {
                /* 公式格按公式原文比：算出来的值可能还没重算，拿值比会虚报「全变了」 */
                const bf = beforeF && beforeF[i] ? beforeF[i][j] : null
                const af = srcForms && srcForms[i] ? srcForms[i][j] : null
                const bIsF = typeof bf === 'string' && bf.trimStart().startsWith('=')
                const aIsF = typeof af === 'string' && af.trimStart().startsWith('=')
                const b0 = bIsF ? bf : (before[i] ? before[i][j] : null)
                const a0 = aIsF ? af : (after[i] ? after[i][j] : null)
                const same = (typeof b0 === 'number' || typeof a0 === 'number')
                    ? Number(b0) === Number(a0)
                    : String(b0 ?? '').trim() === String(a0 ?? '').trim()
                if (!same) changedBack++
            }
        }
    }

    return {
        restored: { sheet: t.sheetName, address: to, rows: sRows, cols: sCols, cells: sRows * sCols },
        from: { backup: name, address: srcAddr, layout: layoutUsed },
        ...(changedBack ? { changedBack, changedBackNote: `${changedBack} 格与备份不同，已改回备份里的值` } : { changedBack: 0, changedBackNote: '目标区与备份本来就一致，这次还原没有实际改动' }),
        ...(verified ? { verify: verified } : {}),
        ...(toExplicit ? {} : { addressFrom: 'registry' }),
        ...(layoutUsed === 'a1' ? {
            layoutNote: '这份备份是「从 A1 起」的旧版摆法，还原到别的地址时公式里的相对引用会被 WPS 按位移调整 —— ' +
                '还原后请用 read_range({formula:true}) 核对公式。'
        } : {}),
        note: `已把「${name}」的 ${srcAddr} 写回 ${to}。备份表仍在，确认无误后用 cleanup_backups({keep:0,dryRun:false}) 清掉。`
    }
}


/**
 * 判断一块区域里有没有内容（用于决定「目标区要不要先备份」）。
 * 读不到时按「有内容」处理 —— 多备份一次远好过覆盖掉别人的数据。
 */
export function boxHasContent(ws, b) {
    try {
        const rg = ws.Range(boxAddr(b))
        const vals = readMatrix(ws, rg, b, 'value', b.rows)
        for (const row of vals) {
            for (const v of row) {
                if (!isBlankValue(v)) return true
            }
        }
        // 未重算或纯公式格的 Value2 可能为空，需同时检查公式文本，避免跳过备份
        const fvals = readMatrix(ws, rg, b, 'formula', b.rows)
        for (const row of fvals) {
            for (const v of row) {
                if (!isBlankValue(v)) return true
            }
        }
        return false
    } catch {
        return true
    }
}


/**
 * 把排序键规范化为工作表绝对列号。
 *
 * 接受三种写法，模型不用记约定：
 *   - 数字 1..N：区域内相对列序号（1 = 区域第一列）
 *   - 字母 "B"：工作表绝对列
 *   - 字符串 "2"：同数字
 */
export function resolveSortColumn(b, spec, ws, header) {
    if (spec === undefined || spec === null || spec === '') return b.col1
    if (typeof spec === 'number' && Number.isFinite(spec)) return b.col1 + Math.max(0, spec - 1)

    const s = String(spec).trim()
    if (/^[A-Za-z]+$/.test(s)) return colToNum(s.toUpperCase())
    if (/^\d+$/.test(s)) return b.col1 + Number(s) - 1
    /*
     * 再认「表头名」。
     * `column:"人数"` 是最自然的写法（用户和模型都这么说），以前直接报
     * 「可用 1、2 或 B、C」—— 于是要先读一遍表头、数出是第几列，白花一轮。
     * header:false 时不猜（首行本身是数据，同名字段可能是值）。
     */
    if (header && ws) {
        try {
            const hb = { row1: b.row1, col1: b.col1, row2: b.row1, col2: b.col2, rows: 1, cols: b.cols }
            const hr = (readMatrix(ws, ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(b.row1, b.col2)}`), hb, 'value', 1)[0] || [])
            const idx = hr.findIndex((h) => String(h === null || h === undefined ? '' : h).trim() === s)
            if (idx >= 0) return b.col1 + idx
        } catch { /* 读不到表头就按错误处理 */ }
    }
    throw new Error(`无法识别的排序列：${spec}（可用表头名如「人数」，或 1、2、B）`)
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
            throw codedError('EARGS', '排序需要指定列表头：column="C" 或 keys=[{column:3,order:"desc"}]')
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
            let d
            if (na !== null && nb !== null) d = na - nb
            else d = String(va).localeCompare(String(vb), 'zh-Hans-CN')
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
    const dr = ds.Range(dstAddr)
    if (!dr) throw new Error(`无法定位目标区域：${to}`)

    let size = null
    if (opt.onlyValues) {
        const b = rangeBounds(src.r)
        const matrix = readMatrix(src.ws, src.r, b, 'value', b.rows)
        // 目标必须按源尺寸展开再写。
        // 早期直接 dr.Value2 = matrix，而 dr 只是「左上角那一格」——
        // 4978 行 × 8 列只写进 A1 一格，调用方还以为复制成功了。
        const target = (b.rows === 1 && b.cols === 1)
            ? dr
            : ds.Range(`${cellRef(dr.Row, dr.Column)}:${cellRef(dr.Row + b.rows - 1, dr.Column + b.cols - 1)}`)
        target.Value2 = matrix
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
 * 自适应行高或列宽。
 * @param {string} target 区域
 * @param {object} [opt]
 * @param {'col'|'row'|'both'} [opt.axis] 默认 col
 */
export function autoFit(target, opt = {}) {
    const { r, addr, sheetName: sn, book } = range(target)
    const axis = String(opt.axis || 'col').toLowerCase()
    if (axis.startsWith('row')) {
        r.EntireRow.AutoFit()
    } else if (axis === 'both' || axis === 'all') {
        r.EntireColumn.AutoFit()
        r.EntireRow.AutoFit()
    } else {
        r.EntireColumn.AutoFit()
    }
    return { sheet: sn, ...(book ? { book } : {}), address: addr, axis }
}


/**
 * 冻结窗格 / 取消冻结。
 *
 * @param {string} target "row" 冻结首行、"col" 冻结首列、"both" 两者、
 *                        "none" 取消，或具体单元格地址（如 "B2" = 冻结第 1 行与第 1 列）
 * @param {string} [sheetRef] 目标工作表名；地址里带 "表名!" 时可省略
 */
export function freezePanes(target = 'row', sheetRef, opt = {}) {
    const A = app()
    const win = A.ActiveWindow
    if (!win) throw new Error('当前窗口不可用，无法冻结窗格')

    const raw = String(target ?? '').trim()
    const low = raw.toLowerCase()

    // 先解除已有冻结，再按需要设置，避免叠加出错
    try { win.FreezePanes = false } catch { /* ignore */ }

    if (!raw || low === 'none' || low === 'off' || low === '取消') {
        try {
            win.SplitRow = 0
            win.SplitColumn = 0
        } catch { /* ignore */ }
        return { frozen: false }
    }

    let addr = raw
    if (low === 'row' || low === '首行') addr = 'A2'
    else if (low === 'col' || low === '首列') addr = 'B1'
    else if (low === 'both' || low === '行列') addr = 'B2'
    else if (!/^[A-Za-z]+\d+(?::[A-Za-z]+\d+)?$/.test(addr.trim())) {
        throw new Error(
            `无法识别的冻结目标：${raw}。` +
            `可用 row（冻结首行）/ col（首列）/ both / none，或单元格地址如 B2。`
        )
    }

    const t = parseTarget(addr, sheetRef)
    /*
     * 跨簿冻结：先按 book 定位，再让那张表 Activate。
     * 冻结是窗口级属性，只能作用于前台表 —— 所以跨簿冻结必然会把视图切到那本簿。
     * 这是必要副作用，必须在返回里说出来（否则用户以为还停在原来的文件上）。
     */
    const fb = opt.book ? bookByName(opt.book) : null
    /* 必须在 Activate 之前判断：切过去之后 workbook() 就已经是目标簿了 */
    const switchedBook = !!fb && bookKey(fb) !== bookKey(workbook())
    /* 跨簿时必须先激活那本簿，再激活表：只 Activate 表不会把簿切到前台 */
    if (fb) { try { fb.Activate() } catch { /* 下面统一校验 */ } }
    const ws = fb ? sheetIn(fb, t.sheetName || sheetRef) : sheet(t.sheetName || sheetRef)
    const wantName = sheetName(ws)
    const targetBook = bookLabel(fb || bookOfSheet(ws))

    // 冻结作用于「当前窗口显示的那张表」，所以必须先真正切过去。
    // 早期 Activate() 失败被吞掉，结果 FreezePanes 冻在了别的表上
    // （真机现象：冻结跑到了刚新建的 __空表对照__ 上）。
    try { ws.Activate() } catch { /* 下面统一校验 */ }

    let activeName = ''
    try { activeName = sheetName(fb ? fb.ActiveSheet : workbook().ActiveSheet) } catch { activeName = '' }
    if (activeName && activeName !== wantName) {
        throw new Error(
            `无法切换到工作表「${wantName}」（当前活动表是「${activeName}」），` +
            `此时冻结会冻错表。请先手动切到该表，或改用「${wantName}!B2」形式指定。`
        )
    }

    const b = rangeBounds(ws.Range(t.addr || 'A1'))

    try {
        win.SplitRow = b.row1 > 1 ? b.row1 - 1 : 0
        win.SplitColumn = b.col1 > 1 ? b.col1 - 1 : 0
        win.FreezePanes = true
    } catch (err) {
        throw new Error(`冻结窗格失败：${String(err?.message || err)}`)
    }

    return {
        frozen: true,
        sheet: wantName,
        ...(targetBook ? { book: targetBook } : {}),
        ...(switchedBook ? {
            switchedBook: true,
            switchedNote: `冻结需要把「${targetBook}」切到前台，当前活动簿已变成它。`
        } : {}),
        splitRow: win.SplitRow,
        splitColumn: win.SplitColumn,
        address: t.addr || 'A1'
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
    if (!needle) throw new Error('要找的内容不能为空')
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

/** 边框线型（xlContinuous=1, xlDash=4, xlDot=-4118, xlDouble=-4119）。 */
export const LINE_STYLES = { thin: 1, medium: 1, thick: 1, dash: 4, dot: -4118, double: -4119 }

/** 边框粗细（xlThin=2, xlMedium=-4138, xlThick=4）。 */
export const LINE_WEIGHTS = { thin: 2, medium: -4138, thick: 4, dash: 2, dot: 2, double: 2 }

/** 条件格式样式落盘辅助。 */
function applyCondStyle(cond, s) {
    if (s.bgColor !== undefined) cond.Interior.Color = toBgr(s.bgColor)
    if (s.color !== undefined) cond.Font.Color = toBgr(s.color)
    if (s.bold !== undefined) cond.Font.Bold = !!s.bold
}

/** 条件格式比较符（xlCellValue 系列）。 */
export const CF_OPERATORS = {
    greater: 5, greaterthan: 5,
    less: 6, lessthan: 6,
    between: 1, notbetween: 2,
    equal: 3, notequal: 4,
    greaterequal: 7, lessequal: 8
}

/** 给区域加边框。 */
export function applyBorder(r, spec) {
    const s = spec === true ? {} : (spec || {})
    const name = String(s.style || 'thin').toLowerCase()
    const lineStyle = LINE_STYLES[name]
    if (!lineStyle) {
        throw new Error(`不支持的边框样式：${s.style}（可用 thin / medium / thick / dash / dot / double）`)
    }
    try {
        r.Borders.LineStyle = lineStyle
        r.Borders.Weight = LINE_WEIGHTS[name] ?? 2
        if (s.color !== undefined) r.Borders.Color = toBgr(s.color)
    } catch (err) {
        throw new Error(`设置边框失败：${String(err?.message || err)}`)
    }
    return name
}

/** 给区域加条件格式。 */
export function applyConditional(r, spec) {
    if (String(spec) === 'clear') {
        try { r.FormatConditions.Delete() } catch { /* 本来就没有 */ }
        return 0
    }
    const list = Array.isArray(spec) ? spec : [spec]
    let added = 0
    for (const s of list) {
        const type = String(s.type || 'greater').toLowerCase().replace(/[^a-z]/g, '')
        if (type === 'formula' || type === 'expression') {
            if (!s.formula) {
                throw new Error(
                    `条件格式 type=formula 需要 formula 字段（相对引用，如 "$G2<2.5"）。` +
                    `作用于整行时区域写 A2:H5000、公式写 $G2<2.5（列绝对、行相对）。`
                )
            }
            applyCondStyle(r.FormatConditions.Add(2, undefined, s.formula), s)
            added++
            continue
        }
        const op = CF_OPERATORS[type]
        if (!op) {
            throw new Error(
                `不支持的条件类型：${s.type}。可用 greater / less / between / equal / notEqual / ` +
                `greaterEqual / lessEqual（配 value，between 还需 value2），` +
                `或 formula（配 formula，如 "$G2<2.5"，用于整行染色）`
            )
        }
        applyCondStyle(r.FormatConditions.Add(1, op, s.value, s.value2), s)
        added++
    }
    return added
}
