/**
 * link.js —— 语义化跨表联动公式生成器（link_formulas）
 *
 * 彻底消除小模型手写联动公式的 4 大高频错误：
 *   1. 行号偏移（误引表头/权重/空行得 0 或拉低 MIN，或漏引末行触发 WPS 绿三角）
 *   2. 宽表数错列字母（如把 AG「平时总成绩」数成 AF「平时互动成绩」）
 *   3. 跨表表名漏单引号 / 相对引用漂移
 *   4. 目标表留出空白行间隙（A1 表头后 A2:A7 空着从 A8 起填）
 *
 * 三种模式：
 *   - columns : 按列名跨表直引整列（默认空值安全 =IF(源="","",源)）
 *   - metrics : 按指标清单生成汇总公式（avg/sum/max/min/count/counta/median/countif/sumif/avgif/ratio）
 *   - lookup  : 按主键跨表精确匹配拉列（=IFERROR(INDEX(...,MATCH(...,0)),"")）
 */

import {
    app, assertWritable, attachBook, bookByName, bookLabel, cellAt, cellRef, codedError,
    colToNum, detectSheetStructure, hasSheet, isBlankValue, numToCol, parseTarget,
    rangeBounds, readMatrix, sheetIn, sheetName, sheetNames,
    sheetOrCreateIn, sheetRefName, usedBounds, workbook
} from './base.js'
import { probeFormulaHealth } from './formula.js'
import { setCellFormulaSmart } from './backup.js'
import { autoFit, format } from './format.js'

const COL_LETTERS_RE = /^[A-Z]{1,3}$/i

function resolveSourceSheetAndStruct(opt = {}) {
    const rawSrc = String(opt.source || '').trim()
    if (!rawSrc) {
        throw codedError('EARGS', 'link_formulas 缺少 source 参数（源工作表名或区域，如 "Sheet1" 或 "Sheet1!A1:AG28"）')
    }
    const parsed = parseTarget(rawSrc, '')
    const srcBookName = opt.sourceBook || opt.book || parsed.book || ''
    const srcWb = srcBookName ? bookByName(srcBookName) : workbook()
    const srcSheetName = parsed.sheetName || (!parsed.addr.includes(':') && !/^[A-Z]+\d+$/i.test(parsed.addr) ? parsed.addr : '') || sheetName(srcWb.ActiveSheet)
    let srcWs
    try {
        srcWs = sheetIn(srcWb, srcSheetName)
    } catch (e) {
        const avail = (() => { try { return sheetNames(srcWb).join('、') } catch { return '' } })()
        throw codedError('ENOSHEET', `源工作表不存在：「${srcSheetName}」。可用工作表：${avail}`)
    }
    const realName = sheetName(srcWs)
    const ub = usedBounds(srcWs)
    const st = detectSheetStructure(srcWs, ub)

    // 允许显式传入区域/行号覆盖自动探测
    let addrBounds = null
    if (parsed.addr && parsed.addr.includes(':')) {
        try { addrBounds = rangeBounds(srcWs.Range(parsed.addr)) } catch { addrBounds = null }
    }
    const headerRow = Number.isInteger(opt.headerRow) && opt.headerRow >= 1
        ? opt.headerRow
        : (st.headerRow || 1)
    const dataStartRow = Number.isInteger(opt.dataStartRow) && opt.dataStartRow >= 1
        ? opt.dataStartRow
        : Math.max(headerRow + 1, addrBounds && addrBounds.row1 > headerRow ? addrBounds.row1 : st.dataStartRow)
    const dataEndRow = Number.isInteger(opt.dataEndRow) && opt.dataEndRow >= dataStartRow
        ? opt.dataEndRow
        : (addrBounds ? Math.max(dataStartRow, addrBounds.row2) : st.dataEndRow)

    // 显式覆写 headerRow 时重建列清单，避免沿用旧表头行上的列名
    let resolvedSt = st
    if (Number.isInteger(opt.headerRow) && opt.headerRow >= 1 && opt.headerRow !== st.headerRow && st.box) {
        try {
            const hb = { row1: headerRow, col1: st.box.col1, row2: headerRow, col2: st.box.col2, rows: 1, cols: st.box.cols }
            const hRow = (readMatrix(srcWs, srcWs.Range(`${cellRef(headerRow, st.box.col1)}:${cellRef(headerRow, st.box.col2)}`), hb, 'value', 1)[0] || [])
            const rebuilt = []
            for (let j = 0; j < hb.cols; j++) {
                const nm = String(hRow[j] ?? '').trim()
                rebuilt.push({ colIndex: hb.col1 + j, colLetter: numToCol(hb.col1 + j), name: nm, fullName: nm })
            }
            resolvedSt = { ...st, headerRow, dataStartRow, dataEndRow, columns: rebuilt }
        } catch { /* 读不到则沿用原结构 */ }
    }

    const prefixBook = srcBookName && !sameBookSafe(srcWb, workbook()) ? `[${bookLabel(srcWb)}]` : ''
    const refSheet = sheetRefName(`${prefixBook}${realName}`)
    return { srcWb, srcWs, realName, refSheet, st: resolvedSt, headerRow, dataStartRow, dataEndRow }
}

function sameBookSafe(a, b) {
    try { return bookLabel(a) === bookLabel(b) } catch { return a === b }
}

function availableColHint(columns) {
    return (columns || [])
        .filter((c) => c.name)
        .slice(0, 24)
        .map((c) => `${c.colLetter}:${c.name}`)
        .join('、')
}

function resolveColumn(spec, columns, srcName) {
    const raw = String(spec ?? '').trim()
    if (!raw) {
        throw codedError('EARGS', `列名不能为空。表「${srcName}」可用列：${availableColHint(columns)}`)
    }
    // 1) 列名精确匹配（优先于裸列字母，防止极短中文名撞车）
    const exact = columns.find((c) => c.name === raw || c.fullName === raw)
    if (exact) return exact

    // 2) 去空格/标点归一化匹配
    const norm = (s) => String(s || '').replace(/[\s()（）:：/]/g, '').toLowerCase()
    const nRaw = norm(raw)
    const byNorm = columns.find((c) => c.name && (norm(c.name) === nRaw || norm(c.fullName) === nRaw))
    if (byNorm) return byNorm

    // 3) 显式列字母（仅当确实像列字母如 "A" / "AG"）
    if (COL_LETTERS_RE.test(raw)) {
        const colNum = colToNum(raw.toUpperCase())
        const existing = columns.find((c) => c.col === colNum)
        if (existing) return existing
        return { col: colNum, colLetter: raw.toUpperCase(), name: raw.toUpperCase(), fullName: raw.toUpperCase() }
    }

    // 4) 唯一包含匹配
    const partials = columns.filter((c) => c.name && (norm(c.name).includes(nRaw) || (nRaw.length >= 2 && norm(c.fullName).includes(nRaw))))
    if (partials.length === 1) return partials[0]
    if (partials.length > 1) {
        throw codedError('EARGS',
            `表「${srcName}」中匹配「${raw}」的列不唯一：${partials.map((c) => `${c.colLetter}:${c.name}`).join('、')}。请指定更精确的列名或列字母。`)
    }

    throw codedError('EARGS',
        `在表「${srcName}」中找不到列「${raw}」。可用列：${availableColHint(columns)}`)
}

function resolveTarget(opt = {}) {
    const rawTarget = String(opt.target || '').trim()
    if (!rawTarget) {
        throw codedError('EARGS', 'link_formulas 缺少 target 参数（目标表左上角地址，如 "图表汇总!A1"）')
    }
    const parsed = parseTarget(rawTarget, sheetName(workbook().ActiveSheet))
    const dstWb = parsed.book ? bookByName(parsed.book) : workbook()
    const dstSheetName = parsed.sheetName || sheetName(dstWb.ActiveSheet)
    const existed = hasSheet(dstWb, dstSheetName)
    const addr = parsed.addr || 'A1'
    if (opt.dryRun === true) {
        let dstWs = null
        let startRow = 1
        let startCol = 1
        if (existed) {
            dstWs = sheetIn(dstWb, dstSheetName)
            try {
                const topLeft = dstWs.Range(addr)
                startRow = Number(topLeft.Row) || 1
                startCol = Number(topLeft.Column) || 1
            } catch { /* fallback A1 */ }
        } else {
            const mA = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})/.exec(addr)
            if (mA) {
                startCol = colToNum(mA[1].toUpperCase())
                startRow = Number(mA[2])
            }
        }
        return { dstWb, dstWs, dstName: dstSheetName, startRow, startCol, existed }
    }
    const createSheet = opt.createSheet !== false
    const dstWs = sheetOrCreateIn(dstWb, dstSheetName, createSheet)
    assertWritable(dstWb, dstWs)
    const topLeft = dstWs.Range(addr)
    const startRow = Number(topLeft.Row) || 1
    const startCol = Number(topLeft.Column) || 1
    return { dstWb, dstWs, dstName: sheetName(dstWs), startRow, startCol, existed }
}

function formatCriteriaLiteral(v) {
    if (typeof v === 'number' && Number.isFinite(v)) return String(v)
    const s = String(v ?? '')
    return `"${s.replace(/"/g, '""')}"`
}

function parseColRangeSpec(m, columns, srcName) {
    if (m.fromColumn && m.toColumn) {
        const c1 = resolveColumn(m.fromColumn, columns, srcName)
        const c2 = resolveColumn(m.toColumn, columns, srcName)
        const lo = Math.min(c1.col, c2.col)
        const hi = Math.max(c1.col, c2.col)
        return { col1: lo, col2: hi, letter1: numToCol(lo), letter2: numToCol(hi), label: `${c1.name || c1.colLetter}~${c2.name || c2.colLetter}` }
    }
    if (m.columnsRange) {
        const parts = String(m.columnsRange).split(':').map((x) => x.trim()).filter(Boolean)
        if (parts.length === 2) {
            const c1 = resolveColumn(parts[0], columns, srcName)
            const c2 = resolveColumn(parts[1], columns, srcName)
            const lo = Math.min(c1.col, c2.col)
            const hi = Math.max(c1.col, c2.col)
            return { col1: lo, col2: hi, letter1: numToCol(lo), letter2: numToCol(hi), label: `${numToCol(lo)}:${numToCol(hi)}` }
        }
    }
    const c = resolveColumn(m.column, columns, srcName)
    return { col1: c.col, col2: c.col, letter1: c.colLetter, letter2: c.colLetter, label: c.name || c.colLetter }
}

/**
 * 语义化跨表联动公式生成器。
 * @param {object} opt
 */
export function linkFormulas(opt = {}) {
    const mode = String(opt.mode || '').toLowerCase().trim()
    if (!['columns', 'metrics', 'lookup', 'group_metrics'].includes(mode)) {
        throw codedError('EARGS',
            `link_formulas 的 mode 必须是 "columns"、"metrics"、"lookup" 或 "group_metrics"（收到 "${opt.mode || ''}"）`)
    }

    const src = resolveSourceSheetAndStruct(opt)
    const dst = resolveTarget(opt)
    const { dataStartRow, dataEndRow, st, realName } = src
    // refSheet 必须相对于目标工作簿 dst.dstWb 判断是否需要 [srcBook] 前缀，而不是相对于活动簿
    const prefixBook = !sameBookSafe(src.srcWb, dst.dstWb) ? `[${bookLabel(src.srcWb)}]` : ''
    const refSheet = sheetRefName(`${prefixBook}${realName}`)
    const rowCount = Math.max(0, dataEndRow - dataStartRow + 1)
    if (rowCount <= 0) {
        throw codedError('ENOENT', `源表「${realName}」在探测区间第 ${dataStartRow}~${dataEndRow} 行没有有效数据`)
    }

    if (mode === 'columns') {
        const colSpecs = Array.isArray(opt.columns) ? opt.columns : []
        if (!colSpecs.length) {
            throw codedError('EARGS', 'mode:"columns" 必须指定 columns 数组（列名或列字母，如 ["姓名","平时总成绩"]）')
        }
        const resolved = colSpecs.map((s) => resolveColumn(s, st.columns, realName))
        const includeHeader = opt.includeHeader !== false
        const blankSafe = opt.blankSafe !== false
        const headerRowOut = includeHeader ? resolved.map((c) => c.name || c.colLetter) : null

        const formulaStartRow = includeHeader ? dst.startRow + 1 : dst.startRow
        const formulaEndRow = formulaStartRow + rowCount - 1
        const endCol = dst.startCol + resolved.length - 1

        if (headerRowOut) {
            const hAddr = `${cellRef(dst.startRow, dst.startCol)}:${cellRef(dst.startRow, endCol)}`
            dst.dstWs.Range(hAddr).Value2 = headerRowOut.length === 1 ? headerRowOut[0] : [headerRowOut]
        }

        const fMatrix = []
        for (let rIdx = 0; rIdx < rowCount; rIdx++) {
            const srcRow = dataStartRow + rIdx
            fMatrix.push(resolved.map((c) => {
                const ref = `${refSheet}!${c.colLetter}${srcRow}`
                return blankSafe ? `=IF(${ref}="","",${ref})` : `=${ref}`
            }))
        }

        const fBox = { row1: formulaStartRow, col1: dst.startCol, row2: formulaEndRow, col2: endCol, rows: rowCount, cols: resolved.length }
        const fAddr = `${cellRef(fBox.row1, fBox.col1)}:${cellRef(fBox.row2, fBox.col2)}`
        const fRange = dst.dstWs.Range(fAddr)
        if (fBox.rows === 1 && fBox.cols === 1) {
            setCellFormulaSmart(fRange, fMatrix[0][0])
        } else {
            try { fRange.Formula = fMatrix } catch {
                for (let i = 0; i < fMatrix.length; i++) {
                    for (let j = 0; j < fMatrix[i].length; j++) {
                        setCellFormulaSmart(cellAt(dst.dstWs, formulaStartRow + i, dst.startCol + j), fMatrix[i][j])
                    }
                }
            }
        }
        try { app().Calculate() } catch { /* ignore */ }
        const health = probeFormulaHealth(dst.dstWs, fBox, rowCount)

        const fullAddr = `${cellRef(dst.startRow, dst.startCol)}:${cellRef(formulaEndRow, endCol)}`
        if (opt.autoFit !== false) {
            try { autoFit(attachBook(`${dst.dstName}!${fullAddr}`, bookLabel(dst.dstWb)), { axis: 'col' }) } catch { /* ignore */ }
        }
        const preview = readMatrix(dst.dstWs, dst.dstWs.Range(fullAddr), {
            row1: dst.startRow, col1: dst.startCol, row2: Math.min(formulaEndRow, dst.startRow + 4), col2: endCol,
            rows: Math.min(5, formulaEndRow - dst.startRow + 1), cols: resolved.length
        }, 'value', 5)

        return {
            mode: 'columns',
            source: realName,
            target: `${dst.dstName}!${fullAddr}`,
            resolvedRange: fullAddr,
            rowSpan: [dataStartRow, dataEndRow],
            rowCount,
            columnMapping: resolved.map((c, idx) => ({
                targetCol: numToCol(dst.startCol + idx),
                sourceRef: `${realName}!${c.colLetter}`,
                header: c.name || c.colLetter
            })),
            formulasWritten: rowCount * resolved.length,
            preview,
            ...(health.settled ? { settled: health.settled } : {}),
            ...(health.warnings.length ? { warning: health.warnings.join('；') } : {})
        }
    }

    if (mode === 'metrics') {
        const metrics = Array.isArray(opt.metrics) ? opt.metrics : []
        if (!metrics.length) {
            throw codedError('EARGS', 'mode:"metrics" 必须指定 metrics 数组（如 [{label:"平均平时总成绩", fn:"avg", column:"平时总成绩", round:1}]）')
        }
        const headers = opt.headers === false
            ? null
            : (Array.isArray(opt.headers) && opt.headers.length >= 2 ? [String(opt.headers[0]), String(opt.headers[1])] : ['项目', '数值'])
        const headerRowCount = headers ? 1 : 0
        if (headers) {
            dst.dstWs.Range(`${cellRef(dst.startRow, dst.startCol)}:${cellRef(dst.startRow, dst.startCol + 1)}`).Value2 = [headers]
        }

        const labelRowMap = new Map()
        const items = []
        const fStartRow = dst.startRow + headerRowCount
        const labelCol = dst.startCol
        const valCol = dst.startCol + 1

        // 预先登记每个指标标签对应的结果单元格地址（供 ratio 引用 numeratorLabel/denominatorLabel）
        metrics.forEach((m, i) => {
            const lbl = String(m.label || '').trim()
            if (lbl) labelRowMap.set(lbl, cellRef(fStartRow + i, valCol))
        })

        for (let i = 0; i < metrics.length; i++) {
            const m = metrics[i] || {}
            const rNum = fStartRow + i
            const lbl = String(m.label || m.column || `指标${i + 1}`).trim()
            const fn = String(m.fn || 'avg').toLowerCase().trim()
            let expr = ''

            if (fn === 'ratio') {
                const numCell = m.numeratorLabel ? labelRowMap.get(String(m.numeratorLabel).trim()) : m.numeratorCell
                const denCell = m.denominatorLabel ? labelRowMap.get(String(m.denominatorLabel).trim()) : m.denominatorCell
                if (numCell && denCell) {
                    expr = `IFERROR(${numCell}/${denCell},0)`
                } else {
                    const cr = parseColRangeSpec(m, st.columns, realName)
                    const rng = `${refSheet}!$${cr.letter1}$${dataStartRow}:$${cr.letter2}$${dataEndRow}`
                    const crit = formatCriteriaLiteral(m.criteria)
                    const denom = m.denominatorCriteria !== undefined
                        ? `COUNTIF(${rng},${formatCriteriaLiteral(m.denominatorCriteria)})`
                        : `COUNTA(${rng})`
                    expr = `IFERROR(COUNTIF(${rng},${crit})/${denom},0)`
                }
            } else {
                const cr = parseColRangeSpec(m, st.columns, realName)
                const rng = `${refSheet}!$${cr.letter1}$${dataStartRow}:$${cr.letter2}$${dataEndRow}`
                if (fn === 'avg' || fn === 'average') expr = `AVERAGE(${rng})`
                else if (fn === 'sum') expr = `SUM(${rng})`
                else if (fn === 'max') expr = `MAX(${rng})`
                else if (fn === 'min') expr = `MIN(${rng})`
                else if (fn === 'count') expr = `COUNT(${rng})`
                else if (fn === 'counta') expr = `COUNTA(${rng})`
                else if (fn === 'median') expr = `MEDIAN(${rng})`
                else if (fn === 'countif') {
                    if (m.criteria === undefined) throw codedError('EARGS', `指标「${lbl}」的 countif 必须指定 criteria（如 "√" 或 ">=60"）`)
                    expr = `COUNTIF(${rng},${formatCriteriaLiteral(m.criteria)})`
                } else if (fn === 'sumif' || fn === 'avgif' || fn === 'averageif') {
                    if (m.criteria === undefined) throw codedError('EARGS', `指标「${lbl}」的 ${fn} 必须指定 criteria`)
                    const excelFn = fn === 'sumif' ? 'SUMIF' : 'AVERAGEIF'
                    if (m.sumColumn) {
                        const sc = resolveColumn(m.sumColumn, st.columns, realName)
                        const sRng = `${refSheet}!$${sc.colLetter}$${dataStartRow}:$${sc.colLetter}$${dataEndRow}`
                        expr = `${excelFn}(${rng},${formatCriteriaLiteral(m.criteria)},${sRng})`
                    } else {
                        expr = `${excelFn}(${rng},${formatCriteriaLiteral(m.criteria)})`
                    }
                } else {
                    throw codedError('EARGS', `指标「${lbl}」不支持的 fn="${m.fn}"（可选 avg/sum/max/min/count/counta/median/countif/sumif/avgif/ratio）`)
                }
            }

            if (Number.isInteger(m.round) && m.round >= 0 && m.round <= 6) {
                expr = `ROUND(${expr},${m.round})`
            }
            const formula = `=${expr}`
            cellAt(dst.dstWs, rNum, labelCol).Value2 = lbl
            setCellFormulaSmart(cellAt(dst.dstWs, rNum, valCol), formula)
            const fmtStr = m.numberFormat || (fn === 'ratio' ? '0.0%' : '')
            if (fmtStr) {
                try { format(attachBook(`${dst.dstName}!${cellRef(rNum, valCol)}`, bookLabel(dst.dstWb)), { numberFormat: fmtStr }) } catch { /* ignore */ }
            }
            items.push({ label: lbl, cell: cellRef(rNum, valCol), formula, value: null })
        }

        try { app().Calculate() } catch { /* ignore */ }
        const fBox = { row1: fStartRow, col1: valCol, row2: fStartRow + metrics.length - 1, col2: valCol, rows: metrics.length, cols: 1 }
        const health = probeFormulaHealth(dst.dstWs, fBox, metrics.length)
        for (let i = 0; i < items.length; i++) {
            try { items[i].value = cellAt(dst.dstWs, fStartRow + i, valCol).Value2 ?? null } catch { /* ignore */ }
        }
        const fullAddr = `${cellRef(dst.startRow, labelCol)}:${cellRef(fStartRow + metrics.length - 1, valCol)}`
        if (opt.autoFit !== false) {
            try { autoFit(attachBook(`${dst.dstName}!${fullAddr}`, bookLabel(dst.dstWb)), { axis: 'col' }) } catch { /* ignore */ }
        }
        return {
            mode: 'metrics',
            source: realName,
            target: `${dst.dstName}!${fullAddr}`,
            rowSpan: [dataStartRow, dataEndRow],
            rowCount,
            formulasWritten: metrics.length,
            items,
            ...(health.settled ? { settled: health.settled } : {}),
            ...(health.warnings.length ? { warning: health.warnings.join('；') } : {})
        }
    }

    if (mode === 'group_metrics') {
        const groupSpec = opt.groupBy || opt.keyColumn
        if (!groupSpec) {
            throw codedError('EARGS', 'mode:"group_metrics" 必须指定 groupBy 分组列名（如 "专业"）')
        }
        const groupCol = resolveColumn(groupSpec, st.columns, realName)
        const includeHeader = opt.includeHeader !== false
        const includeTotal = opt.includeTotal !== false
        const rawMetrics = Array.isArray(opt.metrics) && opt.metrics.length
            ? opt.metrics
            : [{ label: '行数', fn: 'count' }]

        // 1) 扫描源表分组键并统计频次
        const kBox = { row1: dataStartRow, col1: groupCol.col, row2: dataEndRow, col2: groupCol.col, rows: rowCount, cols: 1 }
        const kVals = readMatrix(src.srcWs, src.srcWs.Range(`${cellRef(kBox.row1, kBox.col1)}:${cellRef(kBox.row2, kBox.col2)}`), kBox, 'value', rowCount)
        const freq = new Map()
        for (const rRow of kVals) {
            const raw = rRow ? rRow[0] : null
            if (isBlankValue(raw)) continue
            const key = String(raw).trim()
            if (!key) continue
            freq.set(key, (freq.get(key) || 0) + 1)
        }
        const entries = [...freq.entries()]
        const sortBy = String(opt.sortBy || 'count').toLowerCase()
        const sortDir = String(opt.sortDir || (sortBy === 'key' ? 'asc' : 'desc')).toLowerCase()
        entries.sort((a, b) => {
            const d = sortBy === 'key'
                ? a[0].localeCompare(b[0], 'zh-Hans-CN')
                : (a[1] - b[1]) || a[0].localeCompare(b[0], 'zh-Hans-CN')
            return sortDir.startsWith('asc') ? d : -d
        })
        const sourceKeys = entries.map(([k]) => k)
        if (!sourceKeys.length) {
            throw codedError('ENODATA', `源表「${realName}」分组列「${groupCol.name || groupCol.colLetter}」在第 ${dataStartRow}~${dataEndRow} 行没有非空键`)
        }

        // 2) 键列漂移检测：若目标表已存在，对比目标键列与源表当前唯一键集合
        const prevTargetKeys = []
        let prevBottomRow = 0
        if (dst.existed && dst.dstWs) {
            try {
                const ub = usedBounds(dst.dstWs)
                prevBottomRow = ub.row2 || 0
                const tStart = dst.startRow + (includeHeader ? 1 : 0)
                if (prevBottomRow >= tStart) {
                    const tRows = prevBottomRow - tStart + 1
                    const tBox = { row1: tStart, col1: dst.startCol, row2: prevBottomRow, col2: dst.startCol, rows: tRows, cols: 1 }
                    const tVals = readMatrix(dst.dstWs, dst.dstWs.Range(`${cellRef(tStart, dst.startCol)}:${cellRef(prevBottomRow, dst.startCol)}`), tBox, 'value', tRows)
                    for (const tr of tVals) {
                        const s = String((tr && tr[0]) ?? '').trim()
                        if (!s || /^(合计|总计|汇总)$/.test(s)) continue
                        if (!prevTargetKeys.includes(s)) prevTargetKeys.push(s)
                    }
                }
            } catch { /* ignore */ }
        }
        const prevSet = new Set(prevTargetKeys)
        const srcSet = new Set(sourceKeys)
        const missingInTarget = sourceKeys.filter((k) => !prevSet.has(k))
        const extraInTarget = prevTargetKeys.filter((k) => !srcSet.has(k))
        const keyDrift = {
            drifted: missingInTarget.length > 0 || extraInTarget.length > 0,
            sourceKeyCount: sourceKeys.length,
            previousTargetKeyCount: prevTargetKeys.length,
            missingInTarget,
            extraInTarget
        }

        if (opt.dryRun === true) {
            return {
                mode: 'group_metrics',
                dryRun: true,
                source: realName,
                groupBy: groupCol.name || groupCol.colLetter,
                target: `${dst.dstName}!${cellRef(dst.startRow, dst.startCol)}`,
                rowSpan: [dataStartRow, dataEndRow],
                sourceKeys,
                keyDrift,
                note: keyDrift.drifted
                    ? `检测到键列漂移：源表新增缺失 ${missingInTarget.length} 项${missingInTarget.length ? `（${missingInTarget.slice(0, 6).join('、')}）` : ''}，目标多余过期 ${extraInTarget.length} 项${extraInTarget.length ? `（${extraInTarget.slice(0, 6).join('、')}）` : ''}。去掉 dryRun:true 执行即可同步。`
                    : '源表与目标表分组键完全一致，无漂移。'
            }
        }

        // 3) 解析指标定义并写入表头 + 分组键 + 动态联动公式
        const srcKeyRng = `${refSheet}!$${groupCol.colLetter}$${dataStartRow}:$${groupCol.colLetter}$${dataEndRow}`
        const metricMeta = rawMetrics.map((m, i) => {
            const fn = String(m.fn || 'count').toLowerCase().trim()
            const needCol = fn !== 'count'
            const valCol = needCol ? resolveColumn(m.sumColumn || m.column, st.columns, realName) : null
            const condCol = (fn === 'countif' || fn === 'sumif' || fn === 'avgif' || fn === 'ratio')
                ? resolveColumn(m.column || m.criteriaColumn, st.columns, realName)
                : null
            const label = String(m.label || (valCol ? `${valCol.name || valCol.colLetter}(${fn})` : (fn === 'count' ? '人数' : `指标${i + 1}`))).trim()
            const srcValRng = valCol ? `${refSheet}!$${valCol.colLetter}$${dataStartRow}:$${valCol.colLetter}$${dataEndRow}` : ''
            const srcCondRng = condCol ? `${refSheet}!$${condCol.colLetter}$${dataStartRow}:$${condCol.colLetter}$${dataEndRow}` : ''
            const round = Number.isInteger(m.round) && m.round >= 0 && m.round <= 6 ? m.round : null
            const numberFormat = m.numberFormat || (fn === 'ratio' ? '0.0%' : '')
            return { fn, valCol, condCol, label, srcValRng, srcCondRng, criteria: m.criteria, round, numberFormat }
        })

        const totalCols = 1 + metricMeta.length
        const endCol = dst.startCol + totalCols - 1
        const fStartRow = includeHeader ? dst.startRow + 1 : dst.startRow
        const fEndRow = fStartRow + sourceKeys.length - 1
        const finalEndRow = includeTotal ? fEndRow + 1 : fEndRow
        const keyColLetter = numToCol(dst.startCol)

        if (includeHeader) {
            const hRow = [groupCol.name || groupCol.colLetter, ...metricMeta.map((m) => m.label)]
            dst.dstWs.Range(`${cellRef(dst.startRow, dst.startCol)}:${cellRef(dst.startRow, endCol)}`).Value2 = [hRow]
        }

        // 写入分组键列
        const keyColMat = sourceKeys.map((k) => [k])
        const keyDstRng = sourceKeys.length === 1
            ? dst.dstWs.Range(cellRef(fStartRow, dst.startCol))
            : dst.dstWs.Range(`${cellRef(fStartRow, dst.startCol)}:${cellRef(fEndRow, dst.startCol)}`)
        keyDstRng.Value2 = sourceKeys.length === 1 ? keyColMat[0][0] : keyColMat

        // 生成每组动态联动公式
        const fMatrix = []
        for (let ri = 0; ri < sourceKeys.length; ri++) {
            const rNum = fStartRow + ri
            const keyCell = `$${keyColLetter}${rNum}`
            fMatrix.push(metricMeta.map((m) => {
                let expr = ''
                if (m.fn === 'count') {
                    expr = `COUNTIF(${srcKeyRng},${keyCell})`
                } else if (m.fn === 'sum') {
                    expr = `SUMIF(${srcKeyRng},${keyCell},${m.srcValRng})`
                } else if (m.fn === 'avg') {
                    expr = `IFERROR(AVERAGEIF(${srcKeyRng},${keyCell},${m.srcValRng}),"")`
                } else if (m.fn === 'max') {
                    expr = `IFERROR(MAXIFS(${m.srcValRng},${srcKeyRng},${keyCell}),"")`
                } else if (m.fn === 'min') {
                    expr = `IFERROR(MINIFS(${m.srcValRng},${srcKeyRng},${keyCell}),"")`
                } else if (m.fn === 'countif') {
                    expr = `COUNTIFS(${srcKeyRng},${keyCell},${m.srcCondRng},${formatCriteriaLiteral(m.criteria)})`
                } else if (m.fn === 'sumif') {
                    expr = `SUMIFS(${m.srcValRng},${srcKeyRng},${keyCell},${m.srcCondRng},${formatCriteriaLiteral(m.criteria)})`
                } else if (m.fn === 'avgif') {
                    expr = `IFERROR(AVERAGEIFS(${m.srcValRng},${srcKeyRng},${keyCell},${m.srcCondRng},${formatCriteriaLiteral(m.criteria)}),"")`
                } else if (m.fn === 'ratio') {
                    expr = `IFERROR(COUNTIFS(${srcKeyRng},${keyCell},${m.srcCondRng},${formatCriteriaLiteral(m.criteria)})/COUNTIF(${srcKeyRng},${keyCell}),0)`
                } else {
                    throw codedError('EARGS', `group_metrics 指标「${m.label}」不支持的 fn="${m.fn}"（可选 count/sum/avg/max/min/countif/sumif/avgif/ratio）`)
                }
                if (m.round !== null) expr = `ROUND(${expr},${m.round})`
                return `=${expr}`
            }))
        }

        const fColStart = dst.startCol + 1
        const fBox = { row1: fStartRow, col1: fColStart, row2: fEndRow, col2: endCol, rows: sourceKeys.length, cols: metricMeta.length }
        const fRange = dst.dstWs.Range(`${cellRef(fBox.row1, fBox.col1)}:${cellRef(fBox.row2, fBox.col2)}`)
        if (fBox.rows === 1 && fBox.cols === 1) {
            setCellFormulaSmart(fRange, fMatrix[0][0])
        } else {
            try { fRange.Formula = fMatrix } catch {
                for (let i = 0; i < fMatrix.length; i++) {
                    for (let j = 0; j < fMatrix[i].length; j++) {
                        setCellFormulaSmart(cellAt(dst.dstWs, fStartRow + i, fColStart + j), fMatrix[i][j])
                    }
                }
            }
        }

        // 合计行
        let totalWritten = 0
        if (includeTotal) {
            const totRow = fEndRow + 1
            cellAt(dst.dstWs, totRow, dst.startCol).Value2 = '合计'
            for (let mi = 0; mi < metricMeta.length; mi++) {
                const m = metricMeta[mi]
                const colL = numToCol(fColStart + mi)
                const groupRng = `${colL}${fStartRow}:${colL}${fEndRow}`
                let tExpr = ''
                if (m.fn === 'count' || m.fn === 'sum' || m.fn === 'countif' || m.fn === 'sumif') {
                    tExpr = `SUM(${groupRng})`
                } else if (m.fn === 'avg' || m.fn === 'avgif') {
                    tExpr = m.fn === 'avg'
                        ? `IFERROR(AVERAGE(${m.srcValRng}),"")`
                        : `IFERROR(AVERAGEIF(${m.srcCondRng},${formatCriteriaLiteral(m.criteria)},${m.srcValRng}),"")`
                } else if (m.fn === 'max') {
                    tExpr = `IFERROR(MAX(${m.srcValRng}),"")`
                } else if (m.fn === 'min') {
                    tExpr = `IFERROR(MIN(${m.srcValRng}),"")`
                } else if (m.fn === 'ratio') {
                    tExpr = `IFERROR(COUNTIF(${m.srcCondRng},${formatCriteriaLiteral(m.criteria)})/COUNTA(${srcKeyRng}),0)`
                }
                if (m.round !== null) tExpr = `ROUND(${tExpr},${m.round})`
                setCellFormulaSmart(cellAt(dst.dstWs, totRow, fColStart + mi), `=${tExpr}`)
                totalWritten++
            }
        }

        // 应用数字格式
        for (let mi = 0; mi < metricMeta.length; mi++) {
            const fmtStr = metricMeta[mi].numberFormat
            if (!fmtStr) continue
            try {
                const cL = numToCol(fColStart + mi)
                format(attachBook(`${dst.dstName}!${cL}${fStartRow}:${cL}${finalEndRow}`, bookLabel(dst.dstWb)), { numberFormat: fmtStr })
            } catch { /* ignore */ }
        }

        // 清理目标表此前多出的过期旧行
        if (prevBottomRow > finalEndRow) {
            try {
                dst.dstWs.Range(`${cellRef(finalEndRow + 1, dst.startCol)}:${cellRef(prevBottomRow, endCol)}`).ClearContents()
            } catch { /* ignore */ }
        }

        try { app().Calculate() } catch { /* ignore */ }
        const health = probeFormulaHealth(dst.dstWs, fBox, sourceKeys.length)
        const fullAddr = `${cellRef(dst.startRow, dst.startCol)}:${cellRef(finalEndRow, endCol)}`
        if (opt.autoFit !== false) {
            try { autoFit(attachBook(`${dst.dstName}!${fullAddr}`, bookLabel(dst.dstWb)), { axis: 'col' }) } catch { /* ignore */ }
        }

        return {
            mode: 'group_metrics',
            source: realName,
            target: `${dst.dstName}!${fullAddr}`,
            groupBy: groupCol.name || groupCol.colLetter,
            rowSpan: [dataStartRow, dataEndRow],
            groupCount: sourceKeys.length,
            groups: sourceKeys,
            keyDrift,
            formulasWritten: sourceKeys.length * metricMeta.length + totalWritten,
            ...(health.settled ? { settled: health.settled } : {}),
            ...(health.warnings.length ? { warning: health.warnings.join('；') } : {})
        }
    }

    // mode === 'lookup'
    const keyCol = resolveColumn(opt.keyColumn, st.columns, realName)
    const valSpecs = Array.isArray(opt.valueColumns) ? opt.valueColumns : []
    if (!valSpecs.length) {
        throw codedError('EARGS', 'mode:"lookup" 必须指定 valueColumns 数组（要从源表匹配拉取的列名）')
    }
    const resolvedVals = valSpecs.map((s) => resolveColumn(s, st.columns, realName))
    const targetKeyColLetter = String(opt.targetKeyColumn || numToCol(Math.max(1, dst.startCol - 1))).replace(/\$/g, '').toUpperCase()
    const includeHeader = opt.includeHeader !== false
    const fStartRow = includeHeader ? dst.startRow + 1 : dst.startRow
    let fEndRow = Number.isInteger(opt.targetEndRow) ? opt.targetEndRow : 0
    if (!fEndRow) {
        try {
            const dstUb = usedBounds(dst.dstWs)
            fEndRow = Math.max(fStartRow, dstUb.row2)
        } catch { fEndRow = fStartRow }
    }
    const rowsOut = Math.max(1, fEndRow - fStartRow + 1)
    const endCol = dst.startCol + resolvedVals.length - 1
    if (includeHeader) {
        const hArr = resolvedVals.map((c) => c.name || c.colLetter)
        dst.dstWs.Range(`${cellRef(dst.startRow, dst.startCol)}:${cellRef(dst.startRow, endCol)}`).Value2 = hArr.length === 1 ? hArr[0] : [hArr]
    }

    const srcKeyRng = `${refSheet}!$${keyCol.colLetter}$${dataStartRow}:$${keyCol.colLetter}$${dataEndRow}`
    const fMatrix = []
    for (let rIdx = 0; rIdx < rowsOut; rIdx++) {
        const targetRow = fStartRow + rIdx
        const keyRef = `$${targetKeyColLetter}${targetRow}`
        fMatrix.push(resolvedVals.map((c) => {
            const srcValRng = `${refSheet}!$${c.colLetter}$${dataStartRow}:$${c.colLetter}$${dataEndRow}`
            return `=IFERROR(INDEX(${srcValRng},MATCH(${keyRef},${srcKeyRng},0)),"")`
        }))
    }

    const fBox = { row1: fStartRow, col1: dst.startCol, row2: fEndRow, col2: endCol, rows: rowsOut, cols: resolvedVals.length }
    const fAddr = `${cellRef(fBox.row1, fBox.col1)}:${cellRef(fBox.row2, fBox.col2)}`
    const fRange = dst.dstWs.Range(fAddr)
    if (fBox.rows === 1 && fBox.cols === 1) {
        setCellFormulaSmart(fRange, fMatrix[0][0])
    } else {
        try { fRange.Formula = fMatrix } catch {
            for (let i = 0; i < fMatrix.length; i++) {
                for (let j = 0; j < fMatrix[i].length; j++) {
                    setCellFormulaSmart(cellAt(dst.dstWs, fStartRow + i, dst.startCol + j), fMatrix[i][j])
                }
            }
        }
    }
    try { app().Calculate() } catch { /* ignore */ }
    const health = probeFormulaHealth(dst.dstWs, fBox, rowsOut)
    const fullAddr = `${cellRef(dst.startRow, dst.startCol)}:${cellRef(fEndRow, endCol)}`
    if (opt.autoFit !== false) {
        try { autoFit(`${dst.dstName}!${fullAddr}`, { axis: 'col' }) } catch { /* ignore */ }
    }
    return {
        mode: 'lookup',
        source: realName,
        target: `${dst.dstName}!${fullAddr}`,
        rowSpan: [dataStartRow, dataEndRow],
        keyColumn: `${realName}!${keyCol.colLetter}`,
        columnMapping: resolvedVals.map((c, idx) => ({
            targetCol: numToCol(dst.startCol + idx),
            sourceRef: `${realName}!${c.colLetter}`,
            header: c.name || c.colLetter
        })),
        formulasWritten: rowsOut * resolvedVals.length,
        ...(health.settled ? { settled: health.settled } : {}),
        ...(health.warnings.length ? { warning: health.warnings.join('；') } : {})
    }
}
