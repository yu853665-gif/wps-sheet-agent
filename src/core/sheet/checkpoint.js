/**
 * checkpoint.js —— 全工作簿检查点抓取、恢复与表内备份列表
 *
 * 严格单向依赖：仅引入 ./base.js 与 ./write.js（绝不向上或横向跨组依赖）。
 */
import {
    BACKUP_PREFIX, addrBox, app, assertWritable, bookByName, bookLabel, boxAddr, cellAt, cellRef, codedError,
    isBlankValue, looksLikeAddr, mergeAreasOf, numToCol, range, rangeBounds, readMatrix, sheetIn, sheetName, sheetNames, sheetRefName, splitBackups,
    splitBookSheet, usedBounds, workbook
} from './base.js'
import {
    backupMetaOf, backupSourceOf, hasDynamicArrayFn, setCellFormulaSmart, withCalcOff
} from './write.js'
import { addSheet } from './sheet-ops.js'
import { createRecoveryCatchTracker } from '../common.js'

/** 单个检查点允许抓取的最大单元格总数，避免超大工作簿撑爆内存或本地磁盘。 */
const CHECKPOINT_MAX_TOTAL_CELLS = 100000

/** 单张工作表允许抓取的最大单元格数。 */
const CHECKPOINT_MAX_SHEET_CELLS = 50000

/** 轻量数字格式抓取的单元格上限（大表仅抓数值/公式，保证快照秒级完成）。 */
const CHECKPOINT_FORMAT_MAX_CELLS = 5000

/** 生成全局唯一的检查点 ID（按时间序 + 随机尾码）。 */
export function newCheckpointId() {
    return `cp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`
}

/** 将单元格值归一化为可比字符串/原始标量，空值统一视作空。 */
function cellDisplayOf(v, f) {
    const realFormula = typeof f === 'string' && f.startsWith('=') && String(v ?? '') !== f
    if (realFormula) return f
    if (v === null || v === undefined || v === '') return ''
    return v
}

function normVal(v) {
    if (v === null || v === undefined || v === '') return ''
    return v
}

/** 轻量采集工作表数字格式（按行游程压缩，仅记非 General 格式）与合并单元格索引。 */
function captureSheetFormatting(ws, b) {
    const out = { merges: [], numFormats: [] }
    try {
        out.merges = mergeAreasOf(ws, b).areas || []
    } catch { out.merges = [] }

    if (!b || b.rows * b.cols > CHECKPOINT_FORMAT_MAX_CELLS) return out

    try {
        for (let i = 0; i < b.rows; i++) {
            const rowNum = b.row1 + i
            let runFmt = null
            let runStart = 0
            let runLen = 0
            const flushRun = () => {
                if (!runFmt || runLen <= 0) return
                const addr = runLen === 1
                    ? `${numToCol(runStart)}${rowNum}`
                    : `${numToCol(runStart)}${rowNum}:${numToCol(runStart + runLen - 1)}${rowNum}`
                out.numFormats.push({ addr, fmt: runFmt })
                runFmt = null
                runStart = 0
                runLen = 0
            }
            for (let j = 0; j < b.cols; j++) {
                const colNum = b.col1 + j
                let fmt = ''
                try {
                    const rgFmt = ws.Range(cellRef(rowNum, colNum)).NumberFormat
                    fmt = rgFmt !== undefined ? String(rgFmt ?? '') : String(ws.Cells?.Item?.(rowNum, colNum)?.NumberFormat ?? '')
                } catch { fmt = '' }
                const meaningful = fmt && fmt !== 'General' && fmt !== '常规'
                if (meaningful) {
                    if (runFmt === fmt) {
                        runLen++
                    } else {
                        flushRun()
                        runFmt = fmt
                        runStart = colNum
                        runLen = 1
                    }
                } else {
                    flushRun()
                }
            }
            flushRun()
        }
    } catch { /* 宿主不支持逐格读 NumberFormat 时降级为空 */ }
    return out
}

/** 解析目标增量保护区域（大表超限时的按区降级抓取）。 */
function parseTargetRangeOpt(targetRange, activeSheet) {
    if (!targetRange) return null
    let rawSheet = ''
    let rawAddr = ''
    if (typeof targetRange === 'string') {
        const s = targetRange.trim()
        if (s.includes('!')) {
            const sp = splitBookSheet(s)
            rawSheet = sp.sheet || ''
            rawAddr = sp.addr || ''
        } else if (looksLikeAddr(s)) {
            rawAddr = s
        } else {
            const sp = splitBookSheet(s)
            rawSheet = sp.sheet || ''
            rawAddr = sp.addr || ''
        }
    } else if (typeof targetRange === 'object') {
        const addrStr = String(targetRange.address || '').trim()
        if (addrStr.includes('!')) {
            const sp = splitBookSheet(addrStr)
            rawSheet = String(targetRange.sheet || sp.sheet || '')
            rawAddr = sp.addr || ''
        } else {
            rawSheet = String(targetRange.sheet || '')
            rawAddr = addrStr
        }
    }
    const b = addrBox(rawAddr)
    if (!b) return null
    return {
        sheet: rawSheet || activeSheet || '',
        box: {
            row1: b.row1,
            col1: b.col1,
            row2: b.row2,
            col2: b.col2,
            rows: b.row2 - b.row1 + 1,
            cols: b.col2 - b.col1 + 1
        }
    }
}

/** 安全读取单格/区域的富样式属性（字体/底色/对齐/换行/边框/条件格式数）。 */
function readRangeStyleSnap(rg) {
    const style = {}
    try {
        if (rg.Font) {
            style.font = {
                bold: rg.Font.Bold,
                italic: rg.Font.Italic,
                size: rg.Font.Size,
                name: rg.Font.Name,
                color: rg.Font.Color
            }
        }
    } catch { /* ignore */ }
    try {
        if (rg.Interior) {
            style.interior = {
                color: rg.Interior.Color,
                colorIndex: rg.Interior.ColorIndex
            }
        }
    } catch { /* ignore */ }
    try { style.numberFormat = rg.NumberFormat } catch { /* ignore */ }
    try { style.horizontalAlignment = rg.HorizontalAlignment } catch { /* ignore */ }
    try { style.verticalAlignment = rg.VerticalAlignment } catch { /* ignore */ }
    try { style.wrapText = rg.WrapText } catch { /* ignore */ }
    try {
        if (rg.Borders) {
            style.borders = {
                lineStyle: rg.Borders.LineStyle,
                weight: rg.Borders.Weight,
                color: rg.Borders.Color
            }
        }
    } catch { /* ignore */ }
    try {
        const fc = rg.FormatConditions
        if (fc) {
            style.cfCount = Array.isArray(fc._rules) ? fc._rules.length : (Number(fc.Count) || 0)
        }
    } catch { /* ignore */ }
    return style
}

/** 将 readRangeStyleSnap 抓到的样式属性写回目标区域。 */
function applyRangeStyleSnap(rg, style) {
    if (!rg || !style) return
    if (style.numberFormat !== undefined && style.numberFormat !== null) {
        try { rg.NumberFormat = style.numberFormat } catch { /* ignore */ }
    }
    if (style.font && rg.Font) {
        if (style.font.bold !== undefined && style.font.bold !== null) {
            try { rg.Font.Bold = !!style.font.bold } catch { /* ignore */ }
        }
        if (style.font.italic !== undefined && style.font.italic !== null) {
            try { rg.Font.Italic = !!style.font.italic } catch { /* ignore */ }
        }
        if (Number.isFinite(Number(style.font.size)) && Number(style.font.size) > 0) {
            try { rg.Font.Size = Number(style.font.size) } catch { /* ignore */ }
        }
        if (typeof style.font.name === 'string' && style.font.name) {
            try { rg.Font.Name = style.font.name } catch { /* ignore */ }
        }
        if (style.font.color !== undefined && style.font.color !== null) {
            try { rg.Font.Color = style.font.color } catch { /* ignore */ }
        }
    }
    if (style.interior && rg.Interior) {
        if (style.interior.colorIndex === -4142) {
            try { rg.Interior.ColorIndex = -4142 } catch { /* ignore */ }
        } else if (style.interior.color !== undefined && style.interior.color !== null) {
            try { rg.Interior.Color = style.interior.color } catch { /* ignore */ }
        }
    }
    if (style.horizontalAlignment !== undefined && style.horizontalAlignment !== null) {
        try { rg.HorizontalAlignment = style.horizontalAlignment } catch { /* ignore */ }
    }
    if (style.verticalAlignment !== undefined && style.verticalAlignment !== null) {
        try { rg.VerticalAlignment = style.verticalAlignment } catch { /* ignore */ }
    }
    if (style.wrapText !== undefined && style.wrapText !== null) {
        try { rg.WrapText = !!style.wrapText } catch { /* ignore */ }
    }
    if (style.borders && rg.Borders) {
        if (style.borders.lineStyle !== undefined && style.borders.lineStyle !== null) {
            try { rg.Borders.LineStyle = style.borders.lineStyle } catch { /* ignore */ }
        }
        if (style.borders.weight !== undefined && style.borders.weight !== null) {
            try { rg.Borders.Weight = style.borders.weight } catch { /* ignore */ }
        }
        if (style.borders.color !== undefined && style.borders.color !== null) {
            try { rg.Borders.Color = style.borders.color } catch { /* ignore */ }
        }
    }
    // 原来没有条件格式但操作中添加了规则 → 回滚时清空
    if (style.cfCount === 0 && rg.FormatConditions && typeof rg.FormatConditions.Delete === 'function') {
        try { rg.FormatConditions.Delete() } catch { /* ignore */ }
    }
}

/** 采集列宽与行高。 */
function captureColRowSizes(ws, b) {
    const colWidths = []
    const rowHeights = []
    if (!ws || !b) return { colWidths, rowHeights }
    const maxCols = Math.min(b.col2, b.col1 + 100)
    const maxRows = Math.min(b.row2, b.row1 + 500)
    for (let c = b.col1; c <= maxCols; c++) {
        try {
            const w = ws.Range(cellRef(1, c)).ColumnWidth
            if (Number.isFinite(Number(w))) colWidths.push({ col: c, width: Number(w) })
        } catch { /* ignore */ }
    }
    for (let r = b.row1; r <= maxRows; r++) {
        try {
            const h = ws.Range(cellRef(r, 1)).RowHeight
            if (Number.isFinite(Number(h))) rowHeights.push({ row: r, height: Number(h) })
        } catch { /* ignore */ }
    }
    return { colWidths, rowHeights }
}

/** 还原列宽与行高。 */
function restoreColRowSizes(ws, colWidths, rowHeights) {
    if (!ws) return
    if (Array.isArray(colWidths)) {
        for (const it of colWidths) {
            if (!it || !Number.isFinite(it.width)) continue
            try { ws.Range(cellRef(1, it.col)).ColumnWidth = it.width } catch { /* ignore */ }
        }
    }
    if (Array.isArray(rowHeights)) {
        for (const it of rowHeights) {
            if (!it || !Number.isFinite(it.height)) continue
            try { ws.Range(cellRef(it.row, 1)).RowHeight = it.height } catch { /* ignore */ }
        }
    }
}

/** 采集工作表的自动筛选状态。 */
function captureSheetAutoFilter(ws) {
    try {
        if (!ws || !ws.AutoFilterMode) return { on: false }
        const af = ws.AutoFilter
        let filterAddr = ''
        try { filterAddr = af && af.Range ? (af.Range.Address || af.Range.addr || '') : '' } catch { filterAddr = '' }
        const filters = []
        try {
            const cnt = Number(af?.Filters?.Count) || 0
            for (let i = 1; i <= cnt; i++) {
                const f = af.Filters.Item(i)
                if (f && f.On) {
                    filters.push({ field: i, on: true, criteria1: f.Criteria1, operator: f.Operator })
                }
            }
        } catch { /* ignore */ }
        return { on: true, addr: String(filterAddr || '').replace(/\$/g, ''), filters }
    } catch {
        return { on: false }
    }
}

/** 还原工作表的自动筛选状态。 */
function restoreSheetAutoFilter(ws, afSnap) {
    if (!ws || !afSnap) return
    try {
        if (!afSnap.on) {
            if (ws.AutoFilterMode) ws.AutoFilterMode = false
            return
        }
        try { ws.AutoFilterMode = false } catch { /* ignore */ }
        if (afSnap.addr) {
            const rg = ws.Range(afSnap.addr)
            if (Array.isArray(afSnap.filters) && afSnap.filters.length) {
                for (const f of afSnap.filters) {
                    try { rg.AutoFilter(f.field, f.criteria1, f.operator) } catch { /* ignore */ }
                }
            } else {
                try { rg.AutoFilter() } catch { /* ignore */ }
            }
        }
    } catch { /* ignore */ }
}

/** 采集当前活动窗口的冻结窗格状态。 */
function captureFreezeState(wb) {
    try {
        const win = app()?.ActiveWindow
        if (!win) return null
        return {
            sheet: sheetName(wb?.ActiveSheet) || '',
            freezePanes: !!win.FreezePanes,
            splitRow: Number(win.SplitRow) || 0,
            splitColumn: Number(win.SplitColumn) || 0
        }
    } catch {
        return null
    }
}

/** 还原冻结窗格状态。 */
function restoreFreezeState(wb, snap) {
    if (!snap) return
    try {
        const win = app()?.ActiveWindow
        if (!win) return
        const prevSheet = sheetName(wb?.ActiveSheet) || ''
        if (snap.sheet && wb && snap.sheet !== prevSheet) {
            try { wb.Sheets.Item(snap.sheet).Activate() } catch { /* ignore */ }
        }
        try { win.FreezePanes = false } catch { /* ignore */ }
        try { win.SplitRow = snap.splitRow || 0 } catch { /* ignore */ }
        try { win.SplitColumn = snap.splitColumn || 0 } catch { /* ignore */ }
        if (snap.freezePanes && ((snap.splitRow || 0) > 0 || (snap.splitColumn || 0) > 0)) {
            try { win.FreezePanes = true } catch { /* ignore */ }
        }
        if (prevSheet && wb && prevSheet !== snap.sheet) {
            try { wb.Sheets.Item(prevSheet).Activate() } catch { /* ignore */ }
        }
    } catch { /* ignore */ }
}

/**
 * 抓取单个目标区域的精确格式快照（用于 batch 事务中 format_range / auto_fit / merge_cells / clear_range(formats) 回滚）。
 *
 * @param {string} target 目标地址（支持跨表/跨簿）
 * @returns {object}
 */
export function captureRangeFormat(target) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    const b = rangeBounds(r)
    const cells = b.rows * b.cols
    const style = readRangeStyleSnap(r)
    const { colWidths, rowHeights } = captureColRowSizes(ws, b)
    let merges = []
    try { merges = mergeAreasOf(ws, b).areas || [] } catch { merges = [] }
    let numFormats = []
    if (cells <= CHECKPOINT_FORMAT_MAX_CELLS) {
        try { numFormats = captureSheetFormatting(ws, b).numFormats || [] } catch { numFormats = [] }
    }
    return {
        book: book || '',
        sheet: sn,
        address: addr,
        box: { row1: b.row1, col1: b.col1, row2: b.row2, col2: b.col2, rows: b.rows, cols: b.cols },
        style,
        numFormats,
        colWidths,
        rowHeights,
        merges
    }
}

/**
 * 还原 captureRangeFormat 抓取的区域格式快照。
 *
 * @param {object} snap
 * @returns {{ ok: boolean, sheet: string, address: string }}
 */
export function restoreRangeFormat(snap) {
    if (!snap || !snap.sheet || !snap.address) return { ok: false, sheet: '', address: '' }
    const wb = snap.book ? bookByName(snap.book) : workbook()
    if (!wb) return { ok: false, sheet: snap.sheet, address: snap.address }
    const ws = sheetIn(wb, snap.sheet)
    const rg = ws.Range(snap.address)
    // 合并区差量恢复
    if (snap.box) {
        try {
            const curMerges = mergeAreasOf(ws, snap.box).areas || []
            const keep = new Set(Array.isArray(snap.merges) ? snap.merges : [])
            for (const ma of curMerges) {
                if (!keep.has(ma)) {
                    try { ws.Range(ma).UnMerge() } catch { /* ignore */ }
                }
            }
            for (const ma of keep) {
                try { ws.Range(ma).Merge() } catch { /* ignore */ }
            }
        } catch { /* ignore */ }
    }
    applyRangeStyleSnap(rg, snap.style)
    if (Array.isArray(snap.numFormats) && snap.numFormats.length) {
        for (const item of snap.numFormats) {
            if (!item || !item.addr || !item.fmt) continue
            try { ws.Range(item.addr).NumberFormat = item.fmt } catch { /* ignore */ }
        }
    }
    restoreColRowSizes(ws, snap.colWidths, snap.rowHeights)
    return { ok: true, sheet: snap.sheet, address: snap.address }
}

/**
 * 抓取单张表的视图状态（冻结窗格 + 自动筛选），供 freeze_panes / set_filter 事务回滚。
 *
 * @param {string} [sheetRef] 目标表名；省略则取当前活动表
 * @param {object} [opt]
 * @returns {object}
 */
export function captureViewState(sheetRef, opt = {}) {
    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) return null
    const sn = sheetRef || sheetName(wb.ActiveSheet) || ''
    let ws = null
    try { ws = sn ? sheetIn(wb, sn) : wb.ActiveSheet } catch { ws = wb.ActiveSheet }
    const targetName = sheetName(ws) || sn
    const prevActive = sheetName(wb.ActiveSheet) || ''
    let freeze = null
    try {
        if (targetName && targetName !== prevActive) {
            try { ws.Activate() } catch { /* ignore */ }
        }
        freeze = captureFreezeState(wb)
    } finally {
        if (prevActive && prevActive !== targetName) {
            try { wb.Sheets.Item(prevActive).Activate() } catch { /* ignore */ }
        }
    }
    return {
        book: opt.book || '',
        sheet: targetName,
        autoFilter: captureSheetAutoFilter(ws),
        freeze
    }
}

/**
 * 还原 captureViewState 抓取的冻结与筛选状态。
 *
 * @param {object} snap
 * @returns {{ ok: boolean, sheet: string }}
 */
export function restoreViewState(snap) {
    if (!snap || !snap.sheet) return { ok: false, sheet: '' }
    const wb = snap.book ? bookByName(snap.book) : workbook()
    if (!wb) return { ok: false, sheet: snap.sheet }
    const ws = sheetIn(wb, snap.sheet)
    restoreSheetAutoFilter(ws, snap.autoFilter)
    if (snap.freeze) restoreFreezeState(wb, snap.freeze)
    return { ok: true, sheet: snap.sheet }
}

/**
 * 抓取当前工作簿的可恢复快照（值 + 公式 + 轻量格式/合并区 + 可选富格式/列宽行高/筛选冻结，跳过 _备份_* 与 _工具_*）。
 *
 * 优先抓取活动表/目标表：即使总格子超限触发 partial，也能为超 5 万格大表的指定目标区抓增量快照。
 *
 * @param {object} [opt]
 * @param {string} [opt.id] 自定义检查点 ID
 * @param {string} [opt.label] 展示备注
 * @param {'auto'|'manual'|'pre-restore'} [opt.source] 来源分类
 * @param {string} [opt.book] 目标工作簿名
 * @param {string} [opt.prompt] 触发该次修改的用户输入
 * @param {string} [opt.sessionId] 所属会话 ID
 * @param {string} [opt.writes] 写操作摘要
 * @param {boolean} [opt.pinned] 是否置顶保护
 * @param {string|object} [opt.targetRange] 大表按区增量保护目标（{ sheet, address } 或 "表!A1:D20"）
 * @param {string[]} [opt.focusSheets] 优先保护的工作表列表
 * @returns {object}
 */
export function captureWorkbookCheckpoint(opt = {}) {
    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')

    const activeSheet = sheetName(wb.ActiveSheet) || ''
    const { normal } = splitBackups(sheetNames(wb))
    if (!normal.length) throw codedError('ENOSHEET', '当前工作簿中没有可存档的工作表')

    const targetSpec = parseTargetRangeOpt(opt.targetRange, activeSheet)
    const prioritySet = new Set([
        ...(Array.isArray(opt.focusSheets) ? opt.focusSheets : []),
        ...(targetSpec?.sheet ? [targetSpec.sheet] : []),
        ...(activeSheet ? [activeSheet] : [])
    ])
    const orderMap = new Map(normal.map((n, idx) => [n, idx]))
    const captureOrder = [
        ...normal.filter((n) => prioritySet.has(n)),
        ...normal.filter((n) => !prioritySet.has(n))
    ]

    const captured = []
    const skippedSheets = []
    let totalCells = 0
    let formulaCount = 0

    const includeView = opt.includeViewState !== false
    const includeRich = opt.includeRichFormat === true
    const freezeSnap = includeView ? captureFreezeState(wb) : null

    for (const sn of captureOrder) {
        let ws = null
        try {
            ws = sheetIn(wb, sn)
        } catch {
            skippedSheets.push({ name: sn, cells: 0, reason: '工作表不可读' })
            continue
        }

        const autoFilter = includeView ? captureSheetAutoFilter(ws) : undefined
        const fullBounds = usedBounds(ws)
        if (!fullBounds) {
            captured.push({
                name: sn,
                empty: true,
                used: { row1: 1, col1: 1, row2: 1, col2: 1, rows: 1, cols: 1 },
                values: [[null]],
                formulas: [['']],
                merges: [],
                numFormats: [],
                ...(autoFilter ? { autoFilter } : {}),
                cellCount: 0
            })
            continue
        }

        let b = fullBounds
        let partialRange = false
        let cells = b.rows * b.cols
        if (cells > CHECKPOINT_MAX_SHEET_CELLS || totalCells + cells > CHECKPOINT_MAX_TOTAL_CELLS) {
            // 大表降级为按目标区域增量快照：仅抓本次写入落点区域，不丢失核心修改保护
            if (targetSpec && targetSpec.sheet === sn) {
                const tb = targetSpec.box
                const tCells = tb.rows * tb.cols
                if (tCells > 0 && tCells <= CHECKPOINT_MAX_SHEET_CELLS && totalCells + tCells <= CHECKPOINT_MAX_TOTAL_CELLS) {
                    b = tb
                    cells = tCells
                    partialRange = true
                }
            }
            if (!partialRange) {
                skippedSheets.push({ name: sn, cells, reason: '超过快照单元格上限' })
                continue
            }
        }

        const rg = ws.Range(boxAddr(b))
        const values = readMatrix(ws, rg, b, 'value', b.rows)
        const formulas = readMatrix(ws, rg, b, 'formula', b.rows)
        const fmtInfo = captureSheetFormatting(ws, b)
        let richStyle = null
        let colWidths = []
        let rowHeights = []
        if (includeRich && cells <= CHECKPOINT_FORMAT_MAX_CELLS) {
            richStyle = readRangeStyleSnap(rg)
            const sizes = captureColRowSizes(ws, b)
            colWidths = sizes.colWidths
            rowHeights = sizes.rowHeights
        }

        let hasContent = false
        const spillRanges = []
        const seenSpills = new Set()
        for (let i = 0; i < values.length; i++) {
            const vr = values[i] || []
            const fr = formulas[i] || []
            for (let j = 0; j < Math.max(vr.length, fr.length); j++) {
                const fv = fr[j]
                if (!hasContent && (!isBlankValue(vr[j]) || !isBlankValue(fv))) {
                    hasContent = true
                }
                if (typeof fv === 'string' && fv.startsWith('=') && String(vr[j] ?? '') !== fv) {
                    formulaCount++
                    if (hasDynamicArrayFn(fv)) {
                        const absR = b.row1 + i
                        const absC = b.col1 + j
                        try {
                            const cObj = cellAt(ws, absR, absC)
                            if (cObj && cObj.SpillingToRange) {
                                const sb = rangeBounds(cObj.SpillingToRange)
                                const sk = `${sb.row1},${sb.col1},${sb.row2},${sb.col2}`
                                if (sb && !seenSpills.has(sk) && (sb.rows > 1 || sb.cols > 1)) {
                                    seenSpills.add(sk)
                                    spillRanges.push({
                                        anchorR: absR, anchorC: absC,
                                        r1: sb.row1, c1: sb.col1, r2: sb.row2, c2: sb.col2
                                    })
                                }
                            }
                        } catch { /* 宿主不支持 SpillingToRange 时忽略 */ }
                    }
                }
            }
        }

        const cellCount = hasContent ? cells : 0
        totalCells += cellCount
        captured.push({
            name: sn,
            empty: !hasContent,
            ...(partialRange ? { partialRange: true, partialAddress: boxAddr(b) } : {}),
            ...(spillRanges.length ? { spillRanges } : {}),
            used: {
                row1: b.row1,
                col1: b.col1,
                row2: b.row2,
                col2: b.col2,
                rows: b.rows,
                cols: b.cols
            },
            values,
            formulas,
            ...(fmtInfo.merges.length ? { merges: fmtInfo.merges } : {}),
            ...(fmtInfo.numFormats.length ? { numFormats: fmtInfo.numFormats } : {}),
            ...(richStyle ? { richStyle } : {}),
            ...(colWidths.length ? { colWidths } : {}),
            ...(rowHeights.length ? { rowHeights } : {}),
            ...(autoFilter ? { autoFilter } : {}),
            cellCount
        })
    }

    if (!captured.length) {
        throw codedError('ERANGE', '所有工作表均超过快照单元格上限，无法创建存档', {
            skippedSheets
        })
    }

    // 恢复工作簿原始页签顺序，方便展示与还原后对照
    captured.sort((a, b) => (orderMap.get(a.name) ?? 0) - (orderMap.get(b.name) ?? 0))

    const source = ['auto', 'manual', 'pre-restore'].includes(opt.source) ? opt.source : 'manual'
    const label = String(opt.label || '').trim() ||
        (source === 'pre-restore' ? '回滚前自动保护' : (source === 'auto' ? 'AI 修改前存档' : '手动存档'))
    const hasPartial = skippedSheets.length > 0 || captured.some((s) => s.partialRange)

    return {
        id: opt.id || newCheckpointId(),
        version: 1,
        label: label.slice(0, 80),
        source,
        doc: wb.Name || '未命名',
        book: bookLabel(wb),
        activeSheet,
        ...(freezeSnap ? { freeze: freezeSnap } : {}),
        createdAt: new Date().toISOString(),
        sheetCount: captured.length,
        sheetNames: captured.map((s) => s.name),
        totalCells,
        formulaCount,
        partial: hasPartial,
        skippedSheets,
        pinned: !!opt.pinned,
        prompt: String(opt.prompt || '').slice(0, 120),
        sessionId: String(opt.sessionId || '').slice(0, 64),
        writes: String(opt.writes || '').slice(0, 120),
        sheets: captured
    }
}

/**
 * 格式化 Excel 公式中的工作表名：仅在含特殊字符时加单引号。
 */
function quoteSheetToken(name) {
    return sheetRefName(String(name || ''))
}

/**
 * 清理/修复旧存档中的坏公式引用，彻底避免 WPS 弹出「更新值：团队■■名」模态打开文件框导致卡死。
 *
 * 检查项（自动跳过双引号字符串字面量 `"..."`）：
 *   1. 若工作表引用含 `\uFFFD` 替换符（旧版 readBody 逐 chunk 拼接 UTF-8 造成）：
 *      将其替换为 `.{1,3}` 通配正则匹配 existingSheets，**唯一命中**时自动无损修复；
 *      0 命中或多义命中则标 `unsafe: true`（回退写缓存静态值）。
 *   2. 外部工作簿引用 `[Other.xlsx]Sheet!` 若目标簿不在 existingBooks → `unsafe: true`。
 *   3. 内部工作表引用 `Sheet!`（含 3D 范围 `S1:S3!`）若不在 existingSheets（不区分大小写）→ `unsafe: true`。
 *
 * @param {string} formula
 * @param {Set<string>} existingSheets
 * @param {Set<string>} existingBooks
 * @returns {{ formula: string, repaired: boolean, unsafe: boolean, reason: string }}
 */
export function sanitizeFormulaForRestore(formula, existingSheets, existingBooks) {
    const raw = String(formula || '')
    if (!raw.startsWith('=')) return { formula: raw, repaired: false, unsafe: false, reason: '' }
    const sheetArr = [...existingSheets]
    const sheetLowerMap = new Map(sheetArr.map((s) => [String(s).toLowerCase(), s]))
    const hasSheetCI = (nm) => sheetLowerMap.has(String(nm || '').toLowerCase())
    const bookLower = new Set([...existingBooks].map((b) => String(b || '').toLowerCase()))
    const bookMatch = (bookName) => {
        const bn = String(bookName || '').trim().toLowerCase()
        if (!bn) return true
        if (bookLower.has(bn)) return true
        const bare = bn.replace(/\.(xlsx|xlsm|xls|et|xlsb)$/i, '')
        for (const existing of bookLower) {
            if (existing.replace(/\.(xlsx|xlsm|xls|et|xlsb)$/i, '') === bare) return true
        }
        return false
    }
    const resolveCorruptedSheet = (corrupted) => {
        const parts = String(corrupted).split(/\uFFFD+/)
        const pattern = '^' + parts.map((p) => p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('.{1,3}') + '$'
        let rx
        try { rx = new RegExp(pattern, 'i') } catch { return null }
        const matches = sheetArr.filter((sn) => rx.test(sn))
        return matches.length === 1 ? matches[0] : null
    }
    const checkSheetRef = (refName) => {
        const s = String(refName || '')
        const colonIdx = s.indexOf(':')
        if (colonIdx > 0 && colonIdx < s.length - 1) {
            const p1 = s.slice(0, colonIdx)
            const p2 = s.slice(colonIdx + 1)
            const ok1 = hasSheetCI(p1)
            const ok2 = hasSheetCI(p2)
            if (!ok1 || !ok2) {
                return { ok: false, missing: !ok1 ? p1 : p2 }
            }
            return { ok: true, missing: '' }
        }
        return hasSheetCI(s) ? { ok: true, missing: '' } : { ok: false, missing: s }
    }

    // 分词切出字符串字面量 "..." 与非字面量代码段，避免误判 `"已完成!"` 或 `"A!=B"`
    let out = ''
    let repaired = false
    let unsafe = false
    let reason = ''
    let i = 0
    while (i < raw.length) {
        if (raw[i] === '"') {
            let j = i + 1
            while (j < raw.length) {
                if (raw[j] === '"' && raw[j + 1] === '"') { j += 2; continue }
                if (raw[j] === '"') { j++; break }
                j++
            }
            out += raw.slice(i, j)
            i = j
            continue
        }
        const start = i
        while (i < raw.length && raw[i] !== '"') i++
        let seg = raw.slice(start, i)

        // 1) 带单引号的工作表/外部工作簿引用：'...'! 或 '[book]sheet'!
        seg = seg.replace(/'((?:[^']|'')*)'!/g, (full, inner) => {
            const unesc = inner.replace(/''/g, "'")
            const extM = /^\[([^\]]+)\](.+)$/.exec(unesc)
            if (extM) {
                if (!bookMatch(extM[1])) {
                    unsafe = true
                    if (!reason) reason = `外部工作簿未打开：[${extM[1]}]`
                    return full
                }
                return full
            }
            if (unesc.includes('\uFFFD')) {
                const fixed = resolveCorruptedSheet(unesc)
                if (fixed) {
                    repaired = true
                    return `${quoteSheetToken(fixed)}!`
                }
                unsafe = true
                if (!reason) reason = `损坏的工作表引用：${unesc}`
                return full
            }
            const chk = checkSheetRef(unesc)
            if (!chk.ok) {
                unsafe = true
                if (!reason) reason = `工作表不存在：${chk.missing}`
            }
            return full
        })

        // 2) 不带单引号的外部工作簿引用：[book]sheet!（含 3D 范围）
        seg = seg.replace(/\[([^\]]+)\]([^\s(),+\-*/^&<>=!:;"'][^\s(),+\-*/^&<>=!;"']*?)!/g, (full, bName) => {
            if (!bookMatch(bName)) {
                unsafe = true
                if (!reason) reason = `外部工作簿未打开：[${bName}]`
            }
            return full
        })

        // 3) 不带单引号的本地工作表引用：SheetName!（含 3D 范围 Sheet1:Sheet3!，排除 <> / != / 紧跟 ] 的外部引名）
        seg = seg.replace(/(^|[(),+\-*/^&<>=;\s])([^\s(),+\-*/^&<>=!:'"\[\]][^\s(),+\-*/^&<>=!'"\[\]]*)!/g, (full, lead, sName) => {
            if (!sName || sName === '=') return full
            if (sName.includes('\uFFFD')) {
                const fixed = resolveCorruptedSheet(sName)
                if (fixed) {
                    repaired = true
                    return `${lead}${quoteSheetToken(fixed)}!`
                }
                unsafe = true
                if (!reason) reason = `损坏的工作表引用：${sName}`
                return full
            }
            const chk = checkSheetRef(sName)
            if (!chk.ok) {
                unsafe = true
                if (!reason) reason = `工作表不存在：${chk.missing}`
            }
            return full
        })

        out += seg
    }

    return { formula: out, repaired, unsafe, reason }
}

/**
 * 将工作簿还原到指定检查点（两阶段安全还原：先建齐缺失表 → 再批量写值与经校验的 2D 公式块 → 最后清理新增表与恢复视图）。
 *
 * @param {object} snapshot captureWorkbookCheckpoint 返回的完整快照
 * @param {object} [opt]
 * @param {string} [opt.book] 指定目标工作簿
 * @param {'full'|'values_only'} [opt.restoreMode='full'] values_only 跳过全部公式只恢复缓存值（极速防卡死）
 * @param {boolean} [opt.allowCrossBook] 是否允许跨同名以外的工作簿还原（默认 false）
 * @param {boolean} [opt.dropAddedSheets] 是否尝试删除检查点之后新建的普通工作表（默认 true）
 * @returns {object}
 */
export function restoreWorkbookCheckpoint(snapshot, opt = {}) {
    if (!snapshot || !Array.isArray(snapshot.sheets) || !snapshot.sheets.length) {
        throw codedError('EARGS', '存档快照数据无效或缺少工作表内容', { hint: '请从存档列表或 captureWorkbookCheckpoint 重新获取有效快照后再恢复。' })
    }

    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    assertWritable(wb, wb.ActiveSheet)

    if (snapshot.doc && wb.Name && snapshot.doc !== wb.Name && !opt.allowCrossBook) {
        throw codedError('EBOOK', `该存档属于「${snapshot.doc}」，当前打开的是「${wb.Name}」，已阻止误覆写`, {
            hint: '请先切回对应工作簿，或显式确认后再恢复。'
        })
    }

    const restoreMode = opt.restoreMode === 'values_only' ? 'values_only' : 'full'
    const restoredSheets = []
    const recreatedSheets = []
    const deletedSheets = []
    const cleanedBackups = []
    const extraSheetsRemaining = []
    const warnings = []
    const catchTracker = createRecoveryCatchTracker()
    const warnSeen = new Set()
    const pushWarn = (msg) => {
        const s = String(msg || '').trim()
        if (!s || warnSeen.has(s) || warnings.length >= 8) return
        warnSeen.add(s)
        warnings.push(s)
    }

    let restoredCells = 0
    let formulas = 0
    let repairedFormulas = 0
    let fallbackValueFormulas = 0
    let skippedFormulas = 0

    withCalcOff(() => {
        const A = app()
        let prevAlerts
        let alertsSuppressed = false
        try {
            prevAlerts = A.DisplayAlerts
            A.DisplayAlerts = false
            alertsSuppressed = A.DisplayAlerts === false
        } catch {
            alertsSuppressed = false
        }

        try {
            const knownSnapSheets = new Set([
                ...snapshot.sheets.map((s) => s.name),
                ...(Array.isArray(snapshot.skippedSheets) ? snapshot.skippedSheets.map((s) => s.name) : [])
            ])
            const curNormal = splitBackups(sheetNames(wb)).normal

            // Pass 1：先创建所有缺失工作表，避免后续写入跨表公式时触发 WPS「更新值」模态弹窗
            for (const snap of snapshot.sheets) {
                let ws = null
                try { ws = sheetIn(wb, snap.name) } catch { ws = null }
                if (!ws) {
                    addSheet(snap.name, wb)
                    recreatedSheets.push(snap.name)
                }
            }

            const existingSheets = new Set(sheetNames(wb))
            const existingBooks = new Set()
            try {
                const wbs = A.Workbooks
                const n = wbs && Number.isFinite(Number(wbs.Count)) ? Number(wbs.Count) : 0
                for (let bi = 1; bi <= n; bi++) {
                    try {
                        const nm = wbs.Item(bi)?.Name
                        if (nm) existingBooks.add(String(nm))
                    } catch { /* ignore */ }
                }
            } catch { /* ignore */ }
            if (wb.Name) existingBooks.add(String(wb.Name))

            // Pass 2：写值 + 安全 2D 矩形公式块批量还原
            const VALUE_CHUNK_ROWS = 2000
            const FML_BLOCK_ROWS = 500
            for (const snap of snapshot.sheets) {
                const ws = sheetIn(wb, snap.name)
                assertWritable(wb, ws)

                const b = snap.used
                const clearBounds = snap.partialRange && b ? b : usedBounds(ws)
                if (clearBounds) {
                    try {
                        const existingMerges = mergeAreasOf(ws, clearBounds).areas || []
                        const keepMerges = new Set(Array.isArray(snap.merges) ? snap.merges : [])
                        for (const ma of existingMerges) {
                            if (!keepMerges.has(ma)) {
                                try { ws.Range(ma).UnMerge() } catch { /* ignore */ }
                            }
                        }
                    } catch { /* ignore */ }
                    ws.Range(boxAddr(clearBounds)).ClearContents()
                    if (Array.isArray(snap.numFormats) || (snap.cellCount || 0) <= CHECKPOINT_FORMAT_MAX_CELLS) {
                        try { ws.Range(boxAddr(clearBounds)).NumberFormat = 'General' } catch { /* ignore */ }
                    }
                }

                if (!snap.empty && b && b.rows > 0 && b.cols > 0) {
                    const valueMatrix = []
                    const runs = []
                    const vals = Array.isArray(snap.values) ? snap.values : []
                    const fmls = Array.isArray(snap.formulas) ? snap.formulas : []
                    const spillCells = new Set()
                    if (restoreMode !== 'values_only' && Array.isArray(snap.spillRanges)) {
                        for (const sp of snap.spillRanges) {
                            const af = (fmls[sp.anchorR - b.row1] || [])[sp.anchorC - b.col1]
                            if (typeof af !== 'string' || !af.startsWith('=')) continue
                            const chkSp = sanitizeFormulaForRestore(af, existingSheets, existingBooks)
                            if (chkSp.unsafe) continue
                            for (let sr = sp.r1; sr <= sp.r2; sr++) {
                                for (let sc = sp.c1; sc <= sp.c2; sc++) {
                                    if (sr === sp.anchorR && sc === sp.anchorC) continue
                                    spillCells.add(`${sr},${sc}`)
                                }
                            }
                        }
                    }

                    for (let i = 0; i < b.rows; i++) {
                        const row = []
                        let run = null
                        const vRow = vals[i] || []
                        const fRow = fmls[i] || []
                        for (let j = 0; j < b.cols; j++) {
                            if (spillCells.has(`${b.row1 + i},${b.col1 + j}`)) {
                                row.push(null)
                                run = null
                                continue
                            }
                            const f = fRow[j]
                            const v = vRow[j]
                            const realFormula = typeof f === 'string' && f.startsWith('=') && String(v ?? '') !== f
                            if (realFormula) {
                                if (restoreMode === 'values_only') {
                                    row.push(v === undefined ? null : v)
                                    skippedFormulas++
                                    run = null
                                    continue
                                }
                                const chk = sanitizeFormulaForRestore(f, existingSheets, existingBooks)
                                if (chk.unsafe) {
                                    row.push(v === undefined ? null : v)
                                    fallbackValueFormulas++
                                    pushWarn(`${snap.name}!${cellRef(b.row1 + i, b.col1 + j)} 已退回静态值（${chk.reason || '引用无效'}）`)
                                    run = null
                                    continue
                                }
                                if (chk.repaired) repairedFormulas++
                                row.push(null)
                                if (!run) {
                                    run = { row: i, start: j, vals: [] }
                                    runs.push(run)
                                }
                                run.vals.push(chk.formula)
                            } else {
                                row.push(v === undefined ? null : v)
                                run = null
                            }
                        }
                        valueMatrix.push(row)
                    }

                    // 批量写值（超 2000 行分块，防止单次跨进程数组过大）
                    if (b.rows === 1 && b.cols === 1) {
                        ws.Range(cellRef(b.row1, b.col1)).Value2 = valueMatrix[0][0]
                    } else {
                        for (let r0 = 0; r0 < b.rows; r0 += VALUE_CHUNK_ROWS) {
                            const rEnd = Math.min(b.rows, r0 + VALUE_CHUNK_ROWS)
                            const chunk = valueMatrix.slice(r0, rEnd)
                            const addr = `${cellRef(b.row1 + r0, b.col1)}:${cellRef(b.row1 + rEnd - 1, b.col2)}`
                            ws.Range(addr).Value2 = chunk
                        }
                    }

                    // 把连续行同列跨度 [start, len] 的公式合并成 2D 矩形块，大幅减少 COM 调用次数
                    const blocks = []
                    for (const run of runs) {
                        const prev = blocks.length ? blocks[blocks.length - 1] : null
                        if (prev &&
                            prev.start === run.start &&
                            prev.width === run.vals.length &&
                            prev.rowEnd === run.row - 1 &&
                            prev.rows.length < FML_BLOCK_ROWS) {
                            prev.rowEnd = run.row
                            prev.rows.push(run.vals)
                        } else {
                            blocks.push({
                                rowStart: run.row,
                                rowEnd: run.row,
                                start: run.start,
                                width: run.vals.length,
                                rows: [run.vals]
                            })
                        }
                    }

                    for (const blk of blocks) {
                        const r1 = b.row1 + blk.rowStart
                        const r2 = b.row1 + blk.rowEnd
                        const c1 = b.col1 + blk.start
                        const c2 = c1 + blk.width - 1
                        const singleCell = blk.rows.length === 1 && blk.width === 1
                        const dstAddr = singleCell ? cellRef(r1, c1) : `${cellRef(r1, c1)}:${cellRef(r2, c2)}`
                        const dstRng = ws.Range(dstAddr)
                        if (singleCell) {
                            setCellFormulaSmart(dstRng, blk.rows[0][0])
                            formulas += 1
                        } else {
                            const needF2 = blk.rows.some((rw) => rw.some((f) => hasDynamicArrayFn(f)))
                            try {
                                if (needF2 && 'Formula2' in dstRng) dstRng.Formula2 = blk.rows
                                else dstRng.Formula = blk.rows
                                formulas += blk.rows.length * blk.width
                            } catch {
                                // 降级逐行 → 逐格写入
                                for (let ri = 0; ri < blk.rows.length; ri++) {
                                    const rowNum = r1 + ri
                                    const rowVals = blk.rows[ri]
                                    const rowAddr = blk.width === 1 ? cellRef(rowNum, c1) : `${cellRef(rowNum, c1)}:${cellRef(rowNum, c2)}`
                                    try {
                                        const rRng = ws.Range(rowAddr)
                                        if (blk.width === 1) setCellFormulaSmart(rRng, rowVals[0])
                                        else if (rowVals.some((f) => hasDynamicArrayFn(f)) && 'Formula2' in rRng) rRng.Formula2 = [rowVals]
                                        else rRng.Formula = [rowVals]
                                        formulas += blk.width
                                    } catch {
                                        for (let k = 0; k < rowVals.length; k++) {
                                            try {
                                                setCellFormulaSmart(cellAt(ws, rowNum, c1 + k), rowVals[k])
                                                formulas += 1
                                            } catch { /* ignore single bad cell */ }
                                        }
                                    }
                                }
                            }
                        }
                    }

                    restoredCells += b.rows * b.cols
                }

                // 还原富样式、列宽行高、轻量数字格式、合并区与自动筛选
                if (snap.richStyle && b) {
                    try { applyRangeStyleSnap(ws.Range(boxAddr(b)), snap.richStyle) } catch (eRs) { catchTracker.record(`${snap.name}.richStyle`, eRs) }
                }
                if (Array.isArray(snap.colWidths) || Array.isArray(snap.rowHeights)) {
                    restoreColRowSizes(ws, snap.colWidths, snap.rowHeights)
                }
                if (Array.isArray(snap.numFormats)) {
                    for (const item of snap.numFormats) {
                        if (!item || !item.addr || !item.fmt) continue
                        try { ws.Range(item.addr).NumberFormat = item.fmt } catch (eNf) { catchTracker.record(`${snap.name}.numFormat(${item.addr})`, eNf) }
                    }
                }
                if (Array.isArray(snap.merges)) {
                    for (const ma of snap.merges) {
                        if (!ma) continue
                        try { ws.Range(ma).Merge() } catch (eMg) { catchTracker.record(`${snap.name}.merge(${ma})`, eMg) }
                    }
                }
                if (snap.autoFilter) {
                    restoreSheetAutoFilter(ws, snap.autoFilter)
                }

                restoredSheets.push(snap.name)
            }

            // Pass 3：静默清理存档后新增表与事务中途备份表
            const extra = opt.dropAddedSheets !== false
                ? curNormal.filter((n) => !knownSnapSheets.has(n))
                : []
            const cleanupBk = Array.isArray(opt.cleanupBackupSheets)
                ? opt.cleanupBackupSheets.filter((n) => String(n).startsWith(BACKUP_PREFIX))
                : []
            if (extra.length || cleanupBk.length) {
                if (!alertsSuppressed) {
                    extraSheetsRemaining.push(...extra)
                } else {
                    for (const n of extra) {
                        try {
                            wb.Sheets.Item(n).Delete()
                            deletedSheets.push(n)
                        } catch {
                            extraSheetsRemaining.push(n)
                        }
                    }
                    for (const bn of cleanupBk) {
                        try {
                            wb.Sheets.Item(bn).Delete()
                            cleanedBackups.push(bn)
                        } catch { /* ignore */ }
                    }
                }
            }

            if (snapshot.activeSheet) {
                try {
                    const targetWs = wb.Sheets.Item(snapshot.activeSheet)
                    if (targetWs) targetWs.Activate()
                } catch { /* 激活失败不影响恢复结果 */ }
            }
            if (snapshot.freeze) {
                restoreFreezeState(wb, snapshot.freeze)
            }
        } finally {
            if (alertsSuppressed) {
                try { A.DisplayAlerts = prevAlerts === undefined ? true : prevAlerts } catch { /* ignore */ }
            }
        }
    })

    try { app().Calculate() } catch { /* 重算失败不影响恢复结果 */ }

    return {
        ok: true,
        id: snapshot.id || '',
        doc: wb.Name || '',
        restoreMode,
        restoredSheets,
        recreatedSheets,
        deletedSheets,
        ...(cleanedBackups.length ? { cleanedBackups } : {}),
        extraSheetsRemaining,
        restoredCells,
        formulas,
        repairedFormulas,
        fallbackValueFormulas,
        skippedFormulas,
        ...(warnings.length ? { warnings } : {}),
        ...catchTracker.summary()
    }
}

/**
 * 对比检查点快照与当前工作簿的实时差异（只读，不改表）。
 *
 * @param {object} snapshot 完整检查点快照
 * @param {object} [opt]
 * @param {string} [opt.book]
 * @param {number} [opt.sampleLimit] 每表最多采样多少条单元格差异（默认 12）
 * @returns {object}
 */
export function diffWorkbookCheckpoint(snapshot, opt = {}) {
    if (!snapshot || !Array.isArray(snapshot.sheets)) {
        throw codedError('EARGS', '存档快照数据无效', { hint: '请从存档列表或 captureWorkbookCheckpoint 重新获取有效快照后再对比。' })
    }
    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')

    const sampleLimit = Math.max(1, Number(opt.sampleLimit) || 12)
    const curNormal = splitBackups(sheetNames(wb)).normal
    const knownSnapSheets = new Set([
        ...snapshot.sheets.map((s) => s.name),
        ...(Array.isArray(snapshot.skippedSheets) ? snapshot.skippedSheets.map((s) => s.name) : [])
    ])
    const addedSheets = curNormal.filter((n) => !knownSnapSheets.has(n))
    const deletedSheets = []
    const sheets = []
    let changedSheets = 0
    let changedCells = 0

    for (const snap of snapshot.sheets) {
        let ws = null
        try {
            ws = sheetIn(wb, snap.name)
        } catch {
            ws = null
        }
        if (!ws) {
            deletedSheets.push(snap.name)
            const cnt = Number(snap.cellCount) || 0
            changedSheets++
            changedCells += cnt
            sheets.push({
                name: snap.name,
                status: 'deleted',
                changedCells: cnt,
                samples: []
            })
            continue
        }

        const sb = !snap.empty && snap.used ? snap.used : null
        const curUsed = usedBounds(ws)
        let cmpBox
        if (snap.partialRange && snap.used) {
            cmpBox = snap.used
        } else if (sb && curUsed) {
            const r1 = Math.min(sb.row1, curUsed.row1)
            const c1 = Math.min(sb.col1, curUsed.col1)
            const r2 = Math.max(sb.row2, curUsed.row2)
            const c2 = Math.max(sb.col2, curUsed.col2)
            cmpBox = { row1: r1, col1: c1, row2: r2, col2: c2, rows: r2 - r1 + 1, cols: c2 - c1 + 1 }
        } else {
            cmpBox = sb || curUsed || { row1: 1, col1: 1, row2: 1, col2: 1, rows: 1, cols: 1 }
        }

        // 超大对比区域跳过逐格比对，只保安全上限
        if (cmpBox.rows * cmpBox.cols > CHECKPOINT_MAX_SHEET_CELLS) {
            sheets.push({
                name: snap.name,
                status: 'oversized',
                partialRange: !!snap.partialRange,
                changedCells: 0,
                samples: []
            })
            continue
        }

        const rg = ws.Range(boxAddr(cmpBox))
        const curVals = readMatrix(ws, rg, cmpBox, 'value', cmpBox.rows)
        const curFmls = readMatrix(ws, rg, cmpBox, 'formula', cmpBox.rows)
        const sVals = Array.isArray(snap.values) ? snap.values : []
        const sFmls = Array.isArray(snap.formulas) ? snap.formulas : []

        let diffCount = 0
        const samples = []
        for (let i = 0; i < cmpBox.rows; i++) {
            const absR = cmpBox.row1 + i
            const cvr = curVals[i] || []
            const cfr = curFmls[i] || []
            for (let j = 0; j < cmpBox.cols; j++) {
                const absC = cmpBox.col1 + j
                let sv = ''
                let sf = ''
                if (sb && absR >= sb.row1 && absR <= sb.row2 && absC >= sb.col1 && absC <= sb.col2) {
                    const si = absR - sb.row1
                    const sj = absC - sb.col1
                    sv = (sVals[si] || [])[sj]
                    sf = (sFmls[si] || [])[sj]
                }
                const savedVal = cellDisplayOf(sv, sf)
                const curVal = cellDisplayOf(cvr[j], cfr[j])
                if (normVal(savedVal) !== normVal(curVal)) {
                    diffCount++
                    if (samples.length < sampleLimit) {
                        samples.push({
                            addr: cellRef(absR, absC),
                            saved: savedVal === '' ? '∅' : String(savedVal),
                            current: curVal === '' ? '∅' : String(curVal)
                        })
                    }
                }
            }
        }

        let mergeChanged = false
        try {
            const curM = (mergeAreasOf(ws, cmpBox).areas || []).slice().sort().join(',')
            const snapM = (Array.isArray(snap.merges) ? snap.merges : []).slice().sort().join(',')
            mergeChanged = curM !== snapM
        } catch { /* ignore */ }

        const modified = diffCount > 0 || mergeChanged
        if (modified) {
            changedSheets++
            changedCells += diffCount
        }
        sheets.push({
            name: snap.name,
            status: modified ? 'modified' : 'unchanged',
            partialRange: !!snap.partialRange,
            changedCells: diffCount,
            mergeChanged,
            samples
        })
    }

    if (addedSheets.length) changedSheets += addedSheets.length

    return {
        doc: wb.Name || '',
        snapshotDoc: snapshot.doc || '',
        matchedDoc: !snapshot.doc || !wb.Name || snapshot.doc === wb.Name,
        changedSheets,
        changedCells,
        addedSheets,
        deletedSheets,
        sheets
    }
}

/**
 * 列出当前工作簿内所有 `_备份_*` 工作表及其源表/区域元信息（按时间倒序）。
 *
 * @param {object} [opt]
 * @param {string} [opt.book]
 * @returns {{ open: boolean, book: string, backups: Array }}
 */
export function listSheetBackups(opt = {}) {
    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) return { open: false, book: '', backups: [] }

    let names = []
    try {
        names = sheetNames(wb).filter((n) => String(n).startsWith(BACKUP_PREFIX))
    } catch {
        names = []
    }

    const backups = names
        .slice()
        .sort()
        .reverse()
        .map((n) => {
            const meta = backupMetaOf(n)
            return {
                backup: n,
                sourceSheet: meta ? meta.sourceSheet : backupSourceOf(n),
                ...(meta ? { address: meta.address, rows: meta.rows, cols: meta.cols, at: meta.at } : {}),
                ...(meta?.at ? { atText: new Date(meta.at).toISOString().slice(5, 16).replace('T', ' ') } : {})
            }
        })

    return {
        open: true,
        book: wb.Name || '',
        backups
    }
}
