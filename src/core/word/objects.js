/**
 * word/objects.js —— 原生表格全功能编辑（含三线表/排序/CSV）、书签、图片、超链接、脚注/尾注与题注管理
 */

import {
    CAPTION_RE, INTERNAL_BM_RE, REF_TITLE_RE, TOC_HL_SUB_RE, activeDoc, assertValidColor, assertValidEnum, assertValidUnit,
    assertWritableDoc, cleanRangeToRawRange, cleanWordText, codedError, countBookmarkBreakdown, countBookmarks,
    countEndnotes, countFootnotes, countHyperlinkBreakdown, countHyperlinks, countInlineShapes, countTables,
    findReferencesRangeEnd, locateNoteAnchor, parseWordFieldDisplay, pruneOrphanTocBookmarks, readAllParagraphs, readColWidthsCm,
    readParaFormat, resolveAnchorRange, resolveParaIndex, scanTableBlankCells, toBgr, unitToPt
} from './base.js'
import { insertHeading, insertText } from './edit.js'
import { pushWordUndo } from './doc.js'

const ALIGN_MAP = { left: 0, center: 1, right: 2, justify: 3 }
const VALIGN_MAP = { top: 0, center: 1, middle: 1, bottom: 3 }

function setBorderLine(bordersObj, key, style, width = 6, color = '#000000') {
    if (!bordersObj) return
    const codeMap = { top: -1, left: -2, bottom: -3, right: -4, insideH: -5, insideV: -6 }
    const code = codeMap[key]
    if (!code || typeof bordersObj.Item !== 'function') return
    try {
        const b = bordersObj.Item(code)
        if (!b) return
        b.LineStyle = style
        b.LineWidth = width
        b.Color = toBgr(color)
    } catch { /* ignore */ }
}

/** 套用表格样式预设（grid / three_line 三线表 / modern / plain）。 */
export function applyTableStyle(tbl, opt = {}) {
    if (!tbl) return
    const preset = String(opt.stylePreset || opt.style || 'grid').toLowerCase()
    const rn = Number(tbl.Rows && tbl.Rows.Count) || 0
    const cn = Number(tbl.Columns && tbl.Columns.Count) || 0
    const borderColor = opt.borderColor || (preset === 'modern' ? '#CBD5E1' : '#000000')
    const headerBg = opt.headerBg !== undefined
        ? opt.headerBg
        : (preset === 'modern' ? '#1F4E78' : (preset === 'grid' ? '#F3F4F6' : null))
    const headerTextColor = opt.headerTextColor !== undefined
        ? opt.headerTextColor
        : (preset === 'modern' ? '#FFFFFF' : null)
    const zebraBg = opt.zebraBg !== undefined ? opt.zebraBg : (preset === 'modern' ? '#F8FAFC' : null)

    if (tbl.Borders) {
        if (preset === 'plain') {
            tbl.Borders.Enable = 0
        } else if (preset === 'three_line' || preset === 'academic' || preset === '三线表') {
            tbl.Borders.Enable = 0
            setBorderLine(tbl.Borders, 'top', 1, 12, '#000000')    // 1.5pt 顶线
            setBorderLine(tbl.Borders, 'bottom', 1, 12, '#000000') // 1.5pt 底线
            setBorderLine(tbl.Borders, 'insideH', 0, 0, '#000000')
            setBorderLine(tbl.Borders, 'insideV', 0, 0, '#000000')
            setBorderLine(tbl.Borders, 'left', 0, 0, '#000000')
            setBorderLine(tbl.Borders, 'right', 0, 0, '#000000')
            // 表头下方 0.75pt 栏目线
            if (rn >= 1) {
                for (let c = 1; c <= cn; c++) {
                    try { setBorderLine(tbl.Cell(1, c).Borders, 'bottom', 1, 6, '#000000') } catch { /* ignore */ }
                }
            }
        } else if (preset === 'modern') {
            tbl.Borders.Enable = 0
            setBorderLine(tbl.Borders, 'top', 1, 8, borderColor)
            setBorderLine(tbl.Borders, 'bottom', 1, 8, borderColor)
            setBorderLine(tbl.Borders, 'insideH', 1, 4, borderColor)
            setBorderLine(tbl.Borders, 'insideV', 0, 0, borderColor)
        } else {
            tbl.Borders.Enable = 1
            setBorderLine(tbl.Borders, 'top', 1, 4, borderColor)
            setBorderLine(tbl.Borders, 'bottom', 1, 4, borderColor)
            setBorderLine(tbl.Borders, 'left', 1, 4, borderColor)
            setBorderLine(tbl.Borders, 'right', 1, 4, borderColor)
            setBorderLine(tbl.Borders, 'insideH', 1, 4, borderColor)
            setBorderLine(tbl.Borders, 'insideV', 1, 4, borderColor)
        }
    }

    if (opt.repeatHeader !== undefined || preset === 'three_line' || preset === 'modern') {
        try {
            const flag = opt.repeatHeader !== undefined ? !!opt.repeatHeader : true
            // 必须先将整表所有行清零，再仅对第 1 行设 HeadingFormat=-1；否则 WPS/Word 会把全表所有行都标记为重复表头导致跨页断行异常
            tbl.Rows.HeadingFormat = 0
            if (rn >= 1 && tbl.Rows && typeof tbl.Rows.Item === 'function') {
                tbl.Rows.Item(1).HeadingFormat = flag ? -1 : 0
            } else if (flag) {
                tbl.Rows.HeadingFormat = -1
            }
        } catch { /* ignore */ }
    }

    for (let r = 1; r <= rn; r++) {
        for (let c = 1; c <= cn; c++) {
            try {
                const cell = tbl.Cell(r, c)
                if (cell.Shading) {
                    if (r === 1 && headerBg) cell.Shading.BackgroundPatternColor = toBgr(headerBg)
                    else if (r > 1 && zebraBg && r % 2 === 1) cell.Shading.BackgroundPatternColor = toBgr(zebraBg)
                    else if (preset === 'three_line' || preset === 'academic' || preset === '三线表' || preset === 'plain') {
                        try { cell.Shading.BackgroundPatternColor = 0xFFFFFF } catch { /* ignore */ }
                    }
                }
                if (cell.Range && cell.Range.Font) {
                    if (r === 1 && (opt.headerBold !== false) && (preset === 'three_line' || preset === 'modern' || preset === 'grid')) {
                        cell.Range.Font.Bold = true
                    }
                    if (r === 1 && headerTextColor) cell.Range.Font.Color = toBgr(headerTextColor)
                    else if (r === 1 && !opt.color && (preset === 'three_line' || preset === 'academic' || preset === '三线表' || preset === 'plain')) {
                        // 切回三线表/无边框时重置可能残留的白字表头，避免白底白字不可见
                        try {
                            const curC = Number(cell.Range.Font.Color)
                            if (curC === 0xFFFFFF || curC === 16777215) cell.Range.Font.Color = 0x000000
                        } catch { /* ignore */ }
                    }
                    if (opt.fontName) cell.Range.Font.Name = String(opt.fontName)
                    if (opt.fontNameEastAsia) {
                        try { cell.Range.Font.NameFarEast = String(opt.fontNameEastAsia) } catch { cell.Range.Font.Name = String(opt.fontNameEastAsia) }
                    }
                    if (opt.fontNameAscii) {
                        try { cell.Range.Font.NameAscii = String(opt.fontNameAscii) } catch { /* ignore */ }
                    }
                    if (opt.size !== undefined) cell.Range.Font.Size = Number(opt.size)
                    if (opt.italic !== undefined) cell.Range.Font.Italic = !!opt.italic
                    if (opt.bold !== undefined && !(r === 1 && opt.headerBold !== false)) cell.Range.Font.Bold = !!opt.bold
                    if (opt.color && !(r === 1 && headerTextColor)) cell.Range.Font.Color = toBgr(opt.color)
                }
                if (cell.Range && cell.Range.ParagraphFormat) {
                    const al = Array.isArray(opt.aligns) ? opt.aligns[c - 1] : (opt.cellAlign !== undefined ? opt.cellAlign : opt.align)
                    if (al !== undefined) cell.Range.ParagraphFormat.Alignment = ALIGN_MAP[String(al).toLowerCase()] ?? 0
                    if (opt.lineSpacing !== undefined && Number.isFinite(Number(opt.lineSpacing)) && Number(opt.lineSpacing) > 0) {
                        try {
                            cell.Range.ParagraphFormat.LineSpacingRule = 4
                            cell.Range.ParagraphFormat.LineSpacing = Number(opt.lineSpacing)
                        } catch { /* ignore */ }
                    }
                }
                if (opt.vAlign !== undefined) {
                    cell.VerticalAlignment = VALIGN_MAP[String(opt.vAlign).toLowerCase()] ?? 1
                }
            } catch { /* skip merged */ }
        }
    }

    if (Array.isArray(opt.colWidths) && opt.colWidths.length) {
        const unit = opt.widthUnit || 'cm'
        for (let c = 0; c < Math.min(cn, opt.colWidths.length); c++) {
            const wPt = unitToPt(opt.colWidths[c], unit)
            if (Number.isFinite(wPt) && wPt > 0) {
                try { tbl.Columns.Item(c + 1).Width = wPt } catch { /* ignore */ }
            }
        }
    }
}

/** 读回表格边框与表头重复属性并推断预设样式，用于校验 three_line/grid/modern/plain 是否真正落盘。 */
function readTableStyleSummary(tbl) {
    const readBorder = (bordersObj, code) => {
        if (!bordersObj || typeof bordersObj.Item !== 'function') return null
        try {
            const b = bordersObj.Item(code)
            if (!b) return null
            const rawStyle = Number(b.LineStyle) || 0
            const rawWidth = Number(b.LineWidth) || 0
            // 真机 WPS/Word：部分行有边框、部分行无边框时（典型三线表：仅表头行有底线），
            // 表级 insideH(-5) 会返回 wdLineStyleUndefined(9999999) / 混合态。
            if (rawStyle === 9999999 || rawWidth === 9999999) {
                return { enabled: false, mixed: true, style: rawStyle, widthPt: null }
            }
            return { enabled: rawStyle !== 0 && rawWidth !== 0, mixed: false, style: rawStyle, widthPt: Math.round((rawWidth / 8) * 100) / 100 }
        } catch { return null }
    }
    const borders = tbl && tbl.Borders
    const top = readBorder(borders, -1)
    const left = readBorder(borders, -2)
    const bottom = readBorder(borders, -3)
    const right = readBorder(borders, -4)
    const insideH = readBorder(borders, -5)
    const insideV = readBorder(borders, -6)
    const rowCount = Number(tbl && tbl.Rows && tbl.Rows.Count) || 0
    let headerBottom = null
    let bodyInsideH = null
    try {
        if (rowCount >= 1 && typeof tbl.Cell === 'function') {
            headerBottom = readBorder(tbl.Cell(1, 1).Borders, -3)
        }
        if (rowCount >= 3 && typeof tbl.Cell === 'function') {
            bodyInsideH = readBorder(tbl.Cell(2, 1).Borders, -3)
        }
    } catch { /* ignore */ }
    let repeatHeader = null
    try {
        if (rowCount >= 1 && tbl && tbl.Rows && typeof tbl.Rows.Item === 'function') {
            const r1Hf = tbl.Rows.Item(1).HeadingFormat
            if (r1Hf !== undefined) repeatHeader = Number(r1Hf) === -1 || r1Hf === true
        }
        if (repeatHeader === null && tbl && tbl.Rows && tbl.Rows.HeadingFormat !== undefined) {
            const allHf = Number(tbl.Rows.HeadingFormat)
            repeatHeader = allHf === -1
        }
    } catch { repeatHeader = null }
    const noVertical = (!left || !left.enabled) && (!right || !right.enabled) && (!insideV || !insideV.enabled)
    const noBodyH = bodyInsideH ? !bodyInsideH.enabled : (!insideH || !insideH.enabled)
    const allOff = [top, left, bottom, right, insideH, insideV].every((x) => !x || (!x.enabled && !x.mixed))
    let inferredPreset = 'custom'
    if (allOff && (!headerBottom || !headerBottom.enabled)) inferredPreset = 'plain'
    else if (top && top.enabled && bottom && bottom.enabled && noVertical && headerBottom && headerBottom.enabled && noBodyH) inferredPreset = 'three_line'
    else if (top && top.enabled && bottom && bottom.enabled && noVertical && ((insideH && insideH.enabled) || (bodyInsideH && bodyInsideH.enabled))) inferredPreset = 'modern'
    else if (top && top.enabled && bottom && bottom.enabled && left && left.enabled && right && right.enabled && insideH && insideH.enabled && insideV && insideV.enabled) inferredPreset = 'grid'
    return {
        inferredPreset,
        repeatHeader,
        topBorderPt: top ? (top.enabled ? top.widthPt : 0) : null,
        bottomBorderPt: bottom ? (bottom.enabled ? bottom.widthPt : 0) : null,
        headerBottomBorderPt: headerBottom ? (headerBottom.enabled ? headerBottom.widthPt : 0) : null,
        insideHEnabled: bodyInsideH ? bodyInsideH.enabled : (insideH ? insideH.enabled : null),
        insideVEnabled: insideV ? insideV.enabled : null,
        outerVerticalEnabled: (left && left.enabled) || (right && right.enabled) ? true : (left && right ? false : null)
    }
}

/** 读取指定序号的 Word 表格（1-based，兼容合并单元格）。 */
export function readWordTable(opt = {}) {
    const doc = activeDoc()
    const total = countTables(doc)
    const idx = Number.isFinite(Number(opt.tableIndex)) && Number(opt.tableIndex) >= 1 ? Math.floor(Number(opt.tableIndex)) : 1
    if (total === 0 || idx > total) {
        const avail = listTableSummary(doc)
        throw codedError('ENOENT', `文档中没有第 ${idx} 个表格（共 ${total} 个表格）`, {
            hint: total > 0 ? `现有表格：${avail.join('、')}。请先调 manage_word_table({ action: "list" }) 查看表头与规模。` : '当前文档无原生表格，可先用 insert_word_table 创建。'
        })
    }
    const tbl = doc.Tables.Item(idx)
    const rows = Number(tbl && tbl.Rows && tbl.Rows.Count) || 0
    const cols = Number(tbl && tbl.Columns && tbl.Columns.Count) || 0
    const maxRows = Number.isFinite(Number(opt.maxRows)) && Number(opt.maxRows) > 0 ? Math.floor(Number(opt.maxRows)) : 100
    const takeRows = Math.min(rows, maxRows)
    const data = []
    let mergedCellsSkipped = 0
    for (let r = 1; r <= takeRows; r++) {
        const line = []
        for (let c = 1; c <= cols; c++) {
            try { line.push(cleanWordText(tbl.Cell(r, c).Range.Text)) } catch { line.push(''); mergedCellsSkipped++ }
        }
        data.push(line)
    }
    return {
        doc: String(doc.Name || ''),
        tableIndex: idx,
        tableCount: total,
        totalTablesCount: total,
        rows,
        cols,
        styleSummary: readTableStyleSummary(tbl),
        colWidthsCm: readColWidthsCm(tbl),
        fontSummary: (() => {
            try {
                const headerFmt = rows >= 1 && cols >= 1 ? readParaFormat({ Range: tbl.Cell(1, 1).Range, Format: tbl.Cell(1, 1).Range && tbl.Cell(1, 1).Range.ParagraphFormat }) : null
                const bodyFmt = rows >= 2 && cols >= 1 ? readParaFormat({ Range: tbl.Cell(2, 1).Range, Format: tbl.Cell(2, 1).Range && tbl.Cell(2, 1).Range.ParagraphFormat }) : null
                return {
                    ...(headerFmt ? { header: { fontNameEastAsia: headerFmt.fontNameEastAsia, fontNameAscii: headerFmt.fontNameAscii, size: headerFmt.size, bold: headerFmt.bold } } : {}),
                    ...(bodyFmt ? { body: { fontNameEastAsia: bodyFmt.fontNameEastAsia, fontNameAscii: bodyFmt.fontNameAscii, size: bodyFmt.size, bold: bodyFmt.bold } } : {})
                }
            } catch { return null }
        })(),
        truncated: rows > takeRows,
        ...(mergedCellsSkipped ? { mergedCellsSkipped } : {}),
        data
    }
}

/** 在 Word 文档中插入原生表格（支持三线表/现代/网格预设、列宽、对齐、表头重复与表题）。 */
export function insertWordTable(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const headers = Array.isArray(opt.headers) ? opt.headers : []
    const rowsData = Array.isArray(opt.data) ? opt.data : []
    const grid = headers.length ? [headers, ...rowsData] : rowsData
    if (!grid.length || !Array.isArray(grid[0]) || !grid[0].length) {
        throw codedError('EARGS', 'insert_word_table 需要提供非空 headers 或二维数组 data', { hint: '示例：{ headers: ["列1","列2"], data: [["A","1"]] }。' })
    }
    if (!doc.Tables || !doc.Tables.Add) throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持 Tables.Add 创建表格')

    if (opt.skipUndo !== true) pushWordUndo('插入表格前自动快照')
    const defaultPos = opt.position || ((opt.paraIndex !== undefined || opt.match) ? 'after' : 'end')
    let chainPos = defaultPos
    let chainPara = opt.paraIndex
    let chainMatch = opt.match
    let titleRes = null
    if (opt.title) {
        titleRes = insertHeading({ text: String(opt.title), level: Number(opt.titleLevel) || 2, position: chainPos, paraIndex: chainPara, match: chainMatch, skipUndo: true })
        if (titleRes && titleRes.insertedRange && titleRes.insertedRange.endPara) {
            chainPos = 'after'
            chainPara = titleRes.insertedRange.endPara
            chainMatch = undefined
        }
    }
    let capRes = null
    if (opt.caption) {
        capRes = manageCaptions({ action: 'add', label: '表', text: String(opt.caption), position: chainPos, paraIndex: chainPara, match: chainMatch, skipUndo: true })
        if (capRes && capRes.insertedRange && capRes.insertedRange.endPara) {
            chainPos = 'after'
            chainPara = capRes.insertedRange.endPara
            chainMatch = undefined
        }
    }

    const rowCount = grid.length
    const colCount = Math.max(...grid.map((r) => (Array.isArray(r) ? r.length : 0)))
    const anchorRes = resolveAnchorRange(doc, { position: chainPos, paraIndex: chainPara, match: chainMatch })
    let tblRng = anchorRes.rng
    // 真机 WPS：在标题段落边缘直接 Tables.Add 会导致所有单元格继承标题样式（污染大纲）。
    // 先插入一个独立的「正文」空段并将表格挂到该段，同时显式清空表内 OutlineLevel。
    if (typeof doc._insertParagraphs !== 'function' && (anchorRes.mode === 'after' || anchorRes.mode === 'before' || anchorRes.mode === 'end')) {
        try {
            if (anchorRes.mode === 'before' && typeof tblRng.InsertBefore === 'function') {
                tblRng.InsertBefore('\r')
                tblRng = doc.Range(tblRng.Start, tblRng.Start)
            } else if (typeof tblRng.InsertAfter === 'function') {
                const needLead = anchorRes.mode === 'end' && Number(doc.Paragraphs && doc.Paragraphs.Count) > 0 &&
                    cleanWordText(doc.Paragraphs.Item(doc.Paragraphs.Count).Range.Text).trim().length > 0
                tblRng.InsertAfter(needLead ? '\r\r' : '\r')
                const pos = anchorRes.mode === 'after' && anchorRes.targetIdx
                    ? Math.min(Number(doc.Content.End) - 1, doc.Paragraphs.Item(Math.min(doc.Paragraphs.Count, anchorRes.targetIdx + 1)).Range.Start)
                    : Math.max(0, Number(doc.Content.End) - 1)
                tblRng = doc.Range(pos, pos)
            }
            if (tblRng.ParagraphFormat) tblRng.ParagraphFormat.OutlineLevel = 10
            try { tblRng.Style = doc.Styles.Item(-1) } catch { try { tblRng.Style = '正文' } catch { /* ignore */ } }
        } catch { /* fallback to original rng */ }
    }
    const tbl = doc.Tables.Add(tblRng, rowCount, colCount)
    try { if (tbl.Range && tbl.Range.ParagraphFormat) tbl.Range.ParagraphFormat.OutlineLevel = 10 } catch { /* ignore */ }
    try { if (tbl.Range && doc.Styles) tbl.Range.Style = doc.Styles.Item(-1) } catch { try { if (tbl.Range) tbl.Range.Style = '正文' } catch { /* ignore */ } }

    for (let r = 1; r <= rowCount; r++) {
        const line = Array.isArray(grid[r - 1]) ? grid[r - 1] : []
        for (let c = 1; c <= colCount; c++) {
            const val = line[c - 1] === undefined || line[c - 1] === null ? '' : String(line[c - 1])
            try {
                const cell = tbl.Cell(r, c)
                if (cell && cell.Range) {
                    try { if (cell.Range.ParagraphFormat) cell.Range.ParagraphFormat.OutlineLevel = 10 } catch { /* ignore */ }
                    cell.Range.Text = val
                    if (headers.length && r === 1 && cell.Range.Font) cell.Range.Font.Bold = true
                }
            } catch { /* ignore */ }
        }
    }
    applyTableStyle(tbl, {
        stylePreset: opt.stylePreset || opt.style || 'grid',
        headerBg: opt.headerBg,
        zebraBg: opt.zebraBg,
        borderColor: opt.borderColor,
        colWidths: opt.colWidths,
        widthUnit: opt.widthUnit,
        aligns: opt.aligns,
        cellAlign: opt.cellAlign,
        vAlign: opt.vAlign,
        repeatHeader: opt.repeatHeader,
        fontName: opt.fontName,
        size: opt.size
    })
    // 通过 Range.Start 匹配真实插入的 tableIndex（插入在已有表格之前时未必等于 countTables）
    let realTableIndex = countTables(doc)
    try {
        const targetStart = tbl && tbl.Range ? Number(tbl.Range.Start) : NaN
        if (Number.isFinite(targetStart)) {
            const totalT = countTables(doc)
            for (let ti = 1; ti <= totalT; ti++) {
                try {
                    const cand = doc.Tables.Item(ti)
                    if (cand && cand.Range && Number(cand.Range.Start) === targetStart) {
                        realTableIndex = ti
                        break
                    }
                } catch { /* ignore */ }
            }
        }
    } catch { /* fallback to countTables */ }
    return {
        created: true,
        doc: String(doc.Name || ''),
        tableIndex: realTableIndex,
        rows: rowCount,
        cols: colCount,
        stylePreset: opt.stylePreset || opt.style || 'grid',
        ...(titleRes ? { titleInserted: String(opt.title), titleParaIndex: titleRes.insertedRange ? titleRes.insertedRange.startPara : undefined } : {}),
        ...(capRes && 'caption' in capRes ? { captionInserted: capRes.caption, captionParaIndex: ('insertedRange' in capRes && capRes.insertedRange) ? capRes.insertedRange.startPara : undefined } : {})
    }
}

function listTableSummary(doc) {
    const out = []
    const total = countTables(doc)
    for (let t = 1; t <= total; t++) {
        try {
            const tbl = doc.Tables.Item(t)
            out.push(`表${t}(${Number(tbl.Rows.Count) || 0}×${Number(tbl.Columns.Count) || 0})`)
        } catch { out.push(`表${t}`) }
    }
    return out
}

function listBookmarkNames(doc, max = 12) {
    const out = []
    const bms = doc && doc.Bookmarks
    if (!bms) return out
    const n = countBookmarks(doc)
    for (let i = 1; i <= n; i++) {
        try {
            const nm = String((bms.Item(i) && bms.Item(i).Name) || '')
            if (nm && !/^_(?:Toc\d+|GoBack|Hlk\d+|Ref\d+)$/i.test(nm)) out.push(nm)
        } catch { /* ignore */ }
        if (out.length >= max) break
    }
    return out
}

/**
 * 原生 Word 表格全功能管理：
 *   list | read | write_cell | write_data | add_row | delete_row | add_col | delete_col
 *   merge_cells | split_cell | style | set_widths | autofit | sort | to_csv | delete
 */
export function manageWordTable(opt = {}) {
    const doc = activeDoc()
    const action = String(opt.action || 'list').toLowerCase()
    const total = countTables(doc)

    if (action === 'list') {
        const tables = []
        for (let t = 1; t <= total; t++) {
            try {
                const tbl = doc.Tables.Item(t)
                const rn = Number(tbl.Rows.Count) || 0
                const cn = Number(tbl.Columns.Count) || 0
                const headerPreview = []
                if (rn >= 1) {
                    for (let c = 1; c <= cn; c++) {
                        try {
                            headerPreview.push(cleanWordText(tbl.Cell(1, c).Range.Text).slice(0, 20))
                        } catch {
                            headerPreview.push('(合并)')
                        }
                    }
                }
                const blankScan = scanTableBlankCells(tbl)
                tables.push({
                    tableIndex: t,
                    rows: rn,
                    cols: cn,
                    headers: headerPreview,
                    blankCells: blankScan.blankCells,
                    styleSummary: readTableStyleSummary(tbl),
                    colWidthsCm: readColWidthsCm(tbl),
                    ...(blankScan.blankCellCoords.length ? { blankCellCoords: blankScan.blankCellCoords } : {}),
                    ...(blankScan.blankCellCoordsTruncated ? { blankCellCoordsTruncated: true } : {}),
                    ...(blankScan.mergedCellsSkipped ? { mergedCellsSkipped: blankScan.mergedCellsSkipped } : {})
                })
            } catch { /* ignore */ }
        }
        return { doc: String(doc.Name || ''), count: total, totalTablesCount: total, tables }
    }

    const idx = Number.isFinite(Number(opt.tableIndex)) && Number(opt.tableIndex) >= 1 ? Math.floor(Number(opt.tableIndex)) : 1
    if (total === 0 || idx > total) {
        const avail = listTableSummary(doc)
        throw codedError('ENOENT', `文档中没有第 ${idx} 个表格（共 ${total} 个表格）`, {
            hint: total > 0 ? `现有表格：${avail.join('、')}。请先调 manage_word_table({ action: "list" }) 查看表头与规模。` : '当前文档无原生表格，可先用 insert_word_table 创建。'
        })
    }
    const tbl = doc.Tables.Item(idx)
    const rn = Number(tbl.Rows.Count) || 0
    const cn = Number(tbl.Columns.Count) || 0

    if (action === 'read') return readWordTable({ tableIndex: idx, maxRows: opt.maxRows })

    if (action === 'to_csv') {
        const rd = readWordTable({ tableIndex: idx, maxRows: opt.maxRows || 1000 })
        const esc = (v) => {
            const s = String(v ?? '')
            return /[,"\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s
        }
        const csv = rd.data.map((row) => row.map(esc).join(',')).join('\n')
        return { doc: String(doc.Name || ''), tableIndex: idx, rows: rd.rows, cols: rd.cols, csv }
    }

    assertWritableDoc(doc)

    if (action === 'write_cell') {
        const r = Math.floor(Number(opt.row))
        const c = Math.floor(Number(opt.col))
        if (!Number.isFinite(r) || !Number.isFinite(c) || r < 1 || c < 1 || r > rn || c > cn) {
            throw codedError('EARGS', `write_cell 坐标 (${opt.row},${opt.col}) 越界（表规模 ${rn}×${cn}）`, { hint: `请传 1 <= row <= ${rn}、1 <= col <= ${cn}；不确定结构先调 read_word_table({ tableIndex: ${idx} })。` })
        }
        const cell = tbl.Cell(r, c)
        if (opt.skipUndo !== true) pushWordUndo(`修改表格 ${idx} 单元格 (${r},${c}) 前自动快照`)
        cell.Range.Text = String(opt.value ?? '')
        if (opt.bold !== undefined && cell.Range.Font) cell.Range.Font.Bold = !!opt.bold
        if (opt.color !== undefined && cell.Range.Font) cell.Range.Font.Color = toBgr(opt.color)
        if (opt.bgColor !== undefined && cell.Shading) cell.Shading.BackgroundPatternColor = toBgr(opt.bgColor)
        if (opt.align !== undefined && cell.Range.ParagraphFormat) cell.Range.ParagraphFormat.Alignment = ALIGN_MAP[String(opt.align).toLowerCase()] ?? 0
        return { updated: true, tableIndex: idx, row: r, col: c, value: String(opt.value ?? '') }
    }

    if (action === 'write_data') {
        if (!Array.isArray(opt.data) || !opt.data.length) throw codedError('EARGS', 'write_data 需要提供二维数组 data', { hint: '示例：data: [["甲","10"],["乙","20"]]。' })
        const srRaw = opt.startRow !== undefined ? Number(opt.startRow) : 1
        const scRaw = opt.startCol !== undefined ? Number(opt.startCol) : 1
        if (!Number.isFinite(srRaw) || !Number.isFinite(scRaw) || srRaw < 1 || scRaw < 1 || srRaw > rn || scRaw > cn) {
            throw codedError('EARGS', `write_data 起始坐标 (${opt.startRow ?? 1},${opt.startCol ?? 1}) 越界（表规模 ${rn}×${cn}）`, { hint: `合法起始区间为 (1..${rn}, 1..${cn})。` })
        }
        const sr = Math.floor(srRaw)
        const sc = Math.floor(scRaw)
        if (opt.skipUndo !== true) pushWordUndo(`批量写入表格 ${idx} 前自动快照`)
        let cells = 0
        let skippedCells = 0
        for (let i = 0; i < opt.data.length; i++) {
            const rowArr = Array.isArray(opt.data[i]) ? opt.data[i] : [opt.data[i]]
            for (let j = 0; j < rowArr.length; j++) {
                const rr = sr + i
                const cc = sc + j
                if (rr <= rn && cc <= cn) {
                    try { tbl.Cell(rr, cc).Range.Text = String(rowArr[j] ?? ''); cells++ } catch { skippedCells++ }
                } else {
                    skippedCells++
                }
            }
        }
        return { updated: true, tableIndex: idx, cellsUpdated: cells, ...(skippedCells ? { skippedCells } : {}) }
    }

    if (action === 'add_row') {
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 添加行前自动快照`)
        let insertedAtRequested = false
        if (opt.rowIndex !== undefined && typeof tbl._insertRowAt === 'function') {
            tbl._insertRowAt(Math.floor(Number(opt.rowIndex)))
            insertedAtRequested = true
        } else if (tbl.Rows && typeof tbl.Rows.Add === 'function') {
            const reqRow = opt.rowIndex !== undefined ? Math.floor(Number(opt.rowIndex)) : undefined
            const before = reqRow !== undefined && reqRow >= 1 && reqRow <= rn && tbl.Rows.Item ? tbl.Rows.Item(reqRow) : undefined
            if (before) {
                try { tbl.Rows.Add(before); insertedAtRequested = true } catch { tbl.Rows.Add() }
            } else {
                tbl.Rows.Add()
            }
        } else throw codedError('EUNSUPPORTED', '当前宿主不支持表格添加行')
        const targetRow = insertedAtRequested && opt.rowIndex !== undefined
            ? Math.min(Number(tbl.Rows.Count), Math.max(1, Math.floor(Number(opt.rowIndex))))
            : Number(tbl.Rows.Count)
        let skippedCells = 0
        if (Array.isArray(opt.values)) {
            for (let c = 0; c < Math.min(cn, opt.values.length); c++) {
                try { tbl.Cell(targetRow, c + 1).Range.Text = String(opt.values[c] ?? '') } catch { skippedCells++ }
            }
        }
        return {
            added: true, tableIndex: idx, rowIndex: targetRow,
            rows: Number(tbl.Rows.Count), cols: Number(tbl.Columns.Count),
            ...(skippedCells ? { skippedCells } : {})
        }
    }

    if (action === 'delete_row') {
        const r = Math.floor(Number(opt.rowIndex !== undefined ? opt.rowIndex : opt.row))
        if (!Number.isFinite(r) || r < 1 || r > rn) throw codedError('EARGS', `delete_row 行号 ${r} 越界（共 ${rn} 行）`, { hint: `请传 1..${rn} 之间的行号。` })
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 删除第 ${r} 行前自动快照`)
        tbl.Rows.Item(r).Delete()
        return { deleted: true, tableIndex: idx, rowIndex: r, rows: Number(tbl.Rows.Count), cols: Number(tbl.Columns.Count) }
    }

    if (action === 'add_col') {
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 添加列前自动快照`)
        let insertedAtRequested = false
        if (opt.colIndex !== undefined && typeof tbl._insertColAt === 'function') {
            tbl._insertColAt(Math.floor(Number(opt.colIndex)))
            insertedAtRequested = true
        } else if (tbl.Columns && typeof tbl.Columns.Add === 'function') {
            const reqCol = opt.colIndex !== undefined ? Math.floor(Number(opt.colIndex)) : undefined
            const before = reqCol !== undefined && reqCol >= 1 && reqCol <= cn && tbl.Columns.Item ? tbl.Columns.Item(reqCol) : undefined
            if (before) {
                try { tbl.Columns.Add(before); insertedAtRequested = true } catch { tbl.Columns.Add() }
            } else {
                tbl.Columns.Add()
            }
        } else throw codedError('EUNSUPPORTED', '当前宿主不支持表格添加列')
        const targetCol = insertedAtRequested && opt.colIndex !== undefined
            ? Math.min(Number(tbl.Columns.Count), Math.max(1, Math.floor(Number(opt.colIndex))))
            : Number(tbl.Columns.Count)
        let skippedCells = 0
        if (Array.isArray(opt.values)) {
            for (let r = 0; r < Math.min(rn, opt.values.length); r++) {
                try { tbl.Cell(r + 1, targetCol).Range.Text = String(opt.values[r] ?? '') } catch { skippedCells++ }
            }
        }
        return {
            added: true, tableIndex: idx, colIndex: targetCol,
            rows: Number(tbl.Rows.Count), cols: Number(tbl.Columns.Count),
            ...(skippedCells ? { skippedCells } : {})
        }
    }

    if (action === 'delete_col') {
        const c = Math.floor(Number(opt.colIndex !== undefined ? opt.colIndex : opt.col))
        if (!Number.isFinite(c) || c < 1 || c > cn) throw codedError('EARGS', `delete_col 列号 ${c} 越界（共 ${cn} 列）`, { hint: `请传 1..${cn} 之间的列号。` })
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 删除第 ${c} 列前自动快照`)
        tbl.Columns.Item(c).Delete()
        return { deleted: true, tableIndex: idx, colIndex: c, rows: Number(tbl.Rows.Count), cols: Number(tbl.Columns.Count) }
    }

    if (action === 'merge_cells') {
        const sr = Math.floor(Number(opt.startRow))
        const sc = Math.floor(Number(opt.startCol))
        const er = Math.floor(Number(opt.endRow))
        const ec = Math.floor(Number(opt.endCol))
        if (![sr, sc, er, ec].every((v) => Number.isFinite(v) && v >= 1) || er < sr || ec < sc || er > rn || ec > cn) {
            throw codedError('EARGS', `merge_cells 范围非法（表规模 ${rn}×${cn}）`, { hint: `需满足 1 <= startRow <= endRow <= ${rn} 且 1 <= startCol <= endCol <= ${cn}。` })
        }
        const anchor = tbl.Cell(sr, sc)
        const target = tbl.Cell(er, ec)
        if (typeof anchor.Merge !== 'function') throw codedError('EUNSUPPORTED', '当前宿主不支持合并表格单元格')
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 合并单元格前自动快照`)
        anchor.Merge(target)
        return { merged: true, tableIndex: idx, range: `(${sr},${sc})-(${er},${ec})` }
    }

    if (action === 'split_cell') {
        const r = Math.floor(Number(opt.row))
        const c = Math.floor(Number(opt.col))
        if (!Number.isFinite(r) || !Number.isFinite(c) || r < 1 || c < 1 || r > rn || c > cn) {
            throw codedError('EARGS', `split_cell 坐标 (${opt.row},${opt.col}) 越界（表规模 ${rn}×${cn}）`, { hint: `合法坐标为 (1..${rn}, 1..${cn})。` })
        }
        const numRows = Math.floor(Number(opt.numRows !== undefined ? opt.numRows : 1))
        const numCols = Math.floor(Number(opt.numCols !== undefined ? opt.numCols : 2))
        if (!Number.isFinite(numRows) || !Number.isFinite(numCols) || numRows < 1 || numCols < 1) {
            throw codedError('EARGS', `split_cell 的 numRows/numCols 必须是 >= 1 的整数`, { hint: '示例：split_cell({ tableIndex: 1, row: 1, col: 1, numRows: 1, numCols: 2 })。' })
        }
        const cell = tbl.Cell(r, c)
        if (typeof cell.Split !== 'function') throw codedError('EUNSUPPORTED', '当前宿主不支持拆分表格单元格')
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 拆分单元格前自动快照`)
        cell.Split(numRows, numCols)
        return { split: true, tableIndex: idx, cell: `(${r},${c})`, numRows, numCols }
    }

    if (action === 'style') {
        if (opt.size !== undefined) {
            const sz = Number(opt.size)
            if (!Number.isFinite(sz) || sz <= 0 || sz > 500) {
                throw codedError('EARGS', `manage_word_table(style) 的 size=${opt.size} 非法（需为 1~500 的正数）`, { hint: '常用表内字号：10.5（五号）、9（小五）、11 或 12。' })
            }
        }
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 套用样式前自动快照`)
        applyTableStyle(tbl, opt)
        let fontSummary = null
        try {
            const hf = rn >= 1 && cn >= 1 ? readParaFormat({ Range: tbl.Cell(1, 1).Range, Format: tbl.Cell(1, 1).Range && tbl.Cell(1, 1).Range.ParagraphFormat }) : null
            const bf = rn >= 2 && cn >= 1 ? readParaFormat({ Range: tbl.Cell(2, 1).Range, Format: tbl.Cell(2, 1).Range && tbl.Cell(2, 1).Range.ParagraphFormat }) : null
            fontSummary = { ...(hf ? { header: { size: hf.size, fontNameEastAsia: hf.fontNameEastAsia, fontNameAscii: hf.fontNameAscii, bold: hf.bold } } : {}), ...(bf ? { body: { size: bf.size, fontNameEastAsia: bf.fontNameEastAsia, fontNameAscii: bf.fontNameAscii, bold: bf.bold } } : {}) }
        } catch { /* ignore */ }
        return {
            styled: true,
            tableIndex: idx,
            stylePreset: opt.stylePreset || opt.style || 'grid',
            styleSummary: readTableStyleSummary(tbl),
            ...(fontSummary ? { fontSummary } : {})
        }
    }

    if (action === 'set_widths') {
        if (!Array.isArray(opt.colWidths) || !opt.colWidths.length) throw codedError('EARGS', 'set_widths 需要提供 colWidths 数组', { hint: '示例：colWidths: [3, 6, 4]（默认单位 cm）。' })
        const unit = assertValidUnit(opt.widthUnit || 'cm', false)
        for (let c = 0; c < opt.colWidths.length; c++) {
            const w = Number(opt.colWidths[c])
            if (!Number.isFinite(w) || w <= 0) {
                throw codedError('EARGS', `set_widths 第 ${c + 1} 列宽度非法（收到 ${opt.colWidths[c]}，需为正数）`, { hint: '示例：colWidths: [3, 6, 4]（默认单位 cm）。' })
            }
        }
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 设置列宽前自动快照`)
        for (let c = 0; c < Math.min(cn, opt.colWidths.length); c++) {
            const wPt = unitToPt(opt.colWidths[c], unit)
            tbl.Columns.Item(c + 1).Width = wPt
        }
        return { updated: true, tableIndex: idx, colWidths: opt.colWidths, unit, colWidthsCm: readColWidthsCm(tbl) }
    }

    if (action === 'autofit') {
        const modeMap = { fixed: 0, content: 1, window: 2 }
        const modeKey = assertValidEnum(opt.mode || 'window', Object.keys(modeMap), 'mode')
        const m = modeMap[modeKey]
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 自适应调整前自动快照`)
        if (typeof tbl.AutoFitBehavior === 'function') tbl.AutoFitBehavior(m)
        return { autofit: true, tableIndex: idx, mode: modeKey, colWidthsCm: readColWidthsCm(tbl) }
    }

    if (action === 'sort') {
        const orderKey = assertValidEnum(opt.order || 'asc', ['asc', 'desc'], 'order')
        const hasHeader = opt.header !== false
        const rd = readWordTable({ tableIndex: idx, maxRows: rn })
        if (rd.mergedCellsSkipped > 0) {
            throw codedError('EARGS', `表 ${idx} 含合并单元格（跳过 ${rd.mergedCellsSkipped} 格），按行排序会错位损坏布局`, {
                hint: '请先用 manage_word_table({ action: "split_cell" }) 拆分合并单元格后再排序。'
            })
        }
        const headerRow = hasHeader ? rd.data[0] : null
        const bodyRows = hasHeader ? rd.data.slice(1) : rd.data.slice()
        let colIdx = 0
        if (opt.column !== undefined && (typeof opt.column === 'number' || /^\d+$/.test(String(opt.column).trim()))) {
            const ci = Number(opt.column)
            if (!Number.isFinite(ci) || Math.floor(ci) !== ci || ci < 1 || ci > cn) {
                throw codedError('EARGS', `sort 列号 column=${opt.column} 越界（共 ${cn} 列）`, { hint: `请传 1..${cn} 列号，或直接传表头列名。` })
            }
            colIdx = ci - 1
        } else if (opt.column !== undefined && opt.column !== null && String(opt.column).trim() !== '') {
            if (!headerRow) {
                throw codedError('EARGS', `无表头表格无法按列名「${opt.column}」排序`, {
                    hint: `请传 1..${cn} 列号。`
                })
            }
            const found = headerRow.findIndex((h) => h.trim() === String(opt.column).trim())
            if (found < 0) {
                throw codedError('ENOENT', `未找到表头列「${opt.column}」`, {
                    headers: headerRow,
                    hint: `可用列名：${headerRow.map((h, i) => `${i + 1}:${h.trim() || '(空)'}`).join('、')}；也可直接传 1..${cn} 列号。`
                })
            }
            colIdx = found
        }
        const desc = orderKey === 'desc'
        bodyRows.sort((a, b) => {
            const va = String(a[colIdx] ?? '').trim()
            const vb = String(b[colIdx] ?? '').trim()
            if (va === '' || vb === '') {
                if (va === '' && vb === '') return 0
                return va === '' ? 1 : -1
            }
            const cleanNum = (v) => (/^[-+]?[¥￥$]?\s*\d[\d,]*(?:\.\d+)?\s*%?$/.test(v) ? Number(v.replace(/[¥￥$,%\s]/g, '')) : NaN)
            const na = cleanNum(va)
            const nb = cleanNum(vb)
            const numA = Number.isFinite(na)
            const numB = Number.isFinite(nb)
            // 数值与非数值严格分区：无论升序降序，数值始终排在前面，非数值文本排在后面（满足严格弱序且符合数值列排序直觉）
            if (numA !== numB) return numA ? -1 : 1
            const cmp = (numA && numB) ? na - nb : va.localeCompare(vb, 'zh-CN')
            return desc ? -cmp : cmp
        })
        if (opt.skipUndo !== true) pushWordUndo(`表格 ${idx} 排序前自动快照`)
        const startR = hasHeader ? 2 : 1
        let skippedCells = 0
        for (let i = 0; i < bodyRows.length; i++) {
            for (let c = 0; c < cn; c++) {
                try { tbl.Cell(startR + i, c + 1).Range.Text = bodyRows[i][c] ?? '' } catch { skippedCells++ }
            }
        }
        return { sorted: true, tableIndex: idx, column: colIdx + 1, order: desc ? 'desc' : 'asc', rowsSorted: bodyRows.length, ...(skippedCells ? { skippedCells } : {}) }
    }

    if (action === 'delete') {
        if (opt.skipUndo !== true) pushWordUndo(`删除第 ${idx} 个表格前自动快照`)
        tbl.Delete()
        return { deleted: true, tableIndex: idx, remainingTables: countTables(doc) }
    }

    throw codedError('EARGS', `manage_word_table 不支持的 action="${opt.action}"`, {
        hint: '可选 list / read / write_cell / write_data / add_row / delete_row / add_col / delete_col / merge_cells / split_cell / style / set_widths / autofit / sort / to_csv / delete'
    })
}

/**
 * 书签管理（list / add / read / replace / delete / goto）。
 * 参考 lc2panda/wps-skills `wps_word_insert_bookmark` & `wps_word_replace_bookmark_content`，
 * replace 会自动重建书签防止丢失！
 */
export function manageBookmarks(opt = {}) {
    const doc = activeDoc()
    const bms = doc.Bookmarks
    if (!bms) throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持 Bookmarks 书签接口')
    const action = String(opt.action || 'list').toLowerCase()

    if (action === 'list') {
        const list = []
        const includeInternal = !!opt.includeInternal
        const bmStats = countBookmarkBreakdown(doc)
        const paras = readAllParagraphs(doc)
        const locatePara = (pos) => {
            for (const it of paras) {
                if (pos >= it.start && pos < it.end) return it
            }
            if (paras.length && pos >= paras[paras.length - 1].start) return paras[paras.length - 1]
            return null
        }
        const n = countBookmarks(doc)
        for (let i = 1; i <= n; i++) {
            const b = bms.Item(i)
            if (!b) continue
            const nm = String(b.Name || '')
            const isInternal = INTERNAL_BM_RE.test(nm)
            if (isInternal && !includeInternal) continue
            const start = b.Start != null ? Number(b.Start) : (b.Range ? Number(b.Range.Start) : 0)
            const end = b.End != null ? Number(b.End) : (b.Range ? Number(b.Range.End) : 0)
            const hitPara = locatePara(start)
            list.push({
                name: nm,
                ...(isInternal ? { internal: true } : {}),
                start,
                end,
                ...(hitPara ? { paraIndex: hitPara.index, paraRef: hitPara.paraRef } : {}),
                text: b.Range ? cleanWordText(b.Range.Text).slice(0, 80) : ''
            })
        }
        // 按文档字符偏移升序排列（WPS 内部 Bookmarks 集合常按书签名字典序返回，导致 _Toc7777 排在 _Toc28515 之后）
        list.sort((a, b) => a.start - b.start || a.end - b.end)
        return {
            doc: String(doc.Name || ''),
            count: list.length,
            includeInternal,
            countScope: includeInternal ? 'all_including_internal' : 'user_only',
            countNote: includeInternal
                ? 'count 含用户书签与内部 _Toc* 书签（等于 totalBookmarksCount）。'
                : 'count 仅计用户书签（默认排除内部 _Toc* 书签，总数见 totalBookmarksCount）；若需与 manage_hyperlinks(list) 同口径请传 includeInternal:true。',
            inDocumentOrder: true,
            itemsScanned: n,
            paragraphsScanned: paras.length,
            scannedSource: 'doc.Bookmarks',
            scannedCountNote: 'itemsScanned 为 doc.Bookmarks 集合原始条目数；paragraphsScanned 为用于定位 paraIndex/paraRef 而扫描的 doc.Paragraphs 段数。',
            userBookmarksCount: bmStats.userCount,
            ...(bmStats.tocInternalCount ? { internalTocBookmarksCount: bmStats.tocInternalCount } : {}),
            totalBookmarksCount: bmStats.total,
            ...(bmStats.tocInternalCount && !includeInternal ? { note: `已隐藏 ${bmStats.tocInternalCount} 个目录内部 _Toc* 书签；如需查看请传 includeInternal:true，清理孤立 _Toc 书签请调 action:"prune_toc"。` } : {}),
            bookmarks: list
        }
    }

    if (action === 'prune_toc') {
        assertWritableDoc(doc)
        const pruned = pruneOrphanTocBookmarks(doc)
        const bmStats = countBookmarkBreakdown(doc)
        return {
            pruned,
            doc: String(doc.Name || ''),
            userBookmarksCount: bmStats.userCount,
            internalTocBookmarksCount: bmStats.tocInternalCount,
            totalBookmarksCount: bmStats.total
        }
    }

    const name = String(opt.name || '').trim()
    if (!name) throw codedError('EARGS', `manage_bookmarks(${action}) 需要提供书签名称 name`, { hint: '先调 manage_bookmarks({ action: "list" }) 查看已有书签。' })

    if (action === 'read') {
        if (typeof bms.Exists === 'function' ? !bms.Exists(name) : !bms.Item(name)) {
            const avail = listBookmarkNames(doc)
            throw codedError('ENOENT', `未找到书签「${name}」`, {
                hint: avail.length ? `现有书签：${avail.join('、')}。` : '当前文档没有任何用户书签，可先用 manage_bookmarks({ action: "add", name }) 创建。'
            })
        }
        const bm = bms.Item(name)
        return {
            name,
            start: bm.Range ? Number(bm.Range.Start) : Number(bm.Start || 0),
            end: bm.Range ? Number(bm.Range.End) : Number(bm.End || 0),
            text: bm.Range ? cleanWordText(bm.Range.Text) : ''
        }
    }

    if (action === 'goto') {
        if (typeof bms.Exists === 'function' ? !bms.Exists(name) : !bms.Item(name)) {
            const avail = listBookmarkNames(doc)
            throw codedError('ENOENT', `未找到书签「${name}」`, {
                hint: avail.length ? `现有书签：${avail.join('、')}。` : '当前文档没有任何用户书签。'
            })
        }
        const bm = bms.Item(name)
        if (bm.Range && typeof bm.Range.Select === 'function') bm.Range.Select()
        return { jumped: true, name, start: bm.Range ? Number(bm.Range.Start) : 0 }
    }

    assertWritableDoc(doc)

    if (action === 'add') {
        const cleanName = name.replace(/\s+/g, '_')
        const hasStart = opt.start !== undefined && opt.start !== null
        const hasEnd = opt.end !== undefined && opt.end !== null
        const hasOffsets = hasStart || hasEnd
        const hasParaAnchor = (opt.match !== undefined && opt.match !== null && opt.match !== '') || opt.paraIndex !== undefined
        if (hasOffsets && hasParaAnchor) {
            throw codedError('EARGS',
                'manage_bookmarks(add) 不能同时传 start/end 与 paraIndex/match',
                { hint: 'start/end 是全文 0-based 字符偏移（不是段内相对偏移）。要整段打书签请只传 paraIndex 或 match；要按字符区间打书签请只传 start+end（先用 read_doc({ includeOffsets: true }) 或 find_positions 取偏移）。' })
        }
        if (hasStart !== hasEnd) {
            throw codedError('EARGS', 'manage_bookmarks(add) 的 start 与 end 必须成对传入', { hint: '或改传 paraIndex / match 整段锚定。' })
        }
        let rng = null
        if (hasOffsets) {
            const s = Number(opt.start)
            const e = Number(opt.end)
            if (!Number.isFinite(s) || !Number.isFinite(e) || s < 0 || e < s) {
                throw codedError('EARGS', `manage_bookmarks(add) 无效字符区间 start=${opt.start}, end=${opt.end}`, { hint: '需满足 0 <= start <= end，且为全文字符偏移。' })
            }
            rng = doc.Range(s, e)
        } else if (hasParaAnchor) {
            const pIdx = resolveParaIndex(doc, opt.match || opt.paraIndex)
            const pr = doc.Paragraphs.Item(pIdx).Range
            rng = doc.Range(pr.Start, Math.max(pr.Start, pr.End - 1))
        } else {
            rng = resolveAnchorRange(doc, { position: opt.position || 'selection' }).rng
        }
        if (opt.skipUndo !== true) pushWordUndo(`添加书签「${cleanName}」前自动快照`)
        bms.Add(cleanName, rng)
        const sOut = Number(rng.Start || 0)
        const eOut = Number(rng.End || 0)
        const bmText = cleanWordText(rng.Text)
        const paras = readAllParagraphs(doc)
        const hostPara = paras.find((p) => sOut >= p.start && sOut < p.end) || paras.find((p) => sOut === p.end) || null
        return {
            added: true,
            name: cleanName,
            start: sOut,
            end: eOut,
            text: bmText.slice(0, 120),
            ...(hostPara ? { paraIndex: hostPara.index, paraRef: hostPara.paraRef } : {})
        }
    }

    if (action === 'replace') {
        if (typeof bms.Exists === 'function' ? !bms.Exists(name) : !bms.Item(name)) {
            const avail = listBookmarkNames(doc)
            throw codedError('ENOENT', `未找到书签「${name}」`, {
                hint: avail.length ? `现有书签：${avail.join('、')}；请先 manage_bookmarks({ action: "list" }) 确认名称。` : '当前文档没有任何用户书签。'
            })
        }
        const bm = bms.Item(name)
        const start = Number(bm.Range ? bm.Range.Start : bm.Start) || 0
        const nextText = String(opt.text ?? '')
        const oldText = bm.Range ? cleanWordText(bm.Range.Text) : ''
        if (opt.skipUndo !== true) pushWordUndo(`替换书签「${name}」前自动快照`)
        bm.Range.Text = nextText
        // 替换文本后重建书签，避免书签被 Word/WPS 自动移除
        bms.Add(name, doc.Range(start, start + nextText.length))
        return { replaced: true, name, previousText: oldText, text: nextText, start, end: start + nextText.length }
    }

    if (action === 'delete') {
        if (typeof bms.Exists === 'function' ? !bms.Exists(name) : !bms.Item(name)) {
            const avail = listBookmarkNames(doc)
            throw codedError('ENOENT', `未找到书签「${name}」`, {
                hint: avail.length ? `现有书签：${avail.join('、')}。` : '当前文档没有任何用户书签。'
            })
        }
        if (opt.skipUndo !== true) pushWordUndo(`删除书签「${name}」前自动快照`)
        bms.Item(name).Delete()
        return { deleted: true, name, remainingBookmarks: countBookmarks(doc) }
    }

    throw codedError('EARGS', `manage_bookmarks 不支持的 action="${opt.action}"`, { hint: '可选 list / add / read / replace / delete / goto / prune_toc' })
}

/**
 * 插入图片（支持尺寸/单位/等比缩放/居中对齐/替代文字/自动图题）。
 * 参考 lc2panda/wps-skills `wps_word_insert_image`。
 */
export function insertImage(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const filePath = String(opt.path || opt.imagePath || opt.filePath || opt.url || '').trim()
    if (!filePath) throw codedError('EARGS', 'insert_image 需要提供图片路径 path（本地路径或 URL）', { hint: '示例：insert_image({ path: "C:\\\\path\\\\fig.png", width: 12, unit: "cm" })。' })
    if (!doc.InlineShapes || typeof doc.InlineShapes.AddPicture !== 'function') {
        throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持 InlineShapes.AddPicture 插入图片')
    }
    const unit = assertValidUnit(opt.unit || 'cm', false)
    if (opt.width !== undefined) {
        const wv = Number(opt.width)
        if (!Number.isFinite(wv) || wv <= 0) throw codedError('EARGS', `insert_image 的 width=${opt.width} 非法（需为正数）`, { hint: '示例：width: 12, unit: "cm"。' })
    }
    if (opt.height !== undefined) {
        const hv = Number(opt.height)
        if (!Number.isFinite(hv) || hv <= 0) throw codedError('EARGS', `insert_image 的 height=${opt.height} 非法（需为正数）`, { hint: '示例：height: 8, unit: "cm"。' })
    }
    if (opt.align !== undefined) assertValidEnum(opt.align, ['left', 'center', 'right'], 'align')
    const imgPos = opt.position || ((opt.paraIndex !== undefined || opt.match) ? 'after' : 'end')
    const { rng } = resolveAnchorRange(doc, { position: imgPos, paraIndex: opt.paraIndex, match: opt.match })
    if (opt.skipUndo !== true) pushWordUndo('插入图片前自动快照')
    const sh = doc.InlineShapes.AddPicture(filePath, !!opt.linkToFile, opt.saveWithDoc !== false, rng)
    if (sh) {
        if (opt.keepAspect !== false) { try { sh.LockAspectRatio = -1 } catch { /* ignore */ } }
        if (opt.width !== undefined) {
            sh.Width = unitToPt(opt.width, unit)
        }
        if (opt.height !== undefined) {
            sh.Height = unitToPt(opt.height, unit)
        }
        if (opt.altText) { try { sh.AlternativeText = String(opt.altText) } catch { /* ignore */ } }
        if (opt.align && sh.Range && sh.Range.ParagraphFormat) {
            try { sh.Range.ParagraphFormat.Alignment = ALIGN_MAP[String(opt.align).toLowerCase()] ?? 1 } catch { /* ignore */ }
        }
    }
    if (opt.caption) {
        manageCaptions({
            action: 'add',
            label: '图',
            text: String(opt.caption),
            position: imgPos,
            ...(opt.paraIndex !== undefined ? { paraIndex: opt.paraIndex } : {}),
            ...(opt.match !== undefined ? { match: opt.match } : {}),
            skipUndo: true
        })
    }
    return {
        inserted: true,
        doc: String(doc.Name || ''),
        path: filePath,
        imagesCount: countInlineShapes(doc),
        widthPt: sh ? Number(sh.Width) : null,
        heightPt: sh ? Number(sh.Height) : null
    }
}

/**
 * 超链接管理（list / add / delete；支持外部 URL 或内部书签跳转）。
 */
export function manageHyperlinks(opt = {}) {
    const doc = activeDoc()
    const hls = doc.Hyperlinks
    if (!hls) throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持 Hyperlinks 接口')
    const action = String(opt.action || 'list').toLowerCase()

    if (action === 'list') {
        const includeInternal = opt.includeInternal !== false
        const hlStats = countHyperlinkBreakdown(doc)
        const paras = readAllParagraphs(doc)
        const locatePara = (pos) => {
            if (!Number.isFinite(pos)) return null
            for (const it of paras) {
                if (pos >= it.start && pos < it.end) return it
            }
            if (paras.length && pos >= paras[paras.length - 1].start) return paras[paras.length - 1]
            return null
        }
        const list = []
        const n = countHyperlinks(doc)
        for (let i = 1; i <= n; i++) {
            const h = hls.Item(i)
            if (!h) continue
            const address = String(h.Address || '')
            const subAddress = String(h.SubAddress || '')
            const isTocInternal = !address.trim() && TOC_HL_SUB_RE.test(subAddress.trim())
            if (isTocInternal && !includeInternal) continue
            const parsedText = parseWordFieldDisplay(String(h.TextToDisplay || ''))
            let displayText = parsedText.text.replace(/[\r\u0007\u000b]+/g, '').trim()
            let page = null
            if (isTocInternal || parsedText.hasFieldCodes) {
                const mPg = /(?:\t|\.{2,}|…+|\s{2,})\s*(\d+)\s*$/.exec(displayText)
                if (mPg) {
                    page = Number(mPg[1])
                    displayText = displayText.slice(0, mPg.index).trim()
                }
            }
            const startPos = h.Range && h.Range.Start != null ? Number(h.Range.Start) : NaN
            const hitPara = locatePara(startPos)
            list.push({
                index: i,
                text: displayText,
                ...(page !== null && Number.isFinite(page) ? { page } : {}),
                ...(parsedText.fieldCode ? { fieldCode: parsedText.fieldCode } : {}),
                address,
                subAddress,
                screenTip: String(h.ScreenTip || ''),
                ...(hitPara ? { paraIndex: hitPara.index, paraRef: hitPara.paraRef } : {}),
                ...(isTocInternal ? { isTocInternal: true } : {})
            })
        }
        return {
            doc: String(doc.Name || ''),
            count: list.length,
            includeInternal,
            countScope: includeInternal ? 'all_including_internal' : 'user_only',
            countNote: includeInternal
                ? 'count 含用户超链接与目录内部 _Toc* 超链接（默认 includeInternal:true，等于 totalHyperlinksCount）；仅看用户链接请传 includeInternal:false。'
                : 'count 仅计用户正文超链接（已排除目录内部 _Toc*），总数见 totalHyperlinksCount。',
            itemsScanned: n,
            paragraphsScanned: paras.length,
            scannedSource: 'doc.Hyperlinks',
            scannedCountNote: 'itemsScanned 为 doc.Hyperlinks 集合原始条目数；paragraphsScanned 为用于定位 paraIndex/paraRef 而扫描的 doc.Paragraphs 段数。',
            userHyperlinksCount: hlStats.userCount,
            ...(hlStats.tocInternalCount ? { internalTocHyperlinksCount: hlStats.tocInternalCount } : {}),
            totalHyperlinksCount: hlStats.total,
            ...(hlStats.tocInternalCount ? {
                note: '目录条目在 WPS 中为外层 HYPERLINK 域嵌套内层 PAGEREF 域；fieldCode 展示内层跳转指令，故 fieldsBreakdown.HYPERLINK 与 internalTocHyperlinksCount 数量一一对应。'
            } : {}),
            hyperlinks: list
        }
    }

    assertWritableDoc(doc)

    if (action === 'add') {
        const address = String(opt.url || opt.address || '').trim()
        const subAddress = String(opt.bookmark || opt.subAddress || '').trim()
        if (!address && !subAddress) {
            throw codedError('EARGS', 'manage_hyperlinks(add) 需要提供 url 或内部书签 bookmark', { hint: '外部链接传 url:"https://..."；内部跳转传 bookmark:"书签名"。' })
        }
        let rng
        const display = String(opt.text || opt.textToDisplay || address || subAddress)
        if (opt.start !== undefined && opt.end !== undefined) {
            rng = doc.Range(Number(opt.start), Number(opt.end))
        } else if (opt.paraIndex !== undefined || opt.match) {
            const pIdx = resolveParaIndex(doc, opt.match || opt.paraIndex)
            const p = doc.Paragraphs.Item(pIdx)
            const pTxt = p && p.Range ? cleanWordText(p.Range.Text) : ''
            const hitPos = display ? pTxt.indexOf(display) : -1
            if (hitPos >= 0 && p && p.Range && Number.isFinite(Number(p.Range.Start))) {
                const rawPTxt = String(p.Range.Text ?? '')
                const mapped = cleanRangeToRawRange({ start: Number(p.Range.Start), rawText: rawPTxt, text: pTxt }, hitPos, display.length)
                rng = doc.Range(mapped.start, mapped.end)
            } else if (!opt.position && p && p.Range && Number.isFinite(Number(p.Range.End)) && Number(p.Range.End) > Number(p.Range.Start)) {
                const pt = Math.max(Number(p.Range.Start), Number(p.Range.End) - 1)
                rng = doc.Range(pt, pt)
            } else {
                rng = resolveAnchorRange(doc, { position: opt.position || 'after', paraIndex: pIdx }).rng
            }
        } else {
            rng = resolveAnchorRange(doc, { position: opt.position || 'selection' }).rng
        }
        if (opt.skipUndo !== true) pushWordUndo(`添加超链接「${display.slice(0, 20)}」前自动快照`)
        // 若传入的 rng 末尾误包了 \r 段落标记，收窄 1 字符以免 Hyperlinks.Add 吞并下一段
        try {
            const rs = Number(rng && rng.Start)
            const re = Number(rng && rng.End)
            if (Number.isFinite(rs) && Number.isFinite(re) && re > rs && /[\r\n]$/.test(String(rng.Text || ''))) {
                rng = doc.Range(rs, re - 1)
            }
        } catch { /* ignore */ }
        // 真机 WPS：Hyperlinks.Add(rng, ...) 会删除与 rng 重叠的既有书签，需提前备份并在挂链后原位恢复
        const preservedBms = []
        const rStart = Number(rng && rng.Start)
        const rEnd = Number(rng && rng.End)
        if (doc.Bookmarks && Number.isFinite(rStart) && Number.isFinite(rEnd)) {
            const bmCnt = countBookmarks(doc)
            for (let bi = 1; bi <= bmCnt; bi++) {
                try {
                    const bm = doc.Bookmarks.Item(bi)
                    const bn = String((bm && bm.Name) || '')
                    if (!bn || /^_(?:Toc\d+|GoBack|Hlk\d+|Ref\d+)$/i.test(bn)) continue
                    const bs = bm.Range ? Number(bm.Range.Start) : Number(bm.Start)
                    const be = bm.Range ? Number(bm.Range.End) : Number(bm.End)
                    if (Number.isFinite(bs) && Number.isFinite(be) && bs <= rEnd && be >= rStart) {
                        preservedBms.push({ name: bn, start: bs, end: be })
                    }
                } catch { /* ignore */ }
            }
        }
        hls.Add(rng, address, subAddress, String(opt.screenTip || ''), display)
        if (preservedBms.length && doc.Bookmarks && typeof doc.Bookmarks.Add === 'function') {
            const delta = display.length - Math.max(0, rEnd - rStart)
            for (const bm of preservedBms) {
                try {
                    if (typeof doc.Bookmarks.Exists === 'function' ? !doc.Bookmarks.Exists(bm.name) : !doc.Bookmarks.Item(bm.name)) {
                        const ns = bm.start
                        const ne = (bm.start <= rStart && bm.end >= rEnd) ? Math.max(ns, bm.end + delta) : bm.end
                        const maxEnd = Number(doc.Content && doc.Content.End) || ne
                        doc.Bookmarks.Add(bm.name, doc.Range(Math.min(ns, maxEnd), Math.min(ne, maxEnd)))
                    }
                } catch { /* ignore */ }
            }
        }
        return { added: true, text: display, address, subAddress, hyperlinksCount: countHyperlinks(doc), ...(preservedBms.length ? { preservedBookmarks: preservedBms.map((x) => x.name) } : {}) }
    }

    if (action === 'delete') {
        const idx = Math.floor(Number(opt.index))
        const n = countHyperlinks(doc)
        if (!Number.isFinite(idx) || idx < 1 || idx > n) {
            throw codedError('EARGS', `无效超链接序号 index=${opt.index}（共 ${n} 个）`, {
                hint: n > 0 ? `请先调 manage_hyperlinks({ action: "list" }) 查看序号，传 1..${n}。` : '当前文档没有超链接。'
            })
        }
        if (opt.skipUndo !== true) pushWordUndo(`删除第 ${idx} 个超链接前自动快照`)
        hls.Item(idx).Delete()
        return { deleted: true, index: idx, remainingHyperlinks: countHyperlinks(doc) }
    }

    throw codedError('EARGS', `manage_hyperlinks 不支持的 action="${opt.action}"`, { hint: '可选 list / add / delete' })
}

/**
 * 脚注与尾注管理（type: footnote | endnote; action: list | add | update | delete）。
 */
export function manageNotes(opt = {}) {
    const doc = activeDoc()
    const noteType = String(opt.type || 'footnote').toLowerCase() === 'endnote' ? 'endnote' : 'footnote'
    const col = noteType === 'endnote' ? doc.Endnotes : doc.Footnotes
    const labelZh = noteType === 'endnote' ? '尾注' : '脚注'
    if (!col) throw codedError('EUNSUPPORTED', `当前 Word 宿主不支持 ${labelZh} 接口`)
    const action = String(opt.action || 'list').toLowerCase()
    const count = noteType === 'endnote' ? countEndnotes(doc) : countFootnotes(doc)

    if (action === 'list') {
        const notes = []
        const paras = count > 0 ? readAllParagraphs(doc) : []
        let refSectionIdx = -1
        for (const p of paras) {
            if (REF_TITLE_RE.test(String(p.text || '').trim())) { refSectionIdx = p.index; break }
        }
        const refEndIdx = findReferencesRangeEnd(paras, refSectionIdx)
        let driftedInRef = 0
        for (let i = 1; i <= count; i++) {
            const it = col.Item(i)
            if (!it) continue
            const anchor = locateNoteAnchor(it, paras, refSectionIdx, refEndIdx)
            if (anchor && anchor.anchorInReferences) driftedInRef++
            notes.push({
                index: i,
                text: it.Range ? cleanWordText(it.Range.Text) : '',
                ...(anchor ? {
                    anchorParaIndex: anchor.anchorParaIndex,
                    anchorParaRef: anchor.anchorParaRef,
                    anchorInTable: anchor.anchorInTable,
                    anchorInReferences: anchor.anchorInReferences,
                    ...(anchor.anchorInReferences ? { possibleOrphanAnchor: true } : {})
                } : {})
            })
        }
        const fnCount = countFootnotes(doc)
        const enCount = countEndnotes(doc)
        const otherType = noteType === 'endnote' ? 'footnote' : 'endnote'
        return {
            doc: String(doc.Name || ''),
            type: noteType,
            count: notes.length,
            countType: noteType,
            itemsScanned: count,
            paragraphsScanned: null,
            scannedSource: noteType === 'endnote' ? 'doc.Endnotes' : 'doc.Footnotes',
            scannedCountNote: `itemsScanned 为 ${noteType === 'endnote' ? 'doc.Endnotes' : 'doc.Footnotes'} 集合原始条目数；paragraphsScanned=null 表示该统计不针对正文段数。`,
            footnotesCount: fnCount,
            endnotesCount: enCount,
            totalNotesCount: fnCount + enCount,
            ...(driftedInRef ? { warning: `检测到 ${driftedInRef} 条${labelZh}锚点位于「参考文献」章节内（可能是删段后 WPS 将 \\u0002 漂移至此），请确认是否需 manage_notes({ action: "delete" })。` } : {}),
            note: `独立集合读取（不扫描正文段落；paragraphsScanned=null 表示“不适用”，不可与段落扫描数字比较）；如需查看${otherType === 'endnote' ? '尾注' : '脚注'}请传 type:"${otherType}"。`,
            notes
        }
    }

    assertWritableDoc(doc)

    if (action === 'add') {
        const text = String(opt.text || '').trim()
        if (!text) throw codedError('EARGS', `添加${labelZh}需要提供非空 text 内容`, { hint: `示例：manage_notes({ action: "add", type: "${noteType}", match: "某段关键词", text: "说明" })。` })
        let rng
        if (opt.start !== undefined && opt.end !== undefined) rng = doc.Range(Number(opt.start), Number(opt.end))
        else if (opt.match || opt.paraIndex !== undefined) {
            const idx = resolveParaIndex(doc, opt.match || opt.paraIndex)
            const pr = doc.Paragraphs.Item(idx).Range
            const pt = Math.max(pr.Start, pr.End - 1)
            rng = doc.Range(pt, pt)
        } else {
            rng = resolveAnchorRange(doc, { position: opt.position || 'selection' }).rng
        }
        if (opt.skipUndo !== true) pushWordUndo(`添加${labelZh}前自动快照`)
        col.Add(rng, undefined, text)
        return { added: true, type: noteType, text, count: Number(col.Count) || 0 }
    }

    if (action === 'update') {
        const idx = Math.floor(Number(opt.index))
        if (!Number.isFinite(idx) || idx < 1 || idx > count) throw codedError('EARGS', `${labelZh}序号 ${opt.index} 越界（共 ${count} 条）`, { hint: count > 0 ? `先调 manage_notes({ action: "list", type: "${noteType}" }) 查看序号，传 1..${count}。` : `当前文档没有任何${labelZh}。` })
        if (opt.skipUndo !== true) pushWordUndo(`更新第 ${idx} 条${labelZh}前自动快照`)
        col.Item(idx).Range.Text = String(opt.text ?? '')
        return { updated: true, type: noteType, index: idx, text: String(opt.text ?? '') }
    }

    if (action === 'delete') {
        const idx = Math.floor(Number(opt.index))
        if (!Number.isFinite(idx) || idx < 1 || idx > count) throw codedError('EARGS', `${labelZh}序号 ${opt.index} 越界（共 ${count} 条）`, { hint: count > 0 ? `先调 manage_notes({ action: "list", type: "${noteType}" }) 查看序号，传 1..${count}。` : `当前文档没有任何${labelZh}。` })
        if (opt.skipUndo !== true) pushWordUndo(`删除第 ${idx} 条${labelZh}前自动快照`)
        col.Item(idx).Delete()
        return { deleted: true, type: noteType, index: idx, remaining: Number(col.Count) || 0 }
    }

    throw codedError('EARGS', `manage_notes 不支持的 action="${opt.action}"`, { hint: '可选 list / add / update / delete' })
}

/**
 * 图/表/公式题注管理（list / add，自动递增编号）。
 */
export function manageCaptions(opt = {}) {
    const doc = activeDoc()
    const action = assertValidEnum(opt.action || 'list', ['list', 'add'], 'action')
    const all = readAllParagraphs(doc)
    const capRe = CAPTION_RE

    if (action === 'list') {
        const captions = []
        for (const p of all) {
            const m = capRe.exec(p.text.trim())
            if (m) captions.push({ index: p.index, label: m[1], number: m[2], title: m[3].trim(), text: p.text.trim() })
        }
        return {
            doc: String(doc.Name || ''),
            itemsScanned: all.length,
            paragraphsScanned: all.length,
            scannedSource: 'doc.Paragraphs',
            scannedCountNote: '题注直接扫描 doc.Paragraphs 全文识别，itemsScanned 与 paragraphsScanned 相等。',
            count: captions.length,
            totalCaptionsCount: captions.length,
            captions
        }
    }

    assertWritableDoc(doc)
    const label = String(opt.label || '图').trim()
    const existingNums = all
        .map((p) => capRe.exec(p.text.trim()))
        .filter((m) => m && m[1].toLowerCase() === label.toLowerCase())
        .map((m) => Number(String(m[2]).split(/[-.]/).pop()) || 0)
    const nextNum = opt.number !== undefined ? opt.number : ((existingNums.length ? Math.max(...existingNums) : 0) + 1)
    const rawCap = String(opt.text || '').trim()
    const escLbl = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const strippedCap = rawCap.replace(new RegExp(`^${escLbl}\\s*\\d+(?:[-.]\\d+)?\\s*[:：.\\s]*`, 'i'), '').trim()
    const text = `${label} ${nextNum}${strippedCap ? ' ' + strippedCap : ''}`.trim()
    const res = insertText({
        text,
        position: opt.position || ((opt.paraIndex !== undefined || opt.match) ? 'after' : 'end'),
        paraIndex: opt.paraIndex,
        match: opt.match,
        style: '题注',
        skipUndo: opt.skipUndo
    })
    return { added: true, label, number: nextNum, caption: text, ...res }
}
