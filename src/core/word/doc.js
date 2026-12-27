/**
 * word/doc.js —— 文档信息、生命周期管理（多文档/新建/打开/保存/导出PDF）、读取检索、存档与撤销
 */

import {
    CAPTION_RE, INTERNAL_BM_RE, MAX_UNDO_STACK, TOC_HL_SUB_RE, WORD_COUNT_NOTE, _wordUndoMeta, _wordUndoStack,
    activeDoc, app, applyOrientationSafe, applyParagraphStyle, assertWritableDoc, buildSections, cleanRangeToRawRange, cleanWordText,
    codedError, computeTextStats, countBodyWords, countBookmarkBreakdown, countBookmarks, countComments,
    countEndnotes, countFootnotes, countHyperlinkBreakdown, countHyperlinks, countInlineShapes, countListParagraphs, countManualPageBreaks, countParas,
    countRevisions, countSections, countTables, countTocs, countWordsInText, defineBudgetHint, docFingerprint, docKey,
    docTotalChars, escapeRegex, estimateDocPages, hashParaText, invalidateWordDocCache, paraLevel, paraStyleName, paraText,
    readAllParagraphs, readParaFormat, readTableChars, recordBaseline, resolveTargetList, setParagraphBodyText,
    tryBulkParagraphTexts, writeHeaderFooterSegments
} from './base.js'
import { createRecoveryCatchTracker } from '../common.js'

const MAX_UNDO_BYTES = 16 * 1024 * 1024

function safeNum(v) {
    const n = Number(v)
    return Number.isFinite(n) ? n : null
}

function getHfObj(sec, target, typeCode) {
    if (!sec) return null
    const col = target === 'footer' ? sec.Footers : sec.Headers
    try {
        if (typeof col === 'function') return col(typeCode)
        if (col && typeof col.Item === 'function') return col.Item(typeCode)
    } catch { /* ignore */ }
    return null
}

function normalizeFieldType(f) {
    const t = Number(f && f.Type)
    if (t === 33 || t === 26) return t
    try {
        const code = String((f && f.Code && f.Code.Text) || '').toUpperCase()
        if (code.includes('NUMPAGES')) return 26
        if (code.includes('PAGE')) return 33
    } catch { /* ignore */ }
    return Number.isFinite(t) && t > 0 ? t : 0
}

function extractHfFields(hf, rawText) {
    const fields = []
    const fc = hf && hf.Range && hf.Range.Fields
    if (fc && typeof fc.Item === 'function' && Number(fc.Count) > 0) {
        const n = Number(fc.Count) || 0
        for (let i = 1; i <= n; i++) {
            try {
                const f = fc.Item(i)
                if (!f) continue
                const ft = normalizeFieldType(f)
                const resText = f.Result && f.Result.Text != null ? String(f.Result.Text) : ''
                if (ft > 0) fields.push({ type: ft, result: resText })
            } catch { /* ignore */ }
        }
    } else if (Array.isArray(hf && hf._fields) && hf._fields.length) {
        for (const f of hf._fields) {
            const ft = normalizeFieldType(f)
            const resText = f.Result && f.Result.Text != null ? String(f.Result.Text) : ''
            if (ft > 0) fields.push({ type: ft, result: resText })
        }
    }
    let segments = null
    if (fields.length && typeof rawText === 'string') {
        const built = []
        let cursor = 0
        let ok = true
        for (const f of fields) {
            if (!f.result) { ok = false; break }
            const pos = rawText.indexOf(f.result, cursor)
            if (pos < 0) { ok = false; break }
            if (pos > cursor) built.push({ text: rawText.slice(cursor, pos) })
            built.push({ field: f.type })
            cursor = pos + f.result.length
        }
        if (ok) {
            if (cursor < rawText.length) built.push({ text: rawText.slice(cursor) })
            segments = built
        } else if (fields.length === 1 && fields[0].type === 33) {
            if (/^—\s*\S+\s*—$/.test(rawText.trim())) segments = [{ text: '— ' }, { field: 33 }, { text: ' —' }]
            else segments = [{ field: 33 }]
        } else if (fields.length === 2 && fields[0].type === 33 && fields[1].type === 26) {
            if (rawText.includes('/')) segments = [{ field: 33 }, { text: ' / ' }, { field: 26 }]
            else segments = [{ text: '第 ' }, { field: 33 }, { text: ' 页 共 ' }, { field: 26 }, { text: ' 页' }]
        }
    }
    return { fieldTypes: fields.map((f) => f.type), segments }
}

function readPageSetupSnapshots(doc) {
    const snaps = []
    const secCount = countSections(doc)
    for (let i = 1; i <= secCount; i++) {
        let sec = null
        try { sec = doc.Sections && doc.Sections.Item ? doc.Sections.Item(i) : null } catch { sec = null }
        const ps = (sec && sec.PageSetup) || (i === 1 ? doc.PageSetup : null)
        if (!ps) continue
        try {
            snaps.push({
                section: i,
                orientation: Number(ps.Orientation) === 1 ? 1 : 0,
                pageWidth: safeNum(ps.PageWidth),
                pageHeight: safeNum(ps.PageHeight),
                topMargin: safeNum(ps.TopMargin),
                bottomMargin: safeNum(ps.BottomMargin),
                leftMargin: safeNum(ps.LeftMargin),
                rightMargin: safeNum(ps.RightMargin),
                gutter: safeNum(ps.Gutter),
                headerDistance: safeNum(ps.HeaderDistance),
                footerDistance: safeNum(ps.FooterDistance),
                differentFirstPage: !!ps.DifferentFirstPageHeaderFooter,
                differentOddAndEven: !!ps.OddAndEvenPagesHeaderFooter,
                mirrorMargins: !!ps.MirrorMargins,
                columns: ps.TextColumns ? (Number(ps.TextColumns.Count) || 1) : 1,
                columnSpacing: ps.TextColumns ? safeNum(ps.TextColumns.Spacing) : null,
                columnLineBetween: ps.TextColumns ? !!ps.TextColumns.LineBetween : false,
                lineNumberingActive: ps.LineNumbering ? !!ps.LineNumbering.Active : false,
                lineNumberingStart: ps.LineNumbering ? safeNum(ps.LineNumbering.StartingNumber) : null,
                lineNumberingCountBy: ps.LineNumbering ? safeNum(ps.LineNumbering.CountBy) : null
            })
        } catch { /* ignore */ }
    }
    return snaps
}

function pageSetupDiffers(cur, snap) {
    if (!cur || !snap) return false
    const near = (a, b) => (a === null || b === null) ? a === b : Math.abs(a - b) < 0.05
    return cur.orientation !== snap.orientation ||
        !near(cur.pageWidth, snap.pageWidth) ||
        !near(cur.pageHeight, snap.pageHeight) ||
        !near(cur.topMargin, snap.topMargin) ||
        !near(cur.bottomMargin, snap.bottomMargin) ||
        !near(cur.leftMargin, snap.leftMargin) ||
        !near(cur.rightMargin, snap.rightMargin) ||
        !near(cur.gutter, snap.gutter) ||
        !near(cur.headerDistance, snap.headerDistance) ||
        !near(cur.footerDistance, snap.footerDistance) ||
        cur.differentFirstPage !== snap.differentFirstPage ||
        cur.differentOddAndEven !== snap.differentOddAndEven ||
        cur.mirrorMargins !== snap.mirrorMargins ||
        cur.columns !== snap.columns ||
        !near(cur.columnSpacing, snap.columnSpacing) ||
        cur.columnLineBetween !== snap.columnLineBetween ||
        cur.lineNumberingActive !== snap.lineNumberingActive
}

function applyPageSetupSnapshot(ps, snap) {
    if (!ps || !snap) return
    try { applyOrientationSafe(ps, snap.orientation === 1) } catch { /* ignore */ }
    if (snap.pageWidth !== null && snap.pageWidth > 0) { try { ps.PageWidth = snap.pageWidth } catch { /* ignore */ } }
    if (snap.pageHeight !== null && snap.pageHeight > 0) { try { ps.PageHeight = snap.pageHeight } catch { /* ignore */ } }
    const propPairs = [
        ['topMargin', 'TopMargin'],
        ['bottomMargin', 'BottomMargin'],
        ['leftMargin', 'LeftMargin'],
        ['rightMargin', 'RightMargin'],
        ['gutter', 'Gutter'],
        ['headerDistance', 'HeaderDistance'],
        ['footerDistance', 'FooterDistance']
    ]
    for (const [k, prop] of propPairs) {
        if (snap[k] !== null) { try { ps[prop] = snap[k] } catch { /* ignore */ } }
    }
    try { ps.DifferentFirstPageHeaderFooter = snap.differentFirstPage ? -1 : 0 } catch { /* ignore */ }
    try { ps.OddAndEvenPagesHeaderFooter = snap.differentOddAndEven ? -1 : 0 } catch { /* ignore */ }
    try { ps.MirrorMargins = snap.mirrorMargins ? -1 : 0 } catch { /* ignore */ }
    if (ps.TextColumns) {
        try {
            if (typeof ps.TextColumns.SetCount === 'function') ps.TextColumns.SetCount(Math.max(1, snap.columns || 1))
        } catch { /* ignore */ }
        if (snap.columnSpacing !== null) { try { ps.TextColumns.Spacing = snap.columnSpacing } catch { /* ignore */ } }
        try { ps.TextColumns.LineBetween = snap.columnLineBetween ? -1 : 0 } catch { /* ignore */ }
    }
    if (ps.LineNumbering) {
        try { ps.LineNumbering.Active = snap.lineNumberingActive ? -1 : 0 } catch { /* ignore */ }
        if (snap.lineNumberingActive) {
            if (snap.lineNumberingStart !== null) { try { ps.LineNumbering.StartingNumber = snap.lineNumberingStart } catch { /* ignore */ } }
            if (snap.lineNumberingCountBy !== null) { try { ps.LineNumbering.CountBy = snap.lineNumberingCountBy } catch { /* ignore */ } }
        }
    }
}

function readHeaderFooterSnapshots(doc) {
    const snaps = []
    if (!doc.Sections || typeof doc.Sections.Item !== 'function') return snaps
    const secCount = countSections(doc)
    for (let s = 1; s <= secCount; s++) {
        let sec = null
        try { sec = doc.Sections.Item(s) } catch { sec = null }
        if (!sec) continue
        for (const target of ['header', 'footer']) {
            for (const typeCode of [1, 2, 3]) {
                const hf = getHfObj(sec, target, typeCode)
                if (!hf || !hf.Range) continue
                try {
                    const text = cleanWordText(hf.Range.Text || '')
                    const { fieldTypes, segments } = extractHfFields(hf, text)
                    const align = hf.Range.ParagraphFormat ? safeNum(hf.Range.ParagraphFormat.Alignment) : null
                    const font = hf.Range.Font
                    const fontName = font && font.Name ? String(font.Name) : null
                    const fontSize = font ? safeNum(font.Size) : null
                    const fontColor = font ? safeNum(font.Color) : null
                    const fontBold = font && font.Bold !== undefined ? !!font.Bold : null
                    snaps.push({
                        section: s,
                        target,
                        type: typeCode,
                        linkToPrevious: !!hf.LinkToPrevious,
                        text,
                        fieldTypes,
                        segments,
                        align,
                        fontName,
                        fontSize,
                        fontColor,
                        fontBold
                    })
                } catch { /* ignore */ }
            }
        }
    }
    return snaps
}

function hfSnapDiffers(cur, snap) {
    if (!cur || !snap) return false
    const curFields = (cur.fieldTypes || []).join(',')
    const snapFields = (snap.fieldTypes || []).join(',')
    if (cur.linkToPrevious !== snap.linkToPrevious) return true
    if (curFields !== snapFields) return true
    if (curFields.length === 0 && cur.text !== snap.text) return true
    if (curFields.length > 0 && cur.text !== snap.text && JSON.stringify(cur.segments) !== JSON.stringify(snap.segments)) return true
    if (cur.align !== snap.align && (cur.text || snap.text || curFields || snapFields)) return true
    return false
}

function applyHeaderFooterSnapshot(doc, snap) {
    if (!doc.Sections || typeof doc.Sections.Item !== 'function') return false
    let sec = null
    try { sec = doc.Sections.Item(snap.section) } catch { return false }
    if (!sec) return false
    const ps = sec.PageSetup
    // 若首页不同/奇偶页不同未开启且快照为空，不主动访问以免误翻转页面标志
    if (snap.type === 2 && ps && !ps.DifferentFirstPageHeaderFooter && !snap.text && !(snap.fieldTypes && snap.fieldTypes.length)) return false
    if (snap.type === 3 && ps && !ps.OddAndEvenPagesHeaderFooter && !snap.text && !(snap.fieldTypes && snap.fieldTypes.length)) return false

    const hf = getHfObj(sec, snap.target, snap.type)
    if (!hf || !hf.Range) return false
    const curText = cleanWordText(hf.Range.Text || '')
    const { fieldTypes: curFieldTypes, segments: curSegments } = extractHfFields(hf, curText)
    const curAlign = hf.Range.ParagraphFormat ? safeNum(hf.Range.ParagraphFormat.Alignment) : null
    const curObj = { linkToPrevious: !!hf.LinkToPrevious, text: curText, fieldTypes: curFieldTypes, segments: curSegments, align: curAlign }
    if (!hfSnapDiffers(curObj, snap)) return false

    try {
        if (snap.type !== 1 || snap.section > 1) {
            hf.LinkToPrevious = !!snap.linkToPrevious
        }
    } catch { /* ignore */ }
    if (snap.section > 1 && snap.linkToPrevious) return true

    try {
        if (Array.isArray(snap.segments) && snap.segments.length && hf.Range.Fields && typeof hf.Range.Fields.Add === 'function') {
            writeHeaderFooterSegments(hf, snap.segments)
        } else {
            if (hf.Range.Fields && typeof hf.Range.Fields.Item === 'function') {
                for (let i = Number(hf.Range.Fields.Count) || 0; i >= 1; i--) {
                    try { hf.Range.Fields.Item(i).Delete() } catch { /* ignore */ }
                }
            }
            hf.Range.Text = snap.text || ''
        }
        if (snap.align !== null && hf.Range.ParagraphFormat) {
            try { hf.Range.ParagraphFormat.Alignment = snap.align } catch { /* ignore */ }
        }
        if (hf.Range.Font && (snap.text || (snap.fieldTypes && snap.fieldTypes.length))) {
            if (snap.fontName) { try { hf.Range.Font.Name = snap.fontName } catch { /* ignore */ } }
            if (snap.fontSize !== null && snap.fontSize > 0) { try { hf.Range.Font.Size = snap.fontSize } catch { /* ignore */ } }
            if (snap.fontColor !== null) { try { hf.Range.Font.Color = snap.fontColor } catch { /* ignore */ } }
            if (snap.fontBold !== null) { try { hf.Range.Font.Bold = snap.fontBold } catch { /* ignore */ } }
        }
        return true
    } catch {
        return false
    }
}

function findParaIndexAtPos(allParas, pos) {
    if (!allParas.length) return 1
    for (const p of allParas) {
        if (pos >= p.start && pos < p.end) return p.index
    }
    return Math.min(allParas.length, Math.max(1, pos <= 0 ? 1 : allParas.length))
}

function readTocSnapshots(doc, allParas) {
    const snaps = []
    const tc = countTocs(doc)
    for (let i = 1; i <= tc; i++) {
        try {
            const t = doc.TablesOfContents.Item(i)
            if (!t) continue
            const start = t.Range ? safeNum(t.Range.Start) : 0
            const end = t.Range ? safeNum(t.Range.End) : start
            snaps.push({
                upperLevel: Number(t.UpperHeadingLevel) || 1,
                lowerLevel: Number(t.LowerHeadingLevel) || 3,
                useHeadingStyles: t.UseHeadingStyles !== false,
                useFields: t.UseFields !== false,
                includePageNumbers: t.IncludePageNumbers !== false,
                rightAlignPageNumbers: t.RightAlignPageNumbers !== false,
                useHyperlinks: t.UseHyperlinks !== false,
                tabLeader: Number.isFinite(Number(t.TabLeader)) ? Number(t.TabLeader) : 1,
                start: start === null ? 0 : start,
                end: end === null ? (start || 0) : end,
                anchorPara: findParaIndexAtPos(allParas, start || 0)
            })
        } catch { /* ignore */ }
    }
    return snaps
}

function readBookmarkSnapshots(doc) {
    const snaps = []
    const n = countBookmarks(doc)
    for (let i = 1; i <= n; i++) {
        try {
            const b = doc.Bookmarks.Item(i)
            if (!b) continue
            const name = String(b.Name || '')
            if (!name || INTERNAL_BM_RE.test(name)) continue
            const start = b.Range ? safeNum(b.Range.Start) : safeNum(b.Start)
            const end = b.Range ? safeNum(b.Range.End) : safeNum(b.End)
            snaps.push({
                name,
                start: start === null ? 0 : start,
                end: end === null ? (start || 0) : end,
                text: b.Range ? cleanWordText(b.Range.Text) : ''
            })
        } catch { /* ignore */ }
    }
    return snaps
}

function readHyperlinkSnapshots(doc) {
    const snaps = []
    const n = countHyperlinks(doc)
    for (let i = 1; i <= n; i++) {
        try {
            const h = doc.Hyperlinks.Item(i)
            if (!h) continue
            const subAddress = String(h.SubAddress || '')
            if (TOC_HL_SUB_RE.test(subAddress)) continue
            const start = h.Range ? safeNum(h.Range.Start) : null
            const end = h.Range ? safeNum(h.Range.End) : null
            snaps.push({
                start: start === null ? 0 : start,
                end: end === null ? (start || 0) : end,
                address: String(h.Address || ''),
                subAddress,
                screenTip: String(h.ScreenTip || ''),
                textToDisplay: String(h.TextToDisplay || '')
            })
        } catch { /* ignore */ }
    }
    return snaps
}

function locateSpanForText(doc, allParas, text, prefStart, prefEnd, maxEnd) {
    const clamp = (v) => Math.max(0, Math.min(maxEnd, Number.isFinite(Number(v)) ? Math.floor(Number(v)) : 0))
    const s0 = clamp(prefStart)
    const e0 = Math.max(s0, clamp(prefEnd))
    if (typeof doc.Range === 'function') {
        try {
            const cur = cleanWordText(doc.Range(s0, e0).Text)
            if (cur === text) return { start: s0, end: e0, matched: true }
        } catch { /* ignore */ }
    }
    if (text) {
        let best = null
        let bestDist = Infinity
        for (const p of allParas) {
            let from = 0
            while (from <= p.text.length - text.length) {
                const pos = p.text.indexOf(text, from)
                if (pos < 0) break
                const st = p.start + pos
                const dist = Math.abs(st - s0)
                if (dist < bestDist) {
                    bestDist = dist
                    best = { start: st, end: st + text.length, matched: true }
                }
                from = pos + Math.max(1, text.length)
            }
        }
        if (best) return best
    }
    return { start: s0, end: e0, matched: false }
}

function paragraphsEqual(curParas, snapItems) {
    if (curParas.length !== snapItems.length) return false
    for (let i = 0; i < curParas.length; i++) {
        const a = curParas[i]
        const b = snapItems[i]
        if (!a || !b) return false
        if ((a.text || '') !== (b.text || '')) return false
        if ((a.level || 0) !== (b.level || 0)) return false
        if ((a.style || '') !== (b.style || '')) return false
    }
    return true
}

function estimateCheckpointBytes(cp) {
    if (!cp || typeof cp !== 'object') return 0
    if (Number.isFinite(cp._byteSize) && cp._byteSize > 0) return cp._byteSize
    let sz = 4096
    try { sz = JSON.stringify(cp).length } catch { sz = 4096 }
    try { Object.defineProperty(cp, '_byteSize', { value: sz, enumerable: false, configurable: true }) } catch { /* ignore */ }
    return sz
}

/** 抓取 Word 文档检查点（含段落、表格、页面布局、页眉页脚、目录域、书签、超链接与对象计数）。 */
export function captureDocCheckpoint(opt = {}) {
    const doc = activeDoc()
    const allParas = readAllParagraphs(doc, { allowCache: true })
    const tocs = readTocSnapshots(doc, allParas)
    const items = tocs.length
        ? allParas.map((it) => {
            const inToc = tocs.some((tc) => tc.end > tc.start && it.start >= tc.start && it.start < tc.end)
            return { style: it.style, level: it.level, text: it.text, ...(inToc ? { inToc: true } : {}) }
        })
        : allParas.map((it) => ({ style: it.style, level: it.level, text: it.text }))
    const tables = []
    let tablesSkippedForPerf = false
    const tCount = countTables(doc)
    const isLargeAutoUndo = opt.source === 'auto-undo' && allParas.length > 400
    let skipTables = false
    if (isLargeAutoUndo && tCount > 0) {
        let totalCells = 0
        for (let t = 1; t <= tCount; t++) {
            try {
                const tbl = doc.Tables.Item(t)
                totalCells += (Number(tbl && tbl.Rows && tbl.Rows.Count) || 0) * (Number(tbl && tbl.Columns && tbl.Columns.Count) || 0)
            } catch { /* ignore */ }
            if (totalCells > 300) { skipTables = true; break }
        }
    }
    if (skipTables) {
        tablesSkippedForPerf = true
    } else {
        for (let t = 1; t <= tCount; t++) {
            try {
                const tbl = doc.Tables.Item(t)
                const rN = Number(tbl && tbl.Rows && tbl.Rows.Count) || 0
                const cN = Number(tbl && tbl.Columns && tbl.Columns.Count) || 0
                const grid = []
                for (let r = 1; r <= rN; r++) {
                    const row = []
                    for (let c = 1; c <= cN; c++) {
                        try { row.push(cleanWordText(tbl.Cell(r, c).Range.Text)) } catch { row.push(null) }
                    }
                    grid.push(row)
                }
                tables.push({ rows: rN, cols: cN, data: grid })
            } catch { /* ignore */ }
        }
    }
    const pageSetup = readPageSetupSnapshots(doc)
    const headersFooters = readHeaderFooterSnapshots(doc)
    const bookmarks = readBookmarkSnapshots(doc)
    const hyperlinks = readHyperlinkSnapshots(doc)
    let trackRevisions = false
    try { trackRevisions = !!doc.TrackRevisions } catch { trackRevisions = false }
    const t = Date.now().toString(36)
    const r = Math.random().toString(36).slice(2, 7)
    return {
        id: opt.id || `cp_${t}_${r}`,
        kind: 'word',
        label: String(opt.label || '文档存档').slice(0, 80),
        source: opt.source || 'manual',
        doc: String(doc.Name || '未命名文档'),
        docKey: docKey(doc),
        createdAt: new Date().toISOString(),
        paragraphs: items.length,
        words: countBodyWords(allParas),
        tablesCount: tCount,
        ...(tablesSkippedForPerf ? { tablesSkippedForPerf: true } : {}),
        sectionsCount: countSections(doc),
        tocCount: tocs.length,
        bookmarksCount: bookmarks.length,
        hyperlinksCount: hyperlinks.length,
        imagesCount: countInlineShapes(doc),
        footnotesCount: countFootnotes(doc),
        endnotesCount: countEndnotes(doc),
        commentsCount: countComments(doc),
        revisionsCount: countRevisions(doc),
        trackRevisions,
        prompt: String(opt.prompt || '').slice(0, 120),
        sessionId: String(opt.sessionId || '').slice(0, 64),
        pinned: !!opt.pinned,
        items,
        tables,
        pageSetup,
        headersFooters,
        tocs,
        bookmarks,
        hyperlinks
    }
}

function sameUndoDoc(cp, doc, curKey, curName) {
    if (!cp) return false
    if (cp.docKey) return cp.docKey === curKey
    return !!curName && String(cp.doc || '') === curName
}

function getUndoIndicesForDoc(doc) {
    const curKey = docKey(doc)
    const curName = String((doc && doc.Name) || '')
    const out = []
    for (let i = 0; i < _wordUndoStack.length; i++) {
        if (sameUndoDoc(_wordUndoStack[i], doc, curKey, curName)) out.push(i)
    }
    return out
}

function purgeUndoForDoc(doc) {
    if (!doc) return 0
    const curKey = docKey(doc)
    const curName = String(doc.Name || '')
    let removed = 0
    for (let i = _wordUndoStack.length - 1; i >= 0; i--) {
        if (sameUndoDoc(_wordUndoStack[i], doc, curKey, curName)) {
            _wordUndoStack.splice(i, 1)
            removed++
        }
    }
    return removed
}

function bumpDropped(doc) {
    _wordUndoMeta.dropped++
    const k = docKey(doc)
    if (!_wordUndoMeta.byDoc) _wordUndoMeta.byDoc = {}
    _wordUndoMeta.byDoc[k] = (_wordUndoMeta.byDoc[k] || 0) + 1
}

function getDroppedForDoc(doc) {
    if (!doc) return _wordUndoMeta.dropped || 0
    if (!_wordUndoMeta.byDoc) return 0
    return _wordUndoMeta.byDoc[docKey(doc)] || 0
}

export function pushWordUndoSnapshot(cp) {
    if (!cp || typeof cp !== 'object') return null
    const doc = activeDoc()
    invalidateDocCaches()
    _wordUndoStack.push(cp)
    // 按当前文档独立限制栈深度（>400 段大文档收紧为 10 步防内存膨胀）
    const maxForDoc = (cp.paragraphs || 0) > 400 ? 10 : MAX_UNDO_STACK
    let docIdxs = getUndoIndicesForDoc(doc)
    while (docIdxs.length > maxForDoc) {
        const dropIdx = docIdxs.shift()
        _wordUndoStack.splice(dropIdx, 1)
        bumpDropped(doc)
        docIdxs = getUndoIndicesForDoc(doc)
    }
    if (docIdxs.length > 5) {
        let totalBytes = 0
        for (const di of docIdxs) totalBytes += estimateCheckpointBytes(_wordUndoStack[di])
        while (totalBytes > MAX_UNDO_BYTES && docIdxs.length > 5) {
            const dropIdx = docIdxs.shift()
            const removed = _wordUndoStack[dropIdx]
            _wordUndoStack.splice(dropIdx, 1)
            totalBytes -= estimateCheckpointBytes(removed)
            bumpDropped(doc)
            docIdxs = getUndoIndicesForDoc(doc)
        }
    }
    // 全局跨文档总字节上限，防止长会话切多篇大文档时旧文档快照无限常驻内存
    const globalMaxBytes = MAX_UNDO_BYTES * 2
    let globalBytes = 0
    for (const item of _wordUndoStack) globalBytes += estimateCheckpointBytes(item)
    while (globalBytes > globalMaxBytes && _wordUndoStack.length > 5) {
        const removed = _wordUndoStack.shift()
        globalBytes -= estimateCheckpointBytes(removed)
    }
    return cp
}

export function pushWordUndo(label = '修改前自动快照') {
    const cp = captureDocCheckpoint({ label, source: 'auto-undo' })
    return pushWordUndoSnapshot(cp)
}

export function listUndo() {
    const doc = (() => { try { return activeDoc() } catch { return null } })()
    const curName = doc ? String(doc.Name || '') : ''
    const docIdxs = doc ? getUndoIndicesForDoc(doc) : []
    const docItems = docIdxs.map((i) => _wordUndoStack[i])
    const otherDocsUndoCount = Math.max(0, _wordUndoStack.length - docItems.length)
    const droppedCount = getDroppedForDoc(doc)
    const emptyReason = docItems.length === 0
        ? (droppedCount > 0
            ? `当前文档早期 ${droppedCount} 条快照已因超出上限（${MAX_UNDO_STACK} 条或 16MB）被淘汰。`
            : `当前文档「${curName || '未命名'}」在加载项内存中暂无撤销快照（可能面板重载、服务重启、文档曾关闭或本会话尚未对该文档写入；切换文档不会清空各自撤销栈，另有 ${otherDocsUndoCount} 条其他文档快照已隔离；不代表文档从未编辑过）。`)
        : ''
    return {
        doc: curName,
        count: docItems.length,
        maxDepth: MAX_UNDO_STACK,
        droppedCount,
        otherDocsUndoCount,
        ...(emptyReason ? { historyClearedReason: emptyReason } : {}),
        ...(droppedCount > 0 ? {
            warning: `撤销栈已达到上限（${MAX_UNDO_STACK} 条或 16MB），累计淘汰 ${droppedCount} 条较早快照；做大范围修改前建议先 manage_doc(save_as) 备份副本。`
        } : {}),
        items: docItems.slice().reverse().map((cp, idx) => ({
            depth: idx + 1,
            id: cp.id,
            label: cp.label,
            doc: cp.doc,
            paragraphs: cp.paragraphs,
            words: cp.words,
            tocCount: cp.tocCount ?? (Array.isArray(cp.tocs) ? cp.tocs.length : 0),
            bookmarksCount: cp.bookmarksCount ?? (Array.isArray(cp.bookmarks) ? cp.bookmarks.length : 0),
            hyperlinksCount: cp.hyperlinksCount ?? (Array.isArray(cp.hyperlinks) ? cp.hyperlinks.length : 0),
            createdAt: cp.createdAt
        }))
    }
}

export function undoDoc(opt = {}) {
    if (opt && String(opt.action || '').toLowerCase() === 'list') {
        return listUndo()
    }
    const doc = activeDoc()
    const curKey = docKey(doc)
    const curName = String(doc.Name || '')
    const docIdxs = getUndoIndicesForDoc(doc)
    if (!docIdxs.length) {
        const otherCount = _wordUndoStack.length
        const docDropped = getDroppedForDoc(doc)
        throw codedError('ENOENT', `当前文档「${curName}」没有可撤销的操作快照（撤销栈为空）`, {
            retryable: false,
            ...(otherCount > 0 ? { otherDocsUndoCount: otherCount } : {}),
            hint: docDropped > 0
                ? `早期 ${docDropped} 条快照已因超出上限（${MAX_UNDO_STACK}）被淘汰；请改用存档中心备份或手动恢复。`
                : (otherCount > 0
                    ? `内存中仅存在 ${otherCount} 条其他文档的快照，已按文档隔离拦截（严禁跨文档回滚）。`
                    : '本会话尚未对当前文档执行过写操作，或已全部撤销完毕。')
        })
    }
    let steps = 1
    if (opt && opt.steps !== undefined) {
        const raw = Number(opt.steps)
        if (!Number.isFinite(raw) || Math.floor(raw) !== raw || raw < 1) {
            throw codedError('EARGS', `undo_doc 的 steps 必须是 >= 1 的整数（收到 ${opt.steps}）`, {
                hint: '示例：undo_doc({ steps: 1 })；不确定可撤几步先调 undo_doc({ action: "list" })。'
            })
        }
        if (raw > docIdxs.length) {
            const docDropped = getDroppedForDoc(doc)
            throw codedError('EARGS',
                `undo_doc 请求撤销 ${raw} 步，但当前文档「${curName}」仅有 ${docIdxs.length} 条快照（上限 ${MAX_UNDO_STACK}，已淘汰 ${docDropped} 条）`,
                { hint: `请先调 undo_doc({ action: "list" }) 查看每步标签，再传 steps <= ${docIdxs.length}。做破坏性实验前请先 save_as 存副本。` })
        }
        steps = raw
    }
    // 先校验可写再弹栈，避免只读文档或回滚抛错时永久丢失已弹出的快照
    assertWritableDoc(doc)
    const popped = []
    let cp = null
    for (let i = 0; i < steps; i++) {
        const idx = docIdxs.pop()
        const removed = _wordUndoStack.splice(idx, 1)[0]
        popped.push({ idx, item: removed })
        cp = removed
    }
    const restorePopped = () => {
        for (let i = popped.length - 1; i >= 0; i--) {
            _wordUndoStack.splice(popped[i].idx, 0, popped[i].item)
        }
    }
    if (!sameUndoDoc(cp, doc, curKey, curName)) {
        restorePopped()
        throw codedError('EARGS', `检测到跨文档快照（快照来自「${cp && cp.doc}」，当前文档为「${curName}」），已拦截撤销以防串档损坏。`, {
            docMismatch: true,
            retryable: false,
            hint: '请先切换回对应文档后再撤销。'
        })
    }
    let res
    try {
        res = restoreDocCheckpoint(cp, { skipBaselineReset: false })
    } catch (err) {
        restorePopped()
        throw err
    }
    return {
        undone: true,
        steps,
        restoredLabel: cp.label,
        restoredParagraphs: res.restoredParagraphs,
        paragraphsRewritten: res.paragraphsRewritten,
        fullTextRewrite: res.fullTextRewrite,
        restoredObjects: res.restoredObjects,
        ...(Number.isFinite(res.actualParagraphs) ? { actualParagraphs: res.actualParagraphs } : {}),
        ...(Number.isFinite(res.actualTocCount) ? { actualTocCount: res.actualTocCount } : {}),
        ...(Number.isFinite(res.actualHeadingsCount) ? { actualHeadingsCount: res.actualHeadingsCount } : {}),
        ...(res.actualTrackRevisions !== undefined ? { actualTrackRevisions: res.actualTrackRevisions } : {}),
        ...(Number.isFinite(res.actualRevisionsCount) ? { actualRevisionsCount: res.actualRevisionsCount } : {}),
        ...(res.clearedStaleRevisions ? { clearedStaleRevisions: res.clearedStaleRevisions } : {}),
        ...(res.pausedTrackChangesDuringRestore ? { pausedTrackChangesDuringRestore: true } : {}),
        words: cp.words,
        remainingUndo: docIdxs.length,
        droppedCount: getDroppedForDoc(doc),
        ...(res.warnings ? { warnings: res.warnings } : {})
    }
}

/** 对比当前 Word 文档与历史存档的差异。 */
export function diffDocCheckpoint(cp) {
    if (!cp || !Array.isArray(cp.items)) throw codedError('EARGS', '无效的 Word 文档存档数据', { hint: '请先调用 captureDocCheckpoint 获取合法快照对象后再对比。' })
    const doc = activeDoc()
    const cur = readAllParagraphs(doc)
    const old = cp.items
    const maxLen = Math.max(cur.length, old.length)
    let changedParagraphs = 0
    const samples = []
    for (let i = 0; i < maxLen; i++) {
        const a = old[i] ? old[i].text : null
        const b = cur[i] ? cur[i].text : null
        if (a !== b) {
            changedParagraphs++
            if (samples.length < 10) {
                samples.push({
                    para: i + 1,
                    before: a === null ? '（不存在）' : a.slice(0, 50),
                    after: b === null ? '（已删除）' : b.slice(0, 50)
                })
            }
        }
    }
    let pageSetupChanged = false
    if (Array.isArray(cp.pageSetup) && cp.pageSetup.length) {
        const curPs = readPageSetupSnapshots(doc)
        pageSetupChanged = cp.pageSetup.some((s, idx) => pageSetupDiffers(curPs[idx], s))
    }
    let headersFootersChanged = false
    if (Array.isArray(cp.headersFooters) && cp.headersFooters.length) {
        const curHf = readHeaderFooterSnapshots(doc)
        headersFootersChanged = cp.headersFooters.some((s) => {
            const match = curHf.find((c) => c.section === s.section && c.target === s.target && c.type === s.type)
            return match && hfSnapDiffers(match, s)
        })
    }
    return {
        doc: String(doc.Name || ''),
        changedParagraphs,
        beforeParagraphs: old.length,
        afterParagraphs: cur.length,
        addedParagraphs: Math.max(0, cur.length - old.length),
        removedParagraphs: Math.max(0, old.length - cur.length),
        tableCountDelta: countTables(doc) - (cp.tablesCount || 0),
        pageSetupChanged,
        headersFootersChanged,
        tocsDelta: countTocs(doc) - (Array.isArray(cp.tocs) ? cp.tocs.length : (cp.tocCount || 0)),
        bookmarksDelta: readBookmarkSnapshots(doc).length - (Array.isArray(cp.bookmarks) ? cp.bookmarks.length : (cp.bookmarksCount || 0)),
        hyperlinksDelta: readHyperlinkSnapshots(doc).length - (Array.isArray(cp.hyperlinks) ? cp.hyperlinks.length : (cp.hyperlinksCount || 0)),
        samples
    }
}

/** 从 Word 检查点非破坏性还原段落、表格、页面设置、页眉页脚、目录域、书签与超链接。 */
export function restoreDocCheckpoint(cp, opt = {}) {
    if (!cp || !Array.isArray(cp.items)) throw codedError('EARGS', '无效的 Word 文档存档数据', { hint: '请先调用 captureDocCheckpoint 获取合法快照对象后再对比。' })
    const doc = activeDoc()
    assertWritableDoc(doc)
    if (cp.doc && doc.Name && String(cp.doc) !== String(doc.Name) && !opt.allowCrossDoc) {
        throw codedError('EDOC', `存档属于文档「${cp.doc}」，当前打开的是「${doc.Name}」，已阻止跨文档覆盖还原。`, {
            hint: `请先切回「${cp.doc}」再回退，或显式传 allowCrossDoc: true。`
        })
    }
    const warnings = []
    const catchTracker = createRecoveryCatchTracker()
    const curParas = readAllParagraphs(doc)
    const sameParagraphs = paragraphsEqual(curParas, cp.items)
    let fullTextRewrite = false
    let restoredTables = 0
    let restoredPageSetup = 0
    let restoredHf = 0
    let restoredTocs = 0
    let restoredBms = 0
    let restoredHls = 0
    const restoredTocAnchors = []
    let clearedStaleRevisions = 0

    // 真机踩坑：修订模式（TrackRevisions=true）下清空正文/重插段落/重建目录会把旧正文与旧目录留作待删修订痕迹，
    // 导致 totalChars 翻倍、tocCount=2、headingsCount=0！回滚期间必须临时暂停修订并在 finally 还原。
    let wasTracking = false
    try {
        wasTracking = !!doc.TrackRevisions
        if (wasTracking) doc.TrackRevisions = false
    } catch { wasTracking = false }

    try {
    // 1. 段落恢复：若未变动则完全不碰 doc.Content，避免误毁目录域/书签/超链接/图片
    if (!sameParagraphs) {
        if (typeof doc._restoreParagraphs === 'function') {
            doc._restoreParagraphs(cp.items)
        } else if (curParas.length === cp.items.length) {
            // 同段落数优先做段落级精准更新，最大限度保留其他段落中的域/书签/超链接/图片
            for (let i = 0; i < cp.items.length; i++) {
                const cur = curParas[i]
                const it = cp.items[i]
                if (!cur || !it) continue
                const p = doc.Paragraphs.Item(i + 1)
                if (!p) continue
                if ((cur.text || '') !== (it.text || '')) {
                    try { setParagraphBodyText(doc, p, it.text || '') } catch (ePt) { catchTracker.record(`setParaText(P${i + 1})`, ePt) }
                }
                if ((cur.level || 0) !== (it.level || 0) || (cur.style || '') !== (it.style || '')) {
                    try {
                        if (it.level > 0) applyParagraphStyle(doc, p, it.style, it.level)
                        else if (it.style) p.Style = it.style
                    } catch (ePs) { catchTracker.record(`setParaStyle(P${i + 1})`, ePs) }
                }
            }
        } else {
            // 保护原生表格：在真实 WPS COM（无 doc._restoreTables）中，doc.Content.Text = '' 会彻底销毁所有原生表格
            // 并把单元格摊平为普通正文段。若检测到文档或快照含原生表格且未显式允许破坏性重写，直接拦截并提示使用 Word 原生 Ctrl+Z。
            const hasNativeTables = !doc._restoreTables && (countTables(doc) > 0 || (Array.isArray(cp.tables) && cp.tables.length > 0))
            if (hasNativeTables && opt.allowTableDestructiveRewrite !== true) {
                throw codedError('EUNSAFE_RESTORE',
                    `已拦截破坏性全文重写回退：文档含原生表格（当前 ${countTables(doc)} 张 / 快照 ${Array.isArray(cp.tables) ? cp.tables.length : 0} 张），且段落数已变化（${curParas.length} → ${cp.items.length}），直接清空正文重建会永久销毁表格结构并把单元格摊平为普通段落。`,
                    {
                        retryable: false,
                        tablesCount: countTables(doc),
                        hint: '请在 WPS 文字中直接按 Ctrl+Z 使用原生撤销以无损恢复表格与排版；若确需按纯文本强制覆盖，可显式传 allowTableDestructiveRewrite: true。'
                    })
            }
            fullTextRewrite = true
            if (cp.imagesCount > 0 || countInlineShapes(doc) > 0) {
                warnings.push(`本次回退涉及增删段落并执行全文重写，内嵌图片（快照 ${cp.imagesCount || 0} 张）无法从文本快照自动还原，建议提前 save_as 备份副本。`)
            }
            if (cp.footnotesCount > 0 || cp.endnotesCount > 0) {
                warnings.push(`本次回退涉及全文重写，脚注/尾注（${cp.footnotesCount || 0}/${cp.endnotesCount || 0}）可能无法无损恢复。`)
            }
            // 清空正文前先删除既有目录域，防止保护域残留与后续重建叠成 tocCount=2
            if (doc.TablesOfContents) {
                for (let i = countTocs(doc); i >= 1; i--) {
                    try { doc.TablesOfContents.Item(i).Delete() } catch { /* ignore */ }
                }
            }
            if (doc.Content) doc.Content.Text = ''
            try {
                const remEnd = Number(doc.Content && doc.Content.End) || 0
                if (remEnd > 2 && typeof doc.Range === 'function') {
                    doc.Range(0, remEnd - 1).Delete()
                }
            } catch { /* ignore */ }
            const hasTocToRebuild = Array.isArray(cp.tocs) && cp.tocs.length > 0 && !!doc.TablesOfContents
            const writeItems = (hasTocToRebuild ? cp.items.filter((it) => !it.inToc) : cp.items)
                .filter((it) => !it.isTableRowEnd)
            const endPos = Math.max(0, (Number(doc.Content && doc.Content.End) || 1) - 1)
            const rng = doc.Range(endPos, endPos)
            const chunk = writeItems.map((it) => it.text || '').join('\r')
            if (typeof rng.InsertAfter === 'function') rng.InsertAfter(chunk)
            else rng.Text = chunk
            for (let i = 0; i < writeItems.length; i++) {
                const p = doc.Paragraphs.Item(i + 1)
                const it = writeItems[i]
                if (!p) continue
                try {
                    if (it.level > 0) applyParagraphStyle(doc, p, it.style, it.level)
                    else {
                        if (it.style) p.Style = it.style
                        if (p.Format) p.Format.OutlineLevel = 10
                    }
                } catch { /* ignore */ }
            }
            if (hasTocToRebuild) {
                for (let ti = 0; ti < cp.tocs.length; ti++) {
                    const snap = cp.tocs[ti]
                    const origAnchor = Math.max(1, snap.anchorPara || 1)
                    let droppedBefore = 0
                    for (let k = 0; k < Math.min(cp.items.length, origAnchor - 1); k++) {
                        if (cp.items[k] && cp.items[k].inToc) droppedBefore++
                    }
                    restoredTocAnchors[ti] = Math.max(1, origAnchor - droppedBefore)
                }
            }
        }
    }

    // 2. 表格恢复
    if (Array.isArray(cp.tables) && !cp.tablesSkippedForPerf) {
        if (typeof doc._restoreTables === 'function') {
            doc._restoreTables(cp.tables)
            restoredTables = cp.tables.length
        } else if (cp.tables.length === countTables(doc)) {
            for (let t = 0; t < cp.tables.length; t++) {
                try {
                    const tbl = doc.Tables.Item(t + 1)
                    const snap = cp.tables[t]
                    let changed = false
                    for (let r = 0; r < snap.data.length; r++) {
                        for (let c = 0; c < snap.data[r].length; c++) {
                            if (snap.data[r][c] !== null) {
                                try {
                                    const curTxt = cleanWordText(tbl.Cell(r + 1, c + 1).Range.Text)
                                    if (curTxt !== snap.data[r][c]) {
                                        tbl.Cell(r + 1, c + 1).Range.Text = snap.data[r][c]
                                        changed = true
                                    }
                                } catch { /* skip single merged/protected cell */ }
                            }
                        }
                    }
                    if (changed) restoredTables++
                } catch { /* ignore merged/resized */ }
            }
        } else if (cp.tables.length > 0 || countTables(doc) > 0) {
            warnings.push(`表格数量与快照不一致（快照 ${cp.tables.length} 个，当前 ${countTables(doc)} 个），真机 COM 文本快照无法自动增删表格结构，请人工核对。`)
        }
    }

    // 3. 页面设置恢复（按节恢复，沿用方向安全互换逻辑）
    if (Array.isArray(cp.pageSetup) && cp.pageSetup.length) {
        const curPsList = readPageSetupSnapshots(doc)
        if (countSections(doc) !== cp.pageSetup.length) {
            warnings.push(`分节数量与快照不一致（快照 ${cp.pageSetup.length} 节，当前 ${countSections(doc)} 节），已按现有节尽力恢复页面设置。`)
        }
        for (const snap of cp.pageSetup) {
            let sec = null
            try { sec = doc.Sections && doc.Sections.Item ? doc.Sections.Item(snap.section) : null } catch { sec = null }
            const ps = (sec && sec.PageSetup) || (snap.section === 1 ? doc.PageSetup : null)
            if (!ps) continue
            const cur = curPsList.find((x) => x.section === snap.section)
            if (!cur || pageSetupDiffers(cur, snap)) {
                applyPageSetupSnapshot(ps, snap)
                restoredPageSetup++
            }
        }
    }

    // 4. 页眉/页脚恢复（含清空残留测试页眉页脚与重建 PAGE/NUMPAGES 域）
    if (Array.isArray(cp.headersFooters) && cp.headersFooters.length) {
        for (const snap of cp.headersFooters) {
            if (applyHeaderFooterSnapshot(doc, snap)) restoredHf++
        }
    }

    // 5. 原生目录域恢复（先于书签/超链接恢复，避免展开目录引起偏移错位）
    if (Array.isArray(cp.tocs) && doc.TablesOfContents) {
        const curTocs = readTocSnapshots(doc, readAllParagraphs(doc))
        const tocSig = (arr) => JSON.stringify(arr.map((t) => [t.upperLevel, t.lowerLevel, t.includePageNumbers, t.rightAlignPageNumbers, t.useHyperlinks, t.tabLeader]))
        const needTocRestore = fullTextRewrite || tocSig(curTocs) !== tocSig(cp.tocs)
        if (needTocRestore) {
            for (let i = countTocs(doc); i >= 1; i--) {
                try { doc.TablesOfContents.Item(i).Delete() } catch { /* ignore */ }
            }
            const parasNow = readAllParagraphs(doc)
            for (let ti = 0; ti < cp.tocs.length; ti++) {
                const snap = cp.tocs[ti]
                try {
                    const targetAnchor = (fullTextRewrite && restoredTocAnchors[ti]) ? restoredTocAnchors[ti] : (snap.anchorPara || 1)
                    const pIdx = Math.min(parasNow.length, Math.max(1, targetAnchor))
                    const p = parasNow[pIdx - 1]
                    const maxEnd = Number(doc.Content && doc.Content.End) || 0
                    const pos = p ? p.start : Math.max(0, Math.min(maxEnd, snap.start || 0))
                    const rng = typeof doc.Range === 'function' ? doc.Range(pos, pos) : (p && p.ref ? p.ref.Range : null)
                    if (!rng) continue
                    if (typeof rng.Collapse === 'function') rng.Collapse(1)
                    let toc = null
                    try {
                        toc = doc.TablesOfContents.Add(rng, snap.useHeadingStyles !== false, snap.upperLevel || 1, snap.lowerLevel || 3, snap.useFields !== false)
                    } catch {
                        toc = doc.TablesOfContents.Add(rng)
                    }
                    if (toc) {
                        try { toc.IncludePageNumbers = snap.includePageNumbers !== false } catch { /* ignore */ }
                        try { toc.RightAlignPageNumbers = snap.rightAlignPageNumbers !== false } catch { /* ignore */ }
                        try { toc.UseHyperlinks = snap.useHyperlinks !== false } catch { /* ignore */ }
                        try { toc.TabLeader = Number.isFinite(Number(snap.tabLeader)) ? Number(snap.tabLeader) : 1 } catch { /* ignore */ }
                        try { if (typeof toc.Update === 'function') toc.Update() } catch { /* ignore */ }
                        restoredTocs++
                    }
                } catch { /* ignore */ }
            }
        }
    }

    // 6. 超链接恢复（必须先于书签恢复！真机 WPS 的 Hyperlinks.Add 会删掉重叠书签，跳过 TOC 自动生成的 _Toc 链接）
    if (Array.isArray(cp.hyperlinks) && doc.Hyperlinks) {
        const curHls = readHyperlinkSnapshots(doc)
        const hlSig = (arr) => JSON.stringify(arr.map((h) => [h.address, h.subAddress, h.screenTip, h.textToDisplay]))
        if (fullTextRewrite || hlSig(curHls) !== hlSig(cp.hyperlinks)) {
            for (let i = countHyperlinks(doc); i >= 1; i--) {
                try {
                    const h = doc.Hyperlinks.Item(i)
                    if (h && !TOC_HL_SUB_RE.test(String(h.SubAddress || ''))) h.Delete()
                } catch { /* ignore */ }
            }
            for (const snap of cp.hyperlinks) {
                try {
                    const parasNow = readAllParagraphs(doc)
                    const maxEnd = Number(doc.Content && doc.Content.End) || 0
                    const disp = snap.textToDisplay || snap.address || snap.subAddress
                    const span = locateSpanForText(doc, parasNow, disp, snap.start, snap.end, maxEnd)
                    const rng = span.matched
                        ? doc.Range(span.start, span.end)
                        : doc.Range(span.start, span.start)
                    doc.Hyperlinks.Add(rng, snap.address, snap.subAddress, snap.screenTip || '', disp)
                    restoredHls++
                } catch { /* ignore */ }
            }
        }
    }

    // 7. 书签恢复（放在超链接之后，防止被 Hyperlinks.Add 误删；跳过 Word 内部隐藏书签 _Toc/_GoBack/_Hlk/_Ref）
    if (Array.isArray(cp.bookmarks) && doc.Bookmarks) {
        const curBms = readBookmarkSnapshots(doc)
        const bmSig = (arr) => JSON.stringify(arr.slice().sort((a, b) => a.name.localeCompare(b.name)).map((b) => [b.name, b.text, b.start, b.end]))
        if (fullTextRewrite || bmSig(curBms) !== bmSig(cp.bookmarks)) {
            const wantNames = new Set(cp.bookmarks.map((b) => b.name))
            for (let i = countBookmarks(doc); i >= 1; i--) {
                try {
                    const b = doc.Bookmarks.Item(i)
                    if (b && !INTERNAL_BM_RE.test(String(b.Name || '')) && !wantNames.has(String(b.Name || ''))) {
                        b.Delete()
                    }
                } catch { /* ignore */ }
            }
            const parasNow = readAllParagraphs(doc)
            const maxEnd = Number(doc.Content && doc.Content.End) || 0
            for (const snap of cp.bookmarks) {
                try {
                    const span = locateSpanForText(doc, parasNow, snap.text, snap.start, snap.end, maxEnd)
                    const rng = doc.Range(span.start, span.end)
                    doc.Bookmarks.Add(snap.name, rng)
                    restoredBms++
                } catch { /* ignore */ }
            }
        }
    }

    // 若回滚到了 0 修订的干净快照且正文已重写，清理因本次撤销而失效的遗留修订标记（如修订模式下 delete_paragraphs 留下的删除痕迹），
    // 防止用户/模型后续 reject 过期修订时把已恢复的正文再度覆盖或重复
    if (!sameParagraphs && cp.revisionsCount === 0 && countRevisions(doc) > 0) {
        const stale = countRevisions(doc)
        try {
            if (typeof doc.AcceptAllRevisions === 'function') {
                doc.AcceptAllRevisions()
                clearedStaleRevisions = Math.max(0, stale - countRevisions(doc))
            }
        } catch { /* ignore */ }
    }

    } finally {
        invalidateDocCaches()
        const wantTracking = cp.trackRevisions !== undefined ? !!cp.trackRevisions : wasTracking
        try {
            if (doc.TrackRevisions !== undefined && !!doc.TrackRevisions !== wantTracking) {
                doc.TrackRevisions = wantTracking
            }
        } catch { /* ignore */ }
    }

    const postParas = readAllParagraphs(doc)
    const actualTocCount = countTocs(doc)
    const expectedTocCount = Array.isArray(cp.tocs) ? cp.tocs.length : (cp.tocCount || 0)
    const actualHeadingsCount = postParas.filter((p) => p.level > 0 && p.text.trim()).length
    const expectedHeadingsCount = cp.items.filter((it) => (it.level || 0) > 0 && String(it.text || '').trim()).length
    let actualTrackRevisions = false
    try { actualTrackRevisions = !!doc.TrackRevisions } catch { actualTrackRevisions = false }
    const actualRevisionsCount = countRevisions(doc)
    if (typeof cp.revisionsCount === 'number' && actualRevisionsCount > cp.revisionsCount) {
        warnings.push(`回滚后仍有 ${actualRevisionsCount} 条待处理修订（快照时 ${cp.revisionsCount} 条）；切勿盲目 reject 过期修订，以免覆盖已还原的正文。`)
    }
    if (actualTocCount !== expectedTocCount) {
        warnings.push(`回滚后目录域数异常：预期 ${expectedTocCount}，实际 ${actualTocCount}；请检查文档或用 save_as 副本核对。`)
    }
    if (actualHeadingsCount !== expectedHeadingsCount) {
        warnings.push(`回滚后标题数异常：预期 ${expectedHeadingsCount}，实际 ${actualHeadingsCount}；可能部分样式未成功恢复。`)
    }
    if (postParas.length !== cp.items.length && !(fullTextRewrite && expectedTocCount > 0 && actualTocCount > 0)) {
        warnings.push(`回滚后段落数异常：预期 ${cp.items.length}，实际 ${postParas.length}。`)
    }
    if (!opt.skipBaselineReset) recordBaseline(doc, postParas, false)
    return {
        restored: true,
        doc: String(doc.Name || ''),
        restoredParagraphs: cp.items.length,
        actualParagraphs: postParas.length,
        actualTocCount,
        actualHeadingsCount,
        actualTrackRevisions,
        actualRevisionsCount,
        ...(clearedStaleRevisions ? { clearedStaleRevisions } : {}),
        ...(wasTracking ? { pausedTrackChangesDuringRestore: true } : {}),
        paragraphsRewritten: !sameParagraphs,
        fullTextRewrite,
        restoredObjects: {
            pageSetupSections: restoredPageSetup,
            headersFooters: restoredHf,
            tocs: restoredTocs,
            bookmarks: restoredBms,
            hyperlinks: restoredHls,
            tables: restoredTables
        },
        ...(warnings.length ? { warnings } : {}),
        ...catchTracker.summary()
    }
}

let _docInfoCache = { fp: '', at: 0, full: null }

/** 清空文档元信息与段落扫描缓存（写操作、回滚、切文档后调用）。 */
export function invalidateDocCaches() {
    _docInfoCache = { fp: '', at: 0, full: null }
    invalidateWordDocCache()
}

/** 获取当前 Word 文档摘要信息（fast=true 走纯 O(1) 属性读取；fastIfLarge=true 在 >300 段且无缓存时自动走 fast）。 */
export function docInfo(opt = {}) {
    let a
    try { a = app() } catch { return { open: false, kind: 'word' } }
    const doc = a.ActiveDocument
    if (!doc) return { open: false, kind: 'word' }

    const allowCache = !!opt.allowCache
    const paraCount = countParas(doc)
    const fast = !!opt.fast || (!!opt.fastIfLarge && paraCount > 300)
    const fp = docFingerprint(doc)
    const cacheFresh = _docInfoCache.full && _docInfoCache.fp === fp && (Date.now() - _docInfoCache.at < 15000)

    if (cacheFresh && (fast || allowCache || paraCount > 250)) {
        if (!fast && !opt.skipTableChars && _docInfoCache.full.tableChars === null) {
            const filled = { ..._docInfoCache.full, tableChars: readTableChars(doc) }
            _docInfoCache = { ..._docInfoCache, full: filled }
            return filled
        }
        return _docInfoCache.full
    }

    const fullName = String(doc.FullName || '')
    let trackRevisions = false
    try { trackRevisions = !!doc.TrackRevisions } catch { trackRevisions = false }

    if (fast) {
        const totalChars = docTotalChars(doc)
        let wordsEst = 0
        // 超长文档（>500 段）跳过 ComputeStatistics(0) 防止触发 WPS 后台重排卡顿，直接按 totalChars 粗估
        if (paraCount <= 500) {
            try {
                if (typeof doc.ComputeStatistics === 'function') wordsEst = Number(doc.ComputeStatistics(0 /* wdStatisticWords */)) || 0
            } catch { wordsEst = 0 }
        }
        if (!wordsEst && totalChars > 0) wordsEst = Math.round(totalChars * 0.65)
        const bmTotal = countBookmarks(doc)
        const hlTotal = countHyperlinks(doc)
        return {
            open: true,
            kind: 'word',
            fast: true,
            name: String(doc.Name || '未命名文档'),
            fullName,
            saved: doc.Saved !== false,
            neverSaved: !fullName || !/[\\/]/.test(fullName),
            readOnly: !!doc.ReadOnly,
            paragraphs: paraCount,
            words: wordsEst,
            totalChars,
            tables: countTables(doc),
            tocCount: countTocs(doc),
            sectionsCount: countSections(doc),
            bookmarksCount: bmTotal,
            userBookmarksCount: bmTotal,
            totalBookmarksCount: bmTotal,
            commentsCount: countComments(doc),
            revisionsCount: countRevisions(doc),
            imagesCount: countInlineShapes(doc),
            hyperlinksCount: hlTotal,
            userHyperlinksCount: hlTotal,
            totalHyperlinksCount: hlTotal,
            footnotesCount: countFootnotes(doc),
            endnotesCount: countEndnotes(doc),
            trackRevisions,
            headings: [],
            sections: []
        }
    }

    const items = readAllParagraphs(doc)
    recordBaseline(doc, items)
    const sections = buildSections(items)
    const headings = items
        .filter((it) => it.level > 0 && it.text.trim())
        .slice(0, 40)
        .map((it) => ({ index: it.index, paraRef: it.paraRef, level: it.level, text: it.text.trim().slice(0, 80) }))
    const bmStats = countBookmarkBreakdown(doc)
    const hlStats = countHyperlinkBreakdown(doc)
    const tCount = countTables(doc)
    const skipTableChars = !!opt.skipTableChars || (paraCount > 800 && tCount > 5)
    const info = {
        open: true,
        kind: 'word',
        name: String(doc.Name || '未命名文档'),
        fullName,
        saved: doc.Saved !== false,
        neverSaved: !fullName || !/[\\/]/.test(fullName),
        readOnly: !!doc.ReadOnly,
        paragraphs: items.length,
        words: countBodyWords(items),
        totalChars: docTotalChars(doc),
        tables: tCount,
        tableChars: skipTableChars ? null : readTableChars(doc),
        tocCount: countTocs(doc),
        sectionsCount: countSections(doc),
        bookmarksCount: bmStats.userCount,
        userBookmarksCount: bmStats.userCount,
        ...(bmStats.tocInternalCount ? { internalTocBookmarksCount: bmStats.tocInternalCount } : {}),
        totalBookmarksCount: bmStats.total,
        commentsCount: countComments(doc),
        revisionsCount: countRevisions(doc),
        imagesCount: countInlineShapes(doc),
        hyperlinksCount: hlStats.userCount,
        userHyperlinksCount: hlStats.userCount,
        ...(hlStats.tocInternalCount ? { internalTocHyperlinksCount: hlStats.tocInternalCount } : {}),
        totalHyperlinksCount: hlStats.total,
        footnotesCount: countFootnotes(doc),
        endnotesCount: countEndnotes(doc),
        trackRevisions,
        headings,
        sections
    }
    _docInfoCache = { fp, at: Date.now(), full: info }
    return info
}

/** 兼容 SheetAgent.buildDocNotice / _plan 的文档元信息适配器。 */
export function workbookInfo() {
    const info = docInfo({ allowCache: true, skipTableChars: true, fastIfLarge: true })
    if (!info.open) return { open: false }
    return {
        ...info,
        sheetProtected: false,
        sheets: info.headings.map((h) => `H${h.level}:${h.text.slice(0, 24)}`),
        sheetCount: info.paragraphs,
        activeSheet: info.name
    }
}

/** 渲染当前文档上下文片段（供提示词尾部注入；大文档启用 fastIfLarge 避免每轮全扫卡顿）。 */
export function context() {
    const info = docInfo({ allowCache: true, skipTableChars: true, fastIfLarge: true })
    if (!info.open) return '当前未打开 Word 文档。'
    const extras = []
    if (info.userBookmarksCount) extras.push(`${info.userBookmarksCount} 用户书签`)
    if (info.internalTocBookmarksCount) extras.push(`${info.internalTocBookmarksCount} 目录内部书签`)
    if (info.userHyperlinksCount) extras.push(`${info.userHyperlinksCount} 用户超链接`)
    if (info.internalTocHyperlinksCount) extras.push(`${info.internalTocHyperlinksCount} 目录超链接`)
    if (info.commentsCount) extras.push(`${info.commentsCount} 批注`)
    if (info.revisionsCount) extras.push(`${info.revisionsCount} 修订`)
    if (info.imagesCount) extras.push(`${info.imagesCount} 图片`)
    if (info.footnotesCount) extras.push(`${info.footnotesCount} 脚注`)
    if (info.trackRevisions) extras.push('修订模式已开启')
    const neverSaved = !!info.neverSaved
    // 轻量采样最多 10 个正文段统计常见字号/字体，帮助模型开场即掌握当前排版基线
    let bodyFmtLine = ''
    try {
        const doc = activeDoc()
        const sampleParas = []
        const n = Math.min(countParas(doc), 40)
        for (let i = 1; i <= n && sampleParas.length < 10; i++) {
            const p = doc.Paragraphs.Item(i)
            if (p && paraLevel(p) === 0 && paraText(p).trim().length >= 2) {
                const pf = readParaFormat(p)
                if (pf && (pf.size || pf.fontNameEastAsia || pf.fontNameAscii)) sampleParas.push(pf)
            }
        }
        if (sampleParas.length) {
            const countTop = (arr) => {
                const m = new Map()
                for (const x of arr) if (x !== undefined && x !== null && x !== '') m.set(x, (m.get(x) || 0) + 1)
                let best = null, max = 0
                for (const [k, v] of m) if (v > max) { best = k; max = v }
                return best
            }
            const sz = countTop(sampleParas.map((x) => x.size))
            const fn = countTop(sampleParas.map((x) => x.fontNameEastAsia || x.fontNameAscii))
            const parts = []
            if (fn) parts.push(fn)
            if (sz) parts.push(`${sz}pt`)
            if (parts.length) bodyFmtLine = `正文采样格式：${parts.join(' · ')}（核验单段实际格式请用 read_doc({ includeFormat: true })）`
        }
    } catch { /* ignore */ }
    const lines = [
        `当前文档：${info.name}${info.readOnly ? '（只读）' : ''}${neverSaved ? '（尚未保存到磁盘：请直接用 manage_doc({ action:"save_as", filePath:"..." })，切勿调 save 弹窗阻塞）' : ''}`,
        `规模：共 ${info.paragraphs} 段 · 约 ${info.words} 字 · 总字符 ${info.totalChars || 0} · ${info.tables} 表格 · ${info.tocCount} 目录域 · ${info.sectionsCount} 节${extras.length ? ' · ' + extras.join(' · ') : ''}`,
        ...(bodyFmtLine ? [bodyFmtLine] : [])
    ]
    if (info.headings.length) {
        lines.push('文档大纲（段号 · 标题）：')
        for (const h of info.headings.slice(0, 25)) {
            lines.push(`  ${'  '.repeat(Math.max(0, h.level - 1))}P${h.index} [H${h.level}] ${h.text}`)
        }
        if (info.headings.length > 25) lines.push(`  …（共 ${info.headings.length} 条标题）`)
    } else {
        lines.push('文档大纲：暂未检测到标题样式段落（可用 format_paragraphs 设置 headingLevel 加入大纲）。')
    }
    return lines.join('\n')
}

/** 读取当前 Word 选中文本快照（含所在段落编号、样式、偏移与段内上下文）。 */
export function selectionSnapshot() {
    let a
    try { a = app() } catch { return null }
    const doc = a.ActiveDocument
    if (!doc) return null
    let sel = null
    try { sel = a.Selection } catch { return null }
    if (!sel) return null
    const text = cleanWordText(sel.Text != null ? sel.Text : '').trim()
    if (!text) return null
    const start = Number.isFinite(Number(sel.Start)) ? Number(sel.Start) : 0
    const end = Number.isFinite(Number(sel.End)) ? Number(sel.End) : start

    let paraIndex = null
    let endParaIndex = null
    let offsetInPara = null
    let paraStyle = ''
    let paraLevelNum = 0
    let paraPreview = ''
    try {
        const n = countParas(doc)
        // 优先走 O(1) 原生定位（避免 50 页大文档每次点击/选区变更遍历数千段卡死 WPS）
        let fastHit = false
        try {
            const selParas = sel.Paragraphs
            if (selParas && Number(selParas.Count) >= 1 && typeof selParas.Item === 'function' && typeof doc.Range === 'function') {
                const firstP = selParas.Item(1)
                const beforeRng = doc.Range(0, Math.max(0, start))
                const rawIdx = beforeRng && beforeRng.Paragraphs ? Number(beforeRng.Paragraphs.Count) : NaN
                const idx1 = Number.isFinite(rawIdx) ? Math.max(1, rawIdx) : NaN
                if (firstP && Number.isFinite(idx1) && idx1 >= 1 && idx1 <= n) {
                const pRng = firstP.Range
                const pStart = (pRng && Number.isFinite(Number(pRng.Start))) ? Number(pRng.Start) : start
                const pEnd = (pRng && Number.isFinite(Number(pRng.End))) ? Number(pRng.End) : pStart
                const pText = cleanWordText(pRng && pRng.Text != null ? pRng.Text : '')
                paraIndex = idx1
                endParaIndex = idx1
                if (end > start && Number(selParas.Count) > 1) {
                    endParaIndex = Math.min(n, idx1 + Number(selParas.Count) - 1)
                }
                paraStyle = paraStyleName(firstP)
                paraLevelNum = paraLevel(firstP, paraStyle)
                paraPreview = pText.slice(0, 160)
                offsetInPara = Math.max(0, Math.min(start, pEnd) - pStart)
                fastHit = true
                }
            }
        } catch { fastHit = false }

        // 仅在宿主不支持 O(1) 接口且文档较小时（<=200 段）回退线性扫描
        if (!fastHit && n <= 200) {
            let cursor = 0
            const paras = []
            for (let i = 1; i <= n; i++) {
                const p = doc.Paragraphs.Item(i)
                const rng = p && p.Range
                const pText = cleanWordText(rng && rng.Text != null ? rng.Text : '')
                const pStart = (rng && Number.isFinite(Number(rng.Start))) ? Number(rng.Start) : cursor
                const pEnd = (rng && Number.isFinite(Number(rng.End))) ? Number(rng.End) : (pStart + pText.length + 1)
                cursor = pEnd
                paras.push({ i, p, pText, pStart, pEnd })
                const overlaps = end > start ? (pStart < end && pEnd > start) : (start >= pStart && start < pEnd)
                if (overlaps) {
                    if (paraIndex === null) {
                        paraIndex = i
                        paraStyle = paraStyleName(p)
                        paraLevelNum = paraLevel(p, paraStyle)
                        paraPreview = pText.slice(0, 160)
                        offsetInPara = Math.max(0, start - pStart)
                    }
                    endParaIndex = i
                }
            }
            if (paraIndex === null) {
                const fallback = paras.find((x) => x.pText.includes(text))
                if (fallback) {
                    paraIndex = fallback.i
                    endParaIndex = fallback.i
                    paraStyle = paraStyleName(fallback.p)
                    paraLevelNum = paraLevel(fallback.p, paraStyle)
                    paraPreview = fallback.pText.slice(0, 160)
                    offsetInPara = Math.max(0, fallback.pText.indexOf(text))
                }
            }
        }
    } catch { /* ignore */ }

    return {
        kind: 'word',
        doc: String(doc.Name || ''),
        text: text.slice(0, 1200),
        chars: text.length,
        truncated: text.length > 1200,
        start,
        end,
        ...(paraIndex ? { paraIndex, endParaIndex, offsetInPara, paraStyle, paraLevel: paraLevelNum, paraPreview } : {})
    }
}

/** 分页或按章节读取文档段落（1-based，默认 12000 字符）。 */
export function readDoc(opt = {}) {
    const doc = activeDoc()
    const outlineOnly = !!opt.outlineOnly
    const includeOffsets = !!opt.includeOffsets
    const includeFormat = !!opt.includeFormat
    let maxChars = opt.includeAll && opt.maxChars === undefined ? 40000 : 12000
    if (opt.maxChars !== undefined) {
        const mc = Number(opt.maxChars)
        if (!Number.isFinite(mc) || mc < 200) {
            throw codedError('EARGS', `read_doc 的 maxChars 必须是 >= 200 的数字（收到 ${opt.maxChars}）`, { hint: '推荐省略使用默认值 12000，或传 200~40000 之间的数字。' })
        }
        maxChars = Math.floor(mc)
    }

    const total = countParas(doc)
    let start = 1
    if (opt.startPara !== undefined) {
        const sp = Number(opt.startPara)
        if (!Number.isFinite(sp) || Math.floor(sp) < 1) {
            throw codedError('EARGS', `read_doc 的 startPara 必须是 >= 1 的整数（收到 ${opt.startPara}）`, { hint: '段落号从 1 开始；不确定范围可省略 startPara 从头读取。' })
        }
        start = Math.floor(sp)
    }
    let end = total
    if (opt.endPara !== undefined) {
        const ep = Number(opt.endPara)
        if (!Number.isFinite(ep) || Math.floor(ep) < 1) {
            throw codedError('EARGS', `read_doc 的 endPara 必须是 >= 1 的整数（收到 ${opt.endPara}）`, { hint: '请传 >= startPara 的正整数，或省略 endPara 读取到文末。' })
        }
        if (Math.floor(ep) < start) {
            throw codedError('EARGS', `read_doc 范围非法：endPara (${ep}) 小于 startPara (${start})`, {
                hint: '请确保 startPara <= endPara，或省略 endPara 读取到预算上限/文末。'
            })
        }
        end = Math.min(total, Math.floor(ep))
    }

    // 超大文档（>400 段）且按范围读取时只扫目标窗口，避免每次翻页都遍历整份 50 页文档
    const useSlice = total > 400 && !opt.section && !outlineOnly
    const sliceEnd = useSlice ? (opt.endPara !== undefined ? end : Math.min(total, start + 249)) : total
    const rawSlice = useSlice ? readAllParagraphs(doc, { start, end: sliceEnd }) : readAllParagraphs(doc)
    const all = useSlice ? (() => {
        const sparse = new Array(total)
        for (const it of rawSlice) sparse[it.index - 1] = it
        return sparse
    })() : rawSlice
    if (!useSlice) recordBaseline(doc, rawSlice)
    let matchedSection = null
    if (opt.section) {
        const res = resolveTargetList(doc, { section: opt.section, scope: 'all' }, false)
        matchedSection = res.section
        start = res.section.startPara
        end = res.section.endPara
    }

    if (total === 0 || start > total) {
        return {
            doc: String(doc.Name || ''),
            totalParagraphs: total,
            startPara: start,
            endPara: total,
            hasMore: false,
            ...(total === 0 ? { empty: true, emptyNote: '当前文档为空（没有段落），不是读取失败。' } : {}),
            ...(total > 0 && start > total ? { beyondEnd: true, beyondEndNote: `起始段号 P${start} 超出文档总段数（共 ${total} 段），请从 P1..P${total} 读取。` } : {}),
            paragraphs: []
        }
    }

    const picked = []
    let chars = 0
    let lastIncluded = start - 1
    let truncated = false
    const isGoodAnchor = (p, targetInTable) => p && !p.paraRefAmbiguous && String(p.text || '').trim().length > 0 && (targetInTable ? p.inTable : !p.inTable)
    const findPrevAnchor = (idx1Based, targetInTable) => {
        for (let k = idx1Based - 2; k >= 0; k--) {
            if (isGoodAnchor(all[k], targetInTable)) {
                return { prevNonEmptyRef: all[k].paraRef, offsetFromPrev: idx1Based - all[k].index }
            }
        }
        return null
    }

    const loopEnd = useSlice ? sliceEnd : end
    for (let i = start; i <= loopEnd; i++) {
        const it = all[i - 1]
        if (!it) continue
        if (outlineOnly && it.level === 0) { lastIncluded = i; continue }
        const isAmbiguous = !!it.paraRefAmbiguous || !it.text.trim()
        const cost = it.text.length + 32 + (includeFormat ? 120 : 0)
        if (picked.length > 0 && chars + cost > maxChars) { truncated = true; break }
        const anchorHint = isAmbiguous ? findPrevAnchor(it.index, !!it.inTable) : null
        const tocM = /^(?:目录|toc)\s*([1-9]\d*)$/i.exec(String(it.style || '').trim())
        picked.push({
            index: it.index,
            paraRef: it.paraRef,
            paraRefAmbiguous: isAmbiguous,
            ...(it.isTableRowEnd ? { nonAddressable: true, paraRefNote: '表格行末标记段，不可作为写入/替换锚点。' } : {}),
            ...(anchorHint ? { anchorHint } : {}),
            inTable: !!it.inTable,
            tableRole: it.inTable ? (it.isTableRowEnd ? 'row_end' : 'cell') : null,
            hasPageBreak: !!it.hasPageBreak,
            pageBreakCount: Number(it.pageBreakCount) || 0,
            level: Number(it.level) || 0,
            ...(tocM ? { tocLevel: Number(tocM[1]) } : {}),
            ...(it.style ? { style: it.style } : {}),
            ...(includeOffsets ? {
                start: it.start,
                end: it.end,
                ...((it.end - it.start) > (it.text.length + 1 + (Number(it.pageBreakCount) || 0)) ? { spanIncludesHiddenChars: true } : {})
            } : {}),
            ...(includeFormat ? { format: readParaFormat(it.ref) } : {}),
            text: it.text
        })
        chars += cost
        lastIncluded = i
    }
    if (useSlice && sliceEnd < end) truncated = true

    // 按 section 读取时 hasMore 仅衡量「本章节是否读完」（避免误把下一章当成本章未读）；分页读取则衡量「全文是否还有后续段落」
    const hasMore = matchedSection ? (truncated || lastIncluded < end) : (truncated || lastIncluded < total)
    // 声明 _maxChars 给 budget.js：read_doc 已自行按 maxChars 预算分页，避免外层默认 3000/4000 字符上限把 25 段砍成 4 段
    const budgetHint = Math.min(48000, Math.max(8000, Math.ceil(maxChars * 1.5) + 1000))
    return defineBudgetHint({
        doc: String(doc.Name || ''),
        totalParagraphs: total,
        totalChars: docTotalChars(doc),
        startPara: start,
        endPara: lastIncluded,
        ...(matchedSection ? { section: matchedSection.headingText, docHasMoreAfterSection: lastIncluded < total } : {}),
        truncated,
        hasMore,
        ...(hasMore ? { nextStartPara: lastIncluded + 1 } : {}),
        ...(useSlice ? { partialParaRefScan: true, partialScanNote: '大文档分页读取仅扫描当前窗口（paraRefAmbiguous 仅基于窗口内哈希判断）。' } : {}),
        ...(includeOffsets ? {
            offsetNote: 'start/end 为 WPS 原始 Range 偏移，可能包含不可见域代码（如目录 HYPERLINK/PAGEREF）、脚注标记与段落结束符，跨度可能远大于可见 text 长度；切勿直接用可见文本或 start/end 跨度喂给 replace_range，修改段落请优先使用 paraRef 或 match 锚点。'
        } : {}),
        paragraphs: picked
    }, budgetHint)
}

/** 按精确字符偏移 [start, end] 读取文档文本（对应 wps_word_get_document_text）。 */
export function readRange(opt = {}) {
    const doc = activeDoc()
    const totalEnd = Number(doc.Content && doc.Content.End) || 0
    const rawStart = opt.start !== undefined ? Number(opt.start) : 0
    const rawEnd = opt.end !== undefined ? Number(opt.end) : totalEnd
    if (!Number.isFinite(rawStart) || !Number.isFinite(rawEnd)) {
        throw codedError('EARGS', 'read_range 的 start / end 必须是有效数字', { hint: '请先调用 find_positions 或 read_doc({ includeOffsets: true }) 获取精确字符偏移。' })
    }
    const start = Math.floor(rawStart)
    let end = Math.floor(rawEnd)
    if (start < 0 || end < 0) {
        throw codedError('EARGS', `read_range 的 start/end 不能为负数（收到 ${start}..${end}）`, { hint: '字符偏移从 0 开始，需满足 0 <= start <= end。' })
    }
    if (end < start) {
        throw codedError('EARGS', `read_range 范围非法：end (${end}) 小于 start (${start})`, { hint: `请确保 0 <= start <= end <= ${totalEnd}。` })
    }
    if (start > totalEnd) {
        throw codedError('EARGS', `read_range 起始偏移 ${start} 超出文档长度 ${totalEnd}`, {
            totalEnd,
            hint: `可用区间为 0..${totalEnd}；请先用 find_positions 或 read_doc({ includeOffsets: true }) 定位。`
        })
    }
    let clamped = false
    const requestedEnd = end
    // 实测体验：模型常按估算值多传几十字符（如 [3150, 3700] vs totalEnd=3670）；小幅越界或显式 clamp:true 自动截断到文末，极端越界（如 99999）仍报 EARGS
    if (end > totalEnd) {
        if (opt.clamp === true || (start > 0 && end - totalEnd <= 500)) {
            end = totalEnd
            clamped = true
        } else {
            throw codedError('EARGS', `read_range 偏移 [${start}, ${end}] 超出文档长度 ${totalEnd}`, {
                totalEnd,
                hint: `请传 0 <= start <= end <= ${totalEnd}；只想读到文末请省略 end 或传 clamp: true。`
            })
        }
    }
    let text = ''
    if (typeof doc.Range === 'function') {
        text = cleanWordText(doc.Range(start, end).Text)
    } else if (doc.Content) {
        text = cleanWordText(doc.Content.Text).slice(start, end)
    }
    let maxChars = 12000
    if (opt.maxChars !== undefined) {
        const mc = Number(opt.maxChars)
        if (!Number.isFinite(mc) || mc < 100) {
            throw codedError('EARGS', `read_range 的 maxChars 必须是 >= 100 的数字（收到 ${opt.maxChars}）`, { hint: '推荐省略使用默认值 12000。' })
        }
        maxChars = Math.floor(mc)
    }
    const truncated = text.length > maxChars
    return {
        doc: String(doc.Name || ''),
        start,
        end,
        totalEnd,
        ...(clamped ? { clamped: true, requestedEnd, note: `结束偏移 ${requestedEnd} 超出文档末尾 ${totalEnd}，已自动截断到 ${totalEnd}。` } : {}),
        length: text.length,
        truncated,
        text: truncated ? text.slice(0, maxChars) : text
    }
}

/** 全文搜索段落。 */
export function searchDoc(opt = {}) {
    const doc = activeDoc()
    const query = String(opt.query || '')
    if (!query) throw codedError('EARGS', 'search_doc 需要提供 query 搜索词', { hint: '示例：search_doc({ query: "结论" })；如需读取全部标题请用 read_doc({ outlineOnly: true })。' })
    const maxHits = opt.maxHits !== undefined
        ? (() => {
            const v = Number(opt.maxHits)
            if (!Number.isFinite(v) || v < 1) throw codedError('EARGS', `search_doc 的 maxHits 必须是 >= 1 的数字（收到 ${opt.maxHits}）`, { hint: '推荐省略使用默认值 30。' })
            return Math.min(100, Math.floor(v))
        })()
        : 30
    let re = null
    if (opt.regex) {
        try { re = new RegExp(query, opt.matchCase ? '' : 'i') }
        catch (e) { throw codedError('EARGS', `无效的正则表达式：${e.message}`, { hint: '如要按字面文本搜索（含括号/方括号/点号），请传 regex: false。' }) }
    }
    const needle = opt.matchCase ? query : query.toLowerCase()
    const hits = []
    let totalHits = 0
    const n = countParas(doc)
    const bulkRaw = n > 200 ? tryBulkParagraphTexts(doc, n) : null
    if (bulkRaw) {
        const texts = bulkRaw.map(cleanWordText)
        const hitIndices = []
        for (let i = 0; i < texts.length; i++) {
            const t = texts[i]
            const ok = re ? re.test(t) : (opt.matchCase ? t.includes(needle) : t.toLowerCase().includes(needle))
            if (!ok) continue
            totalHits++
            if (hitIndices.length < maxHits) hitIndices.push(i)
        }
        if (hitIndices.length) {
            const seenHash = new Map()
            const hashes = new Array(texts.length)
            for (let i = 0; i < texts.length; i++) {
                const h = hashParaText(texts[i])
                hashes[i] = h
                seenHash.set(h, (seenHash.get(h) || 0) + 1)
            }
            const occMap = new Map()
            const refByIdx = new Map()
            const hitSet = new Set(hitIndices)
            for (let i = 0; i < texts.length; i++) {
                const h = hashes[i]
                const occ = (occMap.get(h) || 0) + 1
                occMap.set(h, occ)
                if (hitSet.has(i)) {
                    refByIdx.set(i, {
                        paraRef: occ === 1 ? `p_${h}` : `p_${h}_${occ}`,
                        paraRefAmbiguous: (seenHash.get(h) || 1) > 1
                    })
                }
            }
            for (const i of hitIndices) {
                let style = ''
                let level = 0
                try {
                    const p = doc.Paragraphs.Item(i + 1)
                    style = paraStyleName(p)
                    level = paraLevel(p, style)
                } catch { /* ignore */ }
                const refInfo = refByIdx.get(i)
                hits.push({
                    index: i + 1,
                    paraRef: refInfo.paraRef,
                    paraRefAmbiguous: refInfo.paraRefAmbiguous,
                    ...(level > 0 ? { level } : {}),
                    ...(style ? { style } : {}),
                    text: texts[i]
                })
            }
        }
        return { doc: String(doc.Name || ''), query, totalHits, truncated: totalHits > hits.length, hits }
    }
    for (const it of readAllParagraphs(doc, { allowCache: true })) {
        const ok = re ? re.test(it.text) : (opt.matchCase ? it.text.includes(needle) : it.text.toLowerCase().includes(needle))
        if (!ok) continue
        totalHits++
        if (hits.length < maxHits) {
            hits.push({
                index: it.index,
                paraRef: it.paraRef,
                paraRefAmbiguous: !!it.paraRefAmbiguous,
                ...(it.level > 0 ? { level: it.level } : {}),
                ...(it.style ? { style: it.style } : {}),
                text: it.text
            })
        }
    }
    return { doc: String(doc.Name || ''), query, totalHits, truncated: totalHits > hits.length, hits }
}

/**
 * 精准查找文本并返回精确字符起止位置 [start, end]、所在段落索引与上下文（仅查找不替换）。
 * 参考 lc2panda/wps-skills `wps_word_find_in_document`。
 */
export function findPositions(opt = {}) {
    const doc = activeDoc()
    const findText = String(opt.findText !== undefined ? opt.findText : (opt.query || ''))
    if (!findText) throw codedError('EARGS', 'find_positions 需要提供 findText 查找文本', { hint: '示例：find_positions({ findText: "华北区" })。' })
    const maxResults = opt.maxResults !== undefined
        ? (() => {
            const v = Number(opt.maxResults)
            if (!Number.isFinite(v) || v < 1) throw codedError('EARGS', `find_positions 的 maxResults 必须是 >= 1 的数字（收到 ${opt.maxResults}）`, { hint: '推荐省略使用默认值 30。' })
            return Math.min(200, Math.floor(v))
        })()
        : 30
    const contextChars = Number.isFinite(Number(opt.contextChars)) ? Math.max(0, Math.floor(Number(opt.contextChars))) : 40
    const matchCase = !!opt.matchCase
    const matchWholeWord = !!opt.matchWholeWord
    let pattern
    if (opt.regex) {
        try { pattern = new RegExp(findText, 'g' + (matchCase ? '' : 'i')) }
        catch (e) { throw codedError('EARGS', `无效的正则表达式：${e.message}`, { hint: '如要按字面文本搜索（含括号/方括号/点号），请传 regex: false。' }) }
    } else {
        const esc = escapeRegex(findText)
        const src = matchWholeWord ? `\\b${esc}\\b` : esc
        pattern = new RegExp(src, 'g' + (matchCase ? '' : 'i'))
    }

    const results = []
    let totalCount = 0
    const n = countParas(doc)
    const bulkRaw = n > 200 ? tryBulkParagraphTexts(doc, n) : null
    if (bulkRaw) {
        const texts = bulkRaw.map(cleanWordText)
        const rawHits = []
        for (let i = 0; i < texts.length; i++) {
            const t = texts[i]
            pattern.lastIndex = 0
            let m
            while ((m = pattern.exec(t)) !== null) {
                totalCount++
                if (m[0].length === 0) { pattern.lastIndex++; continue }
                if (rawHits.length < maxResults) {
                    rawHits.push({ i, matched: m[0], off: m.index })
                }
            }
        }
        if (rawHits.length) {
            const seenHash = new Map()
            const hashes = new Array(texts.length)
            for (let i = 0; i < texts.length; i++) {
                const h = hashParaText(texts[i])
                hashes[i] = h
                seenHash.set(h, (seenHash.get(h) || 0) + 1)
            }
            const hitSet = new Set(rawHits.map((x) => x.i))
            const occMap = new Map()
            const refByIdx = new Map()
            for (let i = 0; i < texts.length; i++) {
                const h = hashes[i]
                const occ = (occMap.get(h) || 0) + 1
                occMap.set(h, occ)
                if (hitSet.has(i)) {
                    refByIdx.set(i, {
                        paraRef: occ === 1 ? `p_${h}` : `p_${h}_${occ}`,
                        paraRefAmbiguous: (seenHash.get(h) || 1) > 1
                    })
                }
            }
            const paraMeta = new Map()
            let fallbackCursor = 0
            for (const i of hitSet) {
                let pStart = fallbackCursor
                let rawText = ''
                let style = ''
                let level = 0
                try {
                    const p = doc.Paragraphs.Item(i + 1)
                    const rs = p && p.Range && Number(p.Range.Start)
                    if (Number.isFinite(rs)) pStart = rs
                    rawText = p && p.Range && p.Range.Text != null ? String(p.Range.Text) : ''
                    style = paraStyleName(p)
                    level = paraLevel(p, style)
                } catch { /* ignore */ }
                fallbackCursor = pStart + texts[i].length + 1
                paraMeta.set(i, { pStart, rawText, style, level })
            }
            for (const h of rawHits) {
                const t = texts[h.i]
                const meta = paraMeta.get(h.i)
                const refInfo = refByIdx.get(h.i)
                const mapped = cleanRangeToRawRange({ start: meta.pStart, rawText: meta.rawText, text: t }, h.off, h.matched.length)
                const start = mapped.start
                const end = mapped.end
                const ctxStart = Math.max(0, h.off - contextChars)
                const ctxEnd = Math.min(t.length, h.off + h.matched.length + contextChars)
                results.push({
                    text: h.matched,
                    start,
                    end,
                    offsetInPara: h.off,
                    paragraphIndex: h.i + 1,
                    paraRef: refInfo.paraRef,
                    paraRefAmbiguous: refInfo.paraRefAmbiguous,
                    style: meta.style,
                    ...(meta.level > 0 ? { level: meta.level } : {}),
                    context: t.slice(ctxStart, ctxEnd)
                })
            }
        }
        return {
            doc: String(doc.Name || ''),
            findText,
            count: totalCount,
            returned: results.length,
            truncated: totalCount > results.length,
            results
        }
    }
    for (const it of readAllParagraphs(doc, { allowCache: true })) {
        pattern.lastIndex = 0
        let m
        while ((m = pattern.exec(it.text)) !== null) {
            totalCount++
            if (m[0].length === 0) { pattern.lastIndex++; continue }
            if (results.length < maxResults) {
                const off = m.index
                const mapped = cleanRangeToRawRange(it, off, m[0].length)
                const start = mapped.start
                const end = mapped.end
                const ctxStart = Math.max(0, off - contextChars)
                const ctxEnd = Math.min(it.text.length, off + m[0].length + contextChars)
                results.push({
                    text: m[0],
                    start,
                    end,
                    offsetInPara: off,
                    paragraphIndex: it.index,
                    paraRef: it.paraRef,
                    paraRefAmbiguous: !!it.paraRefAmbiguous,
                    style: it.style,
                    ...(it.level > 0 ? { level: it.level } : {}),
                    context: it.text.slice(ctxStart, ctxEnd)
                })
            }
        }
    }
    return {
        doc: String(doc.Name || ''),
        findText,
        count: totalCount,
        returned: results.length,
        truncated: totalCount > results.length,
        results
    }
}

/**
 * 文档生命周期与多文档管理（list_open / switch / open / new / save / save_as / export_pdf / close / stats）。
 * 参考 lc2panda/wps-skills document.ts。
 */
export function manageDoc(opt = {}) {
    const a = app()
    const action = String(opt.action || 'list_open').toLowerCase()
    const docsCol = a.Documents

    if (action === 'list_open' || action === 'list') {
        const list = []
        const active = a.ActiveDocument
        const n = safeCountLocal(docsCol)
        for (let i = 1; i <= n; i++) {
            try {
                const d = docsCol.Item(i)
                if (!d) continue
                list.push({
                    index: i,
                    name: String(d.Name || ''),
                    fullName: String(d.FullName || ''),
                    saved: d.Saved !== false,
                    readOnly: !!d.ReadOnly,
                    active: !!(active && (d === active || d.Name === active.Name))
                })
            } catch { /* ignore */ }
        }
        return { count: list.length, activeDocument: active ? String(active.Name || '') : null, documents: list }
    }

    if (action === 'stats' || action === 'word_count') {
        const doc = activeDoc()
        const all = readAllParagraphs(doc)
        const bodyAll = all.filter((p) => !p.inTable)
        const fullText = bodyAll.map((p) => p.text).join('\n')
        const stats = computeTextStats(fullText)
        const tableChars = readTableChars(doc)
        const tCount = countTables(doc)
        const estimatedPages = estimateDocPages(doc, all, tableChars)
        let trackRevisions = false
        try { trackRevisions = !!doc.TrackRevisions } catch { trackRevisions = false }
        const bmStats = countBookmarkBreakdown(doc)
        const hlStats = countHyperlinkBreakdown(doc)
        const pageBreaks = countManualPageBreaks(doc, all)
        const listParagraphsCount = countListParagraphs(all, doc)
        const totalCaptionsCount = all.filter((it) => CAPTION_RE.test(String(it.text || '').trim())).length
        const docRangeEnd = docTotalChars(doc)
        const { totalChars: visibleChars, ...statsRest } = stats
        const bodyEmptyParagraphs = all.filter((p) => !p.inTable && !p.hasPageBreak && !p.text.trim()).length
        const tableEmptyParagraphs = all.filter((p) => p.inTable && !p.text.trim()).length
        const pageBreakParagraphsCount = all.filter((p) => p.hasPageBreak).length
        const tocChars = bodyAll
            .filter((p) => /^(?:目录|toc)\s*[1-9]\d*$/i.test(String(p.style || '').trim()))
            .reduce((s, p) => s + countWordsInText(p.text), 0)
        return {
            doc: String(doc.Name || ''),
            paragraphs: all.length,
            headings: all.filter((p) => p.level > 0 && p.text.trim()).length,
            headingsCount: all.filter((p) => p.level > 0 && p.text.trim()).length,
            emptyParagraphs: bodyEmptyParagraphs + tableEmptyParagraphs,
            bodyEmptyParagraphs,
            tableEmptyParagraphs,
            pageBreakParagraphsCount,
            emptyParagraphsNote: '不含纯手动分页符段落（分页符见 pageBreakParagraphsCount / manualPageBreaksCount）。',
            tables: tCount,
            tablesCount: tCount,
            totalTablesCount: tCount,
            tableChars,
            tocChars,
            bodyOnlyWords: Math.max(0, statsRest.nonSpaceChars - tocChars),
            sections: countSections(doc),
            sectionsCount: countSections(doc),
            tocCount: countTocs(doc),
            manualPageBreaksCount: pageBreaks.count,
            manualBreakParagraphs: pageBreaks.paragraphs,
            userBookmarksCount: bmStats.userCount,
            ...(bmStats.tocInternalCount ? { internalTocBookmarksCount: bmStats.tocInternalCount } : {}),
            totalBookmarksCount: bmStats.total,
            comments: countComments(doc),
            commentsCount: countComments(doc),
            revisions: countRevisions(doc),
            revisionsCount: countRevisions(doc),
            trackRevisions,
            images: countInlineShapes(doc),
            imagesCount: countInlineShapes(doc),
            listParagraphs: listParagraphsCount,
            listParagraphsCount,
            captions: totalCaptionsCount,
            captionsCount: totalCaptionsCount,
            totalCaptionsCount,
            userHyperlinksCount: hlStats.userCount,
            ...(hlStats.tocInternalCount ? { internalTocHyperlinksCount: hlStats.tocInternalCount } : {}),
            totalHyperlinksCount: hlStats.total,
            footnotes: countFootnotes(doc),
            footnotesCount: countFootnotes(doc),
            endnotes: countEndnotes(doc),
            endnotesCount: countEndnotes(doc),
            estimatedPages,
            // 与 read_doc / docInfo 统一口径：totalChars = doc.Content.End（含控制符/域），visibleChars = 纯段落拼接字符数
            totalChars: docRangeEnd,
            visibleChars,
            words: statsRest.nonSpaceChars,
            ...statsRest,
            wordCountNote: WORD_COUNT_NOTE
        }
    }

    if (action === 'switch') {
        const target = String(opt.name || opt.filePath || '').trim()
        if (!target) throw codedError('EARGS', 'switch 需要提供目标文档名 name', { hint: '先调 manage_doc({ action: "list_open" }) 查看已打开文档名。' })
        const n = safeCountLocal(docsCol)
        const openNames = []
        for (let i = 1; i <= n; i++) {
            const d = docsCol.Item(i)
            if (!d) continue
            const nm = String(d.Name || '')
            const fn = String(d.FullName || '')
            if (nm) openNames.push(nm)
            if (nm === target || fn === target || nm.toLowerCase() === target.toLowerCase() || nm.includes(target)) {
                if (typeof d.Activate === 'function') d.Activate()
                invalidateDocCaches()
                return { switched: true, name: nm, fullName: fn }
            }
        }
        throw codedError('ENOENT', `未找到已打开的文档「${target}」`, {
            hint: openNames.length ? `当前已打开：${openNames.join('、')}。若要打开磁盘文件请改用 action:"open" + filePath。` : '当前没有打开的文档。'
        })
    }

    if (action === 'open') {
        const fp = String(opt.filePath || opt.path || opt.name || '').trim()
        if (!fp) throw codedError('EARGS', 'open 需要提供 filePath 文件路径', { hint: '如要切换已打开文档请改用 action:"switch" + name。' })
        if (!docsCol || typeof docsCol.Open !== 'function') {
            throw codedError('EUNSUPPORTED', '当前宿主不支持 Documents.Open 打开本地文档')
        }
        const d = docsCol.Open(fp, undefined, !!opt.readOnly)
        invalidateDocCaches()
        return { opened: true, name: String((d && d.Name) || fp), fullName: String((d && d.FullName) || fp), readOnly: !!(d && d.ReadOnly) }
    }

    if (action === 'new' || action === 'create') {
        if (!docsCol || typeof docsCol.Add !== 'function') {
            throw codedError('EUNSUPPORTED', '当前宿主不支持 Documents.Add 新建文档')
        }
        const d = docsCol.Add(opt.template || undefined)
        if (opt.title && d) {
            try { setParagraphBodyText(d, d.Paragraphs.Item(1), String(opt.title)) } catch { /* ignore */ }
        }
        invalidateDocCaches()
        return { created: true, name: String((d && d.Name) || '新建文档.docx') }
    }

    if (action === 'save') {
        const doc = activeDoc()
        assertWritableDoc(doc)
        const fn = String(doc.FullName || '')
        if (!fn || !/[\\/]/.test(fn)) {
            // 真机踩坑：对从未落盘的「文字文稿N」调 doc.Save() 会弹出 WPS 模态「另存为」窗口，
            // 直接锁死单线程 JSAPI 桥接直到超时；必须提前用 EARGS 拦截。
            throw codedError('EARGS',
                `文档「${doc.Name || ''}」从未保存到磁盘，直接调用 save 会弹出系统「另存为」对话框卡住加载项。`,
                { retryable: false, neverSaved: true, hint: '请改用 manage_doc({ action: "save_as", filePath: "C:\\\\path\\\\to\\\\file.docx" }) 保存。' })
        }
        if (typeof doc.Save !== 'function') throw codedError('EUNSUPPORTED', '当前宿主不支持 doc.Save')
        doc.Save()
        return { saved: true, name: String(doc.Name || ''), fullName: String(doc.FullName || '') }
    }

    if (action === 'save_as') {
        const doc = activeDoc()
        const fp = String(opt.filePath || opt.path || '').trim()
        if (!fp) throw codedError('EARGS', 'save_as 需要提供目标 filePath 路径', { hint: '示例：manage_doc({ action: "save_as", filePath: "D:\\\\report.docx" })。' })
        const oldKey = docKey(doc)
        if (typeof doc.SaveAs2 === 'function') doc.SaveAs2(fp)
        else if (typeof doc.SaveAs === 'function') doc.SaveAs(fp)
        else throw codedError('EUNSUPPORTED', '当前宿主不支持另存为 SaveAs')
        // 另存为后 doc.FullName 变更，迁移本篇既有撤销快照的 docKey/doc 名，避免旧快照永久失联与内存泄漏
        const newKey = docKey(doc)
        const newName = String(doc.Name || fp)
        if (oldKey && newKey && oldKey !== newKey) {
            for (const item of _wordUndoStack) {
                if (item && item.docKey === oldKey) {
                    item.docKey = newKey
                    item.doc = newName
                }
            }
        }
        return { savedAs: true, name: newName, filePath: fp }
    }

    if (action === 'export_pdf') {
        const doc = activeDoc()
        const rawFp = String(opt.filePath || opt.path || '').trim()
        let fp = rawFp
        if (!fp) {
            const fullName = String(doc.FullName || '')
            const sepIdx = Math.max(fullName.lastIndexOf('\\'), fullName.lastIndexOf('/'))
            if (sepIdx < 0) {
                throw codedError('EARGS', `文档「${doc.Name || ''}」尚未保存到磁盘，export_pdf 需要显式提供 filePath`, {
                    hint: '示例：manage_doc({ action: "export_pdf", filePath: "D:\\\\exports\\\\report.pdf" })。'
                })
            }
            const dir = fullName.slice(0, sepIdx + 1)
            const baseName = fullName.slice(sepIdx + 1).replace(/\.[^.]+$/, '') || 'document'
            fp = `${dir}${baseName}.pdf`
        }
        if (typeof doc.ExportAsFixedFormat === 'function') {
            doc.ExportAsFixedFormat(fp, 17 /* wdExportFormatPDF */)
        } else if (typeof doc.SaveAs2 === 'function') {
            doc.SaveAs2(fp, 17 /* wdFormatPDF */)
        } else {
            throw codedError('EUNSUPPORTED', '当前宿主不支持导出 PDF（ExportAsFixedFormat）')
        }
        return { exported: true, format: 'pdf', doc: String(doc.Name || ''), filePath: fp }
    }

    if (action === 'close') {
        const doc = activeDoc()
        const fn = String(doc.FullName || '')
        const neverSaved = !fn || !/[\\/]/.test(fn)
        if (doc.Saved === false && opt.save && neverSaved) {
            // 同 save：未落盘文档传 save:true 同样会弹出模态「另存为」窗锁死线程
            throw codedError('EARGS',
                `文档「${doc.Name || ''}」从未保存到磁盘，close(save:true) 会弹出「另存为」对话框卡住加载项。`,
                { retryable: false, neverSaved: true, hint: '请先调 save_as 保存到指定 filePath，或传 discardChanges: true 放弃修改关闭。' })
        }
        if (doc.Saved === false && !opt.save && !opt.discardChanges) {
            throw codedError('ECONFIRM_REQUIRED',
                `文档「${doc.Name || ''}」存在未保存修改。`,
                { retryable: false, unsaved: true, hint: '请传 save: true 保存后关闭，或明确传 discardChanges: true 放弃修改关闭。' })
        }
        if (typeof doc.Close !== 'function') throw codedError('EUNSUPPORTED', '当前宿主不支持 doc.Close')
        const nm = String(doc.Name || '')
        purgeUndoForDoc(doc)
        invalidateDocCaches()
        doc.Close(opt.save ? -1 /* wdSaveChanges */ : 0 /* wdDoNotSaveChanges */)
        return { closed: true, name: nm, saved: !!opt.save }
    }

    throw codedError('EARGS', `manage_doc 不支持的 action="${opt.action}"`, {
        hint: '可选 list_open / switch / open / new / save / save_as / export_pdf / close / stats'
    })
}

function safeCountLocal(col) {
    try { return Number(col && col.Count) || 0 } catch { return 0 }
}
