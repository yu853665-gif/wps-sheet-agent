/**
 * checkpoint.js —— 全工作簿检查点抓取、恢复与表内备份列表
 *
 * 严格单向依赖：仅引入 ./base.js 与 ./write.js（绝不向上或横向跨组依赖）。
 */
import {
    BACKUP_PREFIX, addrBox, app, assertWritable, bookByName, boxAddr, cellRef, codedError,
    isBlankValue, mergeAreasOf, numToCol, readMatrix, sheetIn, sheetName, sheetNames, splitBackups,
    splitBookSheet, usedBounds, workbook
} from './base.js'
import {
    addSheet, backupMetaOf, backupSourceOf, withCalcOff
} from './write.js'

/** 单个检查点允许抓取的最大单元格总数，避免超大工作簿撑爆内存或本地磁盘。 */
export const CHECKPOINT_MAX_TOTAL_CELLS = 100000

/** 单张工作表允许抓取的最大单元格数。 */
export const CHECKPOINT_MAX_SHEET_CELLS = 50000

/** 轻量数字格式抓取的单元格上限（大表仅抓数值/公式，保证快照秒级完成）。 */
export const CHECKPOINT_FORMAT_MAX_CELLS = 5000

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
        const sp = splitBookSheet(targetRange)
        rawSheet = sp.sheet || ''
        rawAddr = sp.rest || ''
    } else if (typeof targetRange === 'object') {
        const sp = splitBookSheet(String(targetRange.address || ''))
        rawSheet = String(targetRange.sheet || sp.sheet || '')
        rawAddr = sp.rest || String(targetRange.address || '')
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

/**
 * 抓取当前工作簿的可恢复快照（值 + 公式 + 轻量格式/合并区，跳过 _备份_* 与 _工具_*）。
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

    for (const sn of captureOrder) {
        let ws = null
        try {
            ws = sheetIn(wb, sn)
        } catch {
            skippedSheets.push({ name: sn, cells: 0, reason: '工作表不可读' })
            continue
        }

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

        let hasContent = false
        for (let i = 0; i < values.length && !hasContent; i++) {
            const vr = values[i] || []
            const fr = formulas[i] || []
            for (let j = 0; j < Math.max(vr.length, fr.length); j++) {
                if (!isBlankValue(vr[j]) || !isBlankValue(fr[j])) {
                    hasContent = true
                    break
                }
            }
        }

        const cellCount = hasContent ? cells : 0
        totalCells += cellCount
        captured.push({
            name: sn,
            empty: !hasContent,
            ...(partialRange ? { partialRange: true, partialAddress: boxAddr(b) } : {}),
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
        activeSheet,
        createdAt: new Date().toISOString(),
        sheetCount: captured.length,
        sheetNames: captured.map((s) => s.name),
        totalCells,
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
 * 将工作簿还原到指定检查点（清空现用区 -> 写回值与公式 -> 还原轻量格式与合并区 -> 尝试静默清理新建表）。
 *
 * @param {object} snapshot captureWorkbookCheckpoint 返回的完整快照
 * @param {object} [opt]
 * @param {string} [opt.book] 指定目标工作簿
 * @param {boolean} [opt.allowCrossBook] 是否允许跨同名以外的工作簿还原（默认 false）
 * @param {boolean} [opt.dropAddedSheets] 是否尝试删除检查点之后新建的普通工作表（默认 true）
 * @returns {object}
 */
export function restoreWorkbookCheckpoint(snapshot, opt = {}) {
    if (!snapshot || !Array.isArray(snapshot.sheets) || !snapshot.sheets.length) {
        throw codedError('EARGS', '存档快照数据无效或缺少工作表内容')
    }

    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    assertWritable(wb, wb.ActiveSheet)

    if (snapshot.doc && wb.Name && snapshot.doc !== wb.Name && !opt.allowCrossBook) {
        throw codedError('EBOOK', `该存档属于「${snapshot.doc}」，当前打开的是「${wb.Name}」，已阻止误覆写`, {
            hint: '请先切回对应工作簿，或显式确认后再恢复。'
        })
    }

    const restoredSheets = []
    const recreatedSheets = []
    const deletedSheets = []
    const extraSheetsRemaining = []
    let restoredCells = 0
    let formulas = 0

    withCalcOff(() => {
        const knownSnapSheets = new Set([
            ...snapshot.sheets.map((s) => s.name),
            ...(Array.isArray(snapshot.skippedSheets) ? snapshot.skippedSheets.map((s) => s.name) : [])
        ])
        const curNormal = splitBackups(sheetNames(wb)).normal

        for (const snap of snapshot.sheets) {
            let ws = null
            try {
                ws = sheetIn(wb, snap.name)
            } catch {
                ws = null
            }
            if (!ws) {
                addSheet(snap.name, wb)
                ws = sheetIn(wb, snap.name)
                recreatedSheets.push(snap.name)
            }
            assertWritable(wb, ws)

            // 仅清掉将要覆盖的区域：局部增量快照不动区域外的数据；整表快照清现用区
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
                // 仅对采集过格式信息的表重置默认数字格式，避免误洗大表原有格式
                if (Array.isArray(snap.numFormats) || (snap.cellCount || 0) <= CHECKPOINT_FORMAT_MAX_CELLS) {
                    try { ws.Range(boxAddr(clearBounds)).NumberFormat = 'General' } catch { /* ignore */ }
                }
            }

            if (!snap.empty && b && b.rows > 0 && b.cols > 0) {
                const valueMatrix = []
                const runs = []
                const vals = Array.isArray(snap.values) ? snap.values : []
                const fmls = Array.isArray(snap.formulas) ? snap.formulas : []

                for (let i = 0; i < b.rows; i++) {
                    const row = []
                    let run = null
                    const vRow = vals[i] || []
                    const fRow = fmls[i] || []
                    for (let j = 0; j < b.cols; j++) {
                        const f = fRow[j]
                        const v = vRow[j]
                        // 与 write.js restoreCells 一致：真公式才通过 Formula 还原，避免文本态公式被误算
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

                restoredCells += b.rows * b.cols
            }

            // 还原轻量数字格式与合并区
            if (Array.isArray(snap.numFormats)) {
                for (const item of snap.numFormats) {
                    if (!item || !item.addr || !item.fmt) continue
                    try { ws.Range(item.addr).NumberFormat = item.fmt } catch { /* ignore */ }
                }
            }
            if (Array.isArray(snap.merges)) {
                for (const ma of snap.merges) {
                    if (!ma) continue
                    try { ws.Range(ma).Merge() } catch { /* ignore */ }
                }
            }

            restoredSheets.push(snap.name)
        }

        // 若 AI 在存档之后新建了普通表，仅在能安全关闭 DisplayAlerts 时静默清理，绝不触发阻塞弹框
        const extra = curNormal.filter((n) => !knownSnapSheets.has(n))
        if (opt.dropAddedSheets !== false && extra.length) {
            const A = app()
            let prev
            let canSilent = false
            try {
                prev = A.DisplayAlerts
                A.DisplayAlerts = false
                canSilent = A.DisplayAlerts === false
            } catch {
                canSilent = false
            }
            if (!canSilent) {
                extraSheetsRemaining.push(...extra)
            } else {
                try {
                    for (const n of extra) {
                        try {
                            wb.Sheets.Item(n).Delete()
                            deletedSheets.push(n)
                        } catch {
                            extraSheetsRemaining.push(n)
                        }
                    }
                } finally {
                    try { A.DisplayAlerts = prev === undefined ? true : prev } catch { /* ignore */ }
                }
            }
        }

        if (snapshot.activeSheet) {
            try {
                const targetWs = wb.Sheets.Item(snapshot.activeSheet)
                if (targetWs) targetWs.Activate()
            } catch { /* 激活失败不影响恢复结果 */ }
        }
    })

    try { app().Calculate() } catch { /* 重算失败不影响恢复结果 */ }

    return {
        ok: true,
        id: snapshot.id || '',
        doc: wb.Name || '',
        restoredSheets,
        recreatedSheets,
        deletedSheets,
        extraSheetsRemaining,
        restoredCells,
        formulas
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
        throw codedError('EARGS', '存档快照数据无效')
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
