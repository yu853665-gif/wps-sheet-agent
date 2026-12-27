/**
 * sheet.js —— 表格操作层门面入口
 *
 * 加载项运行在 WPS 进程内的 webview 中，可直接访问 window.Application（同步 API）。
 * 本文件仅负责汇总导出各子模块能力，具体实现拆在 ./sheet/* 与 ./blocks.js 中（严格无环 DAG）。
 */

import { listBlocks, listBlocksDurable } from './blocks.js'
import {
    app, attachBook, autoAddress, bookLabel, booksHavingSheet, cellRef, colToNum, manageWorkbook, normAddr, numToCol, parseTarget, range, rangeBounds, sameBookName, sheet, sheetName, sheetNames, sheetOrCreate, splitBookSheet, usedBounds, workbook
} from './sheet/base.js'
import {
    context, filterState, find, lastColumn, lastRow, read, selection, selectionSnapshot, sheetSnapshot, workbookInfo
} from './sheet/read.js'
import {
    groupSummary, profile, readFormat
} from './sheet/profile.js'
import {
    traceFormula
} from './sheet/formula.js'
import {
    autoFit, captureCells, cleanupBackups, clear, fillFormula, fillSeries, format, freezePanes, merge, pasteValues, recalculate, restoreBackup, restoreCells, snapshotRange, write
} from './sheet/write.js'
import {
    addSheet, copyRange, deleteSheet, manageSheet, renameSheet, replace, shiftRows, sortRange
} from './sheet/sheet-ops.js'
import {
    auditRange, lintRange, recheck, reconcile, verifyTextClaims
} from './sheet/audit.js'
import {
    coerceNumbers, filterToSheet, removeDuplicates, setFilter
} from './sheet/transform.js'
import {
    analyzeSheets, defineSpec, getSpec, listSpecs
} from './sheet/analyze.js'
import {
    captureRangeFormat, captureViewState, captureWorkbookCheckpoint, diffWorkbookCheckpoint, listSheetBackups, restoreRangeFormat, restoreViewState, restoreWorkbookCheckpoint
} from './sheet/checkpoint.js'
import {
    createChart, createPivot, deleteChart, deleteImage, exportChart, exportRangeImage,
    insertImage, inspectChart, listCharts, listImages, manageChart, manageImage, updateChart, updateImage
} from './sheet/visual.js'
import { linkFormulas } from './sheet/link.js'

const sheetApi = {
    app, workbook, sheet, sheetName, sheetNames, sheetOrCreate, context, bookLabel,
    range, normAddr, parseTarget, attachBook, splitBookSheet, booksHavingSheet, sameBookName,
    numToCol, colToNum, cellRef, rangeBounds, autoAddress, usedBounds,
    workbookInfo, read, write, fillFormula, pasteValues, fillSeries,
    clear, format, merge, profile, groupSummary, analyzeSheets,
    defineSpec, listSpecs, getSpec,
    listBlocks, listBlocksDurable,
    replace, removeDuplicates, setFilter, filterToSheet,
    addSheet, deleteSheet, renameSheet, manageSheet, manageWorkbook, recalculate, selection,
    sortRange, shiftRows, copyRange, autoFit, freezePanes,
    lastRow, lastColumn, sheetSnapshot, find, snapshotRange,
    captureCells, restoreCells, cleanupBackups, restoreBackup, filterState, coerceNumbers, auditRange,
    traceFormula, lintRange, readFormat, verifyTextClaims, reconcile, recheck,
    selectionSnapshot,
    captureWorkbookCheckpoint, restoreWorkbookCheckpoint, diffWorkbookCheckpoint, listSheetBackups,
    captureRangeFormat, restoreRangeFormat, captureViewState, restoreViewState,
    createChart, listCharts, inspectChart, updateChart, deleteChart, exportChart, manageChart,
    createPivot, linkFormulas,
    listImages, insertImage, updateImage, deleteImage, exportRangeImage, manageImage
}

// 默认仅挂载受限只读调试句柄；仅显式设置 window.__WPS_AGENT_DEBUG__ = true 时暴露完整实例
if (typeof window !== 'undefined') {
    window.sheetApi = window.__WPS_AGENT_DEBUG__ === true
        ? sheetApi
        : Object.freeze({
            context: () => sheetApi.context(),
            listSheets: () => sheetApi.listSheets(),
            read: (a, o) => sheetApi.read(a, o),
            selection: () => sheetApi.selection()
        })
}

export default sheetApi
