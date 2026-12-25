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
    context, filterState, find, groupSummary, lastColumn, lastRow, profile, read, readFormat, selection, selectionSnapshot, sheetSnapshot, workbookInfo
} from './sheet/read.js'
import {
    traceFormula
} from './sheet/formula.js'
import {
    addSheet, autoFit, captureCells, cleanupBackups, clear, copyRange, deleteSheet, fillFormula, fillSeries, format, freezePanes, manageSheet, merge, pasteValues, recalculate, renameSheet, replace, restoreBackup, restoreCells, shiftRows, snapshotRange, sortRange, write
} from './sheet/write.js'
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

// 面板与加载项共用同一个实例：页面上直接 window.sheetApi 调试
if (typeof window !== 'undefined') window.sheetApi = sheetApi

export default sheetApi
