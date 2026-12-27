/**
 * word.js —— WPS 文字（Word）操作层门面入口
 *
 * 拆分架构与 sheet.js 一致（严格无环 DAG）：
 *   ./word/base.js     基础工具、样式/单位换算、锚点解析与撤销容器
 *   ./word/doc.js      文档信息、多文档生命周期、读取检索、存档与撤销
 *   ./word/edit.js     文本增删改、范围替换、全文替换、智能填充与列表
 *   ./word/layout.js   页面布局、页眉页脚、高级排版、格式刷、预设与目录域
 *   ./word/objects.js  原生表格编辑、书签、图片、超链接、脚注尾注与题注
 *   ./word/review.js   深度体检、中文校对引擎、修订模式与批注协作
 */

import { activeDoc, app, cleanWordText, docFingerprint, readTocAndFieldDetails, resetDocBaseline } from './word/base.js'
import {
    captureDocCheckpoint, context, diffDocCheckpoint, docInfo, findPositions,
    invalidateDocCaches, listUndo, manageDoc, pushWordUndo, pushWordUndoSnapshot, readDoc, readRange, restoreDocCheckpoint,
    searchDoc, selectionSnapshot, undoDoc, workbookInfo
} from './word/doc.js'
import {
    deleteParagraphs, insertHeading, insertText, manageLists, replaceDocText,
    replaceParagraph, replaceRange, smartFillField
} from './word/edit.js'
import {
    DOC_PRESETS, applyDocPreset, copyFormat, formatParagraphs, formatTextRange,
    getSectionOutline, insertBreak, insertToc, manageHeaderFooter, setPageSetup, updateFields
} from './word/layout.js'
import {
    applyTableStyle, insertImage, insertWordTable, manageBookmarks,
    manageCaptions, manageHyperlinks, manageNotes, manageWordTable, readWordTable
} from './word/objects.js'
import { auditDoc, manageComments, proofreadDoc, trackChanges } from './word/review.js'
import { THESIS_PROFILES, analyzeThesisStructure, formatThesis } from './word/thesis.js'

export {
    app, activeDoc, cleanWordText, docFingerprint,
    docInfo, workbookInfo, context, selectionSnapshot,
    readDoc, readRange, searchDoc, findPositions, manageDoc,
    insertText, replaceParagraph, replaceRange, replaceDocText, deleteParagraphs,
    insertHeading, smartFillField, manageLists,
    readWordTable, insertWordTable, manageWordTable, applyTableStyle,
    manageBookmarks, insertImage, manageHyperlinks, manageNotes, manageCaptions,
    formatParagraphs, formatTextRange, copyFormat, setPageSetup, manageHeaderFooter, getSectionOutline,
    DOC_PRESETS, applyDocPreset, insertBreak, insertToc, updateFields, readTocAndFieldDetails,
    THESIS_PROFILES, analyzeThesisStructure, formatThesis,
    auditDoc, proofreadDoc, trackChanges, manageComments,
    pushWordUndo, pushWordUndoSnapshot, undoDoc, listUndo, resetDocBaseline, invalidateDocCaches,
    captureDocCheckpoint, diffDocCheckpoint, restoreDocCheckpoint
}

const wordApi = {
    app, activeDoc, cleanWordText, docFingerprint,
    docInfo, workbookInfo, context, selectionSnapshot,
    readDoc, readRange, searchDoc, findPositions, manageDoc,
    insertText, replaceParagraph, replaceRange, replaceDocText, deleteParagraphs,
    insertHeading, smartFillField, manageLists,
    readWordTable, insertWordTable, manageWordTable, applyTableStyle,
    manageBookmarks, insertImage, manageHyperlinks, manageNotes, manageCaptions,
    formatParagraphs, formatTextRange, copyFormat, setPageSetup, manageHeaderFooter, getSectionOutline,
    DOC_PRESETS, applyDocPreset, insertBreak, insertToc, updateFields, readTocAndFieldDetails,
    THESIS_PROFILES, analyzeThesisStructure, formatThesis,
    auditDoc, proofreadDoc, trackChanges, manageComments,
    pushWordUndo, pushWordUndoSnapshot, undoDoc, listUndo, resetDocBaseline, invalidateDocCaches,
    captureDocCheckpoint, diffDocCheckpoint, restoreDocCheckpoint
}

// 默认仅挂载受限只读调试句柄；仅显式设置 window.__WPS_AGENT_DEBUG__ = true 时暴露完整实例
if (typeof window !== 'undefined') {
    window.wordApi = window.__WPS_AGENT_DEBUG__ === true
        ? wordApi
        : Object.freeze({
            readDoc: (o) => wordApi.readDoc(o),
            auditDoc: () => wordApi.auditDoc(),
            getSectionOutline: () => wordApi.getSectionOutline()
        })
}

export default wordApi
