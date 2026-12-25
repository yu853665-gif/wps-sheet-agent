/**
 * word/thesis.js —— 学术论文排版专项引擎（GB/T 7713 学位论文 / 本科课程论文 / 硕博双面装订 / 期刊投稿版）
 *
 * 严格保持无环依赖（仅依赖 base.js / doc.js / layout.js / objects.js）与 Chrome 80+ 兼容。
 */

import {
    CAPTION_RE, REF_TITLE_RE, activeDoc, applyParagraphStyle, assertValidEnum, assertWritableDoc, buildSections, cleanWordText,
    codedError, countComments, countEndnotes, countFootnotes, countSections, countTables, countTocs, findReferencesRangeEnd,
    getUsableTextWidthCm, locateCommentAnchor, locateNoteAnchor, ptToCm, readAllParagraphs, readColWidthsCm, readHeaderFooterSlot, readTocAndFieldDetails
} from './base.js'
import { pushWordUndo } from './doc.js'
import { formatParagraphs, insertBreak, manageHeaderFooter, setPageSetup, updateFields } from './layout.js'
import { applyTableStyle } from './objects.js'

export const THESIS_PROFILES = {
    general: {
        name: '通用学位论文规范（GB/T 7713）',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 2.5, marginBottom: 2.5, marginLeft: 3.0, marginRight: 2.5, gutter: 0, headerDistance: 1.5, footerDistance: 1.75, unit: 'cm' },
        title: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 18, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 26, spaceBefore: 18, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        subtitle: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 14, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 22, spaceBefore: 0, spaceAfter: 12, firstLineIndent: 0 },
        abstractTitle: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 15, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 24, spaceBefore: 12, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        abstractBody: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 22, firstLineIndent: 24, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        keywords: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 22, firstLineIndent: 0, spaceBefore: 6, spaceAfter: 12 },
        h1: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 16, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 24, spaceBefore: 18, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        h2: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 14, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 22, spaceBefore: 12, spaceAfter: 6, firstLineIndent: 0, keepWithNext: true },
        h3: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 12, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 20, spaceBefore: 6, spaceAfter: 3, firstLineIndent: 0, keepWithNext: true },
        body: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 22, firstLineIndent: 24, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        captionTable: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 16, firstLineIndent: 0, spaceBefore: 6, spaceAfter: 3, keepWithNext: true },
        captionFigure: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 16, firstLineIndent: 0, spaceBefore: 3, spaceAfter: 6 },
        reference: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 18, hangingIndent: 21, spaceBefore: 0, spaceAfter: 2 },
        table: { stylePreset: 'three_line', fontName: '宋体', size: 10.5, cellAlign: 'center', repeatHeader: true },
        header: { size: 9, align: 'center', borderBottom: true },
        footer: { pageNumberFormat: 'page', align: 'center', size: 10 },
        chapterPageBreak: false,
        applySectionNumbering: false
    },
    undergrad: {
        name: '本科毕业论文 / 课程论文',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 2.5, marginBottom: 2.5, marginLeft: 2.5, marginRight: 2.5, gutter: 0, headerDistance: 1.5, footerDistance: 1.75, unit: 'cm' },
        title: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 18, bold: true, align: 'center', lineSpacingRule: '1.5', spaceBefore: 12, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        subtitle: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 14, bold: false, align: 'center', lineSpacingRule: '1.5', spaceBefore: 0, spaceAfter: 10, firstLineIndent: 0 },
        abstractTitle: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 14, bold: true, align: 'center', lineSpacingRule: '1.5', spaceBefore: 10, spaceAfter: 8, firstLineIndent: 0, keepWithNext: true },
        abstractBody: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: '1.5', firstLineIndent: 24, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        keywords: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: '1.5', firstLineIndent: 0, spaceBefore: 6, spaceAfter: 10 },
        h1: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 15, bold: true, align: 'left', lineSpacingRule: '1.5', spaceBefore: 14, spaceAfter: 8, firstLineIndent: 0, keepWithNext: true },
        h2: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 14, bold: true, align: 'left', lineSpacingRule: '1.5', spaceBefore: 10, spaceAfter: 4, firstLineIndent: 0, keepWithNext: true },
        h3: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 12, bold: true, align: 'left', lineSpacingRule: '1.5', spaceBefore: 6, spaceAfter: 2, firstLineIndent: 0, keepWithNext: true },
        body: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: '1.5', firstLineIndent: 24, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        captionTable: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'center', lineSpacingRule: 'single', firstLineIndent: 0, spaceBefore: 6, spaceAfter: 3, keepWithNext: true },
        captionFigure: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'center', lineSpacingRule: 'single', firstLineIndent: 0, spaceBefore: 3, spaceAfter: 6 },
        reference: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'justify', lineSpacingRule: '1.5', hangingIndent: 21, spaceBefore: 0, spaceAfter: 2 },
        table: { stylePreset: 'three_line', fontName: '宋体', size: 10.5, cellAlign: 'center', repeatHeader: true },
        header: { size: 9, align: 'center', borderBottom: true },
        footer: { pageNumberFormat: 'page', align: 'center', size: 10 },
        chapterPageBreak: false,
        applySectionNumbering: false
    },
    master: {
        name: '硕博学位论文（GB/T 7713.1 双面装订）',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 2.5, marginBottom: 2.5, marginLeft: 2.5, marginRight: 2.5, gutter: 0.5, headerDistance: 1.5, footerDistance: 1.75, differentFirstPage: true, differentOddAndEven: true, unit: 'cm' },
        title: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 22, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 30, spaceBefore: 24, spaceAfter: 16, firstLineIndent: 0, keepWithNext: true },
        subtitle: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 15, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 24, spaceBefore: 0, spaceAfter: 12, firstLineIndent: 0 },
        abstractTitle: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 16, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 24, spaceBefore: 18, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        abstractBody: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 20, firstLineIndent: 24, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        keywords: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 20, firstLineIndent: 0, spaceBefore: 6, spaceAfter: 12 },
        h1: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 16, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 24, spaceBefore: 18, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        h2: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 14, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 22, spaceBefore: 12, spaceAfter: 6, firstLineIndent: 0, keepWithNext: true },
        h3: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 12, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 20, spaceBefore: 6, spaceAfter: 3, firstLineIndent: 0, keepWithNext: true },
        body: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 20, firstLineIndent: 24, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        captionTable: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 16, firstLineIndent: 0, spaceBefore: 6, spaceAfter: 3, keepWithNext: true },
        captionFigure: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 16, firstLineIndent: 0, spaceBefore: 3, spaceAfter: 6 },
        reference: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 18, hangingIndent: 21, spaceBefore: 0, spaceAfter: 2 },
        table: { stylePreset: 'three_line', fontName: '宋体', size: 10.5, cellAlign: 'center', repeatHeader: true },
        header: { size: 9, align: 'center', borderBottom: true },
        footer: { pageNumberFormat: 'page', align: 'center', size: 10 },
        chapterPageBreak: true,
        applySectionNumbering: true
    },
    journal: {
        name: '学术期刊投稿版（五号紧凑）',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 2.2, marginBottom: 2.2, marginLeft: 2.0, marginRight: 2.0, gutter: 0, headerDistance: 1.2, footerDistance: 1.4, unit: 'cm' },
        title: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 18, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 24, spaceBefore: 10, spaceAfter: 10, firstLineIndent: 0, keepWithNext: true },
        subtitle: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 18, spaceBefore: 0, spaceAfter: 8, firstLineIndent: 0 },
        abstractTitle: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 10.5, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 16, spaceBefore: 6, spaceAfter: 2, firstLineIndent: 0, keepWithNext: true },
        abstractBody: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 9, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 14, firstLineIndent: 18, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        keywords: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 9, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 14, firstLineIndent: 0, spaceBefore: 2, spaceAfter: 6 },
        h1: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 12, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 18, spaceBefore: 10, spaceAfter: 4, firstLineIndent: 0, keepWithNext: true },
        h2: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 10.5, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 16, spaceBefore: 6, spaceAfter: 2, firstLineIndent: 0, keepWithNext: true },
        h3: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 16, spaceBefore: 4, spaceAfter: 2, firstLineIndent: 0, keepWithNext: true },
        body: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 10.5, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 16, firstLineIndent: 21, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        captionTable: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 9, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 13, firstLineIndent: 0, spaceBefore: 4, spaceAfter: 2, keepWithNext: true },
        captionFigure: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 9, bold: false, align: 'center', lineSpacingRule: 'exact', lineSpacing: 13, firstLineIndent: 0, spaceBefore: 2, spaceAfter: 4 },
        reference: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 9, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 14, hangingIndent: 18, spaceBefore: 0, spaceAfter: 1 },
        table: { stylePreset: 'three_line', fontName: '宋体', size: 9, cellAlign: 'center', repeatHeader: true },
        header: { size: 8.5, align: 'center', borderBottom: true },
        footer: { pageNumberFormat: 'page', align: 'center', size: 9 },
        chapterPageBreak: false,
        applySectionNumbering: false
    }
}

const REF_ENTRY_RE = /^\s*(?:[\[【](\d+)[\]】]|(\d+)[.、])\s*\S/
const REF_TYPE_RE = /\[(?:J|M|D|C|N|S|P|R|G|Z|DB|CP|EB|OL|A)(?:\/OL)?\]/i
const COVER_META_RE = /^(?:学\s*校|院\s*系|学\s*院|专\s*业|班\s*级|姓\s*名|作\s*者|学\s*号|指导教师|导\s*师|日\s*期|完成日期|提交日期|单位|school|author|student|advisor|date)\s*[：:]/i
const CLASS_AUTHOR_RE = /^(?:[\u4e00-\u9fffA-Za-z]{2,16}\d{2,4}\s*[-—级]\s*\d+\s*班(?:\s+\S+)?|[\u4e00-\u9fff]{2,12}(?:学院|系|专业|班级)\s+[\u4e00-\u9fff]{2,4})$/
const TOC_TITLE_RE = /^(?:目\s*录|contents|table\s+of\s+contents|图\s*目\s*录|表\s*目\s*录)\s*[：:]?\s*$/i
const ABS_ZH_RE = /^摘\s*要\s*[：:]?\s*$/
const ABS_ZH_INLINE_RE = /^摘\s*要\s*[：:]\s*\S/
const ABS_EN_RE = /^abstract\s*[：:]?\s*$/i
const ABS_EN_INLINE_RE = /^abstract\s*[：:]\s*\S/i
const KW_ZH_RE = /^(关\s*键\s*词|关键词)\s*[：:]/
const KW_EN_RE = /^(key\s*words?)\s*[：:]/i
const ACK_TITLE_RE = /^(?:致\s*谢|acknowledgements?)\s*[：:]?\s*$/i
const APP_TITLE_RE = /^(?:附\s*录(?:\s*[A-Z一二三四五\d].*)?|appendix\b.*)$/i
const STANDALONE_H1_RE = /^(?:引\s*言|绪\s*论|结\s*论|结\s*语|总\s*结|展\s*望|前\s*言)$/

function detectPlainHeadingLevel(trimmed) {
    if (!trimmed || trimmed.length > 42 || /[。！？；]$/.test(trimmed)) return 0
    if (/^第\s*[一二三四五六七八九十\d]+\s*[章篇]\s*\S/.test(trimmed)) return 1
    if (/^[一二三四五六七八九十]+[、.．]\s*\S/.test(trimmed)) return 1
    if (STANDALONE_H1_RE.test(trimmed)) return 1
    if (/^\d{1,2}\s+[\u4e00-\u9fffA-Za-z]/.test(trimmed) && !/^\d+\s+(?:年|月|日|个|项|条|种|次|人|页|元|万|亿|%|cm|mm|kg|m)/.test(trimmed)) return 1
    if (/^\d+\.\d+\.\d+(?!\d)\s*[\u4e00-\u9fffA-Za-z]/.test(trimmed)) return 3
    if (/^\d+\.\d+(?!\d)\s+[\u4e00-\u9fffA-Za-z]/.test(trimmed)) return 2
    if (/^[（(][一二三四五六七八九十]+[)）]\s*\S/.test(trimmed)) return 2
    return 0
}

/** 只读分析论文语义分区、标题层级、图表题注、参考文献合规性（GB/T 7713 / 7714）。 */
export function analyzeThesisStructure(targetDoc = null) {
    const doc = targetDoc || activeDoc()
    const all = readAllParagraphs(doc, { allowCache: true })
    const result = {
        doc: String(doc.Name || ''),
        paragraphs: all.length,
        sectionsCount: countSections(doc),
        tocCount: countTocs(doc),
        tablesCount: countTables(doc),
        title: null,
        titleText: '',
        subtitle: null,
        coverMeta: [],
        abstractZhTitle: null,
        abstractZhBody: [],
        abstractZhInline: [],
        keywordsZh: null,
        abstractEnTitle: null,
        abstractEnBody: [],
        abstractEnInline: [],
        keywordsEn: null,
        tocTitle: null,
        tocEntries: [],
        h1: [],
        h2: [],
        h3: [],
        chapterStarts: [],
        promoteCandidates: [],
        body: [],
        tableCaptions: [],
        figureCaptions: [],
        referencesTitle: null,
        references: [],
        acknowledgementsTitle: null,
        appendixTitle: null,
        skippedTableParas: 0,
        skippedTableRowEnds: 0,
        skippedBreaks: 0,
        skippedEmpty: 0,
        unclassifiedParagraphs: [],
        nonFormatIssues: [],
        compliance: {
            keywordIssues: [],
            referenceIssues: [],
            captionSequenceGaps: [],
            uncaptionedTables: 0,
            danglingCitations: [],
            uncitedReferences: [],
            headingNumberGaps: [],
            missingAbstractOrKeywords: []
        }
    }

    let zone = 'front' // front | abstract_zh | abstract_en | toc | body | references | acknowledgements | appendix
    const cited = new Set()
    const refNumsSeen = new Map()
    const refNumsOrder = []
    const captionNumsByLabel = new Map()
    const h1Nums = []

    for (const p of all) {
        if (p.inTable) {
            result.skippedTableParas++
            if (p.isTableRowEnd) result.skippedTableRowEnds++
            continue
        }
        const trimmed = p.text.trim()
        if (!trimmed) {
            result.unclassifiedParagraphs.push({ index: p.index, reason: p.hasPageBreak ? 'page_break' : (p.level > 0 ? 'empty_heading_style' : 'empty_body') })
            if (p.hasPageBreak) result.skippedBreaks++
            else result.skippedEmpty++
            continue
        }
        if (/^[\f\u000c]+$/.test(trimmed)) {
            result.unclassifiedParagraphs.push({ index: p.index, reason: 'page_break' })
            result.skippedBreaks++
            continue
        }

        const st = String(p.style || '').trim()
        if (/^(?:目录|toc)\s*\d+$/i.test(st) || (/^(?:目录|toc)$/i.test(st) && /(?:\t|\.{2,}|…+)\s*\d+$/.test(trimmed))) {
            result.tocEntries.push(p.index)
            zone = 'toc'
            continue
        }
        if (TOC_TITLE_RE.test(trimmed)) {
            if (!result.tocTitle) result.tocTitle = p.index
            zone = 'toc'
            continue
        }
        if (ABS_ZH_RE.test(trimmed)) {
            if (!result.abstractZhTitle) result.abstractZhTitle = p.index
            zone = 'abstract_zh'
            continue
        }
        if (ABS_ZH_INLINE_RE.test(trimmed)) {
            result.abstractZhBody.push(p.index)
            result.abstractZhInline.push(p.index)
            zone = 'abstract_zh'
            continue
        }
        if (ABS_EN_RE.test(trimmed)) {
            if (!result.abstractEnTitle) result.abstractEnTitle = p.index
            zone = 'abstract_en'
            continue
        }
        if (ABS_EN_INLINE_RE.test(trimmed)) {
            result.abstractEnBody.push(p.index)
            result.abstractEnInline.push(p.index)
            zone = 'abstract_en'
            continue
        }
        if (REF_TITLE_RE.test(trimmed)) {
            if (!result.referencesTitle) result.referencesTitle = p.index
            zone = 'references'
            result.h1.push(p.index)
            result.chapterStarts.push(p.index)
            if (p.level !== 1) result.promoteCandidates.push({ index: p.index, level: 1, text: trimmed })
            continue
        }
        if (ACK_TITLE_RE.test(trimmed)) {
            if (!result.acknowledgementsTitle) result.acknowledgementsTitle = p.index
            zone = 'acknowledgements'
            result.h1.push(p.index)
            result.chapterStarts.push(p.index)
            if (p.level !== 1) result.promoteCandidates.push({ index: p.index, level: 1, text: trimmed })
            continue
        }
        if (APP_TITLE_RE.test(trimmed) && trimmed.length <= 36) {
            if (!result.appendixTitle) result.appendixTitle = p.index
            zone = 'appendix'
            result.h1.push(p.index)
            result.chapterStarts.push(p.index)
            if (p.level !== 1) result.promoteCandidates.push({ index: p.index, level: 1, text: trimmed })
            continue
        }

        // 关键词行识别（支持「摘要：」同行段及前置区直写「关键词：」，避免无独立摘要标题时漏检）
        if ((zone === 'abstract_zh' || zone === 'front') && KW_ZH_RE.test(trimmed)) {
            result.keywordsZh = p.index
            const bodyPart = trimmed.replace(KW_ZH_RE, '').trim()
            if (/[,，、]/.test(bodyPart) && !/[；;]/.test(bodyPart)) {
                result.compliance.keywordIssues.push({ index: p.index, lang: 'zh', message: '中文关键词建议使用全角分号“；”分隔（当前使用逗号/顿号）' })
            }
            // 关键词行标志中文摘要区结束，后续章节标题与正文不再被吞入 abstractZhBody
            zone = 'body'
            continue
        }
        if ((zone === 'abstract_en' || zone === 'front') && KW_EN_RE.test(trimmed)) {
            result.keywordsEn = p.index
            const bodyPart = trimmed.replace(KW_EN_RE, '').trim()
            if (/[，；]/.test(bodyPart)) {
                result.compliance.keywordIssues.push({ index: p.index, lang: 'en', message: '英文 Key words 建议使用半角分号 ";" 分隔（检测到中文标点）' })
            }
            // Key words 标志英文摘要区结束
            zone = 'body'
            continue
        }

        // 题注识别（必须在参考文献区判定之前！否则文末追加「表 1 xxx」会被误判为缺少编号的参考文献）
        const capM = CAPTION_RE.exec(trimmed)
        if (capM && trimmed.length <= 80 && !/[。！？]$/.test(trimmed)) {
            if (zone === 'references') zone = 'body'
            const lbl = capM[1]
            const numRaw = capM[2]
            const tailNum = Number(String(numRaw).split(/[-.]/).pop())
            const isTable = /^(?:表|table)$/i.test(lbl)
            if (isTable) result.tableCaptions.push(p.index)
            else result.figureCaptions.push(p.index)
            const normLbl = isTable ? '表' : (/^(?:公式|eq\.?)$/i.test(lbl) ? '公式' : '图')
            if (!captionNumsByLabel.has(normLbl)) captionNumsByLabel.set(normLbl, [])
            if (Number.isFinite(tailNum)) captionNumsByLabel.get(normLbl).push(tailNum)
            continue
        }

        // 若处于参考文献区但遇到明确大纲标题样式（如「致谢」「攻读学位期间发表论文」「附录」），先自动退出参考文献区
        if (zone === 'references' && p.level >= 1 && p.level <= 3) {
            zone = 'body'
        }

        // 参考文献区逐条 GB/T 7714 核验
        if (zone === 'references') {
            result.references.push(p.index)
            const mNum = REF_ENTRY_RE.exec(trimmed)
            if (!mNum) {
                result.compliance.referenceIssues.push({ index: p.index, issue: 'missing_number', preview: trimmed.slice(0, 40) })
            } else {
                const n = Number(mNum[1] || mNum[2])
                if (refNumsSeen.has(n)) {
                    result.compliance.referenceIssues.push({ index: p.index, issue: 'duplicate_number', number: n, preview: trimmed.slice(0, 40) })
                }
                refNumsSeen.set(n, p.index)
                refNumsOrder.push({ index: p.index, n })
            }
            if (!REF_TYPE_RE.test(trimmed)) {
                result.compliance.referenceIssues.push({ index: p.index, issue: 'missing_type_tag', message: '缺少 GB/T 7714 文献类型标识（如 [J]/[M]/[D]/[C]/[EB/OL]）', preview: trimmed.slice(0, 40) })
            }
            if (!/[.。]\s*$/.test(trimmed)) {
                result.compliance.referenceIssues.push({ index: p.index, issue: 'missing_period', message: '参考文献条目末尾建议以英文句点 "." 结尾', preview: trimmed.slice(0, 40) })
            }
            continue
        }

        // 封面与标题识别（兼容目录紧贴题名之后、副标题/作者行紧随目录之后的前置排版；跳过已带明确大纲标题样式的 P1）
        if (zone === 'front' || (zone === 'toc' && !result.h1.length)) {
            if (zone === 'front' && !result.title && p.level === 0 && trimmed.length <= 60 && !/[。！？]$/.test(trimmed) && !COVER_META_RE.test(trimmed)) {
                result.title = p.index
                result.titleText = trimmed
                continue
            }
            if (result.title && !result.subtitle && /^(?:——|--|副标题)/.test(trimmed) && trimmed.length <= 60) {
                result.subtitle = p.index
                continue
            }
            if ((COVER_META_RE.test(trimmed) && trimmed.length <= 60) ||
                (CLASS_AUTHOR_RE.test(trimmed) && trimmed.length <= 40 && !/[。！？]$/.test(trimmed))) {
                result.coverMeta.push(p.index)
                continue
            }
        }

        // 标题判定（已有样式标题 或 高置信纯文本学术标题；排除 H4-H6 不掉入正文 body）
        if (p.level >= 4 && p.level <= 6) {
            if (zone === 'front' || zone === 'toc' || zone === 'abstract_zh' || zone === 'abstract_en') zone = 'body'
            continue
        }
        const plainLv = detectPlainHeadingLevel(trimmed)
        const effLv = p.level >= 1 && p.level <= 3 ? p.level : plainLv
        if (effLv >= 1 && effLv <= 3 && !(zone === 'front' && p.index === result.title)) {
            if (zone === 'front' || zone === 'toc' || zone === 'abstract_zh' || zone === 'abstract_en') zone = 'body'
            if (effLv === 1) {
                result.h1.push(p.index)
                result.chapterStarts.push(p.index)
                const mCh = /^(?:第\s*(\d+)\s*章|(\d+)\s+)/.exec(trimmed)
                if (mCh) h1Nums.push({ index: p.index, num: Number(mCh[1] || mCh[2]), text: trimmed.slice(0, 30) })
            } else if (effLv === 2) result.h2.push(p.index)
            else result.h3.push(p.index)
            if (p.level === 0 && plainLv > 0) {
                result.promoteCandidates.push({ index: p.index, level: plainLv, text: trimmed })
            }
            continue
        }

        // 收集正文引用：[1]、[1,2]、[1-3]、[1–3]、[1,3-5] 与全角【】
        for (const m of trimmed.matchAll(/[【\[](\d+(?:\s*[-–—,，]\s*\d+)*)[】\]]/g)) {
            for (const part of String(m[1]).split(/[,，]/)) {
                const seg = part.trim()
                const rangeM = /^(\d+)\s*[-–—]\s*(\d+)$/.exec(seg)
                if (rangeM) {
                    const a = Number(rangeM[1])
                    const b = Number(rangeM[2])
                    if (Number.isFinite(a) && Number.isFinite(b) && a <= b && b - a <= 50) {
                        for (let n = a; n <= b; n++) cited.add(n)
                    }
                } else if (/^\d+$/.test(seg)) {
                    cited.add(Number(seg))
                }
            }
        }

        if (zone === 'abstract_zh') result.abstractZhBody.push(p.index)
        else if (zone === 'abstract_en') result.abstractEnBody.push(p.index)
        else {
            if (zone === 'toc') zone = 'body'
            if (zone === 'front') zone = 'body'
            result.body.push(p.index)
        }
    }

    // 汇总合规性检查
    const hasAbsZh = !!(result.abstractZhTitle || result.abstractZhBody.length)
    const hasAbsEn = !!(result.abstractEnTitle || result.abstractEnBody.length)
    if (hasAbsZh && !result.keywordsZh) {
        result.compliance.missingAbstractOrKeywords.push('检测到中文「摘要」但未找到「关键词：」行')
    }
    if (!hasAbsZh && result.keywordsZh) {
        result.compliance.missingAbstractOrKeywords.push('检测到中文「关键词」但未找到「摘要：」段')
    }
    if (hasAbsEn && !result.keywordsEn) {
        result.compliance.missingAbstractOrKeywords.push('检测到英文「Abstract」但未找到 "Key words:" 行')
    }
    if (!hasAbsEn && result.keywordsEn) {
        result.compliance.missingAbstractOrKeywords.push('检测到英文 "Key words" 但未找到 "Abstract:" 段')
    }
    if (!hasAbsZh && !hasAbsEn && result.h1.length >= 2 && result.references.length >= 1) {
        result.compliance.missingAbstractOrKeywords.push('未检测到中/英文摘要（摘要：/ Abstract:）')
    }
    result.compliance.danglingCitations = [...cited].filter((n) => !refNumsSeen.has(n)).sort((a, b) => a - b)
    result.compliance.uncitedReferences = [...refNumsSeen.keys()].filter((n) => !cited.has(n)).sort((a, b) => a - b)
    if (result.tablesCount > result.tableCaptions.length) {
        result.compliance.uncaptionedTables = result.tablesCount - result.tableCaptions.length
    }
    for (const [lbl, arr] of captionNumsByLabel) {
        const sorted = [...new Set(arr)].sort((a, b) => a - b)
        for (let i = 1; i < sorted.length; i++) {
            if (sorted[i] - sorted[i - 1] > 1) {
                result.compliance.captionSequenceGaps.push({ label: lbl, from: sorted[i - 1], to: sorted[i] })
            }
        }
    }
    for (let i = 1; i < h1Nums.length; i++) {
        if (h1Nums[i].num - h1Nums[i - 1].num > 1) {
            result.compliance.headingNumberGaps.push({ from: h1Nums[i - 1].num, to: h1Nums[i].num, at: h1Nums[i].text })
        }
    }
    for (let i = 1; i < refNumsOrder.length; i++) {
        if (refNumsOrder[i].n < refNumsOrder[i - 1].n) {
            result.compliance.referenceIssues.push({ index: refNumsOrder[i].index, issue: 'out_of_order', message: `编号 ${refNumsOrder[i].n} 小于前一条 ${refNumsOrder[i - 1].n}` })
        }
    }

    // 轻量检测不会随排版自动消失的文档问题，打通 format_thesis 与 audit_doc 之间的盲区
    const nonFormatIssues = []
    for (const p of all) {
        if (p.level >= 1 && p.level <= 6 && !String(p.text || '').trim()) {
            nonFormatIssues.push({ type: 'empty_heading_style', index: p.index, style: p.style || '', message: `P${p.index} 为空文本但带「${p.style || `标题 ${p.level}`}」样式，排版不会删除它` })
        }
    }
    const secOutline = buildSections(all)
    for (const s of secOutline) {
        if (s.directBodyCount === 0 && !s.hasChildHeading && !/^目\s*录$/.test(s.headingText)) {
            nonFormatIssues.push({ type: 'empty_heading', index: s.headingIndex, message: `P${s.headingIndex}「${s.headingText}」下无正文，排版不会自动填充或删除` })
        }
    }
    const tocInfo = readTocAndFieldDetails(doc, all)
    for (const re of (tocInfo.residualEmptyParagraphs || [])) {
        nonFormatIssues.push({ type: 'toc_residual_empty', index: re.index, message: `P${re.index} 为目录域残余空段，请 delete_paragraphs 或重插目录` })
    }
    let refSecIdx = -1
    for (const p of all) {
        if (REF_TITLE_RE.test(String(p.text || '').trim())) { refSecIdx = p.index; break }
    }
    const refEndIdx = findReferencesRangeEnd(all, refSecIdx)
    const fnCnt = countFootnotes(doc)
    if (fnCnt > 0 && doc.Footnotes && typeof doc.Footnotes.Item === 'function') {
        for (let fi = 1; fi <= fnCnt; fi++) {
            try {
                const an = locateNoteAnchor(doc.Footnotes.Item(fi), all, refSecIdx, refEndIdx)
                if (an && an.anchorInReferences) nonFormatIssues.push({ type: 'orphan_footnote', index: an.anchorParaIndex, message: `脚注 #${fi} 锚点漂移至参考文献区 P${an.anchorParaIndex}` })
            } catch { /* ignore */ }
        }
    }
    const cmCnt = countComments(doc)
    if (cmCnt > 0 && doc.Comments && typeof doc.Comments.Item === 'function') {
        for (let ci = 1; ci <= cmCnt; ci++) {
            try {
                const an = locateCommentAnchor(doc.Comments.Item(ci), all, refSecIdx, refEndIdx)
                if (an && an.anchorInReferences) nonFormatIssues.push({ type: 'orphan_comment', index: an.anchorParaIndex, message: `批注 #${ci} 锚点漂移至参考文献区 P${an.anchorParaIndex}` })
            } catch { /* ignore */ }
        }
    }
    result.nonFormatIssues = nonFormatIssues

    return result
}

function boldPrefixBeforeColon(doc, paraIndex) {
    try {
        const p = doc.Paragraphs.Item(paraIndex)
        if (!p || !p.Range) return false
        const txt = cleanWordText(p.Range.Text)
        const m = /^([^：:]+[：:])/.exec(txt)
        if (!m) return false
        const start = Number(p.Range.Start)
        if (!Number.isFinite(start) || typeof doc.Range !== 'function') return false
        const rng = doc.Range(start, start + m[1].length)
        if (rng && rng.Font) { rng.Font.Bold = true; return true }
    } catch { /* ignore */ }
    return false
}

function buildPlanDetails(plan) {
    return {
        title: plan.title,
        titleParaIndex: plan.title,
        subtitle: plan.subtitle,
        subtitleParaIndex: plan.subtitle,
        titleFieldNote: 'title/subtitle 为兼容段号字段；请优先读取 titleParaIndex / subtitleParaIndex（affectedCounts 内同名键为段落计数）。',
        coverMeta: Array.isArray(plan.coverMeta) ? [...plan.coverMeta] : [],
        abstractZh: [plan.abstractZhTitle, ...plan.abstractZhBody].filter(Boolean),
        keywordsZh: plan.keywordsZh,
        abstractEn: [plan.abstractEnTitle, ...plan.abstractEnBody].filter(Boolean),
        keywordsEn: plan.keywordsEn,
        h1: plan.h1,
        h2: plan.h2,
        h3: plan.h3,
        promoteCandidates: plan.promoteCandidates.map((c) => ({ index: c.index, targetLevel: c.level, text: c.text.slice(0, 40) })),
        body: plan.body,
        tableCaptions: plan.tableCaptions,
        figureCaptions: plan.figureCaptions,
        references: plan.references,
        skippedToc: [plan.tocTitle, ...plan.tocEntries].filter(Boolean),
        skippedTableParas: plan.skippedTableParas,
        skippedTableRowEnds: plan.skippedTableRowEnds,
        unclassifiedParagraphs: Array.isArray(plan.unclassifiedParagraphs) ? [...plan.unclassifiedParagraphs] : []
    }
}

function detectThesisConflicts(doc, plan, pageStyle, opts = {}) {
    const conflicts = []
    const all = readAllParagraphs(doc, { allowCache: true })
    const targetLevelByIdx = new Map()
    for (const idx of plan.h1) targetLevelByIdx.set(idx, 1)
    for (const idx of plan.h2) targetLevelByIdx.set(idx, 2)
    for (const idx of plan.h3) targetLevelByIdx.set(idx, 3)

    const existingHeadings = all.filter((p) => p.level >= 1 && p.level <= 6 && p.text.trim())
    const autoNumberedHeadings = []
    for (const h of existingHeadings) {
        let lt = 0
        try { lt = Number(h.ref && h.ref.Range && h.ref.Range.ListFormat && h.ref.Range.ListFormat.ListType) || 0 } catch { lt = 0 }
        if (lt > 0) autoNumberedHeadings.push({ index: h.index, level: h.level, listType: lt, text: h.text.trim().slice(0, 40) })
    }
    if (autoNumberedHeadings.length) {
        const ids = autoNumberedHeadings.map((h) => h.index).join(', ')
        conflicts.push({
            type: 'auto_numbered_headings',
            count: autoNumberedHeadings.length,
            items: autoNumberedHeadings.slice(0, 20),
            message: `检测到 ${autoNumberedHeadings.length} 个标题带 Word 自动编号（易致目录出现双重编号），建议先调 manage_lists({ action: "remove", paragraphs: [${ids}] }) 再更新目录。`
        })
    }
    const levelMismatches = []
    for (const h of existingHeadings) {
        const tgt = targetLevelByIdx.get(h.index)
        if (tgt && tgt !== h.level) {
            levelMismatches.push({ index: h.index, currentLevel: h.level, targetLevel: tgt, text: h.text.trim().slice(0, 40) })
        }
    }
    if (levelMismatches.length) {
        conflicts.push({
            type: 'heading_level_mismatch',
            count: levelMismatches.length,
            items: levelMismatches.slice(0, 20),
            message: `有 ${levelMismatches.length} 个已有标题的级别与论文结构识别结果不一致（如 H1/H2 差异）`
        })
    }
    if (existingHeadings.length && !opts.preserveExistingHeadings) {
        conflicts.push({
            type: 'heading_style_override',
            count: existingHeadings.length,
            indices: existingHeadings.map((h) => h.index).slice(0, 30),
            message: `文档已有 ${existingHeadings.length} 个大纲标题，format_thesis 将重设其字体/对齐/段距（若要保留手工样式请传 preserveExistingHeadings:true）`
        })
    }

    if (opts.applyPageSetup !== false && !opts.preserveExistingPageSetup) {
        try {
            const ps = (doc.Sections && doc.Sections.Item && doc.Sections.Item(1) && doc.Sections.Item(1).PageSetup) || doc.PageSetup
            if (ps) {
                const diffs = []
                const curOrient = Number(ps.Orientation) === 1 ? 'landscape' : 'portrait'
                if (pageStyle.orientation && curOrient !== pageStyle.orientation) {
                    diffs.push({ field: 'orientation', current: curOrient, target: pageStyle.orientation })
                }
                const near = (a, b) => Math.abs((Number(a) || 0) - (Number(b) || 0)) <= 0.01
                const checkCm = [
                    ['marginTop', ps.TopMargin],
                    ['marginBottom', ps.BottomMargin],
                    ['marginLeft', ps.LeftMargin],
                    ['marginRight', ps.RightMargin],
                    ['gutter', ps.Gutter || 0]
                ]
                for (const [k, raw] of checkCm) {
                    if (pageStyle[k] !== undefined) {
                        const curCm = ptToCm(raw)
                        if (!near(curCm, pageStyle[k])) diffs.push({ field: k, currentCm: curCm, targetCm: pageStyle[k] })
                    }
                }
                const curCols = (ps.TextColumns && Number(ps.TextColumns.Count)) || 1
                if (opts.bodyColumns && opts.bodyColumns > 1 && curCols !== opts.bodyColumns) {
                    diffs.push({ field: 'columns', current: curCols, target: opts.bodyColumns })
                }
                if (diffs.length) {
                    conflicts.push({
                        type: 'page_setup_override',
                        diffs,
                        message: `页面设置与目标规范有 ${diffs.length} 项差异将被覆盖（可传 preserveExistingPageSetup:true 保留当前设置）`
                    })
                }
            }
        } catch { /* ignore */ }
    }

    if (opts.applyHeaderFooter !== false && !opts.preserveExistingHeaderFooter) {
        try {
            const sec1 = doc.Sections && doc.Sections.Item ? doc.Sections.Item(1) : null
            const readHf = (target) => {
                if (!sec1) return ''
                const col = target === 'footer' ? sec1.Footers : sec1.Headers
                const hf = typeof col === 'function' ? col(1) : (col && col.Item ? col.Item(1) : null)
                const slot = readHeaderFooterSlot(hf)
                if (!slot) return ''
                return slot.text || (slot.fieldCount > 0 ? (slot.textTemplate || `{${slot.fieldCount} fields}`) : '')
            }
            const eh = readHf('header')
            const ef = readHf('footer')
            if (eh || ef) {
                conflicts.push({
                    type: 'header_footer_override',
                    existingHeader: eh.slice(0, 40),
                    existingFooter: ef.slice(0, 40),
                    message: '现有页眉/页脚将被论文规范重写（可传 preserveExistingHeaderFooter:true 保留）'
                })
            }
        } catch { /* ignore */ }
    }

    if (opts.applySectionNumbering) {
        const secTotal = countSections(doc)
        if (secTotal === 1 && plan.h1.length > 0) {
            const frontBoundary = [plan.abstractZhTitle, ...plan.abstractZhBody, plan.abstractEnTitle, ...plan.abstractEnBody, plan.tocTitle].filter(Boolean).sort((a, b) => a - b)[0] || null
            const bodyBoundary = plan.h1.find((idx) => idx > (frontBoundary || (plan.title || 1))) || null
            if (bodyBoundary && bodyBoundary > 1) {
                conflicts.push({
                    type: 'section_break_insert',
                    currentSections: 1,
                    plannedSections: frontBoundary && frontBoundary > (plan.title || 1) && frontBoundary < bodyBoundary ? 3 : 2,
                    boundaries: { frontBoundary, bodyBoundary },
                    message: '将在摘要/正文前插入分节符以实现封面无页码、前置罗马页码、正文阿拉伯数字从 1 重编'
                })
            }
        } else if (secTotal > 1) {
            conflicts.push({
                type: 'section_already_exists',
                currentSections: secTotal,
                message: `文档已存在 ${secTotal} 节，将跳过自动插入分节符以避免打乱现有分节结构`
            })
        }
    }

    return { conflicts, existingHeadings }
}

/**
 * 一键专业学术论文排版（支持 analyze / format + dryRun 预览 + conflicts 冲突预检 + preserve* 保留开关）。
 */
export function formatThesis(opt = {}) {
    const doc = activeDoc()
    const action = assertValidEnum(
        opt.action === undefined || opt.action === null || opt.action === '' ? 'format' : opt.action,
        ['analyze', 'format'],
        'action'
    )
    const profileKey = assertValidEnum(
        opt.profile === undefined || opt.profile === null || opt.profile === '' ? 'general' : opt.profile,
        Object.keys(THESIS_PROFILES),
        'profile'
    )
    const spec = THESIS_PROFILES[profileKey]
    const plan = analyzeThesisStructure(doc)

    const doPromote = opt.promoteHeadings !== false
    const doTables = opt.threeLineTables !== false
    const doRefs = opt.formatReferences !== false
    const doCaptions = opt.formatCaptions !== false
    const doKeywords = opt.formatKeywords !== false
    const doHeaderFooter = opt.applyHeaderFooter !== false && !opt.preserveExistingHeaderFooter
    const doPageSetup = opt.applyPageSetup !== false && !opt.preserveExistingPageSetup
    const preserveHeadings = !!opt.preserveExistingHeadings
    const preservePageSetup = !!opt.preserveExistingPageSetup
    const preserveHeaderFooter = !!opt.preserveExistingHeaderFooter
    const doChapterBreak = opt.chapterPageBreak !== undefined ? !!opt.chapterPageBreak : !!spec.chapterPageBreak
    const doSectionNum = opt.applySectionNumbering !== undefined ? !!opt.applySectionNumbering : !!spec.applySectionNumbering
    const bodyCols = opt.bodyColumns !== undefined ? Math.max(1, Math.min(3, Math.floor(Number(opt.bodyColumns)) || 1)) : 1

    const bodyStyle = {
        ...spec.body,
        ...(opt.bodyFont ? { fontNameEastAsia: String(opt.bodyFont) } : {}),
        ...(opt.bodySize !== undefined ? { size: Number(opt.bodySize), firstLineIndent: Number(opt.bodySize) * 2 } : {}),
        ...(opt.lineSpacing !== undefined ? { lineSpacing: Number(opt.lineSpacing) } : {}),
        ...(opt.lineSpacingRule !== undefined ? { lineSpacingRule: String(opt.lineSpacingRule) } : {})
    }
    const pageStyle = {
        ...spec.page,
        ...(opt.marginTop !== undefined ? { marginTop: Number(opt.marginTop) } : {}),
        ...(opt.marginBottom !== undefined ? { marginBottom: Number(opt.marginBottom) } : {}),
        ...(opt.marginLeft !== undefined ? { marginLeft: Number(opt.marginLeft) } : {}),
        ...(opt.marginRight !== undefined ? { marginRight: Number(opt.marginRight) } : {}),
        ...(opt.gutter !== undefined ? { gutter: Number(opt.gutter) } : {})
    }

    const planDetails = buildPlanDetails(plan)
    const { conflicts, existingHeadings } = detectThesisConflicts(doc, plan, pageStyle, {
        applyPageSetup: opt.applyPageSetup,
        applyHeaderFooter: opt.applyHeaderFooter,
        applySectionNumbering: doSectionNum,
        bodyColumns: bodyCols,
        preserveExistingHeadings: preserveHeadings,
        preserveExistingPageSetup: preservePageSetup,
        preserveExistingHeaderFooter: preserveHeaderFooter
    })

    const structureSummary = {
        title: plan.title,
        titleParaIndex: plan.title,
        titleText: plan.titleText,
        subtitle: plan.subtitle,
        subtitleParaIndex: plan.subtitle,
        titleFieldNote: 'title/subtitle 为兼容段号字段；请优先读取 titleParaIndex / subtitleParaIndex（affectedCounts 内同名键为段落计数）。',
        coverMetaCount: plan.coverMeta.length,
        hasAbstractZh: !!(plan.abstractZhTitle || plan.abstractZhBody.length),
        hasKeywordsZh: !!plan.keywordsZh,
        hasAbstractEn: !!(plan.abstractEnTitle || plan.abstractEnBody.length),
        hasKeywordsEn: !!plan.keywordsEn,
        tocEntriesCount: plan.tocEntries.length,
        h1Count: plan.h1.length,
        h2Count: plan.h2.length,
        h3Count: plan.h3.length,
        promoteCandidates: plan.promoteCandidates.slice(0, 20),
        bodyCount: plan.body.length,
        tableCaptionsCount: plan.tableCaptions.length,
        figureCaptionsCount: plan.figureCaptions.length,
        tablesCount: plan.tablesCount,
        referencesCount: plan.references.length,
        hasAcknowledgements: !!plan.acknowledgementsTitle,
        hasAppendix: !!plan.appendixTitle,
        skippedTableParas: plan.skippedTableParas,
        skippedTableCells: Math.max(0, plan.skippedTableParas - plan.skippedTableRowEnds),
        skippedTableRowEnds: plan.skippedTableRowEnds,
        unclassifiedCount: plan.unclassifiedParagraphs.length
    }

    const mainTitleParas = plan.title ? 1 : 0
    const subtitleParas = plan.subtitle ? 1 : 0
    const titleParasTotal = mainTitleParas + subtitleParas
    const abstractParas = (plan.abstractZhTitle ? 1 : 0) + plan.abstractZhBody.length + (plan.abstractEnTitle ? 1 : 0) + plan.abstractEnBody.length
    const keywordParas = doKeywords ? ((plan.keywordsZh ? 1 : 0) + (plan.keywordsEn ? 1 : 0)) : 0
    const skippedKeywordParas = doKeywords ? 0 : ((plan.keywordsZh ? 1 : 0) + (plan.keywordsEn ? 1 : 0))
    const tblCaptionParas = doCaptions ? plan.tableCaptions.length : 0
    const figCaptionParas = doCaptions ? plan.figureCaptions.length : 0
    const skippedCaptionParas = doCaptions ? 0 : (plan.tableCaptions.length + plan.figureCaptions.length)
    const refParas = doRefs ? plan.references.length : 0
    const skippedRefParas = doRefs ? 0 : plan.references.length
    const promoteParas = doPromote ? plan.promoteCandidates.length : 0
    const existingHeadingIdxSetForCount = new Set(existingHeadings.map((h) => h.index))
    const countEffectiveHeading = (arr) => (preserveHeadings ? arr.filter((idx) => !existingHeadingIdxSetForCount.has(idx)).length : arr.length)
    const h1Count = countEffectiveHeading(plan.h1)
    const h2Count = countEffectiveHeading(plan.h2)
    const h3Count = countEffectiveHeading(plan.h3)
    const skippedPreservedHeadings = (plan.h1.length - h1Count) + (plan.h2.length - h2Count) + (plan.h3.length - h3Count)
    const skippedTocParas = plan.tocEntries.length + (plan.tocTitle ? 1 : 0)
    const skippedTableCells = Math.max(0, plan.skippedTableParas - plan.skippedTableRowEnds)
    // 注意：promoteCandidates 已包含在 plan.h1/h2/h3 中，属于子集计数，绝不能重复相加导致总数大于文档段落数
    const affectedParagraphsTotal = titleParasTotal + abstractParas + keywordParas + skippedKeywordParas +
        plan.h1.length + plan.h2.length + plan.h3.length + plan.body.length +
        tblCaptionParas + figCaptionParas + skippedCaptionParas + refParas + skippedRefParas +
        skippedTocParas + plan.coverMeta.length + plan.skippedTableParas + plan.unclassifiedParagraphs.length
    const summaryCounts = {
        title: titleParasTotal,
        titleParagraphs: titleParasTotal,
        mainTitleParagraphs: mainTitleParas,
        subtitleParagraphs: subtitleParas,
        abstract: abstractParas,
        keywords: keywordParas,
        h1: h1Count,
        h2: h2Count,
        h3: h3Count,
        ...(skippedPreservedHeadings ? { skippedPreservedHeadings } : {}),
        body: plan.body.length,
        tableCaptions: tblCaptionParas,
        figureCaptions: figCaptionParas,
        references: refParas,
        tables: doTables ? plan.tablesCount : 0,
        promoteCandidates: promoteParas,
        skippedToc: skippedTocParas,
        skippedCoverMeta: plan.coverMeta.length,
        skippedTableParas: plan.skippedTableParas,
        skippedTableCells,
        skippedTableRowEnds: plan.skippedTableRowEnds,
        unclassifiedCount: plan.unclassifiedParagraphs.length,
        affectedParagraphsTotal
    }
    const schemaNote = 'tables 为表格个数（非段落数）；title/titleParagraphs 为主标题与副标题段数之和（拆分见 mainTitleParagraphs 与 subtitleParagraphs）；promoteCandidates 为 h1/h2/h3 子集、skippedTableParas = skippedTableCells + skippedTableRowEnds（子集，勿重复相加）；互斥段落分区之和见 affectedParagraphsTotal。planDetails 与 structure 内请优先使用 titleParaIndex / subtitleParaIndex 区分段号。'

    if (action === 'analyze') {
        return {
            action: 'analyze',
            profile: profileKey,
            profileName: spec.name,
            structure: structureSummary,
            affectedCounts: summaryCounts,
            schemaNote,
            planDetails,
            conflicts,
            nonFormatIssues: plan.nonFormatIssues,
            compliance: plan.compliance
        }
    }

    const postFormatRisks = []
    if (plan.nonFormatIssues && plan.nonFormatIssues.length) {
        postFormatRisks.push(`存在 ${plan.nonFormatIssues.length} 项不会随排版自动消失的问题（详见 nonFormatIssues），排完版后仍需按 audit_doc 清理。`)
    }
    if (doPageSetup && conflicts.some((c) => c.type === 'page_setup_override')) {
        postFormatRisks.push('页边距/纸张/分栏变更会改变分页；若文档含目录域，排版后需刷新目录页码。')
        // 检测当前超宽表格在目标边距下是否会顺带恢复正常
        try {
            const curPs = (doc.Sections && doc.Sections.Item && doc.Sections.Item(1) && doc.Sections.Item(1).PageSetup) || doc.PageSetup
            const curUsable = getUsableTextWidthCm(curPs)
            const targetW = pageStyle.orientation === 'landscape' ? 29.7 : 21
            const targetUsable = Math.round((targetW - (Number(pageStyle.marginLeft) || 0) - (Number(pageStyle.marginRight) || 0) - (Number(pageStyle.gutter) || 0)) * 100) / 100
            const tc = countTables(doc)
            if (Number.isFinite(curUsable) && Number.isFinite(targetUsable) && tc > 0 && doc.Tables && typeof doc.Tables.Item === 'function') {
                for (let t = 1; t <= tc; t++) {
                    const widths = readColWidthsCm(doc.Tables.Item(t))
                    if (widths.length && widths.every((w) => Number.isFinite(w) && w > 0)) {
                        const sumW = Math.round(widths.reduce((a, b) => a + b, 0) * 100) / 100
                        if (sumW > curUsable + 0.05 && sumW <= targetUsable + 0.05) {
                            postFormatRisks.push(`表格 ${t} 总宽 ${sumW}cm 超出当前文本宽 ${curUsable}cm；排版调整边距后文本宽将放宽至 ${targetUsable}cm，可顺带解决该超宽问题。`)
                        }
                    }
                }
            }
        } catch { /* ignore */ }
    }
    if (doHeaderFooter && conflicts.some((c) => c.type === 'header_footer_override')) {
        postFormatRisks.push('将覆盖现有页眉/页脚内容（可能影响既有 PAGE/NUMPAGES 域）；如需保留请传 preserveExistingHeaderFooter:true。')
    }
    if (doSectionNum && countSections(doc) === 1 && plan.h1.length > 0) {
        postFormatRisks.push('将插入分节符并断开节间页眉页脚关联；执行后建议调用 get_section_outline 与 audit_doc 核验。')
    }
    if (doPromote && plan.promoteCandidates.length > 0 && countTocs(doc) > 0) {
        postFormatRisks.push(`将提升 ${plan.promoteCandidates.length} 个纯文本段入大纲，目录条目数会随之变化，请同步刷新目录域。`)
    }
    if (countTocs(doc) > 0 && opt.updateToc === false) {
        postFormatRisks.push('updateToc=false：排版后不会自动刷新目录域，目录页码可能过期。')
    }
    if (bodyCols > 1) {
        postFormatRisks.push(`正文将设为 ${bodyCols} 栏，排版后请核验表格宽度与分页是否正常。`)
    }

    if (opt.dryRun) {
        return {
            dryRun: true,
            profile: profileKey,
            profileName: spec.name,
            doc: String(doc.Name || ''),
            structure: structureSummary,
            affectedCounts: summaryCounts,
            schemaNote,
            planDetails,
            conflicts,
            nonFormatIssues: plan.nonFormatIssues,
            postFormatRisks,
            page: pageStyle,
            bodyStyle,
            chapterPageBreak: doChapterBreak,
            applySectionNumbering: doSectionNum,
            bodyColumns: bodyCols,
            preserveExistingHeadings: preserveHeadings,
            preserveExistingPageSetup: preservePageSetup,
            preserveExistingHeaderFooter: preserveHeaderFooter,
            compliance: plan.compliance
        }
    }

    assertWritableDoc(doc)
    if (opt.skipUndo !== true) pushWordUndo(`套用论文排版「${spec.name}」前自动快照`)

    const existingHeadingIdxSet = new Set(existingHeadings.map((h) => h.index))

    // 1. 提升识别到的纯文本学术标题进入大纲
    const warnings = []
    let promoted = 0
    if (doPromote && plan.promoteCandidates.length) {
        for (const c of plan.promoteCandidates) {
            if (preserveHeadings && existingHeadingIdxSet.has(c.index)) continue
            try {
                const p = doc.Paragraphs.Item(c.index)
                if (p) {
                    applyParagraphStyle(doc, p, `标题 ${c.level}`, c.level)
                    promoted++
                }
            } catch (e) { warnings.push(`提升标题 P${c.index} 失败：${e.message}`) }
        }
    }

    // 2. 页面布局（A4 / 页边距 / 装订线 / 页眉页脚距 / 首页或奇偶页不同）
    if (doPageSetup) {
        try { setPageSetup({ ...pageStyle, section: 'all', skipUndo: true }) } catch (e) { warnings.push(`页面布局未生效：${e.message}`) }
    }

    // 3. 分区精细排版（绝不碰 TOC / 封面元信息 / 表格单元格！）
    const fmt = (indices, styleObj) => {
        if (indices && indices.length) formatParagraphs({ paragraphs: indices, ...styleObj, skipUndo: true })
    }
    if (plan.title) fmt([plan.title], spec.title)
    if (plan.subtitle) fmt([plan.subtitle], spec.subtitle)
    if (plan.abstractZhTitle) fmt([plan.abstractZhTitle], spec.abstractTitle)
    fmt(plan.abstractZhBody, spec.abstractBody)
    if (plan.abstractEnTitle) fmt([plan.abstractEnTitle], spec.abstractTitle)
    fmt(plan.abstractEnBody, spec.abstractBody)
    if (opt.boldKeywordLabel !== false) {
        for (const ai of [...(plan.abstractZhInline || []), ...(plan.abstractEnInline || [])]) {
            boldPrefixBeforeColon(doc, ai)
        }
    }
    if (doKeywords) {
        const kwList = [plan.keywordsZh, plan.keywordsEn].filter(Boolean)
        if (kwList.length) {
            fmt(kwList, spec.keywords)
            if (opt.boldKeywordLabel !== false) {
                for (const ki of kwList) boldPrefixBeforeColon(doc, ki)
            }
        }
    }

    // 预计算分节边界，避免对将插入 section_next 分节符的 bodyBoundary 重复叠加 pageBreakBefore 产生空白页
    const plannedFrontBoundary = (doSectionNum && countSections(doc) === 1 && plan.h1.length > 0)
        ? ([plan.abstractZhTitle, ...plan.abstractZhBody, plan.abstractEnTitle, ...plan.abstractEnBody, plan.tocTitle].filter(Boolean).sort((a, b) => a - b)[0] || null)
        : null
    const plannedBodyBoundary = (doSectionNum && countSections(doc) === 1 && plan.h1.length > 0)
        ? (plan.h1.find((idx) => idx > (plannedFrontBoundary || (plan.title || 1))) || null)
        : null

    const promoteIdxSet = new Set(plan.promoteCandidates.map((c) => c.index))
    const filterHeadingTargets = (arr) => arr.filter((idx) => {
        if (preserveHeadings && existingHeadingIdxSet.has(idx)) return false
        if (!doPromote && promoteIdxSet.has(idx)) return false
        return true
    })
    // step 1 已将 promoteCandidates 提升入大纲并设置 OutlineLevel；此处仅统一字体/字号/对齐/段距，避免已有长标题误触发 format_paragraphs 防污染护栏导致中途报错
    fmt(filterHeadingTargets(plan.h1), spec.h1)
    fmt(filterHeadingTargets(plan.h2), spec.h2)
    fmt(filterHeadingTargets(plan.h3), spec.h3)
    if (doChapterBreak && plan.chapterStarts.length) {
        // 排除第 1 段以及即将插入 section_next 分节符的 bodyBoundary（避免分节符 + 段前分页双重换页产生空白页）
        fmt(filterHeadingTargets(plan.chapterStarts.filter((idx) => idx > 1 && idx !== plannedBodyBoundary)), { pageBreakBefore: true })
    }
    fmt(plan.body, bodyStyle)

    if (doCaptions) {
        fmt(plan.tableCaptions, spec.captionTable)
        fmt(plan.figureCaptions, spec.captionFigure)
    }
    if (doRefs && plan.references.length) {
        fmt(plan.references, spec.reference)
    }

    // 4. 所有表格统一美化为学术三线表（1.5pt 顶/底线 + 0.75pt 表头下线 + 重复表头 + 五号宋体）
    let tablesStyled = 0
    if (doTables) {
        const tc = countTables(doc)
        for (let t = 1; t <= tc; t++) {
            try {
                const tbl = doc.Tables.Item(t)
                if (tbl) { applyTableStyle(tbl, spec.table); tablesStyled++ }
            } catch (e) { warnings.push(`第 ${t} 个表格三线表样式未生效：${e.message}`) }
        }
    }

    // 5. 可选：前置部分罗马页码 + 正文第 1 章起阿拉伯页码重新从 1 编排（倒序插分节符避免段号漂移）
    let sectioned = false
    if (doSectionNum && countSections(doc) === 1 && plan.h1.length > 0) {
        const frontBoundary = [plan.abstractZhTitle, ...plan.abstractZhBody, plan.abstractEnTitle, ...plan.abstractEnBody, plan.tocTitle].filter(Boolean).sort((a, b) => a - b)[0] || null
        const bodyBoundary = plan.h1.find((idx) => idx > (frontBoundary || (plan.title || 1))) || null
        if (bodyBoundary && bodyBoundary > 1) {
            try {
                insertBreak({ type: 'section_next', position: 'before', paraIndex: bodyBoundary, skipUndo: true })
                if (frontBoundary && frontBoundary > (plan.title || 1) && frontBoundary < bodyBoundary) {
                    insertBreak({ type: 'section_next', position: 'before', paraIndex: frontBoundary, skipUndo: true })
                }
                sectioned = countSections(doc) > 1
            } catch (e) { sectioned = false; warnings.push(`自动分节未生效：${e.message}`) }
        }
    }

    // 6. 可选：期刊论文正文双栏（仅作用于正文节）
    if (bodyCols > 1) {
        const targetSec = countSections(doc) > 1 ? countSections(doc) : 1
        try { setPageSetup({ section: targetSec, columns: bodyCols, columnSpacing: 0.7, skipUndo: true }) } catch (e) { warnings.push(`正文分栏未生效：${e.message}`) }
    }

    // 7. 页眉页脚与页码（分节后封面无页眉页脚、前置罗马数字、正文阿拉伯数字从 1 开始；双面装订自动补齐偶数页并关闭节2/3首页不同）
    if (doHeaderFooter) {
        const hfTry = (label, args) => {
            try { manageHeaderFooter({ ...args, skipUndo: true }) } catch (e) { warnings.push(`${label}未生效：${e.message}`) }
        }
        const hText = opt.headerText !== undefined ? String(opt.headerText) : (plan.titleText ? plan.titleText.slice(0, 32) : '')
        const secTotal = countSections(doc)
        const oddEven = !preservePageSetup
            ? !!(spec.page && spec.page.differentOddAndEven)
            : (() => { try { return !!(doc.PageSetup && doc.PageSetup.OddAndEvenPagesHeaderFooter) } catch { return false } })()
        // 分节后封面已是独立第 1 节：关闭第 2..N 节的 differentFirstPage，否则摘要第 1 页与第 1 章第 1 页会丢失页码/页眉
        if (sectioned && secTotal >= 2 && spec.page && spec.page.differentFirstPage && !preservePageSetup) {
            for (let s = 2; s <= secTotal; s++) {
                try { setPageSetup({ section: s, differentFirstPage: false, skipUndo: true }) } catch { /* ignore */ }
            }
        }
        const applyBothParity = (label, args) => {
            hfTry(label, args)
            if (oddEven) {
                hfTry(`${label}(偶数页)`, { ...args, headerType: 'even_pages' })
            }
        }
        const clearAllCoverSlots = (target, zhLabel) => {
            hfTry(`节1${zhLabel}清空`, { action: 'clear', target, section: 1 })
            hfTry(`节1${zhLabel}(首页)清空`, { action: 'clear', target, section: 1, headerType: 'first_page' })
            if (oddEven) hfTry(`节1${zhLabel}(偶数页)清空`, { action: 'clear', target, section: 1, headerType: 'even_pages' })
        }
        if (secTotal >= 3 && sectioned) {
            // 节1=封面（空，含首页/偶数页），节2=摘要/目录（小写罗马 i, ii），节3=正文（页眉 + 阿拉伯 1, 2）
            clearAllCoverSlots('header', '页眉')
            clearAllCoverSlots('footer', '页脚')
            applyBothParity('节2页眉清空', { action: 'clear', target: 'header', section: 2, linkToPrevious: false })
            applyBothParity('节2罗马页码', { action: 'add_page_number', target: 'footer', section: 2, linkToPrevious: false, pageNumberFormat: 'page', numberStyle: 'roman_lower', startNumber: 1, align: 'center', size: spec.footer.size })
            if (hText) applyBothParity('节3正文页眉', { action: 'set', target: 'header', section: 3, linkToPrevious: false, text: hText, ...spec.header })
            applyBothParity('节3阿拉伯页码', { action: 'add_page_number', target: 'footer', section: 3, linkToPrevious: false, pageNumberFormat: 'page', numberStyle: 'arabic', startNumber: 1, align: 'center', size: spec.footer.size })
        } else if (secTotal === 2 && sectioned) {
            clearAllCoverSlots('header', '页眉')
            clearAllCoverSlots('footer', '页脚')
            if (hText) applyBothParity('节2正文页眉', { action: 'set', target: 'header', section: 2, linkToPrevious: false, text: hText, ...spec.header })
            applyBothParity('节2阿拉伯页码', { action: 'add_page_number', target: 'footer', section: 2, linkToPrevious: false, pageNumberFormat: 'page', numberStyle: 'arabic', startNumber: 1, align: 'center', size: spec.footer.size })
        } else {
            if (hText) applyBothParity('页眉设置', { action: 'set', target: 'header', section: 1, text: hText, ...spec.header })
            applyBothParity('页脚页码', { action: 'add_page_number', target: 'footer', section: 1, ...spec.footer })
        }
    }

    // 8. 刷新域与目录（若文档已有目录域；默认自动暂停修订留痕）
    if (opt.updateToc !== false && countTocs(doc) > 0) {
        try { updateFields({ skipUndo: true }) } catch (e) { warnings.push(`目录/域刷新未生效：${e.message}`) }
    }

    return {
        applied: true,
        profile: profileKey,
        profileName: spec.name,
        doc: String(doc.Name || ''),
        promotedHeadings: promoted,
        tablesStyled,
        sectionsCount: countSections(doc),
        sectionedForNumbering: sectioned,
        affectedCounts: summaryCounts,
        planDetails,
        conflicts,
        ...(warnings.length ? { warnings } : {}),
        ...(preserveHeadings ? { preservedExistingHeadings: existingHeadingIdxSet.size } : {}),
        ...(preservePageSetup ? { preservedPageSetup: true } : {}),
        ...(preserveHeaderFooter ? { preservedHeaderFooter: true } : {}),
        compliance: plan.compliance
    }
}
