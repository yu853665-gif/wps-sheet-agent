/**
 * word/layout.js —— 页面布局、分节页眉页脚、页码域、高级段落/字符排版、格式刷、公文预设与目录/域更新
 */

import {
    activeDoc, applyOrientationSafe, applyParagraphStyle, assertValidColor, assertValidEnum,
    assertValidUnit, assertWritableDoc, cleanRangeToRawRange, codedError, countManualPageBreaks, countParas, countSections, countTocs, defineBudgetHint,
    escapeRegex, estimateDocPages, parseWordFieldDisplay, pruneOrphanTocBookmarks, ptToCm, readAllParagraphs, readHeaderFooterSlot, readPageSetupSummary, readTocAndFieldDetails,
    resolveAnchorRange, resolveParaIndex, resolveTargetList, toBgr, unitToPt,
    writeHeaderFooterSegments, cleanWordText
} from './base.js'
import { captureDocCheckpoint, docInfo, pushWordUndo, restoreDocCheckpoint } from './doc.js'

const ALIGN_MAP = { left: 0, center: 1, right: 2, justify: 3, distributed: 4 }
const UNDERLINE_MAP = { none: 0, false: 0, true: 1, single: 1, words: 2, double: 3, dotted: 4, thick: 6, dash: 7, wave: 11 }
const HIGHLIGHT_MAP = {
    none: 0, auto: 0, black: 1, blue: 2, cyan: 3, green: 4,
    pink: 5, magenta: 5, red: 6, yellow: 7, white: 8,
    darkblue: 9, teal: 10, darkgreen: 11, violet: 12, darkred: 13,
    darkyellow: 14, gray: 15, grey: 16, '黄': 7, '绿': 4, '蓝': 2, '红': 6, '粉': 5, '青': 3, '灰': 15
}
const PAPER_SIZES = {
    a3: [29.7, 42.0],
    a4: [21.0, 29.7],
    a5: [14.8, 21.0],
    b4: [25.0, 35.3],
    b5: [17.6, 25.0],
    letter: [21.59, 27.94],
    legal: [21.59, 35.56],
    '16开': [18.4, 26.0],
    '32开': [13.0, 18.4]
}
const BORDER_POS = { top: -1, left: -2, bottom: -3, right: -4 }

function applyFontProps(font, opt = {}, skipped = null) {
    if (!font) return []
    const applied = []
    const noteSkip = (k) => { if (skipped && !skipped.includes(k)) skipped.push(k) }
    if (opt.clearFormatting) {
        try {
            font.Bold = false
            font.Italic = false
            font.Underline = 0
            font.StrikeThrough = false
            font.Subscript = false
            font.Superscript = false
            font.Color = 0
            font.Spacing = 0
            font.HighlightColorIndex = 0
            applied.push('clearFormatting')
        } catch { /* ignore unsupported sub-properties */ applied.push('clearFormatting') }
    }
    if (opt.fontName !== undefined) {
        const fn = String(opt.fontName)
        let ok = false
        try { font.Name = fn; ok = true } catch { noteSkip('fontName') }
        try { font.NameFarEast = fn } catch { /* ignore */ }
        try { font.NameAscii = fn } catch { /* ignore */ }
        try { font.NameOther = fn } catch { /* ignore */ }
        if (ok) applied.push('fontName')
    }
    if (opt.fontNameEastAsia !== undefined) {
        try {
            font.NameFarEast = String(opt.fontNameEastAsia)
            applied.push('fontNameEastAsia')
        } catch {
            // 仅在未显式指定 fontName 时回退写 font.Name，避免静默覆盖用户的 fontName
            if (opt.fontName === undefined) {
                try { font.Name = String(opt.fontNameEastAsia); applied.push('fontNameEastAsia') } catch { noteSkip('fontNameEastAsia') }
            } else {
                noteSkip('fontNameEastAsia')
            }
        }
    }
    if (opt.fontNameAscii !== undefined) {
        try {
            font.NameAscii = String(opt.fontNameAscii)
            try { font.NameOther = String(opt.fontNameAscii) } catch { /* ignore */ }
            applied.push('fontNameAscii')
        } catch { noteSkip('fontNameAscii') }
    }
    if (opt.size !== undefined) {
        const sz = Number(opt.size)
        if (!Number.isFinite(sz) || sz <= 0 || sz > 500) {
            throw codedError('EARGS', `无效字号 size=${opt.size}（需为 1~500 之间的正数）`, { hint: '常用字号：小四=12、五号=10.5、四号=14、小三=15、三号=16（单位 pt）。' })
        }
        try { font.Size = sz; applied.push('size') } catch { noteSkip('size') }
    }
    if (opt.bold !== undefined) { try { font.Bold = !!opt.bold; applied.push('bold') } catch { noteSkip('bold') } }
    if (opt.italic !== undefined) { try { font.Italic = !!opt.italic; applied.push('italic') } catch { noteSkip('italic') } }
    if (opt.underline !== undefined) {
        let uv
        if (typeof opt.underline === 'string') {
            const key = opt.underline.toLowerCase().trim()
            if (UNDERLINE_MAP[key] === undefined) {
                throw codedError('EARGS', `无效下划线样式 underline="${opt.underline}"`, { hint: `可选：${Object.keys(UNDERLINE_MAP).join(' / ')}` })
            }
            uv = UNDERLINE_MAP[key]
        } else {
            uv = opt.underline ? 1 : 0
        }
        try { font.Underline = uv; applied.push('underline') } catch { noteSkip('underline') }
    }
    if (opt.strikethrough !== undefined) {
        try { font.StrikeThrough = !!opt.strikethrough; applied.push('strikethrough') } catch { noteSkip('strikethrough') }
    }
    if (opt.subscript !== undefined) {
        try { font.Subscript = !!opt.subscript; applied.push('subscript') } catch { noteSkip('subscript') }
    }
    if (opt.superscript !== undefined) {
        try { font.Superscript = !!opt.superscript; applied.push('superscript') } catch { noteSkip('superscript') }
    }
    if (opt.charSpacing !== undefined) {
        const cs = Number(opt.charSpacing)
        if (!Number.isFinite(cs)) throw codedError('EARGS', `无效字间距 charSpacing=${opt.charSpacing}`, { hint: '请传数字磅值，如 0.5 / 1 / -0.2。' })
        try { font.Spacing = cs; applied.push('charSpacing') } catch { noteSkip('charSpacing') }
    }
    if (opt.color !== undefined) {
        const bgr = assertValidColor(opt.color, 'color')
        try { font.Color = bgr; applied.push('color') } catch { noteSkip('color') }
    }
    if (opt.highlight !== undefined) {
        let hv
        if (typeof opt.highlight === 'number') {
            if (!Number.isFinite(opt.highlight) || opt.highlight < 0 || opt.highlight > 16) {
                throw codedError('EARGS', `无效高亮色索引 highlight=${opt.highlight}（范围 0~16）`, { hint: '0=无高亮，7=黄色，4=绿色，6=红色，或直接传 "yellow"/"none"。' })
            }
            hv = Math.floor(opt.highlight)
        } else {
            const key = String(opt.highlight).toLowerCase().trim()
            if (HIGHLIGHT_MAP[key] === undefined) {
                throw codedError('EARGS', `无效高亮色 highlight="${opt.highlight}"`, { hint: '可选 none / yellow / green / cyan / pink / red / blue / gray' })
            }
            hv = HIGHLIGHT_MAP[key]
        }
        try { font.HighlightColorIndex = hv; applied.push('highlight') } catch { noteSkip('highlight') }
    }
    return applied
}

function applyBorder(bordersObj, posKey, spec) {
    if (!bordersObj || !spec) return
    const code = BORDER_POS[posKey]
    if (!code) return
    const cfg = spec === true ? { style: 1, width: 6, color: '#1F4E78' } : spec
    const lineStyle = cfg.style === 'none' || cfg.style === false ? 0
        : (cfg.style === 'double' ? 7 : (cfg.style === 'dash' ? 2 : (cfg.style === 'dot' ? 6 : 1)))
    try {
        const b = typeof bordersObj.Item === 'function' ? bordersObj.Item(code) : null
        if (b) {
            b.LineStyle = lineStyle
            if (cfg.width !== undefined) b.LineWidth = Number(cfg.width)
            if (cfg.color !== undefined) b.Color = toBgr(cfg.color)
        }
    } catch { /* ignore */ }
}

/**
 * 原位设置一段/多段或整章样式（样式/标题级/中西文字体/下划线/删除线/高亮/缩进/行距规则/边框底纹/列表/分页/防误设标题保护）。
 */
export function formatParagraphs(opt = {}) {
    const doc = activeDoc()
    if (opt.dryRun !== true) assertWritableDoc(doc)
    const styleProps = [
        'fontName', 'fontNameEastAsia', 'fontNameAscii', 'size', 'bold', 'italic',
        'underline', 'strikethrough', 'subscript', 'superscript', 'charSpacing',
        'color', 'highlight', 'align', 'lineSpacing', 'lineSpacingRule',
        'firstLineIndent', 'leftIndent', 'rightIndent', 'hangingIndent',
        'spaceBefore', 'spaceAfter', 'keepWithNext', 'keepTogether', 'widowControl',
        'shadingColor', 'borderBottom', 'borderTop', 'borderLeft', 'borderBox',
        'listType', 'clearFormatting'
    ]
    const defaultScope = opt.section && opt.headingLevel === undefined && opt.style === undefined && styleProps.some((k) => opt[k] !== undefined)
        ? 'body'
        : opt.scope
    // 默认必须指定目标段落（严禁漏传 match/paragraphs/startPara/section 时静默改动全文！）；确需全篇格式化请显式传 all: true
    const { indices, all, section } = resolveTargetList(doc, { ...opt, ...(defaultScope ? { scope: defaultScope } : {}) }, !!opt.all)
    const appliedSet = new Set()
    const skippedProps = []
    let headingLvl
    if (opt.headingLevel !== undefined) {
        const rawHl = Number(opt.headingLevel)
        if (!Number.isFinite(rawHl) || Math.floor(rawHl) !== rawHl || rawHl < 0 || rawHl > 6) {
            throw codedError('EARGS', `无效标题级别 headingLevel=${opt.headingLevel}（需为 0~6 整数，0=还原正文）`, { hint: '0=正文，1=一级标题(H1)，2=二级标题(H2)，以此类推。' })
        }
        headingLvl = rawHl
    }
    if (opt.align !== undefined) {
        assertValidEnum(opt.align, Object.keys(ALIGN_MAP), 'align')
    }
    if (opt.lineSpacingRule !== undefined) {
        assertValidEnum(opt.lineSpacingRule, ['single', '1', '1.5', '1.5lines', 'double', '2', 'atleast', 'at_least', 'exact', 'exactly', 'multiple'], 'lineSpacingRule')
    }
    if (opt.lineSpacing !== undefined) {
        const ls = Number(opt.lineSpacing)
        if (!Number.isFinite(ls) || ls <= 0) throw codedError('EARGS', `无效行距 lineSpacing=${opt.lineSpacing}（需为正数）`, { hint: '如 lineSpacingRule:"exact" 配 22（磅），或 "multiple" 配 1.5（倍）。' })
    }
    if (opt.listType !== undefined) {
        assertValidEnum(opt.listType, ['none', 'remove', 'bullet', 'number', 'ordered', 'outline'], 'listType')
    }
    if (opt.shadingColor !== undefined) assertValidColor(opt.shadingColor, 'shadingColor')
    if (opt.size !== undefined) {
        const sz = Number(opt.size)
        if (!Number.isFinite(sz) || sz <= 0 || sz > 500) {
            throw codedError('EARGS', `无效字号 size=${opt.size}（需为 1~500 之间的正数）`, { hint: '常用磅值：小四=12、五号=10.5、四号=14、三号=16、二号=22。' })
        }
    }
    if (opt.color !== undefined) assertValidColor(opt.color, 'color')
    if (opt.underline !== undefined && typeof opt.underline === 'string' && UNDERLINE_MAP[opt.underline.toLowerCase().trim()] === undefined) {
        throw codedError('EARGS', `无效下划线样式 underline="${opt.underline}"`, {
            hint: `可选：${Object.keys(UNDERLINE_MAP).join(' / ')}`
        })
    }
    if (opt.highlight !== undefined && (typeof opt.highlight === 'number'
        ? (!Number.isFinite(opt.highlight) || opt.highlight < 0 || opt.highlight > 16)
        : HIGHLIGHT_MAP[String(opt.highlight).toLowerCase().trim()] === undefined)) {
        throw codedError('EARGS', `无效高亮色 highlight="${opt.highlight}"`, {
            hint: '可选 none / yellow / green / cyan / pink / red / blue / gray 或 0~16 索引。'
        })
    }
    const indentUnit = assertValidUnit(opt.indentUnit || 'pt', true)

    if (Number.isFinite(headingLvl) && headingLvl >= 1 && !opt.forceHeading) {
        for (const i of indices) {
            const it = all[i - 1]
            const txt = ((it && it.text) || '').trim()
            if (txt.length > 65 || (txt.length > 35 && /[。！？]$/.test(txt))) {
                throw codedError('EARGS',
                    `第 P${i} 段疑似正文论述（${txt.length} 字：「${txt.slice(0, 28)}…」），已阻止将其设为 H${headingLvl} 标题以防污染大纲；` +
                    '正文格式请设 style:"正文" 或 section+scope:"body"，确需强设为标题请传 forceHeading:true。',
                    { retryable: false, suspectPara: i, hint: '确认该段确实是标题再传 forceHeading:true；若是正文请改用 style:"正文"。' })
            }
        }
    }

    const resolveIndent = (val, refSize) => {
        if (indentUnit === 'char' || indentUnit === '字符') {
            return Number(val) * (Number(refSize) || 11)
        }
        return unitToPt(val, indentUnit)
    }

    if (opt.dryRun === true) {
        const inTableCount = indices.filter((i) => all[i - 1] && all[i - 1].inTable).length
        const targetProps = {}
        for (const k of [...styleProps, 'style', 'headingLevel', 'pageBreakBefore']) {
            if (opt[k] !== undefined) targetProps[k] = opt[k]
        }
        return {
            dryRun: true,
            doc: String(doc.Name || ''),
            scannedCount: all.length,
            matchedCount: indices.length,
            inTableCount,
            ...(section ? { section: section.headingText } : {}),
            affected: indices,
            affectedIndices: indices,
            targetProps,
            note: `预览模式未修改文档：将命中 ${indices.length} 段（其中表内段落 ${inTableCount} 段）；确认无误后去掉 dryRun:true 执行。`
        }
    }

    if (!opt.skipUndo) pushWordUndo(`排版 ${indices.length} 段前自动快照`)
    const affected = []
    const skipped = []
    for (const i of indices) {
        const p = (all[i - 1] && all[i - 1].ref) || doc.Paragraphs.Item(i)
        if (!p) { skipped.push({ index: i, reason: 'paragraph_not_found' }); continue }
        try {
            if (opt.clearFormatting) {
                applyParagraphStyle(doc, p, '正文', 0)
                appliedSet.add('clearFormatting')
            }
            if (opt.style !== undefined || headingLvl !== undefined) {
                applyParagraphStyle(doc, p, opt.style, headingLvl)
                if (opt.style !== undefined) appliedSet.add('style')
                if (headingLvl !== undefined) appliedSet.add('headingLevel')
            }
        } catch (e) {
            skipped.push({ index: i, reason: `style_error: ${e.message}` })
            continue
        }
        const font = p.Range && p.Range.Font
        const fApplied = applyFontProps(font, opt, skippedProps)
        for (const k of fApplied) appliedSet.add(k)
        if (opt.highlight !== undefined && p.Range) {
            try { p.Range.HighlightColorIndex = typeof opt.highlight === 'number' ? opt.highlight : (HIGHLIGHT_MAP[String(opt.highlight).toLowerCase()] ?? 7) } catch { /* ignore */ }
        }

        const fmt = p.Format
        if (fmt) {
            const refSz = opt.size !== undefined ? Number(opt.size) : ((font && Number(font.Size)) || 11)
            if (opt.clearFormatting) {
                try {
                    fmt.LeftIndent = 0
                    fmt.RightIndent = 0
                    fmt.FirstLineIndent = 0
                    fmt.SpaceBefore = 0
                    fmt.SpaceAfter = 0
                    fmt.Alignment = 0
                    fmt.PageBreakBefore = 0
                    fmt.KeepWithNext = 0
                } catch { /* ignore */ }
            }
            if (opt.align !== undefined) { fmt.Alignment = ALIGN_MAP[String(opt.align).toLowerCase()] ?? 0; appliedSet.add('align') }
            if (opt.lineSpacingRule !== undefined) {
                const rule = String(opt.lineSpacingRule).toLowerCase()
                if (rule === 'single' || rule === '1') { fmt.LineSpacingRule = 0; appliedSet.add('lineSpacingRule') }
                else if (rule === '1.5' || rule === '1.5lines') { fmt.LineSpacingRule = 1; appliedSet.add('lineSpacingRule') }
                else if (rule === 'double' || rule === '2') { fmt.LineSpacingRule = 2; appliedSet.add('lineSpacingRule') }
                else if (rule === 'atleast' || rule === 'at_least') {
                    fmt.LineSpacingRule = 3
                    if (opt.lineSpacing !== undefined) fmt.LineSpacing = Number(opt.lineSpacing)
                    appliedSet.add('lineSpacingRule')
                } else if (rule === 'exact' || rule === 'exactly') {
                    fmt.LineSpacingRule = 4
                    if (opt.lineSpacing !== undefined) fmt.LineSpacing = Number(opt.lineSpacing)
                    appliedSet.add('lineSpacingRule')
                } else if (rule === 'multiple') {
                    fmt.LineSpacingRule = 5
                    if (opt.lineSpacing !== undefined) fmt.LineSpacing = Number(opt.lineSpacing) * 12
                    appliedSet.add('lineSpacingRule')
                }
            } else if (opt.lineSpacing !== undefined) {
                fmt.LineSpacing = Number(opt.lineSpacing)
                appliedSet.add('lineSpacing')
            }
            if (opt.leftIndent !== undefined) { fmt.LeftIndent = resolveIndent(opt.leftIndent, refSz); appliedSet.add('leftIndent') }
            if (opt.rightIndent !== undefined) { fmt.RightIndent = resolveIndent(opt.rightIndent, refSz); appliedSet.add('rightIndent') }
            if (opt.hangingIndent !== undefined) {
                const hi = resolveIndent(opt.hangingIndent, refSz)
                fmt.LeftIndent = Math.max(0, hi)
                fmt.FirstLineIndent = -Math.max(0, hi)
                appliedSet.add('hangingIndent')
            } else if (opt.firstLineIndent !== undefined) {
                fmt.FirstLineIndent = resolveIndent(opt.firstLineIndent, refSz)
                appliedSet.add('firstLineIndent')
            }
            if (opt.spaceBefore !== undefined) { fmt.SpaceBefore = Number(opt.spaceBefore); appliedSet.add('spaceBefore') }
            if (opt.spaceAfter !== undefined) { fmt.SpaceAfter = Number(opt.spaceAfter); appliedSet.add('spaceAfter') }
            if (opt.pageBreakBefore !== undefined) { fmt.PageBreakBefore = opt.pageBreakBefore ? -1 : 0; appliedSet.add('pageBreakBefore') }
            if (opt.keepWithNext !== undefined) { fmt.KeepWithNext = opt.keepWithNext ? -1 : 0; appliedSet.add('keepWithNext') }
            if (opt.keepTogether !== undefined) { fmt.KeepTogether = opt.keepTogether ? -1 : 0; appliedSet.add('keepTogether') }
            if (opt.widowControl !== undefined) { fmt.WidowControl = opt.widowControl ? -1 : 0; appliedSet.add('widowControl') }
            if (opt.shadingColor !== undefined && fmt.Shading) {
                fmt.Shading.BackgroundPatternColor = toBgr(opt.shadingColor)
                appliedSet.add('shadingColor')
            }
            if (opt.borderBottom !== undefined && fmt.Borders) { applyBorder(fmt.Borders, 'bottom', opt.borderBottom); appliedSet.add('borderBottom') }
            if (opt.borderTop !== undefined && fmt.Borders) { applyBorder(fmt.Borders, 'top', opt.borderTop); appliedSet.add('borderTop') }
            if (opt.borderLeft !== undefined && fmt.Borders) { applyBorder(fmt.Borders, 'left', opt.borderLeft); appliedSet.add('borderLeft') }
            if (opt.borderBox !== undefined && fmt.Borders) {
                applyBorder(fmt.Borders, 'top', opt.borderBox)
                applyBorder(fmt.Borders, 'bottom', opt.borderBox)
                applyBorder(fmt.Borders, 'left', opt.borderBox)
                applyBorder(fmt.Borders, 'right', opt.borderBox)
                appliedSet.add('borderBox')
            }
        }
        if (opt.listType !== undefined && p.Range && p.Range.ListFormat) {
            const lf = p.Range.ListFormat
            const lt = String(opt.listType).toLowerCase()
            try {
                if (lt === 'none' || lt === 'remove') lf.RemoveNumbers()
                else if (lt === 'bullet') lf.ApplyBulletDefault()
                else if (lt === 'number' || lt === 'ordered') lf.ApplyNumberDefault()
                else if (lt === 'outline') lf.ApplyOutlineNumberDefault()
                appliedSet.add('listType')
            } catch { /* ignore */ }
        }
        affected.push(i)
    }

    const postInfo = (headingLvl === undefined && opt.style === undefined && !opt.clearFormatting)
        ? docInfo({ allowCache: true, fastIfLarge: true })
        : docInfo({ allowCache: true, skipTableChars: true })
    return {
        doc: String(doc.Name || ''),
        scannedCount: all.length,
        matchedCount: indices.length,
        changedCount: affected.length,
        formatted: affected.length,
        paragraphs: affected,
        affected,
        affectedIndices: affected,
        ...(skipped.length ? { skipped } : {}),
        ...(section ? { section: section.headingText } : {}),
        applied: [...appliedSet],
        ...(skippedProps.length ? { skippedProps } : {}),
        headingsCount: postInfo.headings.length,
        headings: postInfo.headings
    }
}

/**
 * 字符级行内格式化：针对当前选区、[start, end] 偏移或匹配关键词进行局部字体/颜色/高亮/下划线/上下标设置。
 * 参考 lc2panda/wps-skills `wps_word_set_font` / `wps_word_set_font_style` / `wps_word_set_text_color`。
 */
export function formatTextRange(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const ranges = []
    if (opt.start !== undefined || opt.end !== undefined) {
        const maxEnd = Number(doc.Content && doc.Content.End) || 0
        const sRaw = Number(opt.start)
        const eRaw = Number(opt.end)
        if (!Number.isFinite(sRaw) || !Number.isFinite(eRaw)) {
            throw codedError('EARGS', 'format_text_range 的 start 与 end 必须是有效数字', { hint: '请先调 find_positions 获取偏移，或改传 find 关键词。' })
        }
        const s = Math.floor(sRaw)
        const e = Math.floor(eRaw)
        if (s < 0 || e < 0 || e < s || s > maxEnd || e > maxEnd) {
            throw codedError('EARGS', `format_text_range 偏移 [${s}, ${e}] 非法或超出文档长度 ${maxEnd}`, {
            hint: `请传 0 <= start <= end <= ${maxEnd}；不确定偏移先调 find_positions。`
        })
        }
        ranges.push(doc.Range(s, e))
    } else if (opt.find) {
        const q = String(opt.find)
        let re
        try {
            re = new RegExp(opt.regex ? q : escapeRegex(q), 'g' + (opt.matchCase ? '' : 'i'))
        } catch (e) {
            throw codedError('EARGS', `无效的正则表达式：${e.message}`, {
                hint: '如要按字面文本高亮/加粗，请传 regex: false。'
            })
        }
        const all = readAllParagraphs(doc)
        let allowed = null
        if (opt.section || opt.paraIndex !== undefined || opt.match || opt.startPara !== undefined) {
            const t = resolveTargetList(doc, {
                section: opt.section,
                match: opt.match,
                startPara: opt.startPara !== undefined ? opt.startPara : opt.paraIndex,
                endPara: opt.endPara !== undefined ? opt.endPara : opt.paraIndex
            }, true)
            allowed = new Set(t.indices)
        }
        const onlyFirst = opt.all === false
        for (const it of all) {
            if (allowed && !allowed.has(it.index)) continue
            re.lastIndex = 0
            let m
            while ((m = re.exec(it.text)) !== null) {
                if (!m[0].length) { re.lastIndex++; continue }
                const mapped = cleanRangeToRawRange(it, m.index, m[0].length)
                ranges.push(doc.Range(mapped.start, mapped.end))
                if (onlyFirst) break
            }
            if (onlyFirst && ranges.length) break
        }
        if (!ranges.length) {
            throw codedError('ENOENT', `未找到匹配文本「${q}」`, {
                hint: '请先调用 find_positions 或 search_doc 确认文档中的准确文本。'
            })
        }
    } else {
        const a = typeof window !== 'undefined' ? window.Application : null
        const sel = a && a.Selection
        if (!sel) {
            throw codedError('EARGS', '请先选中文字，或提供 start/end 或 find 关键词', {
                hint: '示例：{ find: "重要结论", bold: true, color: "#C00000" }。'
            })
        }
        ranges.push(sel.Range || doc.Range(sel.Start, sel.End))
    }

    if (opt.skipUndo !== true) pushWordUndo(`字符格式化（${ranges.length} 处）前自动快照`)
    let applied = []
    const skippedProps = []
    for (const rng of ranges) {
        applied = applyFontProps(rng.Font, opt, skippedProps)
        if (opt.highlight !== undefined) {
            const hv = typeof opt.highlight === 'number'
                ? opt.highlight
                : (HIGHLIGHT_MAP[String(opt.highlight).toLowerCase()] ?? 7)
            try { rng.HighlightColorIndex = hv; if (!applied.includes('highlight')) applied.push('highlight') } catch { if (!skippedProps.includes('highlight')) skippedProps.push('highlight') }
        }
    }
    return { doc: String(doc.Name || ''), formattedCount: ranges.length, applied, ...(skippedProps.length ? { skippedProps } : {}) }
}

/**
 * 格式刷：把源段落（fromPara / fromMatch）的样式、字体与段落格式复制到目标段落或整章。
 */
export function copyFormat(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const srcIdx = resolveParaIndex(doc, opt.fromMatch || opt.fromPara)
    const srcPara = doc.Paragraphs.Item(srcIdx)
    if (!srcPara) throw codedError('ENOENT', `未找到源段落 P${srcIdx}`, { hint: '请先 read_doc 确认有效段落号，或改用 fromMatch 文本锚点。' })

    const { indices, section, all } = resolveTargetList(doc, opt, false)
    const targets = indices.filter((i) => i !== srcIdx)
    if (!targets.length) {
        throw codedError('EARGS', '格式刷目标段落不能为空（不能仅包含源段本身）', {
            hint: '请通过 paragraphs / startPara..endPara / section 指定除源段之外的目标段落。'
        })
    }

    const copyStyle = opt.includeStyle !== false
    const copyFont = opt.includeFont !== false
    const copyPara = opt.includeParagraph !== false

    const sf = srcPara.Range && srcPara.Range.Font
    const sp = srcPara.Format
    const styleName = typeof srcPara.Style === 'string' ? srcPara.Style : (srcPara.Style && (srcPara.Style.NameLocal || srcPara.Style.Name))

    if (opt.skipUndo !== true) pushWordUndo(`格式刷（从 P${srcIdx} 复制到 ${targets.length} 段）前自动快照`)
    const affected = []
    const skipped = []
    if (indices.includes(srcIdx)) skipped.push({ index: srcIdx, reason: 'excluded_source_para' })
    for (const i of targets) {
        const tp = (all[i - 1] && all[i - 1].ref) || doc.Paragraphs.Item(i)
        if (!tp) { skipped.push({ index: i, reason: 'paragraph_not_found' }); continue }
        if (copyStyle && styleName) {
            try { tp.Style = styleName } catch { /* ignore */ }
        }
        if (copyFont && sf && tp.Range && tp.Range.Font) {
            const tf = tp.Range.Font
            for (const k of ['Name', 'NameFarEast', 'NameAscii', 'NameOther', 'Size', 'Bold', 'Italic', 'Underline', 'StrikeThrough', 'Color', 'Spacing']) {
                try { if (sf[k] !== undefined) tf[k] = sf[k] } catch { /* ignore */ }
            }
        }
        if (copyPara && sp && tp.Format) {
            const tfmt = tp.Format
            for (const k of ['Alignment', 'LineSpacingRule', 'LineSpacing', 'FirstLineIndent', 'LeftIndent', 'RightIndent', 'SpaceBefore', 'SpaceAfter', 'KeepWithNext', 'KeepTogether']) {
                try { if (sp[k] !== undefined) tfmt[k] = sp[k] } catch { /* ignore */ }
            }
        }
        affected.push(i)
    }
    return {
        doc: String(doc.Name || ''),
        fromPara: srcIdx,
        sourceStyle: styleName || '',
        formatted: affected.length,
        paragraphs: affected,
        affected,
        ...(skipped.length ? { skipped } : {}),
        ...(section ? { section: section.headingText } : {})
    }
}

/**
 * 设置页面布局（方向/纸张/边距/装订线/页眉页脚距/分栏/行号/对称页边距/读取当前设置）。
 * 参考 lc2panda/wps-skills `wps_word_set_page_setup` 并增强单位换算与分节支持。
 */
export function setPageSetup(opt = {}) {
    const doc = activeDoc()
    const totalSec = countSections(doc)
    const getSecList = () => {
        if (opt.section === 'all') {
            const arr = []
            for (let i = 1; i <= totalSec; i++) arr.push({ idx: i, sec: doc.Sections && doc.Sections.Item(i) })
            return arr.filter((x) => x.sec)
        }
        let idx = 1
        if (opt.section !== undefined) {
            const n = Number(opt.section)
            if (!Number.isFinite(n) || Math.floor(n) !== n || n < 1 || n > totalSec) {
                throw codedError('EARGS', `set_page_setup 的 section=${opt.section} 越界（当前共 ${totalSec} 节，可传 1..${totalSec} 或 "all"）`, { hint: '先调 get_section_outline 确认总节数；注意 insert_break(type:"page") 不会增加节。' })
            }
            idx = n
        }
        const sec = doc.Sections && doc.Sections.Item ? doc.Sections.Item(idx) : null
        return [{ idx, sec }]
    }

    const readSetup = (ps) => {
        if (!ps) return null
        return {
            orientation: Number(ps.Orientation) === 1 ? 'landscape' : 'portrait',
            pageWidthCm: ptToCm(ps.PageWidth),
            pageHeightCm: ptToCm(ps.PageHeight),
            marginTopCm: ptToCm(ps.TopMargin),
            marginBottomCm: ptToCm(ps.BottomMargin),
            marginLeftCm: ptToCm(ps.LeftMargin),
            marginRightCm: ptToCm(ps.RightMargin),
            gutterCm: ptToCm(ps.Gutter || 0),
            headerDistanceCm: ptToCm(ps.HeaderDistance || 0),
            footerDistanceCm: ptToCm(ps.FooterDistance || 0),
            columns: (ps.TextColumns && Number(ps.TextColumns.Count)) || 1,
            differentFirstPage: !!ps.DifferentFirstPageHeaderFooter,
            differentOddAndEven: !!ps.OddAndEvenPagesHeaderFooter,
            mirrorMargins: !!ps.MirrorMargins
        }
    }

    if (String(opt.action || '').trim().toLowerCase() === 'outline') return getSectionOutline()
    if (opt.getOnly || String(opt.action || '').trim().toLowerCase() === 'get') {
        const list = getSecList()
        const ps = (list[0] && list[0].sec && list[0].sec.PageSetup) || doc.PageSetup
        if (!ps) throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持读取 PageSetup')
        return { doc: String(doc.Name || ''), sections: totalSec, pageSetup: readSetup(ps) }
    }

    assertWritableDoc(doc)
    const targets = getSecList()
    const unit = assertValidUnit(opt.unit || 'cm', false)
    if (opt.orientation !== undefined) {
        assertValidEnum(opt.orientation, ['portrait', 'landscape', '纵向', '横向', '0', '1'], 'orientation')
    }
    if (opt.columns !== undefined) {
        const cc = Number(opt.columns)
        if (!Number.isFinite(cc) || Math.floor(cc) !== cc || cc < 1 || cc > 6) {
            throw codedError('EARGS', `set_page_setup 的 columns=${opt.columns} 非法（需为 1~6 整数）`, { hint: '常用单栏=1、双栏=2。' })
        }
    }
    for (const mk of ['marginTop', 'marginBottom', 'marginLeft', 'marginRight', 'gutter', 'headerDistance', 'footerDistance']) {
        if (opt[mk] !== undefined) {
            const mv = Number(opt[mk])
            if (!Number.isFinite(mv) || mv < 0) {
                throw codedError('EARGS', `set_page_setup 的 ${mk}=${opt[mk]} 非法（不能为负数）`, { hint: '常见 A4 边距（cm）：marginTop: 2.54, marginBottom: 2.54, marginLeft: 3.17, marginRight: 3.17。' })
            }
        }
    }
    for (const dk of ['pageWidth', 'pageHeight']) {
        if (opt[dk] !== undefined) {
            const dv = Number(opt[dk])
            if (!Number.isFinite(dv) || dv <= 0) {
                throw codedError('EARGS', `set_page_setup 的 ${dk}=${opt[dk]} 非法（需为正数）`, { hint: '常用 paperSize: "A4" 自动设为 21×29.7 cm。' })
            }
        }
    }
    const applied = []
    let paperDims = null
    if (opt.paperSize !== undefined) {
        const key = String(opt.paperSize).toLowerCase().trim()
        paperDims = PAPER_SIZES[key]
        if (!paperDims) throw codedError('EARGS', `未知纸张规格 paperSize="${opt.paperSize}"`, { hint: '可选 A4 / A3 / A5 / B4 / B5 / Letter / Legal / 16开 / 32开' })
    }
    const wantLand = opt.orientation !== undefined
        ? ['landscape', '横向', '1'].includes(String(opt.orientation).toLowerCase().trim())
        : null

    if (opt.skipUndo !== true) pushWordUndo('修改页面布局前自动快照')

    for (const item of targets) {
        const ps = (item.sec && item.sec.PageSetup) || doc.PageSetup
        if (!ps) throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持设置 PageSetup')

        // 先设置方向，再处理纸张/宽高，防止真机 WPS COM 在切换 Orientation 时自动互换宽高导致二次翻转
        if (wantLand !== null) {
            applyOrientationSafe(ps, wantLand)
            if (!applied.includes('orientation')) applied.push('orientation')
        }
        if (paperDims) {
            const isLand = wantLand !== null ? wantLand : Number(ps.Orientation) === 1
            const wPt = unitToPt(paperDims[0], 'cm')
            const hPt = unitToPt(paperDims[1], 'cm')
            ps.PageWidth = isLand ? hPt : wPt
            ps.PageHeight = isLand ? wPt : hPt
            if (!applied.includes('paperSize')) applied.push('paperSize')
        }
        if (opt.pageWidth !== undefined) { ps.PageWidth = unitToPt(opt.pageWidth, unit); if (!applied.includes('pageWidth')) applied.push('pageWidth') }
        if (opt.pageHeight !== undefined) { ps.PageHeight = unitToPt(opt.pageHeight, unit); if (!applied.includes('pageHeight')) applied.push('pageHeight') }

        const marginMap = [
            ['marginTop', 'TopMargin'],
            ['marginBottom', 'BottomMargin'],
            ['marginLeft', 'LeftMargin'],
            ['marginRight', 'RightMargin'],
            ['gutter', 'Gutter'],
            ['headerDistance', 'HeaderDistance'],
            ['footerDistance', 'FooterDistance']
        ]
        for (const [k, prop] of marginMap) {
            if (opt[k] !== undefined) {
                ps[prop] = unitToPt(opt[k], unit)
                if (!applied.includes(k)) applied.push(k)
            }
        }
        if (opt.differentFirstPage !== undefined) {
            ps.DifferentFirstPageHeaderFooter = opt.differentFirstPage ? -1 : 0
            if (!applied.includes('differentFirstPage')) applied.push('differentFirstPage')
        }
        if (opt.differentOddAndEven !== undefined) {
            ps.OddAndEvenPagesHeaderFooter = opt.differentOddAndEven ? -1 : 0
            if (!applied.includes('differentOddAndEven')) applied.push('differentOddAndEven')
        }
        if (opt.mirrorMargins !== undefined) {
            ps.MirrorMargins = opt.mirrorMargins ? -1 : 0
            if (!applied.includes('mirrorMargins')) applied.push('mirrorMargins')
        }
        if (opt.columns !== undefined && ps.TextColumns) {
            const c = Math.max(1, Math.min(6, Math.floor(Number(opt.columns)) || 1))
            if (typeof ps.TextColumns.SetCount === 'function') ps.TextColumns.SetCount(c)
            if (opt.columnSpacing !== undefined) ps.TextColumns.Spacing = unitToPt(opt.columnSpacing, unit)
            if (opt.columnLineBetween !== undefined) ps.TextColumns.LineBetween = opt.columnLineBetween ? -1 : 0
            if (!applied.includes('columns')) applied.push('columns')
        }
        if (opt.lineNumbers !== undefined && ps.LineNumbering) {
            if (!opt.lineNumbers) {
                ps.LineNumbering.Active = 0
            } else {
                ps.LineNumbering.Active = -1
                if (typeof opt.lineNumbers === 'object') {
                    if (opt.lineNumbers.start !== undefined) ps.LineNumbering.StartingNumber = Number(opt.lineNumbers.start)
                    if (opt.lineNumbers.countBy !== undefined) ps.LineNumbering.CountBy = Number(opt.lineNumbers.countBy)
                }
            }
            if (!applied.includes('lineNumbers')) applied.push('lineNumbers')
        }
    }

    const firstPs = (targets[0] && targets[0].sec && targets[0].sec.PageSetup) || doc.PageSetup
    return {
        doc: String(doc.Name || ''),
        updatedSections: targets.map((t) => t.idx),
        applied,
        unit,
        pageSetup: readSetup(firstPs)
    }
}

/**
 * 页眉、页脚与自动页码域管理（支持分节隔离、首页不同、奇偶页不同、页眉底线/页脚顶线、PAGE/NUMPAGES 域）。
 * 参考 lc2panda/wps-skills `wps_word_insert_header` / `wps_word_insert_footer` 并大幅扩展。
 */
export function manageHeaderFooter(opt = {}) {
    const doc = activeDoc()
    const action = String(opt.action || 'set').toLowerCase()
    if (action === 'outline') return getSectionOutline()
    const target = String(opt.target || (action === 'add_page_number' ? 'footer' : 'header')).toLowerCase()
    if (target !== 'header' && target !== 'footer') {
        throw codedError('EARGS', `target 必须是 header 或 footer（收到 "${opt.target}"）`, { hint: '页眉传 target:"header"，页脚/页码传 target:"footer"。' })
    }
    const typeMap = { primary: 1, first_page: 2, first: 2, even_pages: 3, even: 3 }
    const headerTypeKey = assertValidEnum(
        opt.headerType === undefined || opt.headerType === null || opt.headerType === '' ? 'primary' : opt.headerType,
        Object.keys(typeMap),
        'headerType'
    )
    const typeCode = typeMap[headerTypeKey]

    const totalSec = countSections(doc)
    let secIdx = 1
    if (opt.section !== undefined) {
        const sn = Number(opt.section)
        if (!Number.isFinite(sn) || Math.floor(sn) !== sn || sn < 1 || sn > totalSec) {
            throw codedError('EARGS', `manage_header_footer 的 section=${opt.section} 越界（当前共 ${totalSec} 节）`, {
                hint: `请先调 get_section_outline 确认总节数；注意 insert_break(type:"page") 不会新增节，只有 section_* 才会。`
            })
        }
        secIdx = sn
    }
    const sec = doc.Sections && doc.Sections.Item ? doc.Sections.Item(secIdx) : null
    if (!sec) {
        throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持分节页眉页脚（Sections）', {
            hint: '可改用 set_page_setup 查看当前宿主是否支持 PageSetup。'
        })
    }

    const getHfObj = (s) => {
        const col = target === 'footer' ? s.Footers : s.Headers
        if (typeof col === 'function') return col(typeCode)
        if (col && typeof col.Item === 'function') return col.Item(typeCode)
        return null
    }

    const hf = getHfObj(sec)
    if (!hf) throw codedError('EUNSUPPORTED', `当前 Word 宿主不支持访问第 ${secIdx} 节的${target === 'footer' ? '页脚' : '页眉'}`)

    if (action === 'get') {
        const estimatedPages = estimateDocPages(doc)
        const slot = readHeaderFooterSlot(hf, { includePageNumbers: target === 'footer' && typeCode === 1, estimatedPages }) || {
            text: '', rawRangeTextCached: '', textTemplate: '', fieldCount: 0, fieldTypes: [], fieldResults: [],
            hasPageField: false, hasNumPagesField: false, isDynamicPageField: false, previewNote: '无页码域（已正常读取）。',
            linkToPrevious: !!hf.LinkToPrevious,
            numberStyle: null, restartNumbering: null, startingNumber: null
        }
        return {
            doc: String(doc.Name || ''),
            section: secIdx,
            target,
            headerType: headerTypeKey,
            estimatedPages,
            ...slot
        }
    }

    assertWritableDoc(doc)
    if (action !== 'clear' && action !== 'set' && action !== 'add_page_number') {
        throw codedError('EARGS', `manage_header_footer 不支持的 action="${opt.action}"`, { hint: '可选 get / set / clear / add_page_number / outline' })
    }
    if (action === 'add_page_number') {
        assertValidEnum(
            opt.pageNumberFormat === undefined || opt.pageNumberFormat === null || opt.pageNumberFormat === '' ? 'page_of_total' : opt.pageNumberFormat,
            ['page', 'page_of_total', 'slash', 'dash', 'chinese_dash'],
            'pageNumberFormat'
        )
        assertValidEnum(opt.align || 'center', ['left', 'center', 'right', 'justify', 'distributed'], 'align')
        if (opt.numberStyle !== undefined) {
            assertValidEnum(opt.numberStyle, ['arabic', 'roman_upper', 'roman_lower', 'letter_upper', 'letter_lower', 'chinese'], 'numberStyle')
        }
        if (opt.startNumber !== undefined) {
            const stn = Number(opt.startNumber)
            if (!Number.isFinite(stn) || Math.floor(stn) !== stn || stn < 1) {
                throw codedError('EARGS', `无效起始页码 startNumber=${opt.startNumber}（需为 >= 1 整数）`, { hint: '如正文从第 1 页重新编排，传 startNumber: 1。' })
            }
        }
    }
    if (opt.skipUndo !== true) pushWordUndo(`修改第 ${secIdx} 节${target === 'footer' ? '页脚' : '页眉'}前自动快照`)
    if (sec.PageSetup) {
        if (typeCode === 2) sec.PageSetup.DifferentFirstPageHeaderFooter = -1
        if (typeCode === 3) sec.PageSetup.OddAndEvenPagesHeaderFooter = -1
    }
    if (opt.linkToPrevious !== undefined) {
        try { hf.LinkToPrevious = !!opt.linkToPrevious } catch { /* ignore */ }
    } else if (secIdx > 1 && action !== 'clear' && opt.unlink !== false) {
        try { hf.LinkToPrevious = false } catch { /* ignore */ }
    }

    if (action === 'clear') {
        hf.Range.Text = ''
        return { cleared: true, doc: String(doc.Name || ''), section: secIdx, target, headerType: headerTypeKey }
    }

    if (action === 'set') {
        const txt = String(opt.text ?? '')
        hf.Range.Text = txt
        if (hf.Range.Font) {
            applyFontProps(hf.Range.Font, {
                fontName: opt.fontName,
                size: opt.size !== undefined ? opt.size : 9,
                color: opt.color,
                bold: opt.bold
            })
        }
        if (hf.Range.ParagraphFormat) {
            if (opt.align !== undefined) hf.Range.ParagraphFormat.Alignment = ALIGN_MAP[String(opt.align).toLowerCase()] ?? 1
            if (opt.borderBottom && hf.Range.ParagraphFormat.Borders) {
                applyBorder(hf.Range.ParagraphFormat.Borders, 'bottom', opt.borderBottom)
            }
            if (opt.borderTop && hf.Range.ParagraphFormat.Borders) {
                applyBorder(hf.Range.ParagraphFormat.Borders, 'top', opt.borderTop)
            }
        }
        return {
            set: true,
            doc: String(doc.Name || ''),
            section: secIdx,
            target,
            headerType: headerTypeKey,
            text: txt,
            linkToPrevious: !!hf.LinkToPrevious
        }
    }

    if (action === 'add_page_number') {
        const fmt = assertValidEnum(
            opt.pageNumberFormat === undefined || opt.pageNumberFormat === null || opt.pageNumberFormat === '' ? 'page_of_total' : opt.pageNumberFormat,
            ['page', 'page_of_total', 'slash', 'dash', 'chinese_dash'],
            'pageNumberFormat'
        )
        const alignKey = assertValidEnum(opt.align || 'center', ['left', 'center', 'right', 'justify', 'distributed'], 'align')
        const alignVal = ALIGN_MAP[alignKey]
        if (hf.PageNumbers) {
            const styleMap = { arabic: 0, roman_upper: 1, roman_lower: 2, letter_upper: 3, letter_lower: 4, chinese: 37 }
            if (opt.numberStyle !== undefined) {
                const ns = assertValidEnum(opt.numberStyle, Object.keys(styleMap), 'numberStyle')
                try { hf.PageNumbers.NumberStyle = styleMap[ns] } catch { /* ignore */ }
            }
            if (opt.startNumber !== undefined) {
                const stn = Number(opt.startNumber)
                if (!Number.isFinite(stn) || Math.floor(stn) !== stn || stn < 1) {
                    throw codedError('EARGS', `无效起始页码 startNumber=${opt.startNumber}（需为 >= 1 整数）`, { hint: '如正文从第 1 页重新编排，传 startNumber: 1。' })
                }
                try {
                    hf.PageNumbers.RestartNumberingAtSection = true
                    hf.PageNumbers.StartingNumber = stn
                } catch { /* ignore */ }
            }
        }
        let previewText = ''
        if (hf.Range && hf.Range.Fields && typeof hf.Range.Fields.Add === 'function') {
            if (fmt === 'page') {
                writeHeaderFooterSegments(hf, [{ field: 33 }])
                previewText = '{PAGE}'
            } else if (fmt === 'dash' || fmt === 'chinese_dash') {
                writeHeaderFooterSegments(hf, [{ text: '— ' }, { field: 33 }, { text: ' —' }])
                previewText = '— {PAGE} —'
            } else if (fmt === 'slash') {
                writeHeaderFooterSegments(hf, [{ field: 33 }, { text: ' / ' }, { field: 26 }])
                previewText = '{PAGE} / {NUMPAGES}'
            } else {
                writeHeaderFooterSegments(hf, [{ text: '第 ' }, { field: 33 }, { text: ' 页 共 ' }, { field: 26 }, { text: ' 页' }])
                previewText = '第 {PAGE} 页 共 {NUMPAGES} 页'
            }
        } else if (hf.PageNumbers && typeof hf.PageNumbers.Add === 'function') {
            hf.PageNumbers.Add(alignVal, opt.showFirstPage !== false)
            previewText = '{PAGE}'
        }
        if (hf.Range.ParagraphFormat) hf.Range.ParagraphFormat.Alignment = alignVal
        if (hf.Range.Font && opt.size !== undefined) hf.Range.Font.Size = Number(opt.size)
        return {
            added: true,
            doc: String(doc.Name || ''),
            section: secIdx,
            target,
            pageNumberFormat: fmt,
            preview: previewText
        }
    }

    throw codedError('EARGS', `manage_header_footer 不支持的 action="${opt.action}"`, { hint: '可选 get / set / clear / add_page_number / outline' })
}

/**
 * 一键中文专业排版预设（公文 GB/T 9704 / 学位论文 / 商务报告 / 合同协议 / 简洁笔记）。
 */
export const DOC_PRESETS = {
    official: {
        name: '党政机关公文（GB/T 9704）',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 3.7, marginBottom: 3.5, marginLeft: 2.8, marginRight: 2.6, unit: 'cm' },
        title: { fontNameEastAsia: '方正小标宋简体', fontNameAscii: 'Times New Roman', size: 22, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 32, spaceBefore: 12, spaceAfter: 12, firstLineIndent: 0 },
        h1: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 16, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 28, firstLineIndent: 32, spaceBefore: 6, spaceAfter: 0, keepWithNext: true },
        h2: { fontNameEastAsia: '楷体_GB2312', fontNameAscii: 'Times New Roman', size: 16, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 28, firstLineIndent: 32, keepWithNext: true },
        h3: { fontNameEastAsia: '仿宋_GB2312', fontNameAscii: 'Times New Roman', size: 16, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 28, firstLineIndent: 32, keepWithNext: true },
        body: { fontNameEastAsia: '仿宋_GB2312', fontNameAscii: 'Times New Roman', size: 16, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 28, firstLineIndent: 32, spaceBefore: 0, spaceAfter: 0 },
        footer: { pageNumberFormat: 'dash', align: 'center', size: 12 }
    },
    thesis: {
        name: '学术学位论文规范（GB/T 7713）',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 2.5, marginBottom: 2.5, marginLeft: 3.0, marginRight: 2.5, headerDistance: 1.5, footerDistance: 1.75, unit: 'cm' },
        title: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 18, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 26, spaceBefore: 18, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        h1: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 16, bold: true, align: 'center', lineSpacingRule: 'exact', lineSpacing: 24, spaceBefore: 18, spaceAfter: 12, firstLineIndent: 0, keepWithNext: true },
        h2: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 14, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 22, spaceBefore: 12, spaceAfter: 6, firstLineIndent: 0, keepWithNext: true },
        h3: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 12, bold: true, align: 'left', lineSpacingRule: 'exact', lineSpacing: 20, spaceBefore: 6, spaceAfter: 3, firstLineIndent: 0, keepWithNext: true },
        body: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: false, align: 'justify', lineSpacingRule: 'exact', lineSpacing: 22, firstLineIndent: 24, spaceBefore: 0, spaceAfter: 0, widowControl: true },
        footer: { pageNumberFormat: 'page', align: 'center', size: 10 }
    },
    business: {
        name: '现代商务分析报告',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 2.2, marginBottom: 2.2, marginLeft: 2.4, marginRight: 2.4, unit: 'cm' },
        title: { fontName: '微软雅黑', size: 20, bold: true, color: '#1F4E78', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.3, spaceBefore: 8, spaceAfter: 12, firstLineIndent: 0, borderBottom: { style: 'single', width: 12, color: '#1F4E78' } },
        h1: { fontName: '微软雅黑', size: 16, bold: true, color: '#1F4E78', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.3, spaceBefore: 14, spaceAfter: 6, firstLineIndent: 0, keepWithNext: true },
        h2: { fontName: '微软雅黑', size: 13.5, bold: true, color: '#2F5597', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.3, spaceBefore: 10, spaceAfter: 4, firstLineIndent: 0, keepWithNext: true },
        h3: { fontName: '微软雅黑', size: 11.5, bold: true, color: '#333333', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.3, spaceBefore: 8, spaceAfter: 3, firstLineIndent: 0, keepWithNext: true },
        body: { fontName: '微软雅黑', size: 10.5, bold: false, color: '#222222', align: 'justify', lineSpacingRule: 'multiple', lineSpacing: 1.35, firstLineIndent: 0, spaceBefore: 0, spaceAfter: 6 },
        footer: { pageNumberFormat: 'page_of_total', align: 'center', size: 9 }
    },
    contract: {
        name: '合同协议标准版式',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 2.5, marginBottom: 2.5, marginLeft: 2.5, marginRight: 2.5, unit: 'cm' },
        title: { fontNameEastAsia: '黑体', fontNameAscii: 'Times New Roman', size: 18, bold: true, align: 'center', lineSpacingRule: '1.5', spaceBefore: 12, spaceAfter: 12, firstLineIndent: 0 },
        h1: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 12, bold: true, align: 'left', lineSpacingRule: '1.5', spaceBefore: 8, spaceAfter: 4, firstLineIndent: 0, keepWithNext: true },
        h2: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 11, bold: true, align: 'left', lineSpacingRule: '1.5', spaceBefore: 4, spaceAfter: 2, firstLineIndent: 0, keepWithNext: true },
        h3: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 11, bold: true, align: 'left', lineSpacingRule: '1.5', spaceBefore: 2, spaceAfter: 2, firstLineIndent: 22 },
        body: { fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman', size: 11, bold: false, align: 'justify', lineSpacingRule: '1.5', firstLineIndent: 22, spaceBefore: 0, spaceAfter: 2 },
        footer: { pageNumberFormat: 'page_of_total', align: 'center', size: 9 }
    },
    minimal: {
        name: '简洁笔记与纪要',
        page: { paperSize: 'A4', orientation: 'portrait', marginTop: 1.8, marginBottom: 1.8, marginLeft: 2.0, marginRight: 2.0, unit: 'cm' },
        title: { fontName: '微软雅黑', size: 18, bold: true, color: '#111827', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.25, spaceAfter: 10, firstLineIndent: 0 },
        h1: { fontName: '微软雅黑', size: 15, bold: true, color: '#111827', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.25, spaceBefore: 10, spaceAfter: 4, firstLineIndent: 0 },
        h2: { fontName: '微软雅黑', size: 13, bold: true, color: '#1F2937', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.25, spaceBefore: 8, spaceAfter: 3, firstLineIndent: 0 },
        h3: { fontName: '微软雅黑', size: 11, bold: true, color: '#374151', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.25, spaceBefore: 6, spaceAfter: 2, firstLineIndent: 0 },
        body: { fontName: '微软雅黑', size: 10.5, bold: false, color: '#1F2937', align: 'left', lineSpacingRule: 'multiple', lineSpacing: 1.25, firstLineIndent: 0, spaceAfter: 5 },
        footer: { pageNumberFormat: 'slash', align: 'right', size: 9 }
    }
}

export function applyDocPreset(opt = {}) {
    const doc = activeDoc()
    const key = String(opt.preset || 'business').toLowerCase()
    const preset = DOC_PRESETS[key]
    if (!preset) {
        throw codedError('EARGS', `未知排版预设 preset="${opt.preset}"`, {
            hint: `可选预设：${Object.keys(DOC_PRESETS).join(' / ')}`
        })
    }
    const all = readAllParagraphs(doc)
    const buckets = { title: [], h1: [], h2: [], h3: [], body: [] }
    const skippedCounts = { toc: 0, captions: 0, breaks: 0, empty: 0 }
    all.forEach((p, idx) => {
        const trimmed = p.text.trim()
        if (!trimmed) { skippedCounts.empty++; return }
        if ((p.hasPageBreak && !trimmed) || /^[\f\u000c]+$/.test(trimmed)) { skippedCounts.breaks++; return }
        const st = String(p.style || '').trim()
        if (/^(?:目录|toc)\s*\d*$/i.test(st) || /^(?:目\s*录|contents)$/i.test(trimmed)) { skippedCounts.toc++; return }
        if (/^(?:题注|caption)$/i.test(st)) { skippedCounts.captions++; return }
        if (idx === 0 && (p.level === 1 || trimmed.length <= 40)) {
            buckets.title.push(p.index)
        } else if (p.level === 1) buckets.h1.push(p.index)
        else if (p.level === 2) buckets.h2.push(p.index)
        else if (p.level >= 3) buckets.h3.push(p.index)
        else buckets.body.push(p.index)
    })

    if (opt.dryRun) {
        return {
            dryRun: true,
            preset: key,
            presetName: preset.name,
            doc: String(doc.Name || ''),
            affectedCounts: {
                title: buckets.title.length,
                h1: buckets.h1.length,
                h2: buckets.h2.length,
                h3: buckets.h3.length,
                body: buckets.body.length
            },
            skippedCounts,
            page: preset.page,
            footer: preset.footer
        }
    }

    assertWritableDoc(doc)
    if (opt.skipUndo !== true) pushWordUndo(`套用「${preset.name}」排版预设前自动快照`)
    const warnings = []
    if (opt.applyPageSetup !== false) {
        try { setPageSetup({ ...preset.page, section: 'all', skipUndo: true }) } catch (e) { warnings.push(`页面设置未生效：${e.message}`) }
    }
    for (const role of ['title', 'h1', 'h2', 'h3', 'body']) {
        if (buckets[role].length) {
            formatParagraphs({ paragraphs: buckets[role], ...preset[role], skipUndo: true })
        }
    }
    if (opt.applyHeaderFooter !== false && preset.footer) {
        try { manageHeaderFooter({ action: 'add_page_number', target: 'footer', ...preset.footer, skipUndo: true }) } catch (e) { warnings.push(`页脚页码未生效：${e.message}`) }
    }
    if (opt.headerText) {
        try { manageHeaderFooter({ action: 'set', target: 'header', text: String(opt.headerText), align: 'center', size: 9, borderBottom: true, skipUndo: true }) } catch (e) { warnings.push(`页眉未生效：${e.message}`) }
    }
    return {
        applied: true,
        preset: key,
        presetName: preset.name,
        doc: String(doc.Name || ''),
        affectedCounts: {
            title: buckets.title.length,
            h1: buckets.h1.length,
            h2: buckets.h2.length,
            h3: buckets.h3.length,
            body: buckets.body.length
        },
        skippedCounts,
        ...(warnings.length ? { warnings } : {})
    }
}

/**
 * 插入分页符 / 分栏符 / 分节符 / 换行符。
 */
export function insertBreak(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const typeMap = {
        page: 7,
        column: 8,
        section_next: 2,
        section_continuous: 3,
        section_even: 4,
        section_odd: 5,
        line: 6
    }
    const breakType = String(opt.type || 'page').toLowerCase()
    const code = typeMap[breakType]
    if (!code) {
        throw codedError('EARGS', `未知分隔符类型 type="${opt.type}"`, { hint: '可选 page / column / section_next / section_continuous / section_even / section_odd / line' })
    }
    const defaultPos = (opt.paraIndex !== undefined || opt.match) ? 'before' : 'end'
    const pos = assertValidEnum(
        opt.position === undefined || opt.position === null || opt.position === '' ? defaultPos : opt.position,
        ['before', 'after', 'end', 'start', 'selection', 'cursor'],
        'position'
    )
    if ((pos === 'before' || pos === 'after') && opt.paraIndex === undefined && !opt.match) {
        throw codedError('EARGS', `insert_break 的 position="${pos}" 必须同时指定 paraIndex 或 match`, { hint: '请传 paraIndex / match，或改用 position: "end" / "start" / "selection"。' })
    }
    const anchorIdx = (pos === 'before' || pos === 'after')
        ? resolveParaIndex(doc, opt.match || opt.paraIndex)
        : null

    if (opt.skipUndo !== true) pushWordUndo(`插入分隔符（${breakType}）前自动快照`)
    if (typeof doc._insertBreak === 'function') {
        doc._insertBreak({ type: breakType, code, position: pos, paraIndex: anchorIdx })
        const pb = countManualPageBreaks(doc, readAllParagraphs(doc))
        return {
            inserted: true, doc: String(doc.Name || ''), breakType, position: pos,
            sectionsCount: countSections(doc),
            ...(breakType === 'page' ? { manualPageBreaksCount: pb.count } : {}),
            ...(anchorIdx ? { paraIndex: anchorIdx } : {})
        }
    }

    const { rng, mode } = resolveAnchorRange(doc, { position: pos, paraIndex: anchorIdx })
    if (typeof rng.Collapse === 'function') rng.Collapse(mode === 'before' ? 1 : 0)
    if (typeof rng.InsertBreak === 'function') {
        rng.InsertBreak(code)
    } else if (typeof rng.InsertBefore === 'function' && mode === 'before') {
        rng.InsertBefore(breakType === 'line' ? '\u000b' : '\f')
    } else if (typeof rng.InsertAfter === 'function') {
        rng.InsertAfter(breakType === 'line' ? '\u000b' : '\f')
    } else {
        throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持插入分页/分节符')
    }
    const pb = breakType === 'page'
        ? ((countParas(doc) > 250 && doc.Content && typeof doc.Content.Text === 'string')
            ? { count: (String(doc.Content.Text || '').match(/[\f\u000c]/g) || []).length, paragraphs: [] }
            : countManualPageBreaks(doc, readAllParagraphs(doc)))
        : null
    return {
        inserted: true, doc: String(doc.Name || ''), breakType, position: mode,
        sectionsCount: countSections(doc),
        ...(pb ? { manualPageBreaksCount: pb.count } : {}),
        ...(anchorIdx ? { paraIndex: anchorIdx } : {})
    }
}

// 真机踩坑：在修订模式（TrackRevisions=true）下刷新目录/域会把整块目录重排记成几十条修订痕迹；
// 默认在更新域期间临时暂停修订并 finally 恢复（需留痕时显式传 trackFieldUpdates:true）。
function withTrackingPausedForFields(doc, trackFieldUpdates, fn) {
    let wasTracking = false
    if (!trackFieldUpdates) {
        try {
            if (doc && doc.TrackRevisions) {
                wasTracking = true
                doc.TrackRevisions = false
            }
        } catch { wasTracking = false }
    }
    try {
        return { value: fn(), pausedTrackChangesDuringUpdate: wasTracking }
    } finally {
        if (wasTracking) {
            try { doc.TrackRevisions = true } catch { /* ignore */ }
        }
    }
}

/** 统一读取全文档分节大纲（每节页面设置、页眉/页脚文本与关联、页码数字样式/起始页码、目录与分隔符概况）。 */
export function getSectionOutline() {
    const doc = activeDoc()
    const totalSec = countSections(doc)
    const items = readAllParagraphs(doc)
    const estimatedPages = estimateDocPages(doc, items)
    const sections = []
    for (let s = 1; s <= totalSec; s++) {
        let sec = null
        try { sec = doc.Sections && doc.Sections.Item ? doc.Sections.Item(s) : null } catch { sec = null }
        const ps = (sec && sec.PageSetup) || (s === 1 ? doc.PageSetup : null)
        const readSlot = (target, typeCode) => {
            if (!sec) return null
            const col = target === 'footer' ? sec.Footers : sec.Headers
            let hf = null
            try { hf = typeof col === 'function' ? col(typeCode) : (col && col.Item ? col.Item(typeCode) : null) } catch { hf = null }
            if (!hf || !hf.Range) return null
            return readHeaderFooterSlot(hf, { includePageNumbers: target === 'footer' && typeCode === 1, estimatedPages })
        }
        const diffFirst = !!(ps && ps.DifferentFirstPageHeaderFooter)
        const diffOddEven = !!(ps && ps.OddAndEvenPagesHeaderFooter)
        const hFirst = readSlot('header', 2)
        const hEven = readSlot('header', 3)
        const fFirst = readSlot('footer', 2)
        const fEven = readSlot('footer', 3)
        const slotHasContent = (sl) => !!(sl && (sl.text || sl.fieldCount > 0))
        sections.push({
            section: s,
            pageSetup: readPageSetupSummary(ps),
            headers: {
                primary: readSlot('header', 1),
                ...(diffFirst || slotHasContent(hFirst) ? { first_page: hFirst } : {}),
                ...(diffOddEven || slotHasContent(hEven) ? { even_pages: hEven } : {})
            },
            footers: {
                primary: readSlot('footer', 1),
                ...(diffFirst || slotHasContent(fFirst) ? { first_page: fFirst } : {}),
                ...(diffOddEven || slotHasContent(fEven) ? { even_pages: fEven } : {})
            }
        })
    }
    const pageBreaks = countManualPageBreaks(doc, items)
    return defineBudgetHint({
        doc: String(doc.Name || ''),
        sectionsCount: totalSec,
        estimatedPages,
        tocCount: countTocs(doc),
        manualPageBreaksCount: pageBreaks.count,
        manualBreakParagraphs: pageBreaks.paragraphs,
        sections
    }, 8000)
}

function countTocEntriesTotal(fs) {
    return (fs && Array.isArray(fs.tocs) ? fs.tocs : []).reduce((s, t) => s + (Number(t && t.entryCount) || 0), 0)
}

function buildTocShiftMeta(beforeParas, beforeEntries, afterParas, afterFs) {
    const afterEntries = countTocEntriesTotal(afterFs)
    const shiftDelta = afterParas - beforeParas
    const tocEntriesDelta = afterEntries - beforeEntries
    const meta = {
        paragraphsBefore: beforeParas,
        paragraphsAfter: afterParas,
        shiftDelta,
        tocEntriesDelta
    }
    if (shiftDelta !== 0) {
        meta.shiftWarning = `目录/域刷新导致段落总数变化（${beforeParas}→${afterParas}，shiftDelta=${shiftDelta > 0 ? '+' : ''}${shiftDelta}），请勿沿用刷新前的绝对段号！`
    }
    return meta
}

function cleanupTocResidualEmptyParagraphs(doc) {
    let cleaned = 0
    const removedIndices = []
    const neighbors = []
    try {
        let isTracking = false
        try { isTracking = !!doc.TrackRevisions } catch { isTracking = false }
        if (!isTracking && countTocs(doc) > 0) {
            const preCheck = readTocAndFieldDetails(doc)
            const tocCntBefore = countTocs(doc)
            const emptyTargets = (preCheck.residualEmptyParagraphs || [])
                .map((x) => Number(x && x.index))
                .filter((x) => Number.isFinite(x) && x >= 1)
                .sort((a, b) => b - a)
            for (const pIdx of emptyTargets) {
                try {
                    const p = doc.Paragraphs.Item(pIdx)
                    if (!p) continue
                    const txt = cleanWordText(p.Range ? p.Range.Text : '')
                    if (txt.trim()) continue
                    const readPreview = (k) => {
                        try {
                            const pk = doc.Paragraphs.Item(k)
                            return pk ? { index: k, text: cleanWordText(pk.Range ? pk.Range.Text : '').trim().slice(0, 40) } : null
                        } catch { return null }
                    }
                    const nb = { removedIndex: pIdx, before: pIdx > 1 ? readPreview(pIdx - 1) : null, after: readPreview(pIdx + 1) }
                    if (typeof p.Delete === 'function') p.Delete()
                    else if (p.Range && typeof p.Range.Delete === 'function') p.Range.Delete()
                    if (countTocs(doc) < tocCntBefore) break
                    cleaned++
                    removedIndices.push(pIdx)
                    neighbors.push(nb)
                } catch { /* ignore */ }
            }
        }
    } catch { /* ignore */ }
    return { count: cleaned, removedIndices, neighbors }
}

/** 更新文档内所有域（目录域、页码域、总页数、交叉引用、日期等），并返回刷新后的域/目录/页脚状态与段落漂移量。 */
export function updateFields(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const beforeParas = countParas(doc)
    const beforeEntries = countTocEntriesTotal(readTocAndFieldDetails(doc))
    if (opt.skipUndo !== true) pushWordUndo('更新文档域前自动快照')
    const { value: updated, pausedTrackChangesDuringUpdate } = withTrackingPausedForFields(doc, opt.trackFieldUpdates === true, () => {
        let cnt = 0
        if (doc.Fields && typeof doc.Fields.Update === 'function') {
            cnt = Number(doc.Fields.Update()) || 0
        }
        const tc = countTocs(doc)
        for (let i = 1; i <= tc; i++) {
            try { const item = doc.TablesOfContents.Item(i); if (item && typeof item.Update === 'function') item.Update() } catch { /* ignore */ }
        }
        return cnt
    })
    const cleanRes = cleanupTocResidualEmptyParagraphs(doc)
    const { estimatedPages, ...fieldsStatus } = readTocAndFieldDetails(doc)
    const shiftMeta = buildTocShiftMeta(beforeParas, beforeEntries, countParas(doc), fieldsStatus)
    return defineBudgetHint({
        updated: true,
        doc: String(doc.Name || ''),
        estimatedPages,
        fieldsCount: Math.max(updated, fieldsStatus.fieldsTotal),
        tocCount: fieldsStatus.tocCount,
        ...(cleanRes.count ? {
            cleanedResidualEmpty: cleanRes.count,
            cleanedResidualIndices: cleanRes.removedIndices,
            cleanedNeighbors: cleanRes.neighbors
        } : {}),
        ...shiftMeta,
        fieldsStatus,
        ...(pausedTrackChangesDuringUpdate ? { pausedTrackChangesDuringUpdate: true } : {})
    }, 8000)
}

/**
 * 插入、更新、检查、移除 Word 原生自动目录域（TablesOfContents），或一键更新全部域（update_fields）。
 * - insert 幂等且原子：默认就地更新已有同配置目录域；确需替换时先备份快照，若新目录失败自动回滚保留旧目录。
 * - 所有结果附带 fieldsStatus（条目列表、页码、残余空行、域错误、页脚预览），无需盲目反复 read_doc。
 */
export function insertToc(opt = {}) {
    const doc = activeDoc()
    const action = String(opt.action || 'insert').toLowerCase()
    if (action === 'inspect' || action === 'status') {
        const { estimatedPages, ...fieldsStatus } = readTocAndFieldDetails(doc)
        return defineBudgetHint({
            action: 'inspect',
            doc: String(doc.Name || ''),
            estimatedPages,
            fieldsStatus
        }, 8000)
    }
    assertWritableDoc(doc)
    if (action === 'update_fields') return updateFields({ skipUndo: opt.skipUndo, trackFieldUpdates: opt.trackFieldUpdates })

    const tocs = doc.TablesOfContents
    if (!tocs) throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持原生 TablesOfContents 目录域')

    if (action === 'update') {
        const n = countTocs(doc)
        if (n === 0) {
            throw codedError('ENOENT', '文档里还没有自动目录域，请先用 action:"insert" 插入', {
                hint: '调用 insert_toc({ action: "insert" }) 创建真目录域；若担心现有静态假目录，可先 audit_doc 检查。'
            })
        }
        const beforeParas = countParas(doc)
        const beforeEntries = countTocEntriesTotal(readTocAndFieldDetails(doc))
        if (opt.skipUndo !== true) pushWordUndo('更新目录域前自动快照')
        const { pausedTrackChangesDuringUpdate } = withTrackingPausedForFields(doc, opt.trackFieldUpdates === true, () => {
            for (let i = 1; i <= n; i++) {
                const item = tocs.Item(i)
                if (item && typeof item.Update === 'function') item.Update()
            }
        })
        const { estimatedPages, ...fieldsStatus } = readTocAndFieldDetails(doc)
        const shiftMeta = buildTocShiftMeta(beforeParas, beforeEntries, countParas(doc), fieldsStatus)
        return defineBudgetHint({
            action: 'update',
            doc: String(doc.Name || ''),
            estimatedPages,
            tocCount: n,
            ...shiftMeta,
            fieldsStatus,
            ...(pausedTrackChangesDuringUpdate ? { pausedTrackChangesDuringUpdate: true } : {})
        }, 8000)
    }

    if (action === 'remove') {
        const beforeParas = countParas(doc)
        const beforeEntries = countTocEntriesTotal(readTocAndFieldDetails(doc))
        if (opt.skipUndo !== true) pushWordUndo('移除目录域前自动快照')
        let removed = 0
        for (let i = countTocs(doc); i >= 1; i--) {
            const item = tocs.Item(i)
            if (item && typeof item.Delete === 'function') item.Delete()
            removed++
        }
        const prunedTocBookmarks = pruneOrphanTocBookmarks(doc)
        const { estimatedPages, ...fieldsStatus } = readTocAndFieldDetails(doc)
        const shiftMeta = buildTocShiftMeta(beforeParas, beforeEntries, countParas(doc), fieldsStatus)
        return defineBudgetHint({
            action: 'remove',
            doc: String(doc.Name || ''),
            estimatedPages,
            removed,
            tocCount: countTocs(doc),
            ...shiftMeta,
            ...(prunedTocBookmarks ? { prunedTocBookmarks } : {}),
            fieldsStatus
        }, 8000)
    }

    if (action !== 'insert') {
        throw codedError('EARGS', `未知目录操作 action="${opt.action}"`, { hint: '可选 insert / update / remove / inspect / update_fields' })
    }

    let upper = 1
    if (opt.upperLevel !== undefined) {
        const u = Number(opt.upperLevel)
        if (!Number.isFinite(u) || Math.floor(u) !== u || u < 1 || u > 6) {
            throw codedError('EARGS', `insert_toc 的 upperLevel=${opt.upperLevel} 非法（需为 1~6 整数）`, { hint: '常用 upperLevel: 1, lowerLevel: 3。' })
        }
        upper = u
    }
    let lower = Math.max(upper, 3)
    if (opt.lowerLevel !== undefined) {
        const l = Number(opt.lowerLevel)
        if (!Number.isFinite(l) || Math.floor(l) !== l || l < 1 || l > 6) {
            throw codedError('EARGS', `insert_toc 的 lowerLevel=${opt.lowerLevel} 非法（需为 1~6 整数）`, { hint: '常用 upperLevel: 1, lowerLevel: 3。' })
        }
        if (l < upper) {
            throw codedError('EARGS', `insert_toc 范围非法：lowerLevel (${l}) 小于 upperLevel (${upper})`, { hint: '请确保 upperLevel <= lowerLevel（如 1..3）。' })
        }
        lower = l
    }
    const leadMap = { none: 0, dots: 1, dashes: 2, line: 3 }
    if (opt.tabLeader !== undefined) {
        assertValidEnum(opt.tabLeader, Object.keys(leadMap), 'tabLeader')
    }

    const buildTocWarnMeta = (headingsCount, fieldsStatus) => {
        const autoHeads = (fieldsStatus && Array.isArray(fieldsStatus.autoNumberedHeadings)) ? fieldsStatus.autoNumberedHeadings : []
        const warns = []
        if (headingsCount === 0) {
            warns.push('当前文档没有带标题样式（H1~H3）的段落，目录域暂为空；请先用 format_paragraphs 设置 headingLevel。')
        }
        if (autoHeads.length > 0) {
            const sample = autoHeads.slice(0, 6).map((h) => `P${h.index}`).join('、')
            const allIdx = autoHeads.map((h) => h.index).join(', ')
            warns.push(`检测到 ${autoHeads.length} 个标题带 Word 自动编号（${sample}），目录可能出现双重编号；建议先调用 manage_lists({ action: "remove", paragraphs: [${allIdx}] }) 再 update_fields。`)
        }
        return {
            ...(autoHeads.length ? { autoNumberedHeadings: autoHeads } : {}),
            ...(warns.length ? { warning: warns.join('；') } : {})
        }
    }

    const existingCount = countTocs(doc)
    const explicitAnchor = !!(opt.position || opt.paraIndex !== undefined || opt.match)
    // 幂等优先：已有单个目录域且未强制指定新位置时，同参数直接就地更新而非删除重建（杜绝先删后挂失败丢目录！）
    if (existingCount === 1 && opt.replaceExisting !== false && !explicitAnchor) {
        const cur = tocs.Item(1)
        const sameRange = cur && (Number(cur.UpperHeadingLevel) || 1) === upper && (Number(cur.LowerHeadingLevel) || 3) === lower
        if (sameRange) {
            const beforeParasIdem = countParas(doc)
            const beforeEntriesIdem = countTocEntriesTotal(readTocAndFieldDetails(doc))
            if (opt.skipUndo !== true) pushWordUndo('就地刷新目录域前自动快照')
            const { pausedTrackChangesDuringUpdate } = withTrackingPausedForFields(doc, opt.trackFieldUpdates === true, () => {
                if (opt.includePageNumbers !== undefined) { try { cur.IncludePageNumbers = !!opt.includePageNumbers } catch { /* ignore */ } }
                if (opt.rightAlignPageNumbers !== undefined) { try { cur.RightAlignPageNumbers = !!opt.rightAlignPageNumbers } catch { /* ignore */ } }
                if (opt.useHyperlinks !== undefined) { try { cur.UseHyperlinks = !!opt.useHyperlinks } catch { /* ignore */ } }
                if (opt.tabLeader !== undefined) { try { cur.TabLeader = leadMap[String(opt.tabLeader).toLowerCase()] ?? 1 } catch { /* ignore */ } }
                if (typeof cur.Update === 'function') cur.Update()
            })
            const prunedTocBookmarks = pruneOrphanTocBookmarks(doc)
            const cleanResIdem = cleanupTocResidualEmptyParagraphs(doc)
            const infoIdem = docInfo({ allowCache: true, skipTableChars: true, fastIfLarge: true })
            const { estimatedPages, ...fieldsStatusIdem } = readTocAndFieldDetails(doc)
            const shiftMetaIdem = buildTocShiftMeta(beforeParasIdem, beforeEntriesIdem, countParas(doc), fieldsStatusIdem)
            return defineBudgetHint({
                action: 'insert',
                mode: 'updated_existing',
                idempotent: true,
                inPlaceUpdate: true,
                docChanged: shiftMetaIdem.shiftDelta !== 0 || shiftMetaIdem.tocEntriesDelta !== 0,
                doc: String(doc.Name || ''),
                estimatedPages,
                tocCount: countTocs(doc),
                upperLevel: upper,
                lowerLevel: lower,
                includePageNumbers: opt.includePageNumbers !== false,
                headingsCount: infoIdem.headings.length,
                ...shiftMetaIdem,
                ...(prunedTocBookmarks ? { prunedTocBookmarks } : {}),
                ...(cleanResIdem.count ? {
                    cleanedResidualEmpty: cleanResIdem.count,
                    cleanedResidualIndices: cleanResIdem.removedIndices,
                    cleanedNeighbors: cleanResIdem.neighbors
                } : {}),
                fieldsStatus: fieldsStatusIdem,
                note: '已有目录域已就地刷新（未新增第二个目录；若标题有增删，docChanged=true 且目录条目会同步更新）。核验请改调 insert_toc({ action: "inspect" })。',
                ...(pausedTrackChangesDuringUpdate ? { pausedTrackChangesDuringUpdate: true } : {}),
                ...buildTocWarnMeta(infoIdem.headings.length, fieldsStatusIdem)
            }, 8000)
        }
    }

    const { rng } = resolveAnchorRange(doc, {
        position: opt.position || (opt.paraIndex !== undefined || opt.match ? 'after' : 'start'),
        paraIndex: opt.paraIndex,
        match: opt.match
    })
    const guardCp = (existingCount > 0 && opt.replaceExisting !== false)
        ? captureDocCheckpoint({ label: '重建目录域前原子保护快照', source: 'toc-guard' })
        : null
    const beforeParasIns = countParas(doc)
    const beforeEntriesIns = countTocEntriesTotal(readTocAndFieldDetails(doc))
    if (opt.skipUndo !== true) pushWordUndo('插入目录域前自动快照')

    let pausedTrackChangesDuringUpdate = false
    let addErr = null
    try {
        const res = withTrackingPausedForFields(doc, opt.trackFieldUpdates === true, () => {
            if (opt.replaceExisting !== false) {
                for (let i = countTocs(doc); i >= 1; i--) {
                    try { tocs.Item(i).Delete() } catch { /* ignore */ }
                }
            }
            if (typeof rng.Collapse === 'function') rng.Collapse(1)

            let toc = null
            try {
                toc = tocs.Add(rng, true, upper, lower, true)
            } catch {
                toc = tocs.Add(rng)
            }
            if (!toc) throw new Error('TablesOfContents.Add 返回空对象')
            if (opt.includePageNumbers !== undefined) { try { toc.IncludePageNumbers = !!opt.includePageNumbers } catch { /* ignore */ } }
            if (opt.rightAlignPageNumbers !== undefined) { try { toc.RightAlignPageNumbers = !!opt.rightAlignPageNumbers } catch { /* ignore */ } }
            if (opt.useHyperlinks !== undefined) { try { toc.UseHyperlinks = !!opt.useHyperlinks } catch { /* ignore */ } }
            if (opt.tabLeader !== undefined) {
                try { toc.TabLeader = leadMap[String(opt.tabLeader).toLowerCase()] ?? 1 } catch { /* ignore */ }
            }
            try { if (typeof toc.Update === 'function') toc.Update() } catch { /* ignore */ }
            return toc
        })
        pausedTrackChangesDuringUpdate = res.pausedTrackChangesDuringUpdate
    } catch (e) {
        addErr = e
    }

    // 原子保护：若新建失败或最终 tocCount 意外跌为 0 且存在旧目录快照，立刻自动还原并明确报错！
    if (addErr || countTocs(doc) === 0) {
        let restoredPreviousToc = false
        if (guardCp) {
            try {
                restoreDocCheckpoint(guardCp, { skipBaselineReset: true })
                restoredPreviousToc = countTocs(doc) > 0
            } catch { /* ignore */ }
        }
        throw codedError('ETOC_FAILED',
            `插入目录域失败：${addErr ? addErr.message : '执行后 tocCount=0'}。` +
            (restoredPreviousToc ? '已自动回滚恢复原有的目录域，未丢失内容。' : '未能自动恢复旧目录，请立即调用 undo_doc 检查。'),
            { retryable: false, restoredPreviousToc, tocCount: countTocs(doc) })
    }

    const prunedTocBookmarks = pruneOrphanTocBookmarks(doc)
    // 真机 WPS 踩坑：TablesOfContents.Add + Update() 常在目录域末尾留出 1 个纯空段（residualEmptyParagraphs），
    // 非修订模式下安全清理该残留空段（严格验证为空、且删除后 tocCount 不跌落）。
    const cleanResIns = cleanupTocResidualEmptyParagraphs(doc)
    const info = docInfo({ allowCache: true, skipTableChars: true, fastIfLarge: true })
    const { estimatedPages, ...fieldsStatus } = readTocAndFieldDetails(doc)
    const shiftMetaIns = buildTocShiftMeta(beforeParasIns, beforeEntriesIns, countParas(doc), fieldsStatus)
    return defineBudgetHint({
        action: 'insert',
        mode: existingCount > 0 && opt.replaceExisting !== false ? 'replaced_existing' : 'native',
        idempotent: true,
        inPlaceUpdate: existingCount > 0 && opt.replaceExisting !== false,
        docChanged: shiftMetaIns.shiftDelta !== 0 || shiftMetaIns.tocEntriesDelta !== 0 || existingCount === 0,
        doc: String(doc.Name || ''),
        estimatedPages,
        tocCount: countTocs(doc),
        upperLevel: upper,
        lowerLevel: lower,
        includePageNumbers: opt.includePageNumbers !== false,
        headingsCount: info.headings.length,
        ...shiftMetaIns,
        ...(prunedTocBookmarks ? { prunedTocBookmarks } : {}),
        ...(cleanResIns.count ? {
            cleanedResidualEmpty: cleanResIns.count,
            cleanedResidualIndices: cleanResIns.removedIndices,
            cleanedNeighbors: cleanResIns.neighbors
        } : {}),
        fieldsStatus,
        note: '目录域已自动执行 Update() 并附带 fieldsStatus；无需紧接 update_fields / inspect / read_doc（后续再改标题或页码时再调 update_fields）。',
        ...(pausedTrackChangesDuringUpdate ? { pausedTrackChangesDuringUpdate: true } : {}),
        ...buildTocWarnMeta(info.headings.length, fieldsStatus)
    }, 8000)
}
