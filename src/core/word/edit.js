/**
 * word/edit.js —— 文本增删改、精确字符范围替换、全文正则/全字查找替换、模板智能填充与列表管理
 */

import {
    _wordBaselines, activeDoc, applyParagraphStyle, assertValidEnum, assertWritableDoc,
    cleanRangeToRawRange, cleanWordText, codedError, countBodyWords, countParas, countTables, countTocs, countWordsInText,
    docKey, escapeRegex, invalidateWordDocCache, paraLevel, readAllParagraphs, recordBaseline, resolveAnchorRange,
    resolveParaIndex, resolveTargetList, setParagraphBodyText
} from './base.js'
import { pushWordUndo } from './doc.js'

function buildInsertNeighbors(doc, startPara, endPara, afterCount) {
    const pick = (idx) => {
        if (!Number.isFinite(idx) || idx < 1 || idx > afterCount) return null
        try {
            const p = doc.Paragraphs.Item(idx)
            if (!p) return null
            const style = typeof p.Style === 'string' ? p.Style : (p.Style && (p.Style.NameLocal || p.Style.Name)) || ''
            return { index: idx, style, text: cleanWordText(p.Range ? p.Range.Text : '').trim().slice(0, 40) }
        } catch { return null }
    }
    return {
        before: pick(startPara - 1),
        after: pick(endPara + 1)
    }
}

function buildInsertedPreview(doc, startPara, endPara) {
    const out = []
    if (!Number.isFinite(startPara) || !Number.isFinite(endPara) || startPara < 1 || endPara < startPara) return out
    const limit = Math.min(endPara, startPara + 5)
    for (let i = startPara; i <= limit; i++) {
        try {
            const p = doc.Paragraphs.Item(i)
            if (!p) continue
            const style = typeof p.Style === 'string' ? p.Style : (p.Style && (p.Style.NameLocal || p.Style.Name)) || ''
            const rawLv = Number(p.OutlineLevel)
            const level = (Number.isFinite(rawLv) && rawLv >= 1 && rawLv <= 6) ? rawLv : 0
            const rng = p.Range
            const fullTxt = cleanWordText(rng ? rng.Text : '').trim()
            const previewLimit = 80
            out.push({
                index: i,
                style,
                level,
                start: rng && Number.isFinite(Number(rng.Start)) ? Number(rng.Start) : 0,
                end: rng && Number.isFinite(Number(rng.End)) ? Number(rng.End) : 0,
                text: fullTxt.slice(0, previewLimit),
                ...(fullTxt.length > previewLimit ? { truncated: true, fullLength: fullTxt.length } : {})
            })
        } catch { /* ignore */ }
    }
    return out
}

function findContainingToc(doc, pt) {
    const tc = countTocs(doc)
    if (!tc || !Number.isFinite(pt)) return 0
    for (let k = 1; k <= tc; k++) {
        try {
            const tr = doc.TablesOfContents.Item(k) && doc.TablesOfContents.Item(k).Range
            const ts = Number(tr && tr.Start)
            const te = Number(tr && tr.End)
            if (Number.isFinite(ts) && Number.isFinite(te) && te > ts && pt >= ts && pt < te) {
                return k
            }
        } catch { /* ignore */ }
    }
    return 0
}

function assertNotInsideToc(doc, pt, opt = {}) {
    if (opt.allowInsideToc || /^(?:目录|toc)/i.test(String(opt.style || '').trim())) return
    const tocIdx = findContainingToc(doc, pt)
    if (tocIdx > 0) {
        throw codedError('EARGS',
            `插入锚点落在了第 ${tocIdx} 个自动目录域内部（会继承「目录 N」样式并污染目录），已拦截。`,
            {
                insideToc: true,
                tocIndex: tocIdx,
                hint: '请在「目录」标题段之前（如摘要/关键词之后用 position:"after"）或目录域结束后的首个正文段前插入；确需写入目录内请显式传 allowInsideToc: true。'
            })
    }
}

/** 向文档插入段落文本（精准按插入位套用样式，拦截误插入目录域内部，并返回新增区间与段号漂移信息）。 */
export function insertText(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    if (opt.text === undefined || opt.text === null || String(opt.text) === '') {
        throw codedError('EARGS', 'insert_text 需要提供非空 text 文本', { hint: '示例：insert_text({ text: "新增段落", position: "end" })。' })
    }
    const lines = String(opt.text).replace(/\r\n/g, '\n').split('\n')
    const pos = assertValidEnum(
        opt.position === undefined || opt.position === null || opt.position === '' ? 'end' : opt.position,
        ['end', 'start', 'selection', 'cursor', 'after', 'before'],
        'position'
    )
    const beforeCount = countParas(doc)

    if (typeof doc._insertParagraphs === 'function') {
        if ((pos === 'after' || pos === 'before') && opt.paraIndex === undefined && !opt.match) {
            throw codedError('EARGS', `position="${pos}" 必须同时指定 paraIndex 或 match 锚点`, { hint: '如不按段锚定，请改用 position:"end" / "start" / "selection"。' })
        }
        const targetIdx = (pos === 'after' || pos === 'before')
            ? resolveParaIndex(doc, opt.match || opt.paraIndex)
            : opt.paraIndex
        if ((pos === 'before' || pos === 'after') && targetIdx) {
            try {
                const tr = doc.Paragraphs.Item(targetIdx).Range
                const pt = pos === 'before' ? Number(tr && tr.Start) : Number(tr && tr.End)
                if (pos === 'before') assertNotInsideToc(doc, pt, opt)
                else if (Number.isFinite(pt)) {
                    const prevEnd = Math.max(Number(tr && tr.Start) || 0, pt - 1)
                    assertNotInsideToc(doc, prevEnd, opt)
                }
            } catch (e) { if (e && e.code === 'EARGS' && e.insideToc) throw e }
        }
        if (opt.skipUndo !== true) pushWordUndo(`插入 ${lines.length} 段前自动快照`)
        const added = doc._insertParagraphs(lines, { position: pos, paraIndex: targetIdx, style: opt.style, level: opt.level })
        const afterCount = countParas(doc)
        const startPara = pos === 'start' ? 1
            : (pos === 'before' && targetIdx ? targetIdx
                : (pos === 'after' && targetIdx ? targetIdx + 1 : beforeCount + 1))
        const endPara = Math.min(afterCount, Math.max(startPara, startPara + added - 1))
        const shiftDelta = afterCount - beforeCount
        const shiftedAfterPara = (pos === 'end' || (pos === 'after' && targetIdx === beforeCount)) ? null : startPara
        return {
            inserted: true,
            doc: String(doc.Name || ''),
            paragraphsAdded: added,
            totalParagraphs: afterCount,
            insertedRange: { startPara, endPara },
            shiftDelta,
            shiftedAfterPara,
            neighbors: buildInsertNeighbors(doc, startPara, endPara, afterCount),
            insertedPreview: buildInsertedPreview(doc, startPara, endPara)
        }
    }

    const { rng, mode, targetIdx } = resolveAnchorRange(doc, opt)
    if (rng && Number.isFinite(Number(rng.Start))) {
        assertNotInsideToc(doc, Number(rng.Start), opt)
    }
    if (opt.skipUndo !== true) pushWordUndo(`插入 ${lines.length} 段前自动快照`)
    let chunk = lines.join('\r') + '\r'
    let replacingEmptyLast = false
    // 真机 WPS：文末（含对最后一段传 position:"after"）时：
    //  - 若末段非空，需先补 \r 分段且去掉尾部 \r，避免拼接或截掉末字；
    //  - 若末段本身为空，直接写入该空段且不加尾部 \r，否则会产生多余空段且 startPara 偏移 +1（把标题样式套到空段上）。
    if ((mode === 'end' || (mode === 'after' && targetIdx === beforeCount)) && beforeCount > 0) {
        try {
            const lastP = doc.Paragraphs.Item(beforeCount)
            const lastTxt = cleanWordText(lastP && lastP.Range ? lastP.Range.Text : '')
            if (lastTxt.trim()) {
                chunk = '\r' + lines.join('\r')
            } else {
                replacingEmptyLast = true
                chunk = lines.join('\r')
            }
        } catch { /* ignore */ }
    }
    if (replacingEmptyLast) {
        const lastP = doc.Paragraphs.Item(beforeCount)
        if (!setParagraphBodyText(doc, lastP, lines.join('\r'))) {
            if (typeof rng.InsertAfter === 'function') rng.InsertAfter(chunk)
            else rng.Text = chunk
        }
    } else if (mode === 'before' && typeof rng.InsertBefore === 'function') rng.InsertBefore(chunk)
    else if (typeof rng.InsertAfter === 'function') rng.InsertAfter(chunk)
    else rng.Text = chunk

    const afterCount = countParas(doc)
    let startPara = replacingEmptyLast ? beforeCount
        : (mode === 'start' ? 1
            : (mode === 'before' && targetIdx ? targetIdx
                : (mode === 'after' && targetIdx ? targetIdx + 1 : beforeCount + 1)))
    if (mode === 'selection' && !replacingEmptyLast && rng && Number.isFinite(Number(rng.Start))) {
        try {
            const targetPos = Number(rng.Start)
            for (let i = 1; i <= afterCount; i++) {
                const pr = doc.Paragraphs.Item(i).Range
                if (pr && targetPos >= Number(pr.Start) && targetPos <= Number(pr.End)) {
                    startPara = i
                    break
                }
            }
        } catch { /* fallback */ }
    }
    // 兜底对齐：WPS 不同版本的 Range.InsertAfter 边界行为略有差异，按首行文本在 ±1 邻域内校准真实起始段号
    const firstNeedle = lines[0].trim()
    if (firstNeedle && afterCount >= 1) {
        const matchesAt = (idx) => {
            if (idx < 1 || idx > afterCount) return false
            try { return cleanWordText(doc.Paragraphs.Item(idx).Range.Text).trim() === firstNeedle } catch { return false }
        }
        if (!matchesAt(startPara)) {
            if (matchesAt(startPara - 1)) startPara -= 1
            else if (matchesAt(startPara + 1)) startPara += 1
        }
    }
    const paragraphsAdded = Math.max(0, afterCount - beforeCount)
    const endPara = Math.min(afterCount, Math.max(startPara, startPara + lines.length - 1))
    let resetStrayHeading = false
    if (opt.style || opt.level !== undefined) {
        for (let i = startPara; i <= endPara; i++) {
            try { applyParagraphStyle(doc, doc.Paragraphs.Item(i), opt.style, opt.level !== undefined ? Number(opt.level) : 0) } catch { /* ignore */ }
        }
    } else if (replacingEmptyLast) {
        // 真机踩坑：复用末尾残留的空「标题 N」段时，未传 style/level 绝不可让插入的正文静默变成大纲标题！
        try {
            const pLast = doc.Paragraphs.Item(startPara)
            if (pLast && paraLevel(pLast) > 0) {
                applyParagraphStyle(doc, pLast, '正文', 0)
                resetStrayHeading = true
            }
        } catch { /* ignore */ }
    }
    const shiftDelta = afterCount - beforeCount
    const shiftedAfterPara = (mode === 'end' || (mode === 'after' && targetIdx === beforeCount)) ? null : startPara
    const insertedPreview = buildInsertedPreview(doc, startPara, endPara)
    const enteredOutline = !opt.level && insertedPreview.some((x) => x.level > 0)
    return {
        inserted: true,
        doc: String(doc.Name || ''),
        paragraphsAdded,
        ...(replacingEmptyLast ? { filledExistingEmptyLast: true } : {}),
        ...(resetStrayHeading ? { resetStrayHeadingStyle: true } : {}),
        totalParagraphs: afterCount,
        insertedRange: { startPara, endPara },
        shiftDelta,
        shiftedAfterPara,
        neighbors: buildInsertNeighbors(doc, startPara, endPara, afterCount),
        insertedPreview,
        ...(enteredOutline ? { outlineWarning: '新写入段落带有标题大纲级别（level>0），将会进入大纲与目录；若只想插正文请指定 style:"正文"。' } : {})
    }
}

/** 替换指定段落（1-based 或 match 锚点）正文（保留段落末尾 \r 标记防止误合并段）。 */
export function replaceParagraph(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const idx = resolveParaIndex(doc, opt.match !== undefined && opt.match !== '' ? opt.match : (opt.index !== undefined ? opt.index : opt.paraIndex))
    const nextText = String(opt.text ?? '')
    const p = doc.Paragraphs.Item(idx)
    const oldStyle = p && p.Style ? (typeof p.Style === 'string' ? p.Style : (p.Style.NameLocal || p.Style.Name || '')) : ''
    const oldText = cleanWordText(p && p.Range ? p.Range.Text : '')
    if (opt.skipUndo !== true) pushWordUndo(`替换第 P${idx} 段前自动快照`)
    setParagraphBodyText(doc, p, nextText)
    if (opt.preserveStyle !== false && oldStyle) {
        try { p.Style = oldStyle } catch { /* ignore */ }
    }
    return { replaced: true, doc: String(doc.Name || ''), index: idx, previousText: oldText, text: nextText }
}

/**
 * 按精确字符范围 [start, end] 替换文档文本（在修订模式下会自动产生修订记录）。
 * 参考 lc2panda/wps-skills `wps_word_replace_range`。
 */
export function replaceRange(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const start = Math.floor(Number(opt.start !== undefined ? opt.start : opt.startPos))
    const end = Math.floor(Number(opt.end !== undefined ? opt.end : opt.endPos))
    if (!Number.isFinite(start) || !Number.isFinite(end) || start < 0 || end < 0) {
        throw codedError('EARGS', 'replace_range 需要提供非负整数 start 与 end', { hint: '请先调用 find_positions 获取精确 [start, end]。' })
    }
    if (end < start) {
        throw codedError('EARGS', `replace_range 范围非法：start (${start}) 大于 end (${end})`, { hint: '请确保 0 <= start <= end。' })
    }
    if (opt.text === undefined || opt.text === null) {
        throw codedError('EARGS', 'replace_range 需要提供替换文本 text', { hint: '如要删除该范围，请显式传 text: ""。' })
    }
    const newText = String(opt.text)
    if (typeof doc.Range !== 'function') {
        throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持按字符偏移 doc.Range(start, end)')
    }
    const maxEnd = Number(doc.Content && doc.Content.End) || 0
    if (start > maxEnd || end > maxEnd) {
        throw codedError('EARGS', `replace_range 偏移 [${start}, ${end}] 超出文档长度 ${maxEnd}（为防止误删全文已拦截）`, {
            hint: `请先调用 find_positions 拿精确 [start, end]（合法区间 0..${maxEnd}）。`
        })
    }
    const clampedEnd = end
    const rng = doc.Range(start, clampedEnd)
    const originalText = cleanWordText(rng.Text)
    if (opt.expectedText !== undefined && originalText !== String(opt.expectedText)) {
        throw codedError('EARGS', `replace_range 原文校验不一致：预期「${opt.expectedText}」，实际为「${originalText}」，已放弃写入。`, {
            hint: '文档可能发生过增删导致字符偏移漂移，请重新调用 find_positions 获取最新 [start, end]。'
        })
    }
    if (opt.skipUndo !== true) pushWordUndo(`范围替换 [${start}-${clampedEnd}] 前自动快照`)
    rng.Text = newText
    return {
        replaced: true,
        doc: String(doc.Name || ''),
        startPos: start,
        endPos: clampedEnd,
        newEndPos: start + newText.length,
        originalText,
        newText
    }
}

/**
 * 全文查找替换文本（支持正则、全字匹配、区分大小写、范围限定 body/tables/all/selection、dryRun 预览与保留段内其他格式）。
 */
export function replaceDocText(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const findStr = String(opt.find !== undefined ? opt.find : (opt.findText !== undefined ? opt.findText : ''))
    if (!findStr) throw codedError('EARGS', 'replace_doc_text 需要提供 find 查找文本', { hint: '示例：replace_doc_text({ find: "旧词", replace: "新词", dryRun: true })。' })
    const repStr = String(opt.replace !== undefined ? opt.replace : (opt.replaceText !== undefined ? opt.replaceText : ''))
    const matchCase = !!opt.matchCase
    const matchWholeWord = !!opt.matchWholeWord
    const useRegex = !!opt.regex
    const replaceAll = opt.all !== false && opt.replaceAll !== false
    const scope = assertValidEnum(
        opt.scope === undefined || opt.scope === null || opt.scope === '' ? 'all' : opt.scope,
        ['all', 'body', 'tables', 'selection'],
        'scope'
    )

    let src
    if (useRegex) {
        src = findStr
    } else {
        const esc = escapeRegex(findStr)
        src = matchWholeWord ? `\\b${esc}\\b` : esc
    }
    let testRe
    let repRe
    try {
        testRe = new RegExp(src, 'g' + (matchCase ? '' : 'i'))
        repRe = new RegExp(src, (replaceAll ? 'g' : '') + (matchCase ? '' : 'i'))
    } catch (e) {
        throw codedError('EARGS', `无效的正则表达式：${e.message}`, {
            hint: '如要按字面文本替换（含括号/方括号/点号），请传 regex: false。'
        })
    }

    // 预检正则捕获组引用：防止 replace 里写了 \1 / $1 但 find 没加捕获括号，把字面 \1 写进正文破坏文档
    if (useRegex) {
        let captureCount = 0
        let inCharClass = false
        for (let i = 0; i < src.length; i++) {
            const ch = src[i]
            if (ch === '\\') { i++; continue }
            if (ch === '[') { inCharClass = true; continue }
            if (ch === ']') { inCharClass = false; continue }
            if (!inCharClass && ch === '(') {
                const next = src[i + 1]
                const next2 = src[i + 2]
                if (next !== '?') captureCount++
                else if (next2 === '<' && src[i + 3] !== '=' && src[i + 3] !== '!') captureCount++
            }
        }
        const badRefs = []
        const refCheckRe = /\\(\\|[1-9])|\$([$&`']|\d\d?)/g
        let rm
        while ((rm = refCheckRe.exec(repStr)) !== null) {
            if (rm[1] && rm[1] !== '\\') {
                const n = Number(rm[1])
                if (n > captureCount) badRefs.push(`\\${n}`)
            } else if (rm[2] && /^\d/.test(rm[2])) {
                const n = Number(rm[2])
                if (n >= 1 && n > captureCount) {
                    const n1 = Number(rm[2][0])
                    if (rm[2].length === 1 || n1 > captureCount) badRefs.push(`$${rm[2]}`)
                }
            }
        }
        if (badRefs.length) {
            throw codedError('EARGS',
                `正则替换引用了不存在的捕获组 ${[...new Set(badRefs)].join('、')}（find 模式只有 ${captureCount} 个捕获组），已拦截以免把字面标记写入文档。`,
                { hint: '请用圆括号 (...) 包住 find 中要保留的子串（例如 "^(（[一二三四五]）)" 配 "\\1"），或改用 regex: false。' })
        }
    }

    const dryRun = !!opt.dryRun
    let undoPushed = false
    const ensureUndo = () => {
        if (!dryRun && !undoPushed && opt.skipUndo !== true) {
            pushWordUndo(`全文替换「${findStr.slice(0, 20)}」前自动快照`)
            undoPushed = true
        }
    }

    // 统一展开正则反向引用：同时兼容 JS 的 $1/$&/$$/$<name> 与 Python/小模型常见的 \1..\9（保留 \\1 为字面 \1）
    const expandRegexRep = (match, repTemplate, fullStr) => {
        if (!useRegex) return repTemplate
        const tpl = String(repTemplate)
        return tpl.replace(/\\(\\|[1-9])|\$([$&`']|\d\d?|<([^>]+)>)/g, (tok, bs, key, groupName) => {
            if (bs) {
                if (bs === '\\') return '\\'
                const n = Number(bs)
                return (n >= 1 && n < match.length) ? (match[n] ?? '') : tok
            }
            if (key === '$') return '$'
            if (key === '&') return match[0]
            if (key === '`') return fullStr.slice(0, match.index)
            if (key === "'") return fullStr.slice(match.index + match[0].length)
            if (groupName) return (match.groups && match.groups[groupName] !== undefined) ? match.groups[groupName] : ''
            const n = Number(key)
            if (n >= 1 && n < match.length) return match[n] ?? ''
            if (key.length === 2) {
                const n1 = Number(key[0])
                if (n1 >= 1 && n1 < match.length) return (match[n1] ?? '') + key[1]
            }
            return tok
        })
    }

    let replaced = 0
    let matchedParagraphs = 0
    let matchedCells = 0
    const previews = []

    const doBody = scope === 'all' || scope === 'body' || scope === 'selection'
    const doTablesPlanned = scope === 'all' || scope === 'tables'
    const skippedCells = []
    if (doBody) {
        let selStart = -1
        let selEnd = -1
        if (scope === 'selection') {
            try {
                const a = typeof window !== 'undefined' ? window.Application : null
                const sel = a && a.Selection
                if (sel && Number.isFinite(Number(sel.Start))) {
                    selStart = Number(sel.Start)
                    selEnd = Number(sel.End != null ? sel.End : selStart)
                }
            } catch { /* ignore */ }
            if (selStart < 0 || selEnd <= selStart) {
                throw codedError('EARGS', 'scope="selection" 时当前没有选中文本', {
                    hint: '请先在文档中选中内容，或改用 scope:"all" / scope:"body" / scope:"tables"。'
                })
            }
        }

        const all = readAllParagraphs(doc)
        const hits = []
        for (const it of all) {
            if (it.inTable && (scope === 'body' || doTablesPlanned)) continue
            if (scope === 'selection' && selStart >= 0 && (it.end <= selStart || it.start >= selEnd)) continue
            testRe.lastIndex = 0
            let m
            let paraHit = 0
            while ((m = testRe.exec(it.text)) !== null) {
                if (m[0].length === 0) { testRe.lastIndex++; continue }
                const mapped = cleanRangeToRawRange(it, m.index, m[0].length)
                const absStart = mapped.start
                const absEnd = mapped.end
                if (scope === 'selection' && selStart >= 0 && (absStart < selStart || absEnd > selEnd)) continue
                paraHit++
                const replacement = expandRegexRep(m, repStr, it.text)
                hits.push({ paraIndex: it.index, start: absStart, end: absEnd, matched: m[0], replacement, context: it.text.slice(Math.max(0, m.index - 20), m.index + m[0].length + 20) })
                if (!replaceAll) break
            }
            if (paraHit > 0) {
                matchedParagraphs++
                if (!replaceAll) break
            }
        }

        if (dryRun) {
            replaced += hits.length
            for (const h of hits.slice(0, 12)) {
                previews.push({ paraIndex: h.paraIndex, before: h.matched, after: h.replacement, context: h.context })
            }
        } else if (hits.length) {
            ensureUndo()
            const canRange = typeof doc.Range === 'function'
            if (canRange) {
                // 倒序局部范围替换，先校验 Range 原文与预期 matched 一致再写入，彻底杜绝隐藏域代码引起的错位覆盖
                for (let i = hits.length - 1; i >= 0; i--) {
                    const h = hits[i]
                    const rng = doc.Range(h.start, h.end)
                    if (rng) {
                        const actual = cleanWordText(rng.Text)
                        if (actual === h.matched) {
                            rng.Text = h.replacement
                            replaced++
                        } else {
                            skippedCells.push({ paraIndex: h.paraIndex, reason: `offset_mismatch_skipped (expected "${h.matched.slice(0, 20)}", got "${actual.slice(0, 20)}")` })
                        }
                    }
                }
            } else {
                // 退回整段替换
                const touched = new Set(hits.map((h) => h.paraIndex))
                for (const idx of touched) {
                    const it = all[idx - 1]
                    const next = useRegex ? it.text.replace(repRe, (...args) => {
                        const lastArg = args[args.length - 1]
                        const hasGroupsObj = lastArg && typeof lastArg === 'object'
                        const tailCount = hasGroupsObj ? 3 : 2
                        const offset = args[args.length - tailCount]
                        const full = args[args.length - tailCount + 1]
                        const groups = hasGroupsObj ? lastArg : undefined
                        const matchObj = Object.assign(args.slice(0, args.length - tailCount), { index: offset, groups })
                        return expandRegexRep(matchObj, repStr, full)
                    }) : it.text.replace(repRe, () => repStr)
                    if (next !== it.text) {
                        replaceParagraph({ index: it.index, text: next, preserveStyle: true, skipUndo: true })
                    }
                }
                replaced += hits.length
            }
        }
    }

    const doTables = doTablesPlanned && (replaceAll || replaced === 0)
    if (doTables) {
        if (!dryRun && !undoPushed) {
            // 先检查是否有匹配再建快照；若后续写入，重新取 Cell 句柄避免快照过程中 COM 代理失效
            let hasTblMatch = false
            const tScan = countTables(doc)
            for (let t = 1; t <= tScan && !hasTblMatch; t++) {
                try {
                    const tbl = doc.Tables.Item(t)
                    const rn = Number(tbl && tbl.Rows && tbl.Rows.Count) || 0
                    const cn = Number(tbl && tbl.Columns && tbl.Columns.Count) || 0
                    for (let r = 1; r <= rn && !hasTblMatch; r++) {
                        for (let c = 1; c <= cn && !hasTblMatch; c++) {
                            try {
                                const txt = cleanWordText(tbl.Cell(r, c).Range.Text)
                                testRe.lastIndex = 0
                                if (testRe.test(txt)) hasTblMatch = true
                            } catch { /* merged cell skip */ }
                        }
                    }
                } catch { /* ignore */ }
            }
            if (hasTblMatch) ensureUndo()
        }
        const tCount = countTables(doc)
        for (let t = 1; t <= tCount; t++) {
            try {
                const tbl = doc.Tables.Item(t)
                const rn = Number(tbl && tbl.Rows && tbl.Rows.Count) || 0
                const cn = Number(tbl && tbl.Columns && tbl.Columns.Count) || 0
                for (let r = 1; r <= rn; r++) {
                    for (let c = 1; c <= cn; c++) {
                        try {
                            const cell = tbl.Cell(r, c)
                            const rawCellTxt = String((cell.Range && cell.Range.Text) ?? '')
                            const txt = cleanWordText(rawCellTxt)
                            testRe.lastIndex = 0
                            // 显式跳过零长度正则命中（如 x* / ^），防止把单元格每个字符间都塞入替换串
                            const cellHits = []
                            let cm
                            while ((cm = testRe.exec(txt)) !== null) {
                                if (cm[0].length === 0) { testRe.lastIndex++; continue }
                                cellHits.push({ idx: cm.index, len: cm[0].length, matched: cm[0], m: cm })
                                if (!replaceAll) break
                            }
                            if (!cellHits.length) continue
                            let next = txt
                            for (let hi = cellHits.length - 1; hi >= 0; hi--) {
                                const ch = cellHits[hi]
                                const repVal = useRegex
                                    ? expandRegexRep(Object.assign([...ch.m], { index: ch.idx, groups: ch.m.groups }), repStr, txt)
                                    : repStr
                                next = next.slice(0, ch.idx) + repVal + next.slice(ch.idx + ch.len)
                            }
                            if (next !== txt) {
                                if (dryRun) {
                                    previews.push({ tableIndex: t, row: r, col: c, before: cellHits[0].matched, after: repStr })
                                    matchedCells++
                                    replaced += cellHits.length
                                } else {
                                    let wrote = false
                                    let lastErr = ''
                                    try {
                                        cell.Range.Text = next
                                        wrote = cleanWordText(cell.Range.Text) === next
                                    } catch (e) { lastErr = e.message || String(e) }
                                    if (!wrote && typeof doc.Range === 'function') {
                                        try {
                                            const s = Number(cell.Range.Start)
                                            const eEnd = Number(cell.Range.End)
                                            const cellTrail = /\r\u0007$/.test(rawCellTxt) ? 2 : 1
                                            if (Number.isFinite(s) && Number.isFinite(eEnd) && eEnd >= s + cellTrail) {
                                                const sub = doc.Range(s, Math.max(s, eEnd - cellTrail))
                                                if (sub) {
                                                    sub.Text = next
                                                    wrote = cleanWordText(cell.Range.Text) === next
                                                }
                                            }
                                        } catch (e2) { lastErr = e2.message || lastErr }
                                    }
                                    if (wrote) {
                                        matchedCells++
                                        replaced += cellHits.length
                                    } else {
                                        skippedCells.push({ tableIndex: t, row: r, col: c, reason: lastErr || 'cell_write_no_effect' })
                                    }
                                }
                                if (!replaceAll) break
                            }
                        } catch { /* merged cell skip */ }
                    }
                    if (!replaceAll && replaced > 0) break
                }
            } catch { /* ignore */ }
            if (!replaceAll && replaced > 0) break
        }
    }

    return {
        doc: String(doc.Name || ''),
        find: findStr,
        replace: repStr,
        scope,
        regex: useRegex,
        matchWholeWord,
        dryRun,
        replaced,
        matchedParagraphs,
        ...(matchedCells ? { matchedCells } : {}),
        ...(skippedCells.length ? { skippedCells, warning: `${skippedCells.length} 处表内单元格未能改写（已列入 skippedCells），请改用 manage_word_table(write_cell) 核验。` } : {}),
        ...(dryRun ? { previews } : {})
    }
}

/** 删除段落（含依赖预警、字数降幅门禁、试运行预览及自动撤销快照）。 */
export function deleteParagraphs(opt = {}) {
    const doc = activeDoc()
    assertWritableDoc(doc)
    const { indices, all } = resolveTargetList(doc, opt, false)
    recordBaseline(doc, all)
    const desc = [...indices].sort((a, b) => b - a)

    const totalWords = countBodyWords(all)
    const targets = desc.map((idx) => all[idx - 1]).filter(Boolean)
    // 禁止用 delete_paragraphs 直接删原生表格单元格或行尾标记，防止 COM 抛错或把表格撕成半残状态
    const tableTargets = targets.filter((t) => t.inTable || t.isTableRowEnd)
    if (tableTargets.length) {
        const sampleIdx = tableTargets.slice(0, 6).map((t) => `P${t.index}`).join('、')
        throw codedError('EARGS',
            `delete_paragraphs 不能直接删除原生表格内的单元格或行尾标记段（命中 ${tableTargets.length} 段：${sampleIdx}）。`,
            {
                retryable: false,
                tableParaIndices: tableTargets.map((t) => t.index),
                hint: '删整张表请用 manage_word_table({ action: "delete", tableIndex: 1 })；删表格某行请用 manage_word_table({ action: "delete_row", tableIndex: 1, row: 2 })。'
            })
    }
    const deletedWords = targets.reduce((s, it) => s + countWordsInText(it.text), 0)
    const lossPct = totalWords > 0 ? Math.round((deletedWords * 100) / totalWords) : 0
    const nonEmptyCount = targets.filter((t) => t.text.trim()).length
    const headingTargets = targets.filter((t) => t.level > 0).map((t) => ({ index: t.index, level: t.level, text: t.text.trim().slice(0, 40) }))
    const pageBreakTargets = targets.filter((t) => t.hasPageBreak || /[\f\u000c]/.test(String(t.text || ''))).map((t) => t.index)
    const footnoteAnchorTargets = targets.filter((t) => {
        try { return /\u0002/.test(String((t.ref && t.ref.Range && t.ref.Range.Text) || '')) } catch { return false }
    }).map((t) => t.index)
    const commentAnchorTargets = []
    try {
        const cmCount = Number(doc.Comments && doc.Comments.Count) || 0
        if (cmCount > 0 && typeof doc.Comments.Item === 'function') {
            for (const t of targets) {
                const ps = Number(t.ref && t.ref.Range && t.ref.Range.Start)
                const pe = Number(t.ref && t.ref.Range && t.ref.Range.End)
                if (!Number.isFinite(ps) || !Number.isFinite(pe)) continue
                for (let ci = 1; ci <= cmCount; ci++) {
                    try {
                        const cm = doc.Comments.Item(ci)
                        const sc = cm && cm.Scope
                        const cs = Number(sc && sc.Start)
                        const ce = Number(sc && sc.End)
                        if (Number.isFinite(cs) && Number.isFinite(ce) && cs < pe && ce >= ps) {
                            commentAnchorTargets.push(t.index)
                            break
                        }
                    } catch { /* ignore */ }
                }
            }
        }
    } catch { /* ignore */ }

    let tocContentAffected = false
    let tocEmptyAdjacent = false
    const tc = countTocs(doc)
    if (tc > 0) {
        for (const t of targets) {
            const isEmpty = !t.text.trim()
            const pRng = t.ref && t.ref.Range
            const pStart = Number(pRng && pRng.Start)
            const pEnd = Number(pRng && pRng.End)
            let overlapsToc = false
            for (let k = 1; k <= tc; k++) {
                try {
                    const tr = doc.TablesOfContents.Item(k) && doc.TablesOfContents.Item(k).Range
                    const tStart = Number(tr && tr.Start)
                    const tEnd = Number(tr && tr.End)
                    if (Number.isFinite(pStart) && Number.isFinite(tStart) && tEnd > tStart && pStart < tEnd && pEnd > tStart) {
                        overlapsToc = true
                    }
                } catch { /* ignore */ }
            }
            if (/^目\s*录\s*$/.test(t.text.trim()) || (overlapsToc && !isEmpty)) {
                tocContentAffected = true
            } else if (overlapsToc && isEmpty) {
                tocEmptyAdjacent = true
            }
        }
    }
    const tocAffected = tocContentAffected || tocEmptyAdjacent

    const warnings = []
    if (tocContentAffected) warnings.push('待删除段落包含「目录」标题或目录域非空条目，删除后目录域可能受损')
    else if (tocEmptyAdjacent) warnings.push('待删除段落为紧邻/处于目录域内的 0 字空段；未触发高危拦截，删后若目录显示异常可调用 insert_toc({ action: "update_fields" })')
    if (headingTargets.length) warnings.push(`将删除 ${headingTargets.length} 个大纲标题（${headingTargets.map((h) => `P${h.index}:${h.text}`).join('、')}）`)
    if (pageBreakTargets.length) warnings.push(`待删除段落含 ${pageBreakTargets.length} 处手动分页符（P${pageBreakTargets.join('、P')}），删后将一并移除`)
    if (footnoteAnchorTargets.length) warnings.push(`待删除段落含脚注/尾注锚点（P${footnoteAnchorTargets.join('、P')}）：删段时 WPS 可能保留脚注对象并将 \\u0002 锚点漂移到相邻段，建议先 manage_notes({ action: "delete" })。`)
    if (commentAnchorTargets.length) warnings.push(`待删除段落包含批注锚点（P${commentAnchorTargets.join('、P')}）：删段可能影响关联批注，建议先 manage_comments({ action: "list" }) 确认。`)
    if (lossPct >= 15 && deletedWords >= 40) warnings.push(`将丢失约 ${deletedWords} 字（占当前文档 ${lossPct}%）`)

    const previews = targets.slice(0, 8).map((t) => ({ index: t.index, paraRef: t.paraRef, style: t.style, text: t.text.trim().slice(0, 50) }))
    if (opt.dryRun) {
        return {
            dryRun: true,
            doc: String(doc.Name || ''),
            wouldDelete: desc.length,
            deletedIndices: desc,
            deletedWords,
            lossPct,
            tocAffected,
            tocContentAffected,
            tocEmptyAdjacent,
            headingTargets,
            ...(pageBreakTargets.length ? { pageBreaksAffected: pageBreakTargets } : {}),
            ...(footnoteAnchorTargets.length ? { footnotesAffected: footnoteAnchorTargets } : {}),
            ...(commentAnchorTargets.length ? { commentsAffected: commentAnchorTargets } : {}),
            warnings,
            previews
        }
    }

    // 实测体验：删 1 段 0 字空行若仅因贴着目录域就被高危门禁拦住，理由「0 字，占比 0%，涉及目录域」自相矛盾且打断流程；
    // 只有删除「目录」标题或目录域内的非空条目才强制确认。
    const needsConfirm = (deletedWords >= 120 && lossPct >= 15) ||
        (nonEmptyCount >= 5 && lossPct >= 15) ||
        headingTargets.length >= 2 ||
        tocContentAffected
    if (needsConfirm && !opt.confirmDelete) {
        throw codedError('ECONFIRM_REQUIRED',
            `高危批量删除已拦截：拟删除 ${desc.length} 段（${deletedWords} 字，占比 ${lossPct}%` +
            `${tocContentAffected ? '，涉及目录标题或目录域正文' : ''}${headingTargets.length ? `，含 ${headingTargets.length} 个标题` : ''}）。`,
            {
                retryable: false,
                deletedWords,
                lossPct,
                tocAffected,
                tocContentAffected,
                tocEmptyAdjacent,
                headingTargets,
                warnings,
                previews,
                hint: '请先向用户确认，或传 confirmDelete: true 执行；误删可用 undo_doc 撤销。'
            })
    }

    if (opt.skipUndo !== true) pushWordUndo(`删除 ${desc.length} 段前自动快照`)
    let deleted = 0
    for (const i of desc) {
        const p = (all[i - 1] && all[i - 1].ref) || doc.Paragraphs.Item(i)
        if (p && p.Delete) p.Delete()
        else if (p && p.Range && p.Range.Delete) p.Range.Delete()
        deleted++
    }
    const afterAll = readAllParagraphs(doc)
    const afterWords = countBodyWords(afterAll)
    const base = _wordBaselines.get(docKey(doc))
    const baseDropPct = base && base.words >= 40 ? Math.max(0, Math.round(((base.words - afterWords) * 100) / base.words)) : 0
    let trackRevisionsActive = false
    try { trackRevisionsActive = !!doc.TrackRevisions } catch { trackRevisionsActive = false }
    // 真机踩坑：WPS 在 TrackRevisions=true 时，Paragraph.Delete() 不会立即把段落从列表移除，
    // 而是保留为“修订删除痕迹”；若模型继续读到该段落，会误以为删除失败并重复删。
    if (trackRevisionsActive) {
        warnings.push('当前处于修订模式（TrackRevisions=true），被删段落会暂留为修订删除痕迹而不会立即从段落列表消失；清理空行或假目录请先关闭修订模式或调用 track_changes(action:"accept_all")。')
    }
    const minDeleted = desc.length ? desc[desc.length - 1] : 1
    const actualRemoved = Math.max(0, all.length - afterAll.length)
    const shiftDelta = -actualRemoved
    const shiftedAfterPara = minDeleted <= afterAll.length ? minDeleted : null
    const fmtNeighbor = (it) => (it ? { index: it.index, style: it.style || '', text: it.text.trim().slice(0, 40) } : null)
    const neighbors = {
        before: minDeleted > 1 ? fmtNeighbor(afterAll[minDeleted - 2]) : null,
        after: minDeleted <= afterAll.length ? fmtNeighbor(afterAll[minDeleted - 1]) : null
    }
    return {
        deleted,
        ...(trackRevisionsActive ? { markedForDeletion: deleted, effectiveRemovedNow: actualRemoved } : {}),
        doc: String(doc.Name || ''),
        deletedIndices: desc,
        deletedWords,
        lossPct,
        totalParagraphs: afterAll.length,
        totalWords: afterWords,
        shiftDelta,
        shiftedAfterPara,
        neighbors,
        undoAvailable: true,
        ...(trackRevisionsActive ? { trackRevisionsActive: true } : {}),
        ...(pageBreakTargets.length ? { pageBreaksAffected: pageBreakTargets } : {}),
        ...(footnoteAnchorTargets.length ? { footnotesAffected: footnoteAnchorTargets } : {}),
        ...(commentAnchorTargets.length ? { commentsAffected: commentAnchorTargets } : {}),
        ...(warnings.length ? { warnings } : {}),
        ...(baseDropPct >= 15 ? { baselineDropWarning: `相比初始文档（${base.words} 字）已减少 ${baseDropPct}%，请核对是否误删正文，必要时调用 undo_doc 还原。` } : {})
    }
}

/** 插入标题段落（H1~H6）。 */
export function insertHeading(opt = {}) {
    const text = String(opt.text || '').trim()
    if (!text) throw codedError('EARGS', 'insert_heading 需要提供标题 text', { hint: '如要把已有段落升为标题，请改用 format_paragraphs({ match/paraIndex, headingLevel })。' })
    const lvl = Number.isFinite(Number(opt.level)) ? Math.min(6, Math.max(1, Math.floor(Number(opt.level)))) : 1
    const res = insertText({
        text,
        position: opt.position || ((opt.paraIndex !== undefined || opt.match) ? 'after' : 'end'),
        paraIndex: opt.paraIndex,
        match: opt.match,
        style: `标题 ${lvl}`,
        level: lvl,
        skipUndo: opt.skipUndo
    })
    let prevHeadingLevel = 0
    try {
        const doc = activeDoc()
        const beforeIdx = (res.insertedRange && res.insertedRange.startPara) ? res.insertedRange.startPara - 1 : 0
        for (let i = beforeIdx; i >= 1; i--) {
            const p = doc.Paragraphs.Item(i)
            const pl = paraLevel(p)
            if (pl > 0 && cleanWordText(p && p.Range ? p.Range.Text : '').trim()) {
                prevHeadingLevel = pl
                break
            }
        }
    } catch { /* ignore */ }
    const headingSkipWarning = (prevHeadingLevel > 0 && lvl > prevHeadingLevel + 1)
        ? `跳级标题警告：前一个标题为 H${prevHeadingLevel}，当前插入 H${lvl}（中间跳过 ${lvl - prevHeadingLevel - 1} 级，建议改为 H${prevHeadingLevel + 1} 或先补齐上级标题）。`
        : ''
    return {
        ...res,
        heading: text,
        level: lvl,
        ...(headingSkipWarning ? { previousHeadingLevel: prevHeadingLevel, headingSkipWarning } : {})
    }
}

/**
 * 智能填写 Word 模板字段（单条或批量），保留关键字与原格式。
 * 参考并扩展 lc2panda/wps-skills `wps_word_smart_fill_field`：
 *   - auto: 按 placeholder -> underline -> tableCell -> afterColon -> afterLabel 顺序自动判定
 *   - placeholder: 替换 {{k}} / {k} / 【k】 / [k] / <k> / <<k>>
 *   - underline: 替换关键字（及可选冒号）后的下划线 ___ 或 ＿
 *   - tableCell: 定位表格内标签单元格，填入右侧（或下方）单元格
 *   - afterColon: 在中文/英文冒号后写入（覆盖冒号后已有占位空白）
 *   - afterLabel: 在关键字标签后直接插入
 */
export function smartFillField(opt = {}) {
    const doc = activeDoc()
    const dryRun = !!opt.dryRun
    if (!dryRun) assertWritableDoc(doc)

    const items = Array.isArray(opt.fields) && opt.fields.length
        ? opt.fields
        : [{ keyword: opt.keyword, value: opt.value, fillMode: opt.fillMode || opt.fill_mode, occurrence: opt.occurrence, direction: opt.direction }]

    for (const it of items) {
        if (!it || !String(it.keyword || '').trim()) {
            throw codedError('EARGS', 'smart_fill_field 需要提供非空 keyword 关键字（或 fields 数组）', { hint: '示例：{ keyword: "甲方", value: "XX公司" } 或 { fields: [{ keyword, value }] }。' })
        }
        if (it.value === undefined || it.value === null) {
            throw codedError('EARGS', `smart_fill_field 字段「${it.keyword}」缺少 value 值`, { hint: '请为每个字段提供 value（可为空串 ""）。' })
        }
    }

    const highlightFilled = opt.highlightFilled !== undefined ? Number(opt.highlightFilled) || 7 : 0
    let undoPushed = false
    const ensureUndo = () => {
        if (!dryRun && !undoPushed && opt.skipUndo !== true) {
            pushWordUndo(`智能填写 ${items.length} 个模板字段前自动快照`)
            undoPushed = true
        }
    }

    const results = []
    let filledCount = 0

    const tryFillOne = (spec) => {
        const kw = String(spec.keyword).trim()
        const val = String(spec.value)
        const mode = assertValidEnum(
            spec.fillMode || spec.fill_mode || opt.fillMode || 'auto',
            ['auto', 'placeholder', 'underline', 'tablecell', 'table', 'aftercolon', 'colon', 'afterlabel', 'label'],
            'fillMode'
        )
        const allHits = (spec.occurrence || opt.occurrence) === 'all'
        const escKw = escapeRegex(kw)
        // 每个字段仅扫描一次文档段落（复用缓存），避免 auto 模式下连续 4 次无缓存 O(N^2) 全扫
        let fieldParas = null
        const getFieldParas = () => {
            if (!fieldParas) fieldParas = readAllParagraphs(doc, { allowCache: true })
            return fieldParas
        }

        const tryPlaceholder = () => {
            const re = new RegExp(`(?:\\{\\{\\s*${escKw}\\s*\\}\\}|\\{\\s*${escKw}\\s*\\}|【\\s*${escKw}\\s*】|\\[\\s*${escKw}\\s*\\]|<<\\s*${escKw}\\s*>>|<\\s*${escKw}\\s*>)`, 'g')
            const hits = []
            for (const p of getFieldParas()) {
                re.lastIndex = 0
                let m
                while ((m = re.exec(p.text)) !== null) {
                    const mapped = cleanRangeToRawRange(p, m.index, m[0].length)
                    hits.push({ paraIndex: p.index, start: mapped.start, end: mapped.end, matched: m[0] })
                    if (!allHits) break
                }
                if (!allHits && hits.length) break
            }
            if (!hits.length) {
                // Also check placeholder inside tables
                const tc = countTables(doc)
                for (let t = 1; t <= tc; t++) {
                    try {
                        const tbl = doc.Tables.Item(t)
                        const rn = Number(tbl.Rows.Count) || 0
                        const cn = Number(tbl.Columns.Count) || 0
                        for (let r = 1; r <= rn; r++) {
                            for (let c = 1; c <= cn; c++) {
                                try {
                                    const cell = tbl.Cell(r, c)
                                    const txt = cleanWordText(cell.Range.Text)
                                    re.lastIndex = 0
                                    if (re.test(txt)) {
                                        re.lastIndex = 0
                                        // 使用函数替换避免 $100 / $& / $' 被 String.replace 当作反向引用破坏字面值
                                        const next = allHits ? txt.replace(re, () => val) : txt.replace(new RegExp(re.source), () => val)
                                        if (!dryRun) { ensureUndo(); cell.Range.Text = next; invalidateWordDocCache() }
                                        return { filled: true, keyword: kw, value: val, fillMode: 'placeholder', location: `table ${t} (${r},${c})`, result: next }
                                    }
                                } catch { /* skip merged */ }
                            }
                        }
                    } catch { /* ignore */ }
                }
                return null
            }
            if (!dryRun) {
                ensureUndo()
                for (let i = hits.length - 1; i >= 0; i--) {
                    const h = hits[i]
                    const rng = doc.Range(h.start, h.end)
                    rng.Text = val
                    if (highlightFilled) { try { rng.HighlightColorIndex = highlightFilled } catch { /* ignore */ } }
                }
                invalidateWordDocCache()
            }
            return {
                filled: true,
                keyword: kw,
                value: val,
                fillMode: 'placeholder',
                count: hits.length,
                paraIndex: hits[0].paraIndex,
                matched: hits[0].matched
            }
        }

        const tryUnderline = () => {
            // 两阶段匹配：先精确关键字（甲方名称：____），若未命中再兼容常见短后缀标签（甲方 → 甲方名称：____ / 甲方（委托方）：____）
            const patterns = [
                new RegExp(`(${escKw}\\s*[:：]?\\s*)([_＿\\u00a0]{2,}|(?:[_＿]+(?:[ \\t\\u00a0]+[_＿]+)*))`, 'g'),
                new RegExp(`(${escKw}(?:[（(][^）)\\r\\n]{1,16}[）)]|[\\u4e00-\\u9fffA-Za-z]{1,8})\\s*[:：]\\s*)([_＿\\u00a0]{2,}|(?:[_＿]+(?:[ \\t\\u00a0]+[_＿]+)*))`, 'g')
            ]
            const hits = []
            const paras = getFieldParas()
            for (const re of patterns) {
                for (const p of paras) {
                    re.lastIndex = 0
                    let m
                    while ((m = re.exec(p.text)) !== null) {
                        const mapped = cleanRangeToRawRange(p, m.index + m[1].length, m[2].length)
                        hits.push({ paraIndex: p.index, start: mapped.start, end: mapped.end, matched: m[0] })
                        if (!allHits) break
                    }
                    if (!allHits && hits.length) break
                }
                if (hits.length) break
            }
            if (!hits.length) return null
            if (!dryRun) {
                ensureUndo()
                for (let i = hits.length - 1; i >= 0; i--) {
                    const h = hits[i]
                    const rng = doc.Range(h.start, h.end)
                    rng.Text = val
                    if (highlightFilled) { try { rng.HighlightColorIndex = highlightFilled } catch { /* ignore */ } }
                }
                invalidateWordDocCache()
            }
            return {
                filled: true,
                keyword: kw,
                value: val,
                fillMode: 'underline',
                count: hits.length,
                paraIndex: hits[0].paraIndex
            }
        }

        const tryTableCell = () => {
            const dir = String(spec.direction || 'right').toLowerCase()
            const tc = countTables(doc)
            for (let t = 1; t <= tc; t++) {
                try {
                    const tbl = doc.Tables.Item(t)
                    const rn = Number(tbl.Rows.Count) || 0
                    const cn = Number(tbl.Columns.Count) || 0
                    for (let r = 1; r <= rn; r++) {
                        for (let c = 1; c <= cn; c++) {
                            try {
                                const raw = cleanWordText(tbl.Cell(r, c).Range.Text)
                                const norm = raw.replace(/[\s:：]+/g, '')
                                if (norm === kw.replace(/[\s:：]+/g, '')) {
                                    const tr = dir === 'below' ? r + 1 : r
                                    const tcIdx = dir === 'below' ? c : c + 1
                                    if (tr <= rn && tcIdx <= cn) {
                                        const target = tbl.Cell(tr, tcIdx)
                                        const prev = cleanWordText(target.Range.Text)
                                        if (!dryRun) { ensureUndo(); target.Range.Text = val; invalidateWordDocCache() }
                                        return {
                                            filled: true,
                                            keyword: kw,
                                            value: val,
                                            fillMode: 'tableCell',
                                            tableIndex: t,
                                            labelCell: `(${r},${c})`,
                                            targetCell: `(${tr},${tcIdx})`,
                                            previous: prev
                                        }
                                    }
                                }
                            } catch { /* skip merged */ }
                        }
                    }
                } catch { /* ignore */ }
            }
            return null
        }

        const tryAfterColon = () => {
            const dummyTok = '(?:待填写|请填写|待补充|待定|XXXX?|xxxx?|\\{\\{[^}\\r\\n]{1,40}\\}\\}|\\{[^}\\r\\n]{1,40}\\}|【[^】\\r\\n]{1,40}】|<<[^>\\r\\n]{1,40}>>)'
            const patterns = [
                new RegExp(`(${escKw}\\s*[：:])([ \\t\\u00a0]*(?:${dummyTok})?)`, 'g'),
                new RegExp(`(${escKw}(?:[（(][^）)\\r\\n]{1,16}[）)]|[\\u4e00-\\u9fffA-Za-z]{1,8})\\s*[：:])([ \\t\\u00a0]*(?:${dummyTok})?)`, 'g')
            ]
            const dummyTailRe = new RegExp(`${dummyTok}$`)
            const hits = []
            const paras = getFieldParas()
            for (const re of patterns) {
                for (const p of paras) {
                    re.lastIndex = 0
                    let m
                    while ((m = re.exec(p.text)) !== null) {
                        const hasDummy = dummyTailRe.test(m[2])
                        const cleanStart = m.index + m[1].length + (hasDummy ? (m[2].length - m[2].trimStart().length) : m[2].length)
                        const cleanLen = hasDummy ? m[2].trimStart().length : 0
                        const mapped = cleanRangeToRawRange(p, cleanStart, cleanLen)
                        hits.push({ paraIndex: p.index, start: mapped.start, end: mapped.end })
                        if (!allHits) break
                    }
                    if (!allHits && hits.length) break
                }
                if (hits.length) break
            }
            if (!hits.length) return null
            if (!dryRun) {
                ensureUndo()
                for (let i = hits.length - 1; i >= 0; i--) {
                    const h = hits[i]
                    const rng = doc.Range(h.start, h.end)
                    rng.Text = val
                    if (highlightFilled) { try { rng.HighlightColorIndex = highlightFilled } catch { /* ignore */ } }
                }
                invalidateWordDocCache()
            }
            return {
                filled: true,
                keyword: kw,
                value: val,
                fillMode: 'afterColon',
                count: hits.length,
                paraIndex: hits[0].paraIndex
            }
        }

        const tryAfterLabel = () => {
            for (const p of getFieldParas()) {
                const pos = p.text.indexOf(kw)
                if (pos >= 0) {
                    const mapped = cleanRangeToRawRange(p, pos + kw.length, 0)
                    const at = mapped.start
                    if (!dryRun) {
                        ensureUndo()
                        const rng = doc.Range(at, at)
                        rng.Text = val
                        if (highlightFilled) { try { rng.HighlightColorIndex = highlightFilled } catch { /* ignore */ } }
                        invalidateWordDocCache()
                    }
                    return { filled: true, keyword: kw, value: val, fillMode: 'afterLabel', count: 1, paraIndex: p.index }
                }
            }
            return null
        }

        if (mode === 'placeholder') return tryPlaceholder()
        if (mode === 'underline') return tryUnderline()
        if (mode === 'tablecell' || mode === 'table') return tryTableCell()
        if (mode === 'aftercolon' || mode === 'colon') return tryAfterColon()
        if (mode === 'afterlabel' || mode === 'label') return tryAfterLabel()
        return tryPlaceholder() || tryUnderline() || tryTableCell() || tryAfterColon() || tryAfterLabel()
    }

    for (const spec of items) {
        const res = tryFillOne(spec)
        if (res) {
            filledCount++
            results.push(res)
        } else {
            results.push({ filled: false, keyword: String(spec.keyword).trim(), error: `未找到字段「${spec.keyword}」的匹配填写位` })
        }
    }

    if (items.length === 1 && !results[0].filled) {
        throw codedError('ENOENT', results[0].error, { hint: '可用 find_positions 先确认模板中的实际关键字文本，或指定 fillMode。' })
    }

    if (!dryRun && filledCount > 0) {
        const refreshed = readAllParagraphs(doc, { allowCache: false })
        for (const r of results) {
            if (r.filled && Number.isFinite(r.paraIndex)) {
                const p = refreshed[r.paraIndex - 1]
                if (p) {
                    r.paraRef = p.paraRef
                    r.updatedPreview = p.text.slice(0, 80)
                }
            }
        }
    }

    return {
        doc: String(doc.Name || ''),
        dryRun,
        total: items.length,
        filled: filledCount,
        missed: items.length - filledCount,
        results
    }
}

/**
 * 项目符号/编号/多级大纲列表管理（list / apply / remove）。
 */
export function manageLists(opt = {}) {
    const doc = activeDoc()
    const action = assertValidEnum(
        opt.action === undefined || opt.action === null || opt.action === '' ? 'list' : opt.action,
        ['list', 'apply', 'remove'],
        'action'
    )

    if (action === 'list') {
        const allParas = readAllParagraphs(doc)
        const runs = []
        let cur = null
        for (const it of allParas) {
            let lt = 0
            try { lt = Number(it.ref && it.ref.Range && it.ref.Range.ListFormat && it.ref.Range.ListFormat.ListType) || 0 } catch { lt = 0 }
            if (lt > 0) {
                const kind = lt === 2 ? 'bullet' : (lt === 4 ? 'outline' : 'number')
                if (cur && cur.kind === kind && cur.endPara === it.index - 1) {
                    cur.endPara = it.index
                    cur.count++
                } else {
                    cur = { kind, listTypeCode: lt, startPara: it.index, endPara: it.index, count: 1, sample: it.text.slice(0, 40) }
                    runs.push(cur)
                }
            } else {
                cur = null
            }
        }
        const listParagraphsCount = runs.reduce((s, r) => s + r.count, 0)
        return {
            doc: String(doc.Name || ''),
            paragraphsScanned: allParas.length,
            scannedSource: 'doc.Paragraphs.ListFormat',
            count: listParagraphsCount,
            countType: 'list_paragraph',
            listParagraphsCount,
            runs
        }
    }

    assertWritableDoc(doc)
    const lt = action === 'remove'
        ? 'none'
        : assertValidEnum(
            opt.listType === undefined || opt.listType === null || opt.listType === '' ? 'bullet' : opt.listType,
            ['bullet', 'number', 'ordered', 'outline', 'none'],
            'listType'
        )
    const { indices } = resolveTargetList(doc, opt, false)
    if (opt.skipUndo !== true) pushWordUndo(`列表操作（${action} ${indices.length} 段）前自动快照`)
    let affected = 0
    for (const i of indices) {
        const p = doc.Paragraphs.Item(i)
        const lf = p && p.Range && p.Range.ListFormat
        if (!lf) continue
        try {
            if (action === 'remove' || lt === 'none') lf.RemoveNumbers()
            else if (lt === 'number' || lt === 'ordered') lf.ApplyNumberDefault()
            else if (lt === 'outline') lf.ApplyOutlineNumberDefault()
            else lf.ApplyBulletDefault()
            affected++
        } catch { /* ignore */ }
    }
    const afterParas = readAllParagraphs(doc)
    let remainingListParagraphs = 0
    const autoNumberedHeadingsRemaining = []
    for (const it of afterParas) {
        let ltCode = 0
        try { ltCode = Number(it.ref && it.ref.Range && it.ref.Range.ListFormat && it.ref.Range.ListFormat.ListType) || 0 } catch { ltCode = 0 }
        if (ltCode > 0) {
            remainingListParagraphs++
            if (it.level > 0 && it.text.trim()) {
                autoNumberedHeadingsRemaining.push({ index: it.index, level: it.level, listTypeCode: ltCode, text: it.text.trim().slice(0, 40) })
            }
        }
    }
    const tocCount = countTocs(doc)
    const hint = (action === 'remove' && tocCount > 0 && autoNumberedHeadingsRemaining.length === 0)
        ? '已清除标题自动编号；如仅需刷新目录文本与页码，请只调一次 insert_toc({ action: "update_fields" })，无需移除或重建目录。'
        : ''
    return {
        doc: String(doc.Name || ''),
        action,
        listType: action === 'remove' ? 'none' : lt,
        affected,
        paragraphs: indices,
        remainingListParagraphs,
        autoNumberedHeadingsRemaining,
        ...(hint ? { hint } : {})
    }
}
