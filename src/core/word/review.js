/**
 * word/review.js —— 深度体检、中文校对引擎（带自动修复/批注）、修订模式 (Track Changes) 与批注协作
 */

import {
    activeDoc, assertValidEnum, assertWritableDoc, buildSections, cleanRangeToRawRange, cleanWordText, codedError, REF_TITLE_RE, TOC_STYLE_SKIP_RE, WORD_COUNT_NOTE,
    computeTextStats, countBodyWords, countBookmarkBreakdown, countBookmarks, countComments, countEndnotes, countFootnotes,
    countHyperlinkBreakdown, countHyperlinks, countInlineShapes, countListParagraphs, countManualPageBreaks, countParas, countRevisions, countSections, countTables, countTocs,
    countWordsInText, defineBudgetHint, docTotalChars, estimateDocPages, findReferencesRangeEnd, getUsableTextWidthCm, locateCommentAnchor, locateNoteAnchor, normMatchText, ptToCm, readAllParagraphs,
    readColWidthsCm, readPageSetupSummary, readTableChars, readTocAndFieldDetails, recordBaseline, resolveAnchorRange, resolveParaIndex,
    resolveTargetList, scanTableBlankCells
} from './base.js'
import { pushWordUndo } from './doc.js'

/* -------------------------------- 合法叠词白名单 -------------------------------- */
const VALID_REDUPLICATES = new Set([
    '谢谢', '看看', '慢慢', '常常', '往往', '刚刚', '悄悄', '轻轻', '哈哈', '呵呵', '嗯嗯',
    '等等', '人人', '天天', '年年', '月月', '日日', '周周', '各个', '处处', '时时', '家家',
    '步步', '层层', '点点', '条条', '项项', '面面', '种种', '户户', '行行', '样样', '次次',
    '爸爸', '妈妈', '哥哥', '姐姐', '弟弟', '妹妹', '爷爷', '奶奶', '叔叔', '阿姨', '宝宝',
    '娃娃', '大大', '小小', '多多', '少少', '长长', '短短', '高高', '低低', '快快', '早早',
    '晚晚', '好好', '试试', '想想', '说说', '听听', '走走', '跑跑', '写写', '读读', '查查',
    '问问', '算算', '聊聊', '歇歇', '做做', '练练', '学学', '数数', '隐隐', '纷纷', '源源',
    '井井', '津津', '孜孜', '洋洋', '堂堂', '飘飘', '浩浩', '稳稳', '紧紧', '牢牢', '远远',
    '深深', '静静', '默默', '渐渐', '泛泛', '遥遥', '匆匆', '欣欣', '勃勃', '历历', '寥寥',
    '滔滔', '款款', '娓娓', '念念', '侃侃', '熠熠', '皑皑', '皎皎', '郁郁', '茫茫', '漫漫',
    '拳拳', '殷殷', '切切', '盈盈', '盈溢', '明明', '亮亮', '红红', '白白', '黑黑', '绿绿',
    '蓝蓝', '黄黄', '胖胖', '瘦瘦', '美美', '甜甜', '苦苦', '辣辣', '冷冷', '热热', '暖暖',
    '一一', '偏偏', '恰恰', '稍稍', '略略', '微微', '满满', '重重', '句句', '字字', '声声',
    '阵阵', '片片', '丝丝', '缕缕', '滴滴', '环环', '批批', '代代', '届届', '岁岁', '节节',
    '关关', '团团', '圈圈', '圆圆', '方方', '厚厚', '薄薄', '宽宽', '窄窄', '浓浓', '清清',
    '页页', '章章', '朝朝', '暮暮', '夜夜', '辈辈',
    '迟迟', '个个', '久久', '每每', '件件', '笔笔', '份份', '辆辆', '座座', '栋栋',
    '排排', '组组', '位位'
])

/* -------------------------------- 精选高频错别字/易混词 -------------------------------- */
const TYPO_RULES = [
    { re: /截止目前/g, fix: '截至目前', type: '易混词', severity: 'error', confidence: 'high' },
    { re: /截至到/g, fix: '截至', type: '句式冗余', severity: 'error', confidence: 'high' },
    { re: /做为/g, fix: '作为', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /帐号/g, fix: '账号', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /帐户/g, fix: '账户', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /即然/g, fix: '既然', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /既使/g, fix: '即使', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /既将/g, fix: '即将', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /布署/g, fix: '部署', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /签定(合同|协议)/g, fix: '签订$1', type: '易混词', severity: 'error', confidence: 'high' },
    { re: /一愁莫展/g, fix: '一筹莫展', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /迫不急待/g, fix: '迫不及待', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /走头无路/g, fix: '走投无路', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /默守成规/g, fix: '墨守成规', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /再接再励/g, fix: '再接再厉', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /变本加励/g, fix: '变本加厉', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /名符其实/g, fix: '名副其实', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /悬梁刺骨/g, fix: '悬梁刺股', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /融汇贯通/g, fix: '融会贯通', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /滥芋充数/g, fix: '滥竽充数', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /出奇致胜/g, fix: '出奇制胜', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /针贬时弊/g, fix: '针砭时弊', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /倍受(关注|青睐|好评)/g, fix: '备受$1', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /蜂涌而至/g, fix: '蜂拥而至', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /震憾/g, fix: '震撼', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /幅射/g, fix: '辐射', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /急噪/g, fix: '急躁', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /松驰/g, fix: '松弛', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /必竟/g, fix: '毕竟', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /决对/g, fix: '绝对', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /另人/g, fix: '令人', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /具实/g, fix: '据实', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /按排/g, fix: '安排', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /报歉/g, fix: '抱歉', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /合谐/g, fix: '和谐', type: '错别字', severity: 'error', confidence: 'high' },
    { re: /登陆(系统|平台|账号|网站)/g, fix: '登录$1', type: '易混词', severity: 'error', confidence: 'high' },
    { re: /在次(?=[\u4e00-\u9fff，。！？；：、]|$)/g, fix: '再次', type: '在再混淆', severity: 'error', confidence: 'high' },
    { re: /在来(一[次遍个份碗瓶杯点]|过|找|看|谈|聊|吧|啊)/g, fix: '再来$1', type: '在再混淆', severity: 'error', confidence: 'high' },
    { re: /成份/g, fix: '成分', type: '错别字', severity: 'warning', confidence: 'medium' },
    { re: /定单/g, fix: '订单', type: '易混词', severity: 'warning', confidence: 'medium' },
    { re: /切忌不要/g, fix: '切忌', type: '句式冗余', severity: 'error', confidence: 'high' },
    { re: /的原因是因为/g, fix: '是因为', type: '句式冗余', severity: 'error', confidence: 'high' },
    { re: /的原因是由于/g, fix: '是由于', type: '句式冗余', severity: 'error', confidence: 'high' },
    { re: /目的是为了/g, fix: '是为了', type: '句式冗余', severity: 'error', confidence: 'high' },
    { re: /大约(左右|上下)/g, fix: '大约', type: '句式冗余', severity: 'error', confidence: 'high' },
    { re: /被(广大|众多)所/g, fix: '被', type: '句式冗余', severity: 'warning', confidence: 'medium' }
]

const COLLOQUIAL_RULES = [
    { re: /搞定|搞完|搞好/g, fix: '完成', type: '口语化', severity: 'info', confidence: 'medium' },
    { re: /弄好|弄完|弄出来/g, fix: '完成', type: '口语化', severity: 'info', confidence: 'medium' },
    { re: /去搞|去弄/g, fix: '处理', type: '口语化', severity: 'info', confidence: 'medium' },
    { re: /这样子/g, fix: '这样', type: '口语化', severity: 'info', confidence: 'medium' },
    { re: /那样子/g, fix: '那样', type: '口语化', severity: 'info', confidence: 'medium' },
    { re: /干啥/g, fix: '做什么', type: '口语化', severity: 'info', confidence: 'medium' },
    { re: /什么的/g, fix: '等', type: '口语化', severity: 'info', confidence: 'low' },
    { re: /好的吧/g, fix: '好的', type: '口语化', severity: 'info', confidence: 'low' },
    { re: /挺(好|大|多|快|高|长|难|重|重要|不错|合适)/g, fix: '很$1', type: '口语化', severity: 'info', confidence: 'low' }
]

const TOC_TITLE_RE = /^(?:目\s*录|contents|table\s+of\s+contents)\s*[：:]?\s*$/i
const PROOFREAD_TYPES = [
    '错别字', '易混词', '在再混淆', '的得混淆', '的地混淆',
    '句式冗余', '重复字符', '重复标点', '中英标点混用', '数字空格',
    '标点未配对', '口语化', '多余空格'
]

function scanTextForProofread(text, opt = {}) {
    const mode = String(opt.mode || 'standard').toLowerCase() // standard | formal | strict
    const inReferences = !!opt.inReferences
    const s = String(text || '')
    const issues = []
    const pushIssue = (offset, original, suggestion, type, severity, confidence, autoFixable = false) => {
        if (original === suggestion) return
        const ctxS = Math.max(0, offset - 10)
        const ctxE = Math.min(s.length, offset + original.length + 12)
        issues.push({
            offset,
            length: original.length,
            original,
            suggestion,
            type,
            severity,
            confidence,
            autoFixable,
            context: s.slice(ctxS, ctxE)
        })
    }

    // 1. 的/得/地 混淆
    const dedeRules = [
        { re: /(很|真|极|更|最|非)的(好|坏|快|慢|多|少|高|低|长|短|大|小|开心|高兴|努力)/g, type: '的得混淆', fix: (m) => m.replace('的', '得') },
        { re: /(做|搞|弄|写|说|画|跑|跳|走|看|听|吃|喝)的(太|很|非常|比较|极为|十分|挺|不错|很好)/g, type: '的得混淆', fix: (m) => m.replace('的', '得') },
        { re: /(笑|哭|叫|闹)的(合不拢嘴|不停|不亦乐乎|很|开心)/g, type: '的得混淆', fix: (m) => m.replace('的', '得') },
        { re: /(努力|飞快|慢慢|静静|默默|悄悄|使劲|不断|不停|大力|全力|迅速|认真)的(?=[\u4e00-\u9fff])/g, type: '的地混淆', fix: (m) => m.replace('的', '地') }
    ]
    for (const dr of dedeRules) {
        dr.re.lastIndex = 0
        let m
        while ((m = dr.re.exec(s)) !== null) {
            pushIssue(m.index, m[0], dr.fix(m[0]), dr.type, 'error', 'high', true)
        }
    }

    // 2. 高频错别字/易混词/句式冗余
    for (const r of TYPO_RULES) {
        r.re.lastIndex = 0
        let m
        while ((m = r.re.exec(s)) !== null) {
            const sug = m[0].replace(new RegExp(r.re.source), r.fix)
            pushIssue(m.index, m[0], sug, r.type, r.severity, r.confidence, r.confidence === 'high')
        }
    }

    // 3. 异常重复汉字（排除合法叠词与常见跨词边界重叠，如“不同同学”“无感感知”）
    const dupRe = /([\u4e00-\u9fff])\1/g
    let dm
    while ((dm = dupRe.exec(s)) !== null) {
        const pair = dm[0]
        if (VALID_REDUPLICATES.has(pair)) continue
        const beforeCh = dm.index > 0 ? s[dm.index - 1] : ''
        const afterCh = dm.index + 2 < s.length ? s[dm.index + 2] : ''
        // 跨词边界排除：不同/相同/共同 + 同学/同事/同时...；无感/有感/好感/情感/痛感/手感/质感... + 感知/感觉/感受/感情...
        // 真机踩坑：WPS 对「迟迟/个个」等叠词及跨词边界（「不同同学」「无感感知」）会误报为异常重复字；
        // 这里按白名单 + 前后字边界过滤，仅保留真正的误打重复字。
        if (pair === '同同' && /[不相共大小每各众新老某]/.test(beforeCh) && /[学事样时步行等志胞伴期类款一]/.test(afterCh)) continue
        if (pair === '感感' && /[无有好坏美快痛手情质口冷热超敏传多预实]/.test(beforeCh) && /[知觉受情动谢兴冒染慨观悟应召]/.test(afterCh)) continue
        pushIssue(dm.index, pair, dm[1], '重复字符', 'warning', 'medium', false)
    }

    // 4. 重复标点 / 异常省略号 / 破折号
    const puncRules = [
        { re: /([，。；：、！？])\1+/g, fix: (m) => m[0] },
        { re: /\.{3,}/g, fix: () => '……' },
        { re: /-{3,}/g, fix: () => '——' }
    ]
    for (const pr of puncRules) {
        pr.re.lastIndex = 0
        let m
        while ((m = pr.re.exec(s)) !== null) {
            pushIssue(m.index, m[0], pr.fix(m[0]), '重复标点', 'error', 'high', true)
        }
    }

    // 5. 中英文标点混用 & 数字异常空格（GB/T 7714 参考文献区强制使用半角标点，如「北京晚报, 2026-11-06」，必须跳过混用报错）
    const mixRe = /[\u4e00-\u9fff]([,.!?;:])(?=[\u4e00-\u9fff\s]|$)/g
    let mm
    const pMap = { ',': '，', '.': '。', '!': '！', '?': '？', ';': '；', ':': '：' }
    if (!inReferences) {
        while ((mm = mixRe.exec(s)) !== null) {
            const pCh = mm[1]
            if (pCh === '.') continue // 小数/缩写常见
            pushIssue(mm.index + 1, pCh, pMap[pCh], '中英标点混用', 'warning', 'high', true)
        }
    }
    const spNumRe = /(\d)\s+([,.;:!?%])/g
    while ((mm = spNumRe.exec(s)) !== null) {
        pushIssue(mm.index, mm[0], `${mm[1]}${mm[2]}`, '数字空格', 'warning', 'high', true)
    }

    // 6. 括号/引号/书名号未成对闭合检测
    const pairs = [['“', '”'], ['（', '）'], ['【', '】'], ['《', '》'], ['(', ')']]
    for (const [openCh, closeCh] of pairs) {
        let bal = 0
        let lastOpen = -1
        for (let i = 0; i < s.length; i++) {
            if (s[i] === openCh) { bal++; lastOpen = i }
            else if (s[i] === closeCh) {
                bal--
                if (bal < 0) {
                    pushIssue(i, closeCh, '', '标点未配对', 'warning', 'medium', false)
                    bal = 0
                }
            }
        }
        if (bal > 0 && lastOpen >= 0) {
            pushIssue(lastOpen, openCh, `${openCh}…${closeCh}`, '标点未配对', 'warning', 'medium', false)
        }
    }

    // 7. 口语化提示（formal/strict 模式启用）
    if (mode === 'formal' || mode === 'strict') {
        for (const cr of COLLOQUIAL_RULES) {
            cr.re.lastIndex = 0
            let m
            while ((m = cr.re.exec(s)) !== null) {
                if (mode === 'formal' && cr.confidence === 'low') continue
                const sug = m[0].replace(new RegExp(cr.re.source), cr.fix)
                pushIssue(m.index, m[0], sug, cr.type, cr.severity, cr.confidence, false)
            }
        }
    }

    // 8. 连续多余半角空格（strict 模式）
    if (mode === 'strict') {
        const multiSpRe = /[\u4e00-\u9fff] {2,}[\u4e00-\u9fff]/g
        while ((mm = multiSpRe.exec(s)) !== null) {
            pushIssue(mm.index, mm[0], mm[0].replace(/ {2,}/g, ''), '多余空格', 'info', 'high', true)
        }
    }

    return issues
}

/**
 * 本地零 API 中文校对引擎（参考并大幅扩展 lc2panda/wps-skills `wps_word_proofread_basic`）。
 * 支持 text 单段校验、全文/章节/段落范围扫描、autoFix 高置信度自动修复与 annotateAsComments 批注标记。
 */
export function proofreadDoc(opt = {}) {
    const mode = assertValidEnum(
        opt.mode === undefined || opt.mode === null || opt.mode === '' ? 'standard' : opt.mode,
        ['standard', 'formal', 'strict'],
        'mode'
    )
    if (opt.minConfidence !== undefined) {
        assertValidEnum(opt.minConfidence, ['high', 'medium', 'low'], 'minConfidence')
    }
    if (opt.text !== undefined) {
        const baseOffset = Number(opt.startOffset) || 0
        const found = scanTextForProofread(opt.text, { mode }).map((it, idx) => ({
            id: idx + 1,
            ...it,
            start: baseOffset + it.offset,
            end: baseOffset + it.offset + it.length
        }))
        return {
            mode,
            issueCount: found.length,
            issues: found
        }
    }

    const doc = activeDoc()
    if ((opt.autoFix || opt.annotateAsComments) && !opt.dryRun) assertWritableDoc(doc)
    const { indices, all } = resolveTargetList(doc, opt, true)
    const idxSet = new Set(indices)
    let refSectionIdx = -1
    for (const p of all) {
        if (REF_TITLE_RE.test(p.text.trim())) { refSectionIdx = p.index; break }
    }
    const refEndIdx = findReferencesRangeEnd(all, refSectionIdx)
    const issues = []
    let seq = 1
    let paragraphsScanned = 0
    let tocParagraphsSkipped = 0
    let tableParagraphsSkipped = 0
    let emptyParagraphsSkipped = 0
    let punctCheckExcludedReferences = 0
    for (const p of all) {
        if (!idxSet.has(p.index)) continue
        if (p.inTable) { tableParagraphsSkipped++; continue }
        if (!p.text || !p.text.trim()) { emptyParagraphsSkipped++; continue }
        // 跳过目录条目段落（避免与正文标题错字重复报错，或因制表符+页码尾数误触数字/空格规则）
        if (TOC_STYLE_SKIP_RE.test(String(p.style || '').trim())) { tocParagraphsSkipped++; continue }
        const inReferences = refSectionIdx > 0 && p.index > refSectionIdx && p.index < refEndIdx
        paragraphsScanned++
        if (inReferences) punctCheckExcludedReferences++
        const found = scanTextForProofread(p.text, { mode, inReferences })
        for (const f of found) {
            const mapped = cleanRangeToRawRange(p, f.offset, f.length)
            issues.push({
                id: seq++,
                paraIndex: p.index,
                start: mapped.start,
                end: mapped.end,
                ...f
            })
        }
    }

    const bySeverity = { error: 0, warning: 0, info: 0 }
    const byType = {}
    for (const t of PROOFREAD_TYPES) byType[t] = 0
    for (const it of issues) {
        bySeverity[it.severity] = (bySeverity[it.severity] || 0) + 1
        byType[it.type] = (byType[it.type] || 0) + 1
    }

    let fixedCount = 0
    let annotatedCount = 0
    const dryRun = !!opt.dryRun
    const modifiedParaIndices = new Set()

    if (opt.autoFix && issues.length) {
        const minConf = String(opt.minConfidence || 'high').toLowerCase()
        const confRank = { high: 3, medium: 2, low: 1 }
        const needRank = confRank[minConf] || 3
        const fixable = issues
            .filter((it) => it.autoFixable && (confRank[it.confidence] || 0) >= needRank)
            .sort((a, b) => b.start - a.start)
        // 去重叠（倒序检查，避免同一片段重复修复）
        const nonOverlap = []
        let lastStart = Infinity
        for (const f of fixable) {
            if (f.end <= lastStart) {
                nonOverlap.push(f)
                lastStart = f.start
            }
        }
        if (!dryRun && nonOverlap.length) {
            assertWritableDoc(doc)
            if (opt.skipUndo !== true) pushWordUndo(`自动校对修复 ${nonOverlap.length} 处前自动快照`)
            for (const f of nonOverlap) {
                const rng = doc.Range(f.start, f.end)
                if (rng) {
                    const actual = cleanWordText(rng.Text)
                    if (!f.original || actual === f.original) {
                        rng.Text = f.suggestion
                        fixedCount++
                        if (Number.isFinite(f.paraIndex)) modifiedParaIndices.add(f.paraIndex)
                    }
                }
            }
        } else {
            fixedCount = nonOverlap.length
        }
    }

    let updatedParagraphs = null
    let postFixParas = null
    if (!dryRun && modifiedParaIndices.size > 0) {
        postFixParas = readAllParagraphs(doc, { allowCache: false })
        updatedParagraphs = [...modifiedParaIndices]
            .sort((a, b) => a - b)
            .map((idx) => {
                const p = postFixParas[idx - 1]
                return p ? { index: p.index, paraRef: p.paraRef, preview: p.text.slice(0, 80) } : null
            })
            .filter(Boolean)
    }

    if (opt.annotateAsComments && !dryRun && issues.length && doc.Comments && typeof doc.Comments.Add === 'function') {
        assertWritableDoc(doc)
        // 若刚刚执行了 autoFix：先基于修复后最新段落扫描未自动修复的残余问题（精准偏移），
        // 再对已自动修复的段落补充「已自动修复」审阅批注（按修复后位置定位，绝不使用过时偏移）。
        const commentTasks = []
        if (fixedCount > 0) {
            const paraSource = postFixParas || readAllParagraphs(doc, { allowCache: false })
            const postRefIdx = paraSource.findIndex((x) => !x.inTable && REF_TITLE_RE.test(x.text.trim()))
            const postRefParaNo = postRefIdx >= 0 ? paraSource[postRefIdx].index : -1
            const postRefEnd = findReferencesRangeEnd(paraSource, postRefParaNo)
            for (const p of paraSource) {
                if (!idxSet.has(p.index)) continue
                if (p.inTable || !p.text || !p.text.trim()) continue
                if (TOC_STYLE_SKIP_RE.test(String(p.style || '').trim())) continue
                const inRef = postRefParaNo > 0 && p.index > postRefParaNo && p.index < postRefEnd
                for (const pi of scanTextForProofread(p.text, { mode, inReferences: inRef })) {
                    const mapped = cleanRangeToRawRange(p, pi.offset, pi.length)
                    commentTasks.push({
                        start: mapped.start,
                        end: mapped.end,
                        text: `[${pi.type}] 建议改为「${pi.suggestion || '删除/补全'}」（原：${pi.original}）`
                    })
                }
            }
            for (const idx of [...modifiedParaIndices].sort((a, b) => a - b)) {
                const p = paraSource[idx - 1]
                if (!p) continue
                const pIssues = issues.filter((x) => x.paraIndex === idx && x.autoFixable)
                const summary = pIssues.slice(0, 4).map((x) => `「${x.original}」→「${x.suggestion}」`).join('、')
                const mapped = cleanRangeToRawRange(p, 0, Math.min(p.text.length, 24))
                commentTasks.push({
                    start: mapped.start,
                    end: mapped.end,
                    text: `[已自动校对修复] ${summary || `已修复 ${pIssues.length} 处`}`
                })
            }
        } else {
            for (const it of issues) {
                commentTasks.push({
                    start: it.start,
                    end: it.end,
                    text: `[${it.type}] 建议改为「${it.suggestion || '删除/补全'}」（原：${it.original}）`
                })
            }
        }
        const maxComments = Math.min(30, commentTasks.length)
        for (let i = 0; i < maxComments; i++) {
            const task = commentTasks[i]
            try {
                const rng = doc.Range(task.start, task.end)
                doc.Comments.Add(rng, task.text)
                annotatedCount++
            } catch { /* ignore */ }
        }
    }

    return {
        doc: String(doc.Name || ''),
        mode,
        modeNote: 'standard 检出错别字/的得地/标点/句式冗余；formal 额外启用口语化（medium+）；strict 再启用 low 口语化与多余半角空格。',
        minConfidence: opt.autoFix ? String(opt.minConfidence || 'high').toLowerCase() : (opt.minConfidence ? String(opt.minConfidence).toLowerCase() : 'all'),
        minConfidenceNote: '只读/dryRun 返回全部置信度问题（minConfidence 仅在 autoFix:true 时过滤待修项）；与 audit_doc（proofreadMinConfidence:"high"）对照请只筛选 confidence:"high"。',
        dryRun,
        estimatedPages: estimateDocPages(doc, all),
        issueCount: issues.length,
        bySeverity,
        byType,
        paragraphsScanned,
        tocParagraphsSkipped,
        tableParagraphsSkipped,
        emptyParagraphsSkipped,
        otherExcludedParagraphs: 0,
        punctCheckExcludedReferences,
        ...(opt.autoFix ? { fixedCount } : {}),
        ...(updatedParagraphs && updatedParagraphs.length ? { updatedParagraphs, paraRefNote: '正文修复后上述段落的 paraRef 已更新，后续批注/改段请直接用 updatedParagraphs[].paraRef 或 index。' } : {}),
        ...(opt.annotateAsComments ? { annotatedCount } : {}),
        issues: issues.slice(0, 100),
        truncated: issues.length > 100
    }
}

/**
 * 修订模式（Track Changes）管理：
 *   status | enable | disable | list | accept | reject | accept_all | reject_all
 */
export function trackChanges(opt = {}) {
    const doc = activeDoc()
    const action = String(opt.action || 'status').toLowerCase()

    if (action === 'status') {
        let active = false
        try { active = !!doc.TrackRevisions } catch { active = false }
        return {
            doc: String(doc.Name || ''),
            trackRevisions: active,
            revisionsCount: countRevisions(doc)
        }
    }

    if (action === 'list') {
        const revs = doc.Revisions
        const list = []
        const n = countRevisions(doc)
        const typeLabel = (t) => (t === 1 ? 'insert' : (t === 2 ? 'delete' : (t === 3 ? 'format' : `type_${t}`)))
        for (let i = 1; i <= n; i++) {
            const r = revs.Item(i)
            if (!r) continue
            list.push({
                index: i,
                type: typeLabel(Number(r.Type)),
                author: String(r.Author || ''),
                date: String(r.Date || ''),
                start: r.Range ? Number(r.Range.Start) : 0,
                end: r.Range ? Number(r.Range.End) : 0,
                text: r.Range ? cleanWordText(r.Range.Text).slice(0, 120) : ''
            })
        }
        return {
            doc: String(doc.Name || ''),
            trackRevisions: !!doc.TrackRevisions,
            count: list.length,
            revisions: list
        }
    }

    assertWritableDoc(doc)

    if (action === 'enable' || action === 'disable') {
        const next = action === 'enable'
        try { doc.TrackRevisions = next } catch { throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持切换 TrackRevisions 修订模式', { hint: '可改用 manage_comments 添加批注记录修改建议。' }) }
        return {
            doc: String(doc.Name || ''),
            trackRevisions: !!doc.TrackRevisions,
            active: !!doc.TrackRevisions,
            message: next ? '已开启修订模式，后续修改将被跟踪记录' : '已关闭修订模式'
        }
    }

    if (action === 'accept' || action === 'reject') {
        const idx = Math.floor(Number(opt.index))
        const n = countRevisions(doc)
        if (!Number.isFinite(idx) || idx < 1 || idx > n) {
            throw codedError('EARGS', `无效修订序号 index=${opt.index}（共 ${n} 条修订）`, {
                hint: n > 0 ? `请先调 track_changes({ action: "list" }) 查看序号，传 1..${n}。` : '当前文档没有任何修订记录。'
            })
        }
        if (action === 'reject' && opt.skipUndo !== true) pushWordUndo(`拒绝第 ${idx} 条修订前自动快照`)
        const rev = doc.Revisions.Item(idx)
        if (action === 'accept') rev.Accept()
        else rev.Reject()
        return { [action === 'accept' ? 'accepted' : 'rejected']: true, index: idx, remainingRevisions: countRevisions(doc) }
    }

    if (action === 'accept_all' || action === 'reject_all') {
        const n = countRevisions(doc)
        const paragraphsBefore = countParas(doc)
        const byType = { insert: 0, delete: 0, other: 0 }
        for (let i = 1; i <= n; i++) {
            try {
                const rv = doc.Revisions.Item(i)
                const rt = Number(rv && rv.Type)
                if (rt === 1) byType.insert++
                else if (rt === 2) byType.delete++
                else byType.other++
            } catch { byType.other++ }
        }
        if (action === 'reject_all' && n > 0 && opt.skipUndo !== true) pushWordUndo(`拒绝全部 ${n} 条修订前自动快照`)
        if (action === 'accept_all') {
            if (typeof doc.AcceptAllRevisions === 'function') doc.AcceptAllRevisions()
            else { for (let i = n; i >= 1; i--) doc.Revisions.Item(i).Accept() }
        } else {
            if (typeof doc.RejectAllRevisions === 'function') doc.RejectAllRevisions()
            else { for (let i = n; i >= 1; i--) doc.Revisions.Item(i).Reject() }
        }
        const paragraphsAfter = countParas(doc)
        return {
            [action === 'accept_all' ? 'acceptedAll' : 'rejectedAll']: true,
            count: n,
            revisionsByType: byType,
            paragraphsBefore,
            paragraphsAfter,
            paragraphsDelta: paragraphsAfter - paragraphsBefore,
            remainingRevisions: countRevisions(doc)
        }
    }

    throw codedError('EARGS', `track_changes 不支持的 action="${opt.action}"`, {
        hint: '可选 status / enable / disable / list / accept / reject / accept_all / reject_all'
    })
}

/**
 * 批注协作管理（list / add / reply / resolve / delete / delete_all）。
 */
export function manageComments(opt = {}) {
    const doc = activeDoc()
    const col = doc.Comments
    if (!col) throw codedError('EUNSUPPORTED', '当前 Word 宿主不支持 Comments 批注接口', { hint: '可在正文旁另起段落标注审阅意见，或检查 WPS 版本。' })
    const action = String(opt.action || 'list').toLowerCase()
    const n = countComments(doc)

    if (action === 'list') {
        const list = []
        const paras = readAllParagraphs(doc, { allowCache: true })
        let refSectionIdx = -1
        for (const p of paras) {
            if (REF_TITLE_RE.test(String(p.text || '').trim())) { refSectionIdx = p.index; break }
        }
        const refEndIdx = findReferencesRangeEnd(paras, refSectionIdx)
        let driftedInRef = 0
        for (let i = 1; i <= n; i++) {
            const c = col.Item(i)
            if (!c) continue
            const replies = []
            try {
                const rc = c.Replies && Number(c.Replies.Count) || 0
                for (let j = 1; j <= rc; j++) {
                    const rp = c.Replies.Item(j)
                    if (rp) replies.push({ author: String(rp.Author || ''), text: cleanWordText(rp.Text != null ? rp.Text : ((rp.Range && rp.Range.Text) || '')) })
                }
            } catch { /* ignore */ }
            const anchor = locateCommentAnchor(c, paras, refSectionIdx, refEndIdx)
            if (anchor && anchor.anchorInReferences) driftedInRef++
            const rawTarget = c.Scope ? cleanWordText(c.Scope.Text).replace(/\u0002/g, '') : ''
            const targetLimit = 80
            const rawDate = c.Date
            const isoDate = (() => {
                if (rawDate === undefined || rawDate === null || rawDate === '') return ''
                const d = rawDate instanceof Date ? rawDate : new Date(rawDate)
                return Number.isFinite(d.getTime()) ? d.toISOString() : String(rawDate)
            })()
            list.push({
                index: i,
                author: String(c.Author || ''),
                date: isoDate,
                resolved: !!c.Done,
                text: c.Range ? cleanWordText(c.Range.Text) : '',
                targetPreview: rawTarget.slice(0, targetLimit),
                ...(rawTarget.length > targetLimit ? { targetPreviewTruncated: true, targetFullLength: rawTarget.length } : {}),
                ...(anchor ? {
                    anchorParaIndex: anchor.anchorParaIndex,
                    anchorParaRef: anchor.anchorParaRef,
                    anchorInTable: anchor.anchorInTable,
                    anchorInReferences: anchor.anchorInReferences,
                    ...(anchor.anchorInReferences ? { possibleOrphanAnchor: true } : {})
                } : {}),
                ...(replies.length ? { replies } : {})
            })
        }
        return {
            doc: String(doc.Name || ''),
            itemsScanned: n,
            paragraphsScanned: paras.length,
            scannedSource: 'doc.Comments',
            scannedCountNote: 'itemsScanned 为 doc.Comments 集合原始条目数；paragraphsScanned 为用于定位 anchorParaIndex/anchorParaRef 而扫描的 doc.Paragraphs 段数。',
            count: list.length,
            totalCommentsCount: list.length,
            ...(driftedInRef ? { warning: `检测到 ${driftedInRef} 条批注锚点位于「参考文献」章节内（可能是删段后批注范围漂移至此），请确认是否需 manage_comments({ action: "delete" })。` } : {}),
            comments: list
        }
    }

    assertWritableDoc(doc)

    if (action === 'add') {
        const text = String(opt.text || '').trim()
        if (!text) throw codedError('EARGS', 'manage_comments(add) 需要提供批注文本 text', { hint: '示例：{ action: "add", match: "某段关键词", text: "建议补充数据来源" }。' })
        let rng
        if (opt.start !== undefined && opt.end !== undefined) {
            rng = doc.Range(Number(opt.start), Number(opt.end))
        } else if (opt.match || opt.paraIndex !== undefined) {
            const idx = resolveParaIndex(doc, opt.match || opt.paraIndex)
            const pr = doc.Paragraphs.Item(idx).Range
            rng = doc.Range(pr.Start, Math.max(pr.Start, pr.End - 1))
        } else {
            rng = resolveAnchorRange(doc, { position: 'selection' }).rng
        }
        const cm = col.Add(rng, text)
        if (opt.author && cm) { try { cm.Author = String(opt.author) } catch { /* ignore */ } }
        return { added: true, text, count: countComments(doc) }
    }

    if (action === 'reply') {
        const idx = Math.floor(Number(opt.index))
        if (!Number.isFinite(idx) || idx < 1 || idx > n) {
            throw codedError('EARGS', `无效批注序号 index=${opt.index}（共 ${n} 条）`, {
                hint: n > 0 ? `请先调 manage_comments({ action: "list" }) 查看序号，传 1..${n}。` : '当前文档没有任何批注。'
            })
        }
        const replyText = String(opt.text || '').trim()
        if (!replyText) throw codedError('EARGS', 'reply 需要提供回复文本 text', { hint: '示例：{ action: "reply", index: 1, text: "已修改" }。' })
        const cm = col.Item(idx)
        // 真机踩坑：部分 WPS 版本调 cm.Replies.Add(...) 不抛错却静默无效，
        // 必须校验 Replies.Count 是否真的增加；未增加则回退为在原批注后追加 `\n[回复] ...`。
        let repliedViaApi = false
        if (cm.Replies && typeof cm.Replies.Add === 'function') {
            const beforeReplies = Number(cm.Replies.Count) || 0
            try { cm.Replies.Add(cm.Range || cm.Scope, replyText) } catch { /* fallback */ }
            if ((Number(cm.Replies.Count) || 0) > beforeReplies) repliedViaApi = true
            if (!repliedViaApi) {
                try { cm.Replies.Add(replyText) } catch { /* fallback */ }
                if ((Number(cm.Replies.Count) || 0) > beforeReplies) repliedViaApi = true
            }
        }
        if (!repliedViaApi) {
            cm.Range.Text = `${cleanWordText(cm.Range.Text)}\n[回复] ${replyText}`
        }
        return { replied: true, index: idx, text: replyText, viaRepliesApi: repliedViaApi }
    }

    if (action === 'resolve') {
        const idx = Math.floor(Number(opt.index))
        if (!Number.isFinite(idx) || idx < 1 || idx > n) {
            throw codedError('EARGS', `无效批注序号 index=${opt.index}（共 ${n} 条）`, {
                hint: n > 0 ? `请先调 manage_comments({ action: "list" }) 查看序号，传 1..${n}。` : '当前文档没有任何批注。'
            })
        }
        const cm = col.Item(idx)
        cm.Done = opt.resolved !== false
        return { resolved: !!cm.Done, index: idx }
    }

    if (action === 'delete') {
        const idx = Math.floor(Number(opt.index))
        if (!Number.isFinite(idx) || idx < 1 || idx > n) {
            throw codedError('EARGS', `无效批注序号 index=${opt.index}（共 ${n} 条）`, {
                hint: n > 0 ? `请先调 manage_comments({ action: "list" }) 查看序号，传 1..${n}。` : '当前文档没有任何批注。'
            })
        }
        col.Item(idx).Delete()
        return { deleted: true, index: idx, remainingComments: countComments(doc) }
    }

    if (action === 'delete_all') {
        let removed = 0
        for (let i = n; i >= 1; i--) {
            col.Item(i).Delete()
            removed++
        }
        return { deletedAll: true, removed, remainingComments: countComments(doc) }
    }

    throw codedError('EARGS', `manage_comments 不支持的 action="${opt.action}"`, {
        hint: '可选 list / add / reply / resolve / delete / delete_all'
    })
}

/**
 * 深度体检：格式合规 + 内容保真 + 对象统计 + 页面设置 + 快速校对摘要。
 */
export function auditDoc() {
    const doc = activeDoc()
    const items = readAllParagraphs(doc, { allowCache: true })
    const baseline = recordBaseline(doc, items)
    const tocCount = countTocs(doc)
    const emptyRuns = []
    const headingSkips = []
    const straySpaces = []
    const dirtyStyles = []
    const overlongHeadings = []
    const stylesSummary = {}

    let emptyStart = -1
    let lastLevel = 0
    let headingCount = 0
    let refSectionIdx = -1
    let tocTitleIdx = -1

    for (const it of items) {
        const st = it.style || '默认'
        stylesSummary[st] = (stylesSummary[st] || 0) + 1

        // 跳过表格单元格与纯手动分页符段，避免把空单元格/相邻分页符误拼成「连续空段」
        if (it.inTable || (it.hasPageBreak && !it.text.trim())) {
            if (emptyStart > 0 && it.index - emptyStart >= 2) {
                emptyRuns.push({ startPara: emptyStart, endPara: it.index - 1, count: it.index - emptyStart })
            }
            emptyStart = -1
            continue
        }
        const trimmed = it.text.trim()
        if (!trimmed) {
            if (emptyStart < 0) emptyStart = it.index
            continue
        }
        if (emptyStart > 0 && it.index - emptyStart >= 2) {
            emptyRuns.push({ startPara: emptyStart, endPara: it.index - 1, count: it.index - emptyStart })
        }
        emptyStart = -1

        if (it.text !== trimmed && /^\s{2,}|\s{2,}$/.test(it.text)) {
            straySpaces.push({ index: it.index, preview: it.text.slice(0, 40) })
        }
        if (/网站|web|html|preformatted|normal\s*\(/i.test(st)) {
            dirtyStyles.push({ index: it.index, style: st, preview: trimmed.slice(0, 40) })
        }
        // 兼容尾部中英文冒号（如「参考文献：」「目录：」），避免标题带标点导致漏识参考文献区并误报悬空引用
        if (REF_TITLE_RE.test(trimmed)) refSectionIdx = it.index
        if (TOC_TITLE_RE.test(trimmed) && tocTitleIdx < 0) tocTitleIdx = it.index

        if (it.level > 0) {
            headingCount++
            if (trimmed.length > 65 || (trimmed.length > 40 && /[。！？]$/.test(trimmed))) {
                overlongHeadings.push({ index: it.index, level: it.level, chars: trimmed.length, preview: trimmed.slice(0, 40) })
            }
            if (lastLevel > 0 && it.level - lastLevel > 1) {
                headingSkips.push({ index: it.index, fromLevel: lastLevel, toLevel: it.level, text: trimmed.slice(0, 40) })
            }
            lastLevel = it.level
        }
    }
    if (emptyStart > 0 && items.length - emptyStart + 1 >= 2) {
        emptyRuns.push({ startPara: emptyStart, endPara: items.length, count: items.length - emptyStart + 1 })
    }

    const sections = buildSections(items)
    const emptyHeadings = sections
        .filter((s) => s.directBodyCount === 0 && !s.hasChildHeading && !/^目\s*录$/.test(s.headingText))
        .map((s) => ({ index: s.headingIndex, level: s.level, heading: s.headingText }))

    let pageSetupSummary = null
    try {
        const ps = (doc.Sections && doc.Sections.Item(1) && doc.Sections.Item(1).PageSetup) || doc.PageSetup
        pageSetupSummary = readPageSetupSummary(ps)
    } catch { /* ignore */ }

    const tableChars = readTableChars(doc)
    const tblIssues = []
    const tableWidthOverflows = []
    const tCount = countTables(doc)
    for (let t = 1; t <= tCount; t++) {
        try {
            const tbl = doc.Tables.Item(t)
            const bs = scanTableBlankCells(tbl)
            if (bs.blankCells > 0 || bs.mergedCellsSkipped > 0) {
                tblIssues.push({
                    tableIndex: t,
                    rows: bs.rows,
                    cols: bs.cols,
                    blankCells: bs.blankCells,
                    ...(bs.blankCellCoords.length ? { blankCellCoords: bs.blankCellCoords } : {}),
                    ...(bs.blankCellCoordsTruncated ? { blankCellCoordsTruncated: true } : {}),
                    ...(bs.mergedCellsSkipped ? { mergedCellsSkipped: bs.mergedCellsSkipped } : {})
                })
            }
            let tblUsableCm = getUsableTextWidthCm(pageSetupSummary)
            try {
                const tblSecPs = tbl.Range && tbl.Range.Sections && tbl.Range.Sections.Item && tbl.Range.Sections.Item(1) && tbl.Range.Sections.Item(1).PageSetup
                const secUsable = getUsableTextWidthCm(tblSecPs)
                if (Number.isFinite(secUsable)) tblUsableCm = secUsable
            } catch { /* fallback to section 1 */ }
            const colWidthsCm = readColWidthsCm(tbl)
            if (Number.isFinite(tblUsableCm) && colWidthsCm.length > 0 && colWidthsCm.every((w) => Number.isFinite(w) && w > 0)) {
                const totalWidthCm = Math.round(colWidthsCm.reduce((a, b) => a + b, 0) * 100) / 100
                if (totalWidthCm > tblUsableCm + 0.05) {
                    tableWidthOverflows.push({
                        tableIndex: t,
                        colWidthsCm,
                        totalWidthCm,
                        usableWidthCm: tblUsableCm,
                        overflowCm: Math.round((totalWidthCm - tblUsableCm) * 100) / 100
                    })
                }
            }
        } catch { /* ignore */ }
    }

    const estimatedPages = estimateDocPages(doc, items, tableChars)

    const fakeTocSet = new Set()
    const staleTocPageNumbers = []
    if (tocCount === 0) {
        const tocPageTailRe = /(?:\t|\.{2,}|…+|→|\s{2,})\s*(\d+)\s*$/
        const tocTitleRe = /^(?:目\s*录|contents|table\s+of\s+contents)\s*$/i
        // A. 样式识别：目录域丢失后残留的 "目录 1" / "目录 2" / "TOC 1" 静态段落（即便无“目录”标题行或超过15行）
        for (const p of items) {
            const trimmed = p.text.trim()
            if (!trimmed || tocTitleRe.test(trimmed)) continue
            const st = String(p.style || '').trim()
            if (/^(?:目录标题|toc\s*heading)$/i.test(st)) continue
            const isNumberedTocStyle = /^(?:目录|toc)\s*[1-9]\d*$/i.test(st)
            const isPlainTocStyleWithPage = /^(?:目录|toc)$/i.test(st) && tocPageTailRe.test(trimmed)
            if (isNumberedTocStyle || isPlainTocStyleWithPage) {
                fakeTocSet.add(p.index)
            }
        }
        // B. 结构识别：在“目录”标题后 80 段内检测编号条目或带制表符/点线/箭头的伪页码行
        if (tocTitleIdx > 0) {
            const patternHits = []
            for (let i = tocTitleIdx; i < Math.min(items.length, tocTitleIdx + 80); i++) {
                const p = items[i]
                const trimmed = p.text.trim()
                if (!trimmed) continue
                if (p.level > 0 && patternHits.length > 0) break
                const looksLikeTocEntry = p.level === 0 && (
                    /^\d+(?:\.\d+)*\s+\S/.test(trimmed) ||
                    /(?:\t|\.{2,}|…+|→|\s{2,})\s*\d+\s*$/.test(trimmed) ||
                    fakeTocSet.has(p.index)
                )
                if (looksLikeTocEntry) {
                    patternHits.push(p.index)
                } else if (patternHits.length > 0) {
                    break
                }
            }
            if (patternHits.length >= 3) {
                for (const idx of patternHits) fakeTocSet.add(idx)
            }
        }
        // 检测伪目录中超过文档实际估算页数的过期手工页码
        for (const idx of fakeTocSet) {
            const p = items[idx - 1]
            if (!p) continue
            const m = tocPageTailRe.exec(p.text.trim())
            if (m) {
                const pgNum = Number(m[1])
                if (Number.isFinite(pgNum) && pgNum > estimatedPages) {
                    staleTocPageNumbers.push({ index: idx, page: pgNum, estimatedPages, preview: p.text.trim().slice(0, 60) })
                }
            }
        }
    }
    const fakeToc = [...fakeTocSet].sort((a, b) => a - b)

    const refEndIdx = findReferencesRangeEnd(items, refSectionIdx)
    const cited = new Set()
    const definedRefs = new Set()
    for (const it of items) {
        const isRefZone = refSectionIdx > 0 && it.index > refSectionIdx && it.index < refEndIdx
        const isTrailingRefEntry = refSectionIdx > 0 && it.index >= refEndIdx && !it.inTable &&
            /^\s*[\[【](\d+)[\]】]\s*.+\[(?:J|M|D|C|N|R|S|P|EB\/OL|DB\/OL|J\/OL)\]/i.test(it.text)
        if (isRefZone || isTrailingRefEntry) {
            const mDef = /^\s*(?:[\[【](\d+)[\]】]|(\d+)[.、])\s*\S/.exec(it.text)
            if (mDef) definedRefs.add(Number(mDef[1] || mDef[2]))
        } else {
            // 兼容 GB/T 7714 单引 [1]、多引 [1,2]/[1, 3]、范围引 [1-3]/[1–3] 及全角【1】
            for (const m of it.text.matchAll(/[【\[](\d+(?:\s*[-–—~]\s*\d+)?(?:\s*[,，、]\s*\d+(?:\s*[-–—~]\s*\d+)?)*)[】\]]/g)) {
                for (const seg of m[1].split(/[,，、]/)) {
                    const rm = /^\s*(\d+)\s*[-–—~]\s*(\d+)\s*$/.exec(seg)
                    if (rm) {
                        const lo = Number(rm[1])
                        const hi = Number(rm[2])
                        if (hi >= lo && hi - lo <= 50) {
                            for (let k = lo; k <= hi; k++) cited.add(k)
                        }
                    } else {
                        const n = Number(seg.trim())
                        if (Number.isFinite(n) && n > 0) cited.add(n)
                    }
                }
            }
        }
    }
    const danglingCitations = [...cited].filter((n) => !definedRefs.has(n)).sort((a, b) => a - b)
    const uncitedReferences = [...definedRefs].filter((n) => !cited.has(n)).sort((a, b) => a - b)
    const missingRefSection = cited.size > 0 && refSectionIdx < 0

    const bodyItems = items.filter((it) => !it.inTable)
    const words = countBodyWords(items)
    let contentLossAlert = null
    let missingSections = []
    if (baseline && baseline.words >= 40) {
        const wordDropPct = Math.max(0, Math.round(((baseline.words - words) * 100) / baseline.words))
        const paraDropPct = baseline.paragraphs > 0 ? Math.max(0, Math.round(((baseline.paragraphs - items.length) * 100) / baseline.paragraphs)) : 0
        if (wordDropPct > 15 || paraDropPct > 25) {
            contentLossAlert = {
                baselineWords: baseline.words,
                currentWords: words,
                wordDropPct,
                baselineParagraphs: baseline.paragraphs,
                currentParagraphs: items.length,
                paraDropPct
            }
        }
        if (baseline.headings && baseline.headings.length) {
            const curNorm = new Set(items.filter((x) => x.text.trim()).map((x) => normMatchText(x.text)))
            missingSections = baseline.headings.filter((h) => !curNorm.has(normMatchText(h)))
        }
    }

    const tocAudit = readTocAndFieldDetails(doc, items, estimatedPages)
    const tocParaSet = new Set()
    for (const tc of tocAudit.tocs || []) {
        for (const en of tc.entries || []) tocParaSet.add(en.index)
    }
    for (const rp of tocAudit.residualEmptyParagraphs || []) tocParaSet.add(rp.index)
    const listParagraphsCount = countListParagraphs(items, doc)
    let proofreadParagraphsScanned = 0
    let proofreadTocParagraphsSkipped = 0
    let proofreadTableParagraphsSkipped = 0
    let proofreadEmptyParagraphsSkipped = 0
    let punctCheckExcludedReferences = 0
    const prQuick = []
    for (const it of items) {
        if (it.inTable) { proofreadTableParagraphsSkipped++; continue }
        if (!it.text || !it.text.trim()) { proofreadEmptyParagraphsSkipped++; continue }
        // 跳过目录条目段落：避免标题错字在正文与目录各报一次，或因「\t页码」尾数引发误报
        if (tocParaSet.has(it.index) || TOC_STYLE_SKIP_RE.test(String(it.style || '').trim())) {
            proofreadTocParagraphsSkipped++
            continue
        }
        const inReferences = refSectionIdx > 0 && it.index > refSectionIdx && it.index < refEndIdx
        proofreadParagraphsScanned++
        if (inReferences) punctCheckExcludedReferences++
        for (const pi of scanTextForProofread(it.text, { mode: 'standard', inReferences })) {
            if (pi.confidence === 'high') prQuick.push({ paraIndex: it.index, original: pi.original, suggestion: pi.suggestion, type: pi.type })
        }
    }

    const emptyHeadingStyleParagraphs = items
        .filter((it) => it.level >= 1 && it.level <= 6 && !String(it.text || '').trim())
        .map((it) => ({ index: it.index, level: it.level, style: it.style || '', reason: '空文本但带标题样式（会导致 stylesSummary 与 headingsCount 不一致）' }))

    const bmStats = countBookmarkBreakdown(doc)
    const hlStats = countHyperlinkBreakdown(doc)
    const sectionsCount = countSections(doc)
    const commentsCount = countComments(doc)
    const revisionsCount = countRevisions(doc)
    const footnotesCount = countFootnotes(doc)
    const endnotesCount = countEndnotes(doc)
    const noteAnchors = []
    const driftedNoteAnchors = []
    if (footnotesCount > 0 && doc.Footnotes && typeof doc.Footnotes.Item === 'function') {
        for (let fi = 1; fi <= footnotesCount; fi++) {
            try {
                const fnObj = doc.Footnotes.Item(fi)
                const an = locateNoteAnchor(fnObj, items, refSectionIdx, refEndIdx)
                if (an) {
                    const textPreview = fnObj && fnObj.Range ? cleanWordText(fnObj.Range.Text).trim().slice(0, 60) : ''
                    const entry = {
                        type: 'footnote',
                        index: fi,
                        textPreview,
                        ...an,
                        ...(an.anchorInReferences ? { possibleOrphanAnchor: true } : {})
                    }
                    noteAnchors.push(entry)
                    if (an.anchorInReferences) driftedNoteAnchors.push(entry)
                }
            } catch { /* ignore */ }
        }
    }
    if (endnotesCount > 0 && doc.Endnotes && typeof doc.Endnotes.Item === 'function') {
        for (let ei = 1; ei <= endnotesCount; ei++) {
            try {
                const enObj = doc.Endnotes.Item(ei)
                const an = locateNoteAnchor(enObj, items, refSectionIdx, refEndIdx)
                if (an) {
                    const textPreview = enObj && enObj.Range ? cleanWordText(enObj.Range.Text).trim().slice(0, 60) : ''
                    const entry = {
                        type: 'endnote',
                        index: ei,
                        textPreview,
                        ...an,
                        ...(an.anchorInReferences ? { possibleOrphanAnchor: true } : {})
                    }
                    noteAnchors.push(entry)
                    if (an.anchorInReferences) driftedNoteAnchors.push(entry)
                }
            } catch { /* ignore */ }
        }
    }
    const commentAnchors = []
    const driftedCommentAnchors = []
    if (commentsCount > 0 && doc.Comments && typeof doc.Comments.Item === 'function') {
        for (let ci = 1; ci <= commentsCount; ci++) {
            try {
                const cmObj = doc.Comments.Item(ci)
                const an = locateCommentAnchor(cmObj, items, refSectionIdx, refEndIdx)
                if (an) {
                    const entry = {
                        type: 'comment',
                        index: ci,
                        author: String((cmObj && cmObj.Author) || ''),
                        textPreview: cmObj && cmObj.Range ? cleanWordText(cmObj.Range.Text).trim().slice(0, 60) : '',
                        ...an,
                        ...(an.anchorInReferences ? { possibleOrphanAnchor: true } : {})
                    }
                    commentAnchors.push(entry)
                    if (an.anchorInReferences) driftedCommentAnchors.push(entry)
                }
            } catch { /* ignore */ }
        }
    }

    const issueCount = emptyRuns.length + headingSkips.length + straySpaces.length +
        dirtyStyles.length + overlongHeadings.length + emptyHeadings.length +
        emptyHeadingStyleParagraphs.length +
        (fakeToc.length ? 1 : 0) + (staleTocPageNumbers.length ? 1 : 0) +
        (tocAudit.residualEmptyParagraphs.length ? 1 : 0) +
        (tocAudit.orphanFakeTocParagraphs.length ? 1 : 0) +
        (tocAudit.autoNumberedHeadings && tocAudit.autoNumberedHeadings.length ? 1 : 0) +
        tocAudit.fieldErrors.length +
        tocAudit.emptyTocs.length +
        (tocAudit.staleEntries.length ? 1 : 0) +
        tocAudit.unupdatedPageFields.length +
        danglingCitations.length + tblIssues.length + tableWidthOverflows.length +
        driftedNoteAnchors.length + driftedCommentAnchors.length +
        (contentLossAlert ? 1 : 0) + (missingRefSection ? 1 : 0)

    const issuesSummary = []
    if (emptyRuns.length) issuesSummary.push(`连续空段 ${emptyRuns.length} 处`)
    if (headingSkips.length) issuesSummary.push(`标题跳级 ${headingSkips.length} 处`)
    if (dirtyStyles.length) issuesSummary.push(`网页残留样式 ${dirtyStyles.length} 段`)
    if (overlongHeadings.length) issuesSummary.push(`过长标题 ${overlongHeadings.length} 个`)
    if (emptyHeadings.length) issuesSummary.push(`空章节标题 ${emptyHeadings.length} 个`)
    if (emptyHeadingStyleParagraphs.length) issuesSummary.push(`空文本标题样式段 ${emptyHeadingStyleParagraphs.length} 段（P${emptyHeadingStyleParagraphs.map((x) => x.index).join('/P')}）`)
    if (straySpaces.length) issuesSummary.push(`首尾多余空格 ${straySpaces.length} 段`)
    if (fakeToc.length) issuesSummary.push(`假目录（静态文本无域）${fakeToc.length} 段`)
    if (staleTocPageNumbers.length) issuesSummary.push(`过期手工页码 ${staleTocPageNumbers.length} 条`)
    if (tocAudit.residualEmptyParagraphs.length) issuesSummary.push(`目录域残余空段 ${tocAudit.residualEmptyParagraphs.length} 段`)
    if (tocAudit.orphanFakeTocParagraphs.length) issuesSummary.push(`孤立静态目录行 ${tocAudit.orphanFakeTocParagraphs.length} 段`)
    if (tocAudit.autoNumberedHeadings && tocAudit.autoNumberedHeadings.length) issuesSummary.push(`标题带 Word 自动编号 ${tocAudit.autoNumberedHeadings.length} 个（易致目录双重编号，请调 manage_lists({ action:"remove" }) 清除，勿用 replace_doc_text 删「一、」「（一）」等中文文字）`)
    if (tocAudit.fieldErrors.length) issuesSummary.push(`域错误 ${tocAudit.fieldErrors.length} 处`)
    if (tocAudit.emptyTocs.length) issuesSummary.push(`空目录域 ${tocAudit.emptyTocs.length} 个`)
    if (tocAudit.staleEntries.length) issuesSummary.push(`目录过期/缺项 ${tocAudit.staleEntries.length} 处`)
    if (tocAudit.unupdatedPageFields.length) issuesSummary.push(`未刷新页码域 ${tocAudit.unupdatedPageFields.length} 节`)
    if (danglingCitations.length) issuesSummary.push(`悬空文献引用 ${danglingCitations.length} 条`)
    if (missingRefSection) issuesSummary.push('存在引用但缺少参考文献章节')
    if (tblIssues.length) issuesSummary.push(`表格空单元格/异常 ${tblIssues.length} 表`)
    if (tableWidthOverflows.length) issuesSummary.push(`表格总宽超出文本区 ${tableWidthOverflows.length} 表`)
    if (driftedNoteAnchors.length) issuesSummary.push(`脚注/尾注锚点漂移至参考文献区 ${driftedNoteAnchors.length} 条`)
    if (driftedCommentAnchors.length) issuesSummary.push(`批注锚点漂移至参考文献区 ${driftedCommentAnchors.length} 条`)
    if (contentLossAlert) issuesSummary.push(`正文内容骤降 ${contentLossAlert.wordDropPct}%`)
    const imagesCount = countInlineShapes(doc)
    const pageBreaks = countManualPageBreaks(doc, items)
    let trackRevisions = false
    try { trackRevisions = !!doc.TrackRevisions } catch { trackRevisions = false }

    // issueCount / issuesSummary / issues 置顶，并声明 _maxChars: 8000，防止长结果裁剪时丢掉问题定位明细
    return defineBudgetHint({
        doc: String(doc.Name || ''),
        issueCount,
        issuesSummary,
        issuesSummaryNote: 'issuesSummary 按问题类别聚合，单行可能包含多条（如「空章节标题 2 个」）；精确总问题数请看 issueCount。',
        issues: {
            consecutiveEmptyParagraphs: emptyRuns,
            headingLevelSkips: headingSkips,
            dirtyStyles: dirtyStyles.slice(0, 20),
            overlongHeadings,
            emptyHeadings,
            emptyHeadingStyleParagraphs,
            ...(contentLossAlert ? { contentLossAlert } : {}),
            ...(missingSections.length ? { missingSections } : {}),
            fakeTocParagraphs: fakeToc,
            staleTocPageNumbers,
            tocResidualEmptyParagraphs: tocAudit.residualEmptyParagraphs,
            ...(tocAudit.residualCleanupHint ? { tocResidualCleanupHint: tocAudit.residualCleanupHint } : {}),
            orphanFakeTocParagraphs: tocAudit.orphanFakeTocParagraphs,
            autoNumberedHeadings: tocAudit.autoNumberedHeadings || [],
            tocFieldErrors: tocAudit.fieldErrors,
            tocEmptyEntries: tocAudit.emptyTocs,
            tocStaleEntries: tocAudit.staleEntries,
            unupdatedPageFields: tocAudit.unupdatedPageFields,
            danglingCitations,
            uncitedReferences,
            missingRefSection: missingRefSection ? ['存在正文引用但未找到「参考文献」章节'] : [],
            strayWhitespace: straySpaces.slice(0, 20),
            tableBlankCells: tblIssues,
            tableWidthOverflows,
            orphanNoteAnchors: driftedNoteAnchors,
            orphanCommentAnchors: driftedCommentAnchors
        },
        checkedSummary: (() => {
            const footerFieldsChecked = tocAudit.footerPreviews.reduce((s, f) => s + (Number(f.fieldCount) || 0), 0)
            return {
                paragraphsScanned: items.length,
                headingsChecked: headingCount,
                tablesChecked: tCount,
                tableWidthsChecked: tCount,
                ...(tCount === 0 ? { tablesBlankCheckNote: '文档无表格（已检查 0 表）' } : {}),
                tocsChecked: tocAudit.tocCount,
                bodyFieldsChecked: tocAudit.fieldsTotal,
                footerFieldsChecked,
                fieldsChecked: tocAudit.fieldsTotal + footerFieldsChecked,
                fieldsCheckedBreakdown: { body: tocAudit.fieldsTotal, footer: footerFieldsChecked },
                fieldsCheckedNote: 'fieldsChecked = bodyFieldsChecked + footerFieldsChecked（含页眉/页脚域；fieldsStatus.fieldsTotal 仅计正文域）。',
                bookmarksChecked: bmStats.total,
                bookmarksCheckedBreakdown: {
                    user: bmStats.userCount,
                    internalToc: bmStats.tocInternalCount,
                    ...(bmStats.otherInternalCount ? { otherInternal: bmStats.otherInternalCount } : {})
                },
                hyperlinksChecked: hlStats.total,
                hyperlinksCheckedBreakdown: {
                    user: hlStats.userCount,
                    internalToc: hlStats.tocInternalCount
                },
                imagesChecked: imagesCount,
                listsChecked: listParagraphsCount,
                commentsChecked: commentsCount,
                revisionsChecked: revisionsCount,
                footnotesChecked: footnotesCount,
                endnotesChecked: endnotesCount,
                citationsChecked: cited.size,
                referencesChecked: definedRefs.size,
                sectionsChecked: sectionsCount,
                pageBreakScanParagraphs: items.length,
                proofreadParagraphsScanned,
                proofreadTocParagraphsSkipped,
                proofreadTableParagraphsSkipped,
                proofreadEmptyParagraphsSkipped,
                proofreadOtherExcludedParagraphs: 0,
                punctCheckExcludedReferences
            }
        })(),
        paragraphs: items.length,
        emptyParagraphs: items.filter((p) => !p.hasPageBreak && !String(p.text || '').trim()).length,
        bodyEmptyParagraphs: items.filter((p) => !p.inTable && !p.hasPageBreak && !String(p.text || '').trim()).length,
        tableEmptyParagraphs: items.filter((p) => p.inTable && !String(p.text || '').trim()).length,
        pageBreakParagraphsCount: items.filter((p) => p.hasPageBreak).length,
        emptyParagraphsNote: '不含纯手动分页符段落（分页符见 pageBreakParagraphsCount / manualPageBreaksCount）。',
        ...(() => {
            const bodyStats = computeTextStats(bodyItems.map((it) => it.text).join('\n'))
            const { totalChars: visibleChars, ...bodyStatsRest } = bodyStats
            const tc = bodyItems.filter((p) => /^(?:目录|toc)\s*[1-9]\d*$/i.test(String(p.style || '').trim())).reduce((s, p) => s + countWordsInText(p.text), 0)
            return {
                totalChars: docTotalChars(doc),
                visibleChars,
                words,
                tableChars,
                tocChars: tc,
                bodyOnlyWords: Math.max(0, words - tc),
                ...bodyStatsRest,
                wordCountNote: WORD_COUNT_NOTE
            }
        })(),
        citationCheckNote: 'citationsChecked 为正文唯一引用编号数（如 [1][2][3] 去重计 3，用于检出 danglingCitations）；referencesChecked 为「参考文献」章节下定义条目数（用于检出 uncitedReferences）。',
        ...(revisionsCount > 0 ? {
            revisionsNote: `当前文档含 ${revisionsCount} 条修订（trackRevisions=${trackRevisions}）：WPS 的 Range.Text 可能包含待删修订痕迹，字数与快速校对结果会受影响，需定稿请先确认是否接受/拒绝修订。`
        } : (trackRevisions ? {
            revisionsNote: '修订模式已开启（trackRevisions=true），当前尚无待处理修订（revisionsCount=0）；后续删段或改写将记录修订痕迹。'
        } : {})),
        estimatedPages: tocAudit.estimatedPages,
        tables: tCount,
        tocCount,
        sectionsCount,
        manualPageBreaksCount: pageBreaks.count,
        manualBreakParagraphs: pageBreaks.paragraphs,
        userBookmarksCount: bmStats.userCount,
        internalTocBookmarksCount: bmStats.tocInternalCount,
        totalBookmarksCount: bmStats.total,
        commentsCount,
        revisionsCount,
        trackRevisions,
        imagesCount,
        listParagraphsCount,
        userHyperlinksCount: hlStats.userCount,
        internalTocHyperlinksCount: hlStats.tocInternalCount,
        totalHyperlinksCount: hlStats.total,
        footnotesCount,
        endnotesCount,
        ...(noteAnchors.length ? { noteAnchors } : {}),
        ...(driftedNoteAnchors.length ? {
            noteAnchorWarning: `检测到 ${driftedNoteAnchors.length} 条脚注/尾注锚点位于「参考文献」章节内（${driftedNoteAnchors.map((x) => `${x.type}#${x.index}@P${x.anchorParaIndex}`).join('、')}），可能是删段后 WPS 将 \\u0002 锚点漂移至此，建议 manage_notes({ action: "list" }) 核查。`
        } : {}),
        ...(commentAnchors.length ? { commentAnchors } : {}),
        ...(driftedCommentAnchors.length ? {
            commentAnchorWarning: `检测到 ${driftedCommentAnchors.length} 条批注锚点位于「参考文献」章节内（${driftedCommentAnchors.map((x) => `comment#${x.index}@P${x.anchorParaIndex}`).join('、')}），可能是删段后锚点漂移至此，建议 manage_comments({ action: "list" }) 核查。`
        } : {}),
        headingsCount: headingCount,
        ...(pageSetupSummary ? { pageSetupSummary } : {}),
        fieldsStatus: {
            tocCount: tocAudit.tocCount,
            fieldsTotal: tocAudit.fieldsTotal,
            fieldsBreakdown: tocAudit.fieldsBreakdown,
            ...(tocAudit.hyperlinkFieldBreakdown ? { hyperlinkFieldBreakdown: tocAudit.hyperlinkFieldBreakdown } : {}),
            ...(tocAudit.fieldsBreakdownTruncated ? { fieldsBreakdownTruncated: true } : {}),
            fieldsBreakdownNote: tocAudit.fieldsBreakdownNote,
            tocs: tocAudit.tocs,
            footerPreviews: tocAudit.footerPreviews
        },
        stylesSummary,
        proofreadMode: 'standard',
        proofreadMinConfidence: 'high',
        proofreadHighConfidenceCount: prQuick.length,
        ...(prQuick.length ? { proofreadSamples: prQuick.slice(0, 10) } : {})
    }, 8000)
}
