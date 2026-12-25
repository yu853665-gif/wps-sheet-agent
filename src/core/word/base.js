/**
 * word/base.js —— WPS 文字（Word）基础工具、样式/单位换算、锚点解析与撤销快照容器
 *
 * 严格保持 Chrome 80+ 兼容（不使用 structuredClone / replaceAll / at / Object.hasOwn）。
 */

export function app() {
    const a = typeof window !== 'undefined' ? window.Application : null
    if (!a) throw new Error('未检测到 WPS 文字宿主环境（window.Application 不存在）')
    return a
}

/** 确定性硬错误：同一参数原样重试结果不变，必须先改参数或状态（避免模型白烧轮次）。 */
const HARD_ERROR_CODES = new Set([
    'EARGS', 'ENOENT', 'EEXIST', 'EREADONLY', 'ECONFIRM_REQUIRED',
    'EUNSUPPORTED', 'ENODOC', 'ETOC_FAILED'
])

/**
 * 构造带错误码与可执行提示的错误（对齐 Sheet Agent `sheet/base.js` 的 codedError）。
 * 早期版本漏把 `extra.hint` 拼进 `err.message`，导致所有「下一步怎么改」的提示对模型完全不可见。
 */
export function codedError(code, message, extra = {}) {
    const raw = String(message || '')
    const head = raw.startsWith(`[${code}]`) ? raw : `[${code}] ${raw}`
    const fullMsg = extra.hint ? `${head}\n→ ${extra.hint}` : head
    const err = new Error(fullMsg)
    err.code = code
    Object.assign(err, extra)
    if (err.retryable === undefined && HARD_ERROR_CODES.has(code)) {
        err.retryable = false
    }
    return err
}

export function activeDoc() {
    const doc = app().ActiveDocument
    if (!doc) {
        throw codedError('ENODOC', '当前没有打开的 Word 文档', {
            hint: '请先在 WPS 文字中打开一个文档，或调用 manage_doc({ action: "new" }) 新建空白文档。'
        })
    }
    return doc
}

export function assertWritableDoc(doc) {
    if (!doc) {
        throw codedError('ENODOC', '当前没有打开的 Word 文档', {
            hint: '请先在 WPS 文字中打开一个文档，或调用 manage_doc({ action: "new" }) 新建。'
        })
    }
    if (doc.ReadOnly) {
        throw codedError('EREADONLY', '当前 Word 文档处于只读状态，无法修改', {
            retryable: false,
            hint: '请先调用 manage_doc({ action: "save_as", filePath: "..." }) 另存为可写副本后再编辑。'
        })
    }
}

const NAMED_COLORS = {
    black: '000000', white: 'ffffff', red: 'ff0000', green: '008000',
    blue: '0000ff', yellow: 'ffff00', orange: 'ffa500', purple: '800080',
    gray: '808080', grey: '808080', navy: '000080', teal: '008080',
    darkred: '8b0000', darkblue: '00008b', darkgreen: '006400',
    '黑': '000000', '白': 'ffffff', '红': 'ff0000', '绿': '008000',
    '蓝': '0000ff', '黄': 'ffff00', '灰': '808080', '橙': 'ffa500',
    '深蓝': '1f4e78', '深红': 'c00000'
}

function isValidColor(color) {
    if (typeof color === 'number') return Number.isFinite(color) && color >= 0 && color <= 0xffffff
    const raw = String(color || '').trim().toLowerCase()
    if (!raw) return false
    if (NAMED_COLORS[raw]) return true
    const clean = raw.replace(/^#/, '').trim()
    return /^[0-9a-fA-F]{3}$/.test(clean) || /^[0-9a-fA-F]{6}$/.test(clean)
}

export function assertValidColor(color, label = 'color') {
    if (!isValidColor(color)) {
        throw codedError('EARGS', `无效颜色参数 ${label}="${color}"`, { hint: '请传 6 位十六进制颜色（如 #1F4E78）或常用中英文颜色名（red/blue/红/深蓝等）' })
    }
    return toBgr(color)
}

export function toBgr(color) {
    if (typeof color === 'number' && Number.isFinite(color)) return color
    const raw = String(color || '').trim().toLowerCase()
    const clean = (NAMED_COLORS[raw] || raw.replace(/^#/, '')).trim()
    if (/^[0-9a-fA-F]{3}$/.test(clean)) {
        const exp = clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2]
        return (parseInt(exp.slice(4, 6), 16) << 16) | (parseInt(exp.slice(2, 4), 16) << 8) | parseInt(exp.slice(0, 2), 16)
    }
    if (!/^[0-9a-fA-F]{6}$/.test(clean)) return 0
    return (parseInt(clean.slice(4, 6), 16) << 16) | (parseInt(clean.slice(2, 4), 16) << 8) | parseInt(clean.slice(0, 2), 16)
}

const VALID_UNITS = new Set(['pt', 'cm', 'mm', 'in', 'inch', '厘米', '毫米', '英寸'])
export function assertValidUnit(unit, allowChar = false) {
    const u = String(unit === undefined || unit === null || unit === '' ? 'pt' : unit).toLowerCase().trim()
    if (VALID_UNITS.has(u) || (allowChar && (u === 'char' || u === '字符'))) return u
    throw codedError('EARGS', `无效单位参数 "${unit}"`, { hint: `可选 ${allowChar ? 'pt / cm / mm / inch / char' : 'pt / cm / mm / inch'}` })
}

function fromBgrToHex(bgr) {
    if (typeof bgr !== 'number' || !Number.isFinite(bgr) || bgr < 0) return ''
    const r = bgr & 0xff
    const g = (bgr >> 8) & 0xff
    const b = (bgr >> 16) & 0xff
    const h = (v) => v.toString(16).padStart(2, '0')
    return `#${h(r)}${h(g)}${h(b)}`.toUpperCase()
}

/** 长度单位换算为磅（pt）。支持 cm / mm / pt / inch(in)。 */
export function unitToPt(val, unit = 'pt') {
    const n = Number(val)
    if (!Number.isFinite(n)) return NaN
    const u = String(unit || 'pt').toLowerCase().trim()
    if (u === 'cm' || u === '厘米') return n * 28.3464567
    if (u === 'mm' || u === '毫米') return n * 2.83464567
    if (u === 'in' || u === 'inch' || u === '英寸') return n * 72
    return n
}

export function ptToCm(pt) {
    const n = Number(pt)
    if (!Number.isFinite(n)) return 0
    return Number((n / 28.3464567).toFixed(2))
}

export function cleanWordText(raw) {
    // 剔除结尾段落/单元格/软换行标记以及 Word/WPS 脚注锚点 \u0002 与分页符控制符 \f/\u000c，避免污染检索、哈希与校对；
    // 分页符计数请在 readAllParagraphs 中基于原始文本记录 hasPageBreak / pageBreakCount。
    return String(raw ?? '').replace(/[\r\u0007\u000b]+$/g, '').replace(/[\u0002\f\u000c]/g, '').replace(/\r/g, '\n')
}

/**
 * 解析 Word/WPS 文本中的域控制符（\u0013 域开始 / \u0014 分隔 / \u0015 域结束）。
 * 例："一、引言\t\u0013 PAGEREF _Toc7777 \\h \u00141\u0015"
 *  -> { text: "一、引言\t1", fieldCode: "PAGEREF _Toc7777 \\h", templateText: "一、引言\t{PAGEREF}", hasFieldCodes: true }
 */
export function parseWordFieldDisplay(raw) {
    const s = String(raw ?? '')
    if (!/[\u0013\u0014\u0015]/.test(s)) {
        return { text: s, fieldCode: '', templateText: s, hasFieldCodes: false }
    }
    const codes = []
    let out = ''
    let tpl = ''
    let depth = 0
    let inResult = false
    let curCode = ''
    let curResult = ''
    const codeStack = []
    const resultStack = []
    const inResultStack = []

    for (let i = 0; i < s.length; i++) {
        const ch = s[i]
        if (ch === '\u0013') {
            if (depth > 0) {
                codeStack.push(curCode)
                resultStack.push(curResult)
                inResultStack.push(inResult)
            }
            depth++
            curCode = ''
            curResult = ''
            inResult = false
        } else if (ch === '\u0014' && depth > 0) {
            inResult = true
        } else if (ch === '\u0015' && depth > 0) {
            const trimmedCode = curCode.trim()
            if (trimmedCode) codes.push(trimmedCode)
            const mType = /^\s*([A-Z]+)/i.exec(trimmedCode)
            const tag = mType ? `{${mType[1].toUpperCase()}}` : ''
            depth--
            if (depth === 0) {
                out += curResult
                tpl += tag || curResult
            } else {
                const parentInResult = inResultStack.pop()
                const parentResult = resultStack.pop()
                const parentCode = codeStack.pop()
                if (parentInResult) curResult = parentResult + curResult
                else curCode = parentCode + curResult
                inResult = parentInResult
            }
        } else if (depth === 0) {
            out += ch
            tpl += ch
        } else if (inResult) {
            curResult += ch
        } else {
            curCode += ch
        }
    }
    if (depth > 0 && inResult) {
        out += curResult
        tpl += curResult
    }
    return {
        text: out.replace(/[\u0013\u0014\u0015]/g, ''),
        fieldCode: codes.join(' | '),
        templateText: tpl.replace(/[\u0013\u0014\u0015]/g, ''),
        hasFieldCodes: true
    }
}

export function paraStyleName(p) {
    try {
        const s = p && p.Style
        return typeof s === 'string' ? s : String((s && (s.NameLocal || s.Name)) || '')
    } catch { return '' }
}

export function paraLevel(p, styleNameOpt) {
    const st = styleNameOpt !== undefined ? styleNameOpt : paraStyleName(p)
    const m = /(?:标题|Heading)\s*([1-9])/i.exec(st)
    if (m) return Number(m[1])
    try {
        const fmt = p && p.Format
        const ol = Number(fmt && fmt.OutlineLevel != null ? fmt.OutlineLevel : 10)
        if (ol >= 1 && ol <= 9) return ol
    } catch { /* ignore */ }
    return 0
}

export const paraText = (p) => {
    try { return cleanWordText(p && p.Range && p.Range.Text != null ? p.Range.Text : '') } catch { return '' }
}

const safeCount = (col) => {
    try { return Number(col && col.Count) || 0 } catch { return 0 }
}

export const countParas = (doc) => safeCount(doc && doc.Paragraphs)
export const countTables = (doc) => safeCount(doc && doc.Tables)
export const countTocs = (doc) => safeCount(doc && doc.TablesOfContents)
export const countSections = (doc) => Math.max(1, safeCount(doc && doc.Sections))
export const countBookmarks = (doc) => safeCount(doc && doc.Bookmarks)
export const countComments = (doc) => safeCount(doc && doc.Comments)
export const countRevisions = (doc) => safeCount(doc && doc.Revisions)
export const countHyperlinks = (doc) => safeCount(doc && doc.Hyperlinks)
export const countInlineShapes = (doc) => safeCount(doc && doc.InlineShapes)
export const countFootnotes = (doc) => safeCount(doc && doc.Footnotes)
export const countEndnotes = (doc) => safeCount(doc && doc.Endnotes)

export const countWordsInText = (t) => String(t || '').replace(/\s+/g, '').length

/** 细粒度字数统计（中文字符、英文单词、数字串、标点、估算页数）。 */
export function computeTextStats(text) {
    const s = String(text || '')
    const cjkChars = (s.match(/[\u4e00-\u9fff\u3400-\u4dbf]/g) || []).length
    const latinWords = (s.match(/[A-Za-z]+(?:['-][A-Za-z]+)*/g) || []).length
    const latinChars = (s.match(/[A-Za-z]/g) || []).length
    const numbers = (s.match(/\d+(?:\.\d+)?/g) || []).length
    const digitChars = (s.match(/\d/g) || []).length
    const punct = (s.match(/[，。；：！？、“”‘’（）()\[\]【】《》.,;:!?\-—…·]/g) || []).length
    const nonSpaceChars = s.replace(/\s+/g, '').length
    const otherNonSpaceChars = Math.max(0, nonSpaceChars - cjkChars - latinChars - digitChars - punct)
    return {
        totalChars: s.length,
        nonSpaceChars,
        cjkChars,
        latinWords,
        latinChars,
        wordCount: cjkChars + latinWords + numbers,
        numbers,
        digitChars,
        punctuation: punct,
        otherNonSpaceChars
    }
}

/** 统一字数/字符数统计口径说明（manage_doc(stats) 与 audit_doc 共用同一常量，杜绝两套描述漂移）。 */
export const WORD_COUNT_NOTE = 'totalChars 为主文档 Range 终偏移（含表格与域代码如重建后的 _Toc* ID，跨重建轮次可能微幅波动，核对正文稳定性请看 visibleChars / nonSpaceChars）；words（兼容别名）= nonSpaceChars（计全部非表格段落非空白字符，含目录条目行，不含 tableChars 与脚注/批注故事；增删目录条目时 words 会同步变化，纯正文请减去 tocChars）；nonSpaceChars = cjkChars + latinChars + digitChars + punctuation + otherNonSpaceChars（otherNonSpaceChars 为不属于 CJK 汉字/英文字母/ASCII 数字/常规中英文标点的剩余非空白符号，如全角数学符号、项目符号、单位符号或 emoji）；wordCount = cjkChars + latinWords + numbers（latinWords 为英文词/连字符词个数，区别于英文字母数 latinChars；numbers 为按连续数字/小数段计数的数字串个数，如 "2026"、"3.14" 各计 1 个，区别于数字字符数 digitChars）。'

/** 估算或读取文档总页数（优先 ComputeStatistics(2)，缺失时按正文+附加非空白字符每 700 字一页估算）。 */
export function estimateDocPages(doc, itemsOpt = null, extraNonSpaceChars = 0) {
    try {
        if (doc && typeof doc.ComputeStatistics === 'function') {
            const pg = Number(doc.ComputeStatistics(2 /* wdStatisticPages */))
            if (Number.isFinite(pg) && pg >= 1) return pg
        }
    } catch { /* ignore */ }
    const items = Array.isArray(itemsOpt) ? itemsOpt : readAllParagraphs(doc)
    const totalNonSpace = items.reduce((s, it) => s + String((it && it.text) || '').replace(/\s+/g, '').length, 0) + (Number(extraNonSpaceChars) || 0)
    return Math.max(1, Math.ceil(totalNonSpace / 700))
}

/** 参考文献标题与带编号目录样式正则（供 review / thesis 共用）。 */
export const REF_TITLE_RE = /^(?:参考文献|references)\s*[：:]?\s*$/i
export const TOC_STYLE_SKIP_RE = /^(?:目录|toc)\s*[1-9]\d*$/i

/** 统计带自动项目符号/编号的段落数（优先走 O(1) doc.ListParagraphs.Count，回退逐段扫描）。 */
export function countListParagraphs(items, docOpt = null) {
    if (docOpt && docOpt.ListParagraphs) {
        try {
            const lc = Number(docOpt.ListParagraphs.Count)
            if (Number.isFinite(lc) && lc >= 0) return lc
        } catch { /* fallback to per-para scan */ }
    }
    let cnt = 0
    for (const it of (items || [])) {
        try {
            const lt = Number(it && it.ref && it.ref.Range && it.ref.Range.ListFormat && it.ref.Range.ListFormat.ListType) || 0
            if (lt > 0) cnt++
        } catch { /* ignore */ }
    }
    return cnt
}

/** Word/WPS 内部自动书签（TOC 跳转 / 光标返回 / 超链接 / 交叉引用）。 */
export const INTERNAL_BM_RE = /^_(?:Toc\d+|GoBack|Hlk\d+|Ref\d+)$/i
export const TOC_HL_SUB_RE = /^_Toc\d+$/i

/** 不可枚举预算提示：供 budget.js truncateToolResult 避免砍掉 audit_doc / fieldsStatus 明细。 */
export function defineBudgetHint(obj, maxChars = 8000) {
    if (!obj || typeof obj !== 'object') return obj
    try { Object.defineProperty(obj, '_maxChars', { value: maxChars, enumerable: false, configurable: true }) } catch { /* ignore */ }
    return obj
}

export const docTotalChars = (doc) => {
    try { return Number(doc && doc.Content && doc.Content.End) || 0 } catch { return 0 }
}

/** 拆分用户书签与 WPS 内部 _Toc/_GoBack/_Hlk/_Ref 书签，避免把目录重建产生的 _Toc 误报为用户书签泄漏。 */
export function countBookmarkBreakdown(doc) {
    const bms = doc && doc.Bookmarks
    if (!bms) return { total: 0, userCount: 0, tocInternalCount: 0, otherInternalCount: 0 }
    const total = safeCount(bms)
    let userCount = 0
    let tocInternalCount = 0
    let otherInternalCount = 0
    for (let i = 1; i <= total; i++) {
        try {
            const nm = String((bms.Item(i) && bms.Item(i).Name) || '')
            if (!nm) continue
            if (TOC_HL_SUB_RE.test(nm)) tocInternalCount++
            else if (INTERNAL_BM_RE.test(nm)) otherInternalCount++
            else userCount++
        } catch { /* ignore */ }
    }
    return { total, userCount, tocInternalCount, otherInternalCount }
}

/** 拆分用户正文超链接与目录条目自带的 `_Toc\d+` 内部跳转超链接。 */
export function countHyperlinkBreakdown(doc) {
    const hls = doc && doc.Hyperlinks
    if (!hls) return { total: 0, userCount: 0, tocInternalCount: 0 }
    const total = safeCount(hls)
    let userCount = 0
    let tocInternalCount = 0
    for (let i = 1; i <= total; i++) {
        try {
            const h = hls.Item(i)
            const sub = String((h && h.SubAddress) || '').trim()
            const addr = String((h && h.Address) || '').trim()
            if (!addr && TOC_HL_SUB_RE.test(sub)) tocInternalCount++
            else userCount++
        } catch { /* ignore */ }
    }
    return { total, userCount, tocInternalCount }
}

const HF_NUM_STYLE_LABELS = { 0: 'arabic', 1: 'roman_upper', 2: 'roman_lower', 3: 'letter_upper', 4: 'letter_lower', 37: 'chinese' }

/** 统一读取单个页眉/页脚槽位的域类型、稳定结果、模板、缓存值与页码编号格式（确保 4 个入口 100% 同源同构）。 */
export function readHeaderFooterSlot(hf, meta = {}) {
    if (!hf || !hf.Range) return null
    const parsed = parseWordFieldDisplay(cleanWordText(hf.Range.Text || '').replace(/\r/g, ''))
    const rangeText = parsed.text.trim()
    const fieldTypes = []
    const fieldResults = []
    const seenFt = new Set()
    const addFt = (f) => {
        if (!f) return
        const t = Number(f.Type)
        let code = ''
        try { code = String((f.Code && f.Code.Text) || '').toUpperCase() } catch { code = '' }
        let label = ''
        if (t === 33 || /\bPAGE\b/.test(code)) label = 'PAGE'
        else if (t === 26 || /\bNUMPAGES\b/.test(code)) label = 'NUMPAGES'
        else if (Number.isFinite(t) && t > 0) label = `TYPE_${t}`
        let resVal = ''
        try {
            resVal = f.Result && f.Result.Text != null
                ? parseWordFieldDisplay(cleanWordText(f.Result.Text)).text.trim()
                : ''
        } catch { resVal = '' }
        if (label && !seenFt.has(label)) { seenFt.add(label); fieldTypes.push(label) }
        if (label) fieldResults.push({ type: label, value: resVal.slice(0, 20) })
    }
    let fieldCount = 0
    const fc = hf.Range.Fields
    if (fc && typeof fc.Item === 'function' && Number(fc.Count) > 0) {
        fieldCount = Number(fc.Count) || 0
        for (let fi = 1; fi <= fieldCount; fi++) {
            try { addFt(fc.Item(fi)) } catch { /* ignore */ }
        }
    } else if (Array.isArray(hf._fields) && hf._fields.length) {
        fieldCount = hf._fields.length
        for (const f of hf._fields) addFt(f)
    }
    const hasPageField = fieldTypes.includes('PAGE')
    const hasNumPagesField = fieldTypes.includes('NUMPAGES')
    const isDynamicPageField = hasPageField || hasNumPagesField
    // 真机踩坑：WPS 在 ComputeStatistics(2) 后会让单 PAGE 域的页脚 Range.Text 漂移成 5，而 Field.Result.Text 仍稳定为 1；
    // 仅当 Range.Text 为纯非零数字且与 Result.Text 不同时采用 Result.Text（并保留 rawRangeText）；
    // 带前后缀（如 "— 3 —"）或为空/0（需触发 unupdatedPageFields 检测）时保持 Range.Text 原貌。
    const pageResultVal = fieldCount === 1 && hasPageField && fieldResults[0] && fieldResults[0].value
        ? fieldResults[0].value
        : ''
    const rangeLooksStaleZero = !rangeText || /^\D*0\D*$/.test(rangeText)
    const isPureDigits = /^\d+$/.test(rangeText)
    const usePageResult = !!(pageResultVal && isPureDigits && !rangeLooksStaleZero && rangeText !== pageResultVal)
    const text = usePageResult ? pageResultVal : rangeText
    const rawDiffers = usePageResult
    let textTemplate = parsed.hasFieldCodes ? parsed.templateText.trim().slice(0, 40) : ''
    if (!textTemplate && fieldCount === 1 && hasPageField && /^\d+$/.test(text)) {
        textTemplate = '{PAGE}'
    }
    const estNum = Number(meta && meta.estimatedPages)
    const estHint = Number.isFinite(estNum) && estNum >= 1
        ? `（不受 1~estimatedPages=${estNum} 约束；rawRangeTextCached 直接读取 hf.Range.Text 视图显示缓存，不同 COM 路径/工具读取的缓存快照可能相差数页且超出总页数）`
        : '（rawRangeTextCached 直接读取 hf.Range.Text 视图显示缓存，不同 COM 路径/工具读取的缓存快照可能相差数页）'
    const previewNote = isDynamicPageField
        ? `PAGE/NUMPAGES 为动态域，text 取自权威 Field.Result.Text；rawRangeTextCached 为未结算视图缓存${estHint}，勿用于页码断言；核验总页数请看 estimatedPages，核验页码结构请看 textTemplate / fieldTypes。`
        : (fieldCount > 0 ? '含非页码域，详见 fieldTypes。' : '无页码域（已正常读取）。')
    let linkToPrevious = false
    try { linkToPrevious = !!hf.LinkToPrevious } catch { linkToPrevious = false }
    let pnMeta = { numberStyle: null, restartNumbering: null, startingNumber: null }
    if (meta && meta.includePageNumbers && hf.PageNumbers) {
        const pn = hf.PageNumbers
        pnMeta = {
            numberStyle: HF_NUM_STYLE_LABELS[Number(pn.NumberStyle)] || `code_${pn.NumberStyle ?? 0}`,
            restartNumbering: !!pn.RestartNumberingAtSection,
            startingNumber: Number(pn.StartingNumber) || 1
        }
    }
    return {
        text: text.slice(0, 40),
        rawRangeTextCached: isDynamicPageField ? rangeText.slice(0, 40) : '',
        textTemplate,
        fieldCount,
        fieldTypes,
        fieldResults,
        hasPageField,
        hasNumPagesField,
        isDynamicPageField,
        previewNote,
        linkToPrevious,
        ...pnMeta
    }
}

/** 统一读取节/文档页面设置摘要（供 audit_doc 与 get_section_outline 复用，确保 A4/装订线/首页奇偶页字段一致）。 */
export function readPageSetupSummary(ps) {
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
        columns: (ps.TextColumns && Number(ps.TextColumns.Count)) || 1,
        differentFirstPage: !!ps.DifferentFirstPageHeaderFooter,
        differentOddAndEven: !!ps.OddAndEvenPagesHeaderFooter
    }
}

/** 题注识别正则（供 manage_captions / manage_doc(stats) / format_thesis 共用）。 */
export const CAPTION_RE = /^\s*(图|表|公式|Figure|Table|Fig\.?|Eq\.?)\s*(\d+(?:[-.]\d+)?)\s*[:：.\s]\s*(.*)$/i

/** 统一统计手动分页符数量与所在段落号（匹配段内与独立段落中的 \f / \u000c，供 get_section_outline / audit_doc / insert_break / stats 复用）。 */
export function countManualPageBreaks(doc, items) {
    const paragraphs = []
    let inlineHits = 0
    for (const it of (items || [])) {
        if (it && it.hasPageBreak) {
            paragraphs.push(it.index)
            inlineHits += Number(it.pageBreakCount) || 1
            continue
        }
        const matches = String(it && it.text || '').match(/[\f\u000c]/g)
        if (matches && matches.length) {
            paragraphs.push(it.index)
            inlineHits += matches.length
        }
    }
    const count = (Array.isArray(doc && doc._breaks) ? doc._breaks.length : 0) || inlineHits
    return { count, paragraphs }
}

/** 统计正文 doc.Fields 分类明细（页眉/页脚域在 WPS 中独立于正文故事，由 footerPreviews 另行汇总）。 */
function readBodyFieldsBreakdown(doc, fieldsTotal) {
    const breakdown = {}
    let internalTocHyperlinkFields = 0
    let userHyperlinkFields = 0
    const limit = Math.min(fieldsTotal, 500)
    if (!doc || !doc.Fields || typeof doc.Fields.Item !== 'function' || limit <= 0) {
        return { fieldsBreakdown: breakdown, internalTocHyperlinkFields, userHyperlinkFields, truncated: false }
    }
    const typeNameByCode = {
        13: 'TOC', 37: 'PAGEREF', 88: 'HYPERLINK', 33: 'PAGE', 26: 'NUMPAGES',
        3: 'REF', 12: 'SEQ', 31: 'DATE', 32: 'TIME', 29: 'FILENAME'
    }
    for (let i = 1; i <= limit; i++) {
        let f = null
        try { f = doc.Fields.Item(i) } catch { f = null }
        if (!f) continue
        const t = Number(f.Type)
        let code = ''
        try { code = String((f.Code && f.Code.Text) || '').trim() } catch { code = '' }
        let label = typeNameByCode[t] || ''
        if (!label) {
            const m = /^([A-Z]+)/i.exec(code)
            label = m ? m[1].toUpperCase() : 'other'
        }
        if (label === 'HYPERLINK') {
            if (/\\l\s*"?_Toc\d+"?/i.test(code) || /\b_Toc\d+\b/i.test(code)) internalTocHyperlinkFields++
            else userHyperlinkFields++
        }
        breakdown[label] = (breakdown[label] || 0) + 1
    }
    return { fieldsBreakdown: breakdown, internalTocHyperlinkFields, userHyperlinkFields, truncated: fieldsTotal > limit }
}

/**
 * 清理未被任何活跃目录超链接引用的孤立 `_Toc\d+` 内部书签（真机踩坑：WPS 每次重建目录都会新建一批 `_Toc*`，旧的不会自动清理）。
 * 绝不触碰用户书签或 `_Ref`/`_Hlk`/`_GoBack`。
 */
export function pruneOrphanTocBookmarks(doc) {
    const bms = doc && doc.Bookmarks
    if (!bms) return 0
    const hasToc = countTocs(doc) > 0
    const liveTargets = new Set()
    if (hasToc && doc.Hyperlinks) {
        const hn = countHyperlinks(doc)
        for (let i = 1; i <= hn; i++) {
            try {
                const sub = String((doc.Hyperlinks.Item(i) && doc.Hyperlinks.Item(i).SubAddress) || '')
                if (TOC_HL_SUB_RE.test(sub)) liveTargets.add(sub.toLowerCase())
            } catch { /* ignore */ }
        }
    }
    let pruned = 0
    const total = safeCount(bms)
    for (let i = total; i >= 1; i--) {
        try {
            const b = bms.Item(i)
            const nm = String((b && b.Name) || '')
            if (!TOC_HL_SUB_RE.test(nm)) continue
            if (!hasToc || !liveTargets.has(nm.toLowerCase())) {
                if (typeof b.Delete === 'function') {
                    b.Delete()
                    pruned++
                }
            }
        } catch { /* ignore */ }
    }
    return pruned
}

export function hashParaText(s) {
    // 纯标点非空段（如「—」「——」「。」）经 normMatchText 会变空串，回落到 trim() 原文避免并入空段哈希族
    const str = normMatchText(s) || String(s || '').trim() || '__empty__'
    let h = 2166136261
    for (let i = 0; i < str.length; i++) {
        h ^= str.charCodeAt(i)
        h = Math.imul(h, 16777619)
    }
    return (h >>> 0).toString(16).padStart(8, '0')
}

/** 读取主文档各表格的 [start, end) 字符范围与各行行末标记偏移 rowEndStarts，用于区分单元格段落与行末空段。 */
function readTableRanges(doc) {
    const out = []
    const tc = countTables(doc)
    if (!tc || !doc || !doc.Tables || typeof doc.Tables.Item !== 'function') return out
    for (let t = 1; t <= tc; t++) {
        try {
            const tbl = doc.Tables.Item(t)
            const tr = tbl && tbl.Range
            const s = Number(tr && tr.Start)
            const e = Number(tr && tr.End)
            if (!Number.isFinite(s) || !Number.isFinite(e) || e <= s) continue
            const rowEndStarts = new Set()
            const rn = Number(tbl.Rows && tbl.Rows.Count) || 0
            // 大表（>100 行）跳过逐行 COM 探测，保留表格整体 [start, end) 区间判断 inTable，防止 50 页文档卡顿
            if (rn > 0 && rn <= 100) {
                for (let r = 1; r <= rn; r++) {
                    try {
                        const rr = tbl.Rows.Item(r) && tbl.Rows.Item(r).Range
                        const re = Number(rr && rr.End)
                        if (Number.isFinite(re) && re > s) rowEndStarts.add(re - 1)
                    } catch { /* ignore */ }
                }
            }
            out.push({ start: s, end: e, rowEndStarts })
        } catch { /* ignore */ }
    }
    return out
}

/** 统一统计所有表格单元格非空白字符数（不含单元格标记符）。 */
export function readTableChars(doc) {
    let total = 0
    const tc = countTables(doc)
    if (!tc || !doc || !doc.Tables || typeof doc.Tables.Item !== 'function') return 0
    for (let t = 1; t <= tc; t++) {
        try {
            const tbl = doc.Tables.Item(t)
            const rn = Number(tbl && tbl.Rows && tbl.Rows.Count) || 0
            const cn = Number(tbl && tbl.Columns && tbl.Columns.Count) || 0
            for (let r = 1; r <= rn; r++) {
                for (let c = 1; c <= cn; c++) {
                    try { total += cleanWordText(tbl.Cell(r, c).Range.Text).replace(/\s+/g, '').length } catch { /* ignore */ }
                }
            }
        } catch { /* ignore */ }
    }
    return total
}

/** 判断某段是否属于表格单元格（当 doc.Tables 范围完整覆盖时纯内存 O(T) 判定，避免逐段触发高开销的 Information(12) 布局引擎查询）。 */
function isParaInTable(p, start, tableRanges, totalTables = 0, cachedRange = null) {
    if (!totalTables) return false
    const rangesComplete = Array.isArray(tableRanges) && tableRanges.length >= totalTables
    if (Array.isArray(tableRanges) && tableRanges.length && Number.isFinite(start)) {
        for (const tr of tableRanges) {
            if (start >= tr.start && start < tr.end) return true
        }
        if (rangesComplete) return false
    }
    try {
        const rng = cachedRange || (p && p.Range)
        if (rng && typeof rng.Information === 'function') {
            const v = rng.Information(12 /* wdWithInTable */)
            if (v === true || v === -1 || v === 1) return true
            if (v === false || v === 0) return false
        }
    } catch { /* ignore */ }
    return false
}

/** 计算正文段落非空白字符总数（排除表格单元格段落，避免与 tableChars 重复计数）。 */
export function countBodyWords(items) {
    let sum = 0
    for (const it of (items || [])) {
        if (it && !it.inTable) sum += countWordsInText(it.text)
    }
    return sum
}

/** 查找「参考文献」章节的结束段号（遇到后续标题、表格单元格或题注即止，避免把文末追加表/图题误判为文献条目）。 */
export function findReferencesRangeEnd(items, refSectionIdx) {
    if (!(refSectionIdx > 0)) return 0
    for (const it of (items || [])) {
        if (!it || it.index <= refSectionIdx) continue
        if ((it.level || 0) > 0) return it.index
        if (it.inTable) return it.index
        const trimmed = String(it.text || '').trim()
        if (trimmed && CAPTION_RE.test(trimmed)) return it.index
    }
    return Infinity
}

/** 扫描表格空单元格并返回总数与最多 20 个 [row, col] 坐标（供 audit_doc 与 manage_word_table(list) 复用）。 */
export function scanTableBlankCells(tbl, coordLimit = 20) {
    const rN = Number(tbl && tbl.Rows && tbl.Rows.Count) || 0
    const cN = Number(tbl && tbl.Columns && tbl.Columns.Count) || 0
    let blankCells = 0
    let mergedCellsSkipped = 0
    const blankCellCoords = []
    for (let r = 1; r <= rN; r++) {
        for (let c = 1; c <= cN; c++) {
            try {
                const cellTxt = cleanWordText(tbl.Cell(r, c).Range.Text).trim()
                if (!cellTxt) {
                    blankCells++
                    if (blankCellCoords.length < coordLimit) blankCellCoords.push([r, c])
                }
            } catch {
                mergedCellsSkipped++
            }
        }
    }
    return {
        rows: rN,
        cols: cN,
        blankCells,
        blankCellCoords,
        ...(blankCells > coordLimit ? { blankCellCoordsTruncated: true } : {}),
        ...(mergedCellsSkipped ? { mergedCellsSkipped } : {})
    }
}

/** 读取表格各列宽度（cm），遇到 WPS wdUndefined(9999999) 或异常值返回 null。 */
export function readColWidthsCm(tbl) {
    const cn = Number(tbl && tbl.Columns && tbl.Columns.Count) || 0
    if (!cn || !tbl.Columns || typeof tbl.Columns.Item !== 'function') return []
    const out = []
    for (let c = 1; c <= cn; c++) {
        try {
            const w = Number(tbl.Columns.Item(c).Width)
            out.push(Number.isFinite(w) && w > 0 && w < 10000 ? ptToCm(w) : null)
        } catch { out.push(null) }
    }
    return out
}

/** 根据 PageSetup 摘要或原始 COM PageSetup 计算版心可用文本宽度（cm）。 */
export function getUsableTextWidthCm(psOrSummary) {
    if (!psOrSummary) return null
    const readNum = (summaryKey, rawKey) => {
        if (psOrSummary[summaryKey] !== undefined && Number.isFinite(Number(psOrSummary[summaryKey]))) {
            return Number(psOrSummary[summaryKey])
        }
        if (rawKey && psOrSummary[rawKey] !== undefined && Number.isFinite(Number(psOrSummary[rawKey]))) {
            return ptToCm(psOrSummary[rawKey])
        }
        return NaN
    }
    const pageW = readNum('pageWidthCm', 'PageWidth')
    const left = readNum('marginLeftCm', 'LeftMargin')
    const right = readNum('marginRightCm', 'RightMargin')
    const gutter = Number.isFinite(readNum('gutterCm', 'Gutter')) ? readNum('gutterCm', 'Gutter') : 0
    if (!Number.isFinite(pageW) || !Number.isFinite(left) || !Number.isFinite(right) || pageW <= 0) return null
    const usable = Math.round((pageW - left - right - gutter) * 100) / 100
    return usable > 0 ? usable : null
}

/** 定位脚注/尾注锚点所在段落（优先 Note.Reference.Start，回退原始段落 Range.Text 中的 \\u0002）。 */
export function locateNoteAnchor(note, paras, refSectionIdx = -1, refEndIdx = 0) {
    let hit = null
    let pos = NaN
    try {
        const refRng = note && note.Reference
        if (refRng && refRng.Start != null) pos = Number(refRng.Start)
    } catch { pos = NaN }
    if (Number.isFinite(pos) && Array.isArray(paras) && paras.length) {
        for (const p of paras) {
            if (pos >= p.start && pos < p.end) { hit = p; break }
        }
        if (!hit && pos >= paras[paras.length - 1].start) hit = paras[paras.length - 1]
    }
    if (!hit && Array.isArray(paras)) {
        for (const p of paras) {
            try {
                if (/\u0002/.test(String((p.ref && p.ref.Range && p.ref.Range.Text) || ''))) {
                    hit = p
                    break
                }
            } catch { /* ignore */ }
        }
    }
    if (!hit) return null
    const inRef = refSectionIdx > 0 && hit.index > refSectionIdx && hit.index < refEndIdx
    return {
        anchorParaIndex: hit.index,
        anchorParaRef: hit.paraRef,
        anchorInTable: !!hit.inTable,
        anchorInReferences: !!inRef
    }
}

/** 定位批注锚点所在段落（读取 Comment.Scope.Start）。 */
export function locateCommentAnchor(comment, paras, refSectionIdx = -1, refEndIdx = 0) {
    let pos = NaN
    try {
        const sc = comment && comment.Scope
        if (sc && sc.Start != null) pos = Number(sc.Start)
    } catch { pos = NaN }
    if (!Number.isFinite(pos) || !Array.isArray(paras) || !paras.length) return null
    let hit = null
    for (const p of paras) {
        if (pos >= p.start && pos < p.end) { hit = p; break }
    }
    if (!hit && pos >= paras[paras.length - 1].start) hit = paras[paras.length - 1]
    if (!hit) return null
    const inRef = refSectionIdx > 0 && hit.index > refSectionIdx && hit.index < refEndIdx
    return {
        anchorParaIndex: hit.index,
        anchorParaRef: hit.paraRef,
        anchorInTable: !!hit.inTable,
        anchorInReferences: !!inRef
    }
}

let _paraScanCache = { fp: '', at: 0, list: null }
const PARA_SCAN_TTL = 3000

/** 清空段落扫描缓存（写操作、回滚、切文档后调用）。 */
export function invalidateWordDocCache() {
    _paraScanCache = { fp: '', at: 0, list: null }
}

/** 单次 COM 批量读取全文并按 \\r 切分段落；仅当段落数与 expectedCount 严格 1:1 对齐时返回数组，否则返回 null。 */
export function tryBulkParagraphTexts(doc, expectedCount) {
    if (!doc || !doc.Content || !(expectedCount > 0)) return null
    try {
        const raw = doc.Content.Text
        if (typeof raw !== 'string') return null
        const parts = raw.split(/\r\u0007|\r/)
        if (parts.length === expectedCount + 1 && parts[parts.length - 1] === '') parts.pop()
        return parts.length === expectedCount ? parts : null
    } catch {
        return null
    }
}

/** 轻量 O(1) 文档指纹，用于大文档缓存与轮询去抖（不遍历段落）。 */
export function docFingerprint(doc) {
    if (!doc) return ''
    let saved = 1
    try { saved = doc.Saved === false ? 0 : 1 } catch { saved = 1 }
    return `${docKey(doc)}|${countParas(doc)}|${docTotalChars(doc)}|${countTables(doc)}|${countTocs(doc)}|${countSections(doc)}|${countRevisions(doc)}|${saved}`
}

export function readAllParagraphs(doc, opt = {}) {
    const isFullScan = opt.start === undefined && opt.end === undefined && !opt.skipTableRanges
    const fp = isFullScan ? docFingerprint(doc) : ''
    if (isFullScan && opt.allowCache === true && _paraScanCache.list && _paraScanCache.fp === fp && (Date.now() - _paraScanCache.at < PARA_SCAN_TTL)) {
        return _paraScanCache.list
    }
    const n = countParas(doc)
    const from = opt.start !== undefined ? Math.max(1, Math.floor(Number(opt.start))) : 1
    const to = opt.end !== undefined ? Math.min(n, Math.floor(Number(opt.end))) : n
    const list = []
    const seenHash = new Map()
    const totalTables = opt.skipTableRanges ? 0 : countTables(doc)
    const tableRanges = totalTables > 0 ? readTableRanges(doc) : []
    let cursor = 0
    // WPS/Word COM 中 Paragraphs.Item(i) 为 O(i)，整篇顺序遍历退化成 O(N^2)；优先用 O(1) 链表 Next() 推进，缺省再回退 Item(i)
    let curPara = null
    let useNextChain = false
    if (from <= to) {
        try {
            curPara = (from === 1 && doc.Paragraphs && doc.Paragraphs.First)
                ? doc.Paragraphs.First
                : doc.Paragraphs.Item(from)
            useNextChain = !!(curPara && typeof curPara.Next === 'function')
        } catch {
            curPara = null
            useNextChain = false
        }
    }
    for (let i = from; i <= to; i++) {
        let p = null
        if (i === from && curPara) {
            p = curPara
        } else if (useNextChain) {
            try { curPara = curPara ? curPara.Next() : null } catch { curPara = null; useNextChain = false }
            p = curPara
        }
        if (!p) {
            try { p = doc.Paragraphs.Item(i) } catch { p = null }
        }
        if (!p) continue
        // 缓存单次 p.Range 代理，避免同一段 3~4 次重复跨进程读取 Range
        let rng = null
        try { rng = p.Range } catch { rng = null }
        const rawTxt = (() => { try { return rng && rng.Text != null ? String(rng.Text) : '' } catch { return '' } })()
        const pbMatches = rawTxt.match(/[\f\u000c]/g)
        const pageBreakCount = pbMatches ? pbMatches.length : 0
        const text = cleanWordText(rawTxt)
        let start = cursor
        let end = cursor + text.length + 1
        try {
            if (rng) {
                const rs = Number(rng.Start)
                const re = Number(rng.End)
                if (Number.isFinite(rs)) start = rs
                if (Number.isFinite(re)) end = re
            }
        } catch { /* ignore */ }
        cursor = end
        const h = hashParaText(text)
        const occ = (seenHash.get(h) || 0) + 1
        seenHash.set(h, occ)
        const inTable = isParaInTable(p, start, tableRanges, totalTables, rng)
        let isTableRowEnd = false
        if (inTable && !text.trim()) {
            const matchedTbl = tableRanges.find((tr) => start >= tr.start && start < tr.end)
            if (matchedTbl && matchedTbl.rowEndStarts && matchedTbl.rowEndStarts.has(start)) {
                isTableRowEnd = true
            } else if (/^\r?\u0007$/.test(rawTxt)) {
                try {
                    if (rng && rng.Cells && Number(rng.Cells.Count) === 0) isTableRowEnd = true
                } catch { /* ignore */ }
            }
        }
        const style = paraStyleName(p)
        list.push({
            index: i,
            // 轻量无副作用稳定引用（不建书签、不改文档）：增删其他段落后仍可定位同一段落
            paraRef: occ === 1 ? `p_${h}` : `p_${h}_${occ}`,
            _baseHash: h,
            style,
            level: paraLevel(p, style),
            text,
            rawText: rawTxt,
            start,
            end,
            ...(pageBreakCount ? { hasPageBreak: true, pageBreakCount } : {}),
            ...(inTable ? { inTable: true, ...(isTableRowEnd ? { isTableRowEnd: true } : {}) } : {}),
            ref: p
        })
    }
    // 统一按 baseHash 碰撞次数标记 paraRefAmbiguous（而非仅看文本是否为空），
    // 确保首条重复项与纯标点/重复正文同族全部如实预警。
    for (const item of list) {
        const cnt = seenHash.get(item._baseHash) || 1
        item.paraRefAmbiguous = cnt > 1
        delete item._baseHash
    }
    if (isFullScan && fp) {
        _paraScanCache = { fp, at: Date.now(), list }
    }
    return list
}

export function escapeRegex(s) {
    return String(s || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

export function normMatchText(s) {
    return String(s || '').replace(/\s+/g, '').replace(/[，。；：！？、“”‘’（）()\[\]【】《》.,;:!?\-—…·]/g, '').toLowerCase()
}

function diceSimilarity(a, b) {
    if (!a || !b) return 0
    if (a === b) return 1
    if (a.length < 2 || b.length < 2) return a.includes(b) || b.includes(a) ? 0.8 : 0
    const grams = new Map()
    for (let i = 0; i < a.length - 1; i++) {
        const g = a.slice(i, i + 2)
        grams.set(g, (grams.get(g) || 0) + 1)
    }
    let hit = 0
    for (let i = 0; i < b.length - 1; i++) {
        const g = b.slice(i, i + 2)
        const c = grams.get(g) || 0
        if (c > 0) { hit++; grams.set(g, c - 1) }
    }
    return (2 * hit) / ((a.length - 1) + (b.length - 1))
}

export function buildSections(all) {
    const heads = all.filter((it) => it.level > 0 && it.text.trim())
    const sections = []
    for (let hi = 0; hi < heads.length; hi++) {
        const h = heads[hi]
        let endPara = all.length
        for (let hj = hi + 1; hj < heads.length; hj++) {
            if (heads[hj].level <= h.level) { endPara = heads[hj].index - 1; break }
        }
        if (REF_TITLE_RE.test(h.text.trim())) {
            const refEnd = findReferencesRangeEnd(all, h.index)
            if (refEnd < Infinity && refEnd - 1 < endPara) endPara = refEnd - 1
        }
        const nextAnyHead = heads[hi + 1] ? heads[hi + 1].index - 1 : all.length
        const directSlice = all.slice(h.index, nextAnyHead)
        const fullSlice = all.slice(h.index, endPara)
        const hasChildHeading = hi + 1 < heads.length && heads[hi + 1].index <= endPara
        const directNonEmpty = directSlice.filter((x) => x.text.trim()).length
        const fullNonEmpty = fullSlice.filter((x) => x.text.trim()).length
        const words = fullSlice.reduce((s, x) => s + countWordsInText(x.text), 0)
        sections.push({
            headingIndex: h.index,
            level: h.level,
            headingText: h.text.trim().slice(0, 80),
            startPara: h.index,
            endPara,
            bodyStart: Math.min(h.index + 1, endPara + 1),
            bodyEnd: endPara,
            bodyCount: fullNonEmpty,
            directBodyCount: directNonEmpty,
            hasChildHeading,
            words
        })
    }
    return sections
}

/** 读取段落实际生效的字体/字号/对齐/行距/缩进/底纹属性（遇 WPS 混合态 9999999 标 mixed 并置 null）。 */
export function readParaFormat(p) {
    if (!p) return null
    const ALIGN_NAMES = { 0: 'left', 1: 'center', 2: 'right', 3: 'justify', 4: 'distributed' }
    const RULE_NAMES = { 0: 'single', 1: '1.5', 2: 'double', 3: 'atLeast', 4: 'exact', 5: 'multiple' }
    const mixed = []
    const isUndef = (v) => v === 9999999 || v === -9999999 || v === 9999998
    const bgrToHex = (v) => {
        if (!Number.isFinite(v) || v < 0 || isUndef(v)) return null
        const n = Math.floor(v)
        const r = n & 0xff
        const g = (n >> 8) & 0xff
        const b = (n >> 16) & 0xff
        return '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase()
    }
    const out = {}
    try {
        const f = p.Range && p.Range.Font
        if (f) {
            const nameEa = f.NameFarEast
            if (nameEa && typeof nameEa === 'string' && nameEa.trim()) out.fontNameEastAsia = nameEa.trim()
            const nameAscii = f.NameAscii || f.Name
            if (nameAscii && typeof nameAscii === 'string' && nameAscii.trim()) out.fontNameAscii = nameAscii.trim()
            const sz = Number(f.Size)
            if (Number.isFinite(sz)) {
                if (isUndef(sz)) { out.size = null; mixed.push('size') }
                else if (sz > 0 && sz < 1000) out.size = Math.round(sz * 10) / 10
            }
            const bold = Number(f.Bold)
            if (isUndef(bold)) { out.bold = null; mixed.push('bold') }
            else if (f.Bold !== undefined) out.bold = bold === -1 || f.Bold === true
            const italic = Number(f.Italic)
            if (isUndef(italic)) { out.italic = null; mixed.push('italic') }
            else if (f.Italic !== undefined) out.italic = italic === -1 || f.Italic === true
            const color = Number(f.Color)
            if (isUndef(color)) { out.color = null; mixed.push('color') }
            else if (Number.isFinite(color) && color >= 0) out.color = bgrToHex(color)
        }
    } catch { /* ignore */ }
    try {
        const pf = p.Format
        if (pf) {
            const al = Number(pf.Alignment)
            if (isUndef(al)) { out.align = null; mixed.push('align') }
            else if (ALIGN_NAMES[al] !== undefined) out.align = ALIGN_NAMES[al]
            const rule = Number(pf.LineSpacingRule)
            if (RULE_NAMES[rule] !== undefined) out.lineSpacingRule = RULE_NAMES[rule]
            const ls = Number(pf.LineSpacing)
            if (Number.isFinite(ls) && !isUndef(ls) && ls > 0) out.lineSpacing = Math.round(ls * 100) / 100
            const fli = Number(pf.FirstLineIndent)
            if (Number.isFinite(fli) && !isUndef(fli)) out.firstLineIndent = Math.round(fli * 100) / 100
            const sb = Number(pf.SpaceBefore)
            if (Number.isFinite(sb) && !isUndef(sb)) out.spaceBefore = Math.round(sb * 100) / 100
            const sa = Number(pf.SpaceAfter)
            if (Number.isFinite(sa) && !isUndef(sa)) out.spaceAfter = Math.round(sa * 100) / 100
            const bg = pf.Shading && Number(pf.Shading.BackgroundPatternColor)
            if (Number.isFinite(bg) && bg >= 0 && bg !== 16777215 && !isUndef(bg)) out.shadingColor = bgrToHex(bg)
        }
    } catch { /* ignore */ }
    if (mixed.length) out.mixed = mixed
    return out
}

export function resolveParaIndex(doc, ref, cache = null) {
    if (typeof ref === 'number' || (typeof ref === 'string' && /^\d+$/.test(ref.trim()))) {
        const total = cache ? cache.length : countParas(doc)
        const idx = Math.floor(Number(ref))
        if (!Number.isFinite(idx) || idx < 1 || idx > total) {
            throw codedError('ENOENT', `段落编号 P${ref} 超出范围（当前共 ${total} 段）`, {
                hint: total > 0 ? `请传 1..${total} 之间的段号，或先 read_doc({ startPara: 1 }) 确认实际段落。` : '当前文档为空，可先用 insert_text 写入正文。'
            })
        }
        return idx
    }
    const all = cache || readAllParagraphs(doc)
    const total = all.length
    const q = String(ref || '').trim()
    if (!q) {
        throw codedError('EARGS', '请提供有效段落号、paraRef 或 match 定位文本', {
            hint: '示例：{ paraIndex: 3 }、{ match: "p_a1b2c3d4" } 或 { match: "一、引言" }。'
        })
    }
    if (/^p_[0-9a-f]{8}(?:_\d+)?$/i.test(q)) {
        const refHit = all.find((x) => x.paraRef && x.paraRef.toLowerCase() === q.toLowerCase())
        if (refHit) return refHit.index
        throw codedError('ENOENT', `文档中未找到稳定段落引用「${q}」（该段可能已被删除或修改正文）`, {
            hint: '请重新调用 read_doc 获取最新 paraRef 或改用 match 关键词定位。'
        })
    }
    const qn = normMatchText(q)
    const hit = all.find((x) => x.text.trim() === q) ||
        all.find((x) => x.text.trim().startsWith(q)) ||
        all.find((x) => x.text.includes(q)) ||
        (qn ? (all.find((x) => normMatchText(x.text) === qn) ||
            all.find((x) => normMatchText(x.text).startsWith(qn)) ||
            all.find((x) => normMatchText(x.text).includes(qn))) : null)
    if (hit) return hit.index

    const ranked = all
        .filter((x) => x.text.trim())
        .map((x) => {
            const tn = normMatchText(x.text)
            const sim = Math.max(diceSimilarity(qn, tn), qn.length >= 6 && tn.includes(qn.slice(0, 6)) ? 0.68 : 0)
            return { index: x.index, score: Number(sim.toFixed(2)), preview: x.text.trim().slice(0, 60) }
        })
        .sort((a, b) => b.score - a.score)
        .slice(0, 3)

    if (ranked.length && ranked[0].score >= 0.78 && (!ranked[1] || ranked[0].score - ranked[1].score >= 0.12)) {
        return ranked[0].index
    }
    throw codedError('ENOENT', `文档中未找到匹配文本「${q}」的段落`, {
        candidates: ranked,
        hint: ranked.length ? `最接近段落：${ranked.map((c) => `P${c.index}(${Math.round(c.score * 100)}%)「${c.preview}」`).join('；')}` : '请先 read_doc 查看实际段落号。'
    })
}

export function resolveTargetList(doc, opt = {}, defaultAll = false) {
    const all = readAllParagraphs(doc)
    const total = all.length
    if (total === 0) {
        throw codedError('ENOENT', '文档为空，没有任何段落', {
            hint: '请先调用 insert_text 写入内容后再执行段落定位或格式化。'
        })
    }
    const scope = String(opt.scope || 'all').toLowerCase()
    const applyScope = (list) => {
        if (scope === 'body') return list.filter((i) => all[i - 1] && all[i - 1].level === 0)
        if (scope === 'heading') return list.filter((i) => all[i - 1] && all[i - 1].level > 0)
        return list
    }
    if (opt.section !== undefined && opt.section !== '') {
        const sections = buildSections(all)
        const ref = String(opt.section).trim()
        const sec = (/^\d+$/.test(ref) ? sections.find((s) => s.headingIndex === Number(ref)) : null) ||
            sections.find((s) => s.headingText === ref) ||
            sections.find((s) => s.headingText.includes(ref) || normMatchText(s.headingText).includes(normMatchText(ref)))
        if (!sec) {
            throw codedError('ENOENT', `未找到章节「${ref}」`, {
                availableSections: sections.map((s) => `P${s.headingIndex}:${s.headingText}`)
            })
        }
        const indices = []
        for (let i = sec.startPara; i <= sec.endPara; i++) {
            const p = all[i - 1]
            if (!p) continue
            if (scope === 'body' && p.level > 0) continue
            if (scope === 'heading' && p.level === 0) continue
            indices.push(i)
        }
        return { indices, all, section: sec }
    }
    if (Array.isArray(opt.paraRefs) && opt.paraRefs.length) {
        const set = new Set(opt.paraRefs.map((item) => resolveParaIndex(doc, item, all)))
        return { indices: applyScope([...set].sort((a, b) => a - b)), all }
    }
    if (opt.paraRef) {
        const first = resolveParaIndex(doc, opt.paraRef, all)
        const cnt = Number.isFinite(Number(opt.count)) && Number(opt.count) > 1 ? Math.floor(Number(opt.count)) : 1
        const indices = []
        for (let i = first; i <= Math.min(total, first + cnt - 1); i++) indices.push(i)
        return { indices: applyScope(indices), all }
    }
    if (Array.isArray(opt.paragraphs) && opt.paragraphs.length) {
        const set = new Set(opt.paragraphs.map((item) => resolveParaIndex(doc, item, all)))
        return { indices: applyScope([...set].sort((a, b) => a - b)), all }
    }
    if (opt.match) {
        const first = resolveParaIndex(doc, opt.match, all)
        const cnt = Number.isFinite(Number(opt.count)) && Number(opt.count) > 1 ? Math.floor(Number(opt.count)) : 1
        const indices = []
        for (let i = first; i <= Math.min(total, first + cnt - 1); i++) indices.push(i)
        return { indices: applyScope(indices), all }
    }
    if (opt.paraIndex !== undefined && opt.startPara === undefined && opt.endPara === undefined) {
        const idx = resolveParaIndex(doc, opt.paraIndex, all)
        return { indices: applyScope([idx]), all }
    }
    if (opt.startPara !== undefined || opt.endPara !== undefined) {
        const start = opt.startPara !== undefined ? Math.floor(Number(opt.startPara)) : 1
        const end = opt.endPara !== undefined ? Math.floor(Number(opt.endPara)) : start
        if (!Number.isFinite(start) || start < 1 || end < start || end > total) {
            throw codedError('EARGS', `段落范围 P${opt.startPara}..P${opt.endPara ?? opt.startPara} 非法（共 ${total} 段）`, {
                hint: `需满足 1 <= startPara <= endPara <= ${total}；不确定段号可先调 read_doc({ outlineOnly: true })。`
            })
        }
        const indices = []
        for (let i = start; i <= end; i++) indices.push(i)
        return { indices, all }
    }
    if (defaultAll) return { indices: all.map((x) => x.index), all }
    throw codedError('EARGS', '请指定 startPara/endPara、paragraphs 数组、section 或 match 匹配文本', {
        hint: '示例：{ startPara: 2, endPara: 5 }、{ paraIndex: 3 }、{ match: "引言" } 或 { section: "一、概述" }。'
    })
}

export function assertValidEnum(val, allowed, label) {
    const k = String(val ?? '').toLowerCase().trim()
    if (!allowed.includes(k)) {
        throw codedError('EARGS', `无效参数 ${label}="${val}"`, { hint: `可选：${allowed.join(' / ')}` })
    }
    return k
}

export function resolveAnchorRange(doc, opt = {}) {
    const hasAnchor = opt.paraIndex !== undefined || !!opt.match
    const rawPos = opt.position === undefined || opt.position === null || opt.position === '' ? (hasAnchor ? 'after' : 'end') : opt.position
    const pos = assertValidEnum(rawPos, ['end', 'start', 'selection', 'cursor', 'after', 'before'], 'position')
    if (pos === 'selection' || pos === 'cursor') {
        try {
            const sel = app().Selection
            if (sel && sel.Range) return { rng: sel.Range, mode: 'selection', targetIdx: null }
            if (sel && typeof sel.Start === 'number') {
                return { rng: doc.Range(sel.Start, sel.End != null ? sel.End : sel.Start), mode: 'selection', targetIdx: null }
            }
        } catch { /* 回退文末 */ }
    }
    if (pos === 'after' || pos === 'before') {
        if (opt.paraIndex === undefined && !opt.match) {
            throw codedError('EARGS', `position="${pos}" 必须同时指定 paraIndex 或 match 锚点`, {
                hint: '如不按段落锚定，请改用 position:"end" / "start" / "selection"。'
            })
        }
        const idx = resolveParaIndex(doc, opt.match || opt.paraIndex)
        const r = doc.Paragraphs.Item(idx).Range
        const docMax = Math.max(0, (Number(doc.Content && doc.Content.End) || 1) - 1)
        const pt = pos === 'before' ? r.Start : Math.min(r.End, docMax)
        return { rng: doc.Range(pt, pt), mode: pos, targetIdx: idx }
    }
    if (pos === 'start') return { rng: doc.Range(0, 0), mode: 'start', targetIdx: 1 }
    const endPos = Math.max(0, (Number(doc.Content && doc.Content.End) || 1) - 1)
    return { rng: doc.Range(endPos, endPos), mode: 'end', targetIdx: countParas(doc) + 1 }
}

/**
 * 把 cleanWordText(raw) 上的字符偏移精确映射回 doc.Range 的原始偏移。
 *
 * 当段落含脚注锚点(\u0002)、分页符(\f/\u000c)或域代码时，直接用 `it.start + cleanOffset`
 * 会左偏并覆盖错误字符甚至破坏脚注/超链接域。这里逐字符对齐 rawText → cleanText。
 */
export function cleanRangeToRawRange(paraItem, cleanOffset, cleanLen) {
    const baseStart = Number(paraItem && paraItem.start) || 0
    const raw = typeof (paraItem && paraItem.rawText) === 'string'
        ? paraItem.rawText
        : (() => { try { return String((paraItem && paraItem.ref && paraItem.ref.Range && paraItem.ref.Range.Text) ?? '') } catch { return '' } })()
    const clean = String((paraItem && paraItem.text) ?? '')
    // 快路径：无被 cleanWordText 剥离的隐藏字符，偏移 1:1 对应
    if (!raw || !/[\u0002\f\u000c]/.test(raw)) {
        return { start: baseStart + cleanOffset, end: baseStart + cleanOffset + cleanLen }
    }
    const strippedTail = raw.replace(/[\r\u0007\u000b]+$/g, '')
    const map = []
    for (let ri = 0; ri < strippedTail.length; ri++) {
        const ch = strippedTail[ri]
        if (ch === '\u0002' || ch === '\f' || ch === '\u000c') continue
        map.push(ri)
    }
    if (map.length !== clean.length) {
        return { start: baseStart + cleanOffset, end: baseStart + cleanOffset + cleanLen }
    }
    const rawStartOff = cleanOffset < map.length ? map[cleanOffset] : strippedTail.length
    const rawEndOff = cleanLen <= 0
        ? rawStartOff
        : ((cleanOffset + cleanLen - 1) < map.length ? (map[cleanOffset + cleanLen - 1] + 1) : strippedTail.length)
    return { start: baseStart + rawStartOff, end: baseStart + rawEndOff }
}

/**
 * 安全替换单个段落的正文内容（排除尾部 \r 或表格单元格尾 \r\u0007 标记）。
 *
 * 真机踩坑：WPS COM 的 `para.Range.Text` 包含段尾 `\r` 换行符（表格单元格内为 `\r\u0007` 2 字符）；
 * 直接整段赋值会把段落/单元格标记一并删掉，导致下一段被静默合并或表格结构抛错。
 */
export function setParagraphBodyText(doc, para, nextText) {
    const s = String(nextText ?? '')
    const pRng = para && para.Range
    if (!pRng) return false
    const start = Number(pRng.Start)
    const end = Number(pRng.End)
    const raw = String(pRng.Text ?? '')
    if (/^\r?\u0007$/.test(raw)) {
        throw codedError('EARGS', '不能直接改写表格行尾标记段落（\\r\\u0007）', {
            hint: '修改表格内容请使用 manage_word_table({ action: "write_cell" | "write_data" })。'
        })
    }
    const hasCellBreak = /\r\u0007$/.test(raw)
    const hasTrailingBreak = /[\r\n]$/.test(raw)
    const trailLen = hasCellBreak ? 2 : (hasTrailingBreak ? 1 : 0)
    if (trailLen > 0 && Number.isFinite(start) && Number.isFinite(end) && end >= start + trailLen && typeof doc.Range === 'function') {
        const bodyRng = doc.Range(start, end - trailLen)
        bodyRng.Text = s
        return true
    }
    pRng.Text = s
    return true
}

/**
 * 按内置样式 ID → 本地化中文名 → 英文名的顺序应用段落样式。
 *
 * 真机踩坑：不同语言/模板的 WPS 可能拒绝字符串样式名（如 `"标题 1"` 或 `"Heading 1"`），
 * 优先走内置数字常量（`wdStyleNormal=-1`、`wdStyleHeading1=-2`…）最稳。
 */
export function applyParagraphStyle(doc, para, styleName, level) {
    if (!para) return
    const assignStyle = (candidates) => {
        for (const c of candidates) {
            if (c === undefined || c === null || c === '') continue
            try {
                if (typeof c === 'number' && doc && doc.Styles) {
                    para.Style = doc.Styles.Item(c)
                    return true
                }
                para.Style = c
                return true
            } catch { /* 尝试下一候选 */ }
        }
        return false
    }

    if (level === 0 || (styleName && /^(正文|normal)$/i.test(String(styleName).trim()))) {
        assignStyle([-1, '正文', 'Normal'])
        try { if (para.Format) para.Format.OutlineLevel = 10 } catch { /* ignore */ }
        return
    }
    if (styleName) assignStyle([styleName])
    if (Number.isFinite(level) && level >= 1 && level <= 6) {
        assignStyle([-(level + 1), `标题 ${level}`, `Heading ${level}`])
        try { if (para.Format) para.Format.OutlineLevel = level } catch { /* ignore */ }
        try {
            if (para.Range && para.Range.Font) {
                para.Range.Font.Bold = true
                const sizeMap = { 1: 22, 2: 16, 3: 14, 4: 12 }
                if (sizeMap[level]) para.Range.Font.Size = sizeMap[level]
            }
        } catch { /* ignore */ }
    }
}

/**
 * 安全设置页面方向并避免真机 WPS/Word COM 的“二次互换”错乱。
 *
 * 真机踩坑：WPS COM 在赋值 `Orientation = 1`（横向）时会自动互换 `PageWidth`/`PageHeight`；
 * 若后续代码再无条件手动对调宽高，就会二次翻回 `landscape + 21×29.7` 导致版面错乱。
 * 因此仅当当前宽高大小关系与目标方向**不一致**时才交换。
 */
export function applyOrientationSafe(ps, wantLand) {
    if (!ps) return
    const target = wantLand ? 1 : 0
    ps.Orientation = target
    const w = Number(ps.PageWidth)
    const h = Number(ps.PageHeight)
    if (Number.isFinite(w) && Number.isFinite(h) && w > 0 && h > 0) {
        const disagree = (target === 1 && w < h) || (target === 0 && w > h)
        if (disagree) {
            ps.PageWidth = h
            ps.PageHeight = w
        }
    }
}

/**
 * 按片段序列安全写入页眉/页脚文本与域。
 *
 * 真机踩坑：WPS COM 在页眉/页脚内用 `Collapse` + `InsertAfter` 混插文本与域时会把顺序反转
 * （实测 `"— 3 —"` 变成 `"3 —"`，`"第 1 页 共 2 页"` 变成 `" 页1 页 共 2第 "`）。
 * 必须先写入带唯一占位符的纯文本模板，再**倒序** `Duplicate.SetRange` 替换为 `Fields.Add`。
 */
export function writeHeaderFooterSegments(hf, segments = []) {
    if (!hf || !hf.Range) return
    const r = hf.Range
    if (r.Fields && typeof r.Fields.Item === 'function') {
        for (let i = Number(r.Fields.Count) || 0; i >= 1; i--) {
            try { r.Fields.Item(i).Delete() } catch { /* ignore */ }
        }
    }
    const canSetRange = !!(r.Duplicate && typeof r.Duplicate.SetRange === 'function' && Number.isFinite(Number(r.Start)))
    if (canSetRange) {
        const fields = []
        let template = ''
        for (const seg of segments) {
            if (!seg) continue
            if (seg.field) {
                const token = `@@__F${fields.length}__@@`
                fields.push({ token, field: seg.field })
                template += token
            } else if (seg.text) {
                template += seg.text
            }
        }
        r.Text = template
        for (let i = fields.length - 1; i >= 0; i--) {
            const { token, field } = fields[i]
            const cur = String(hf.Range.Text || '')
            const pos = cur.indexOf(token)
            if (pos < 0) continue
            const baseStart = Number(hf.Range.Start)
            const fRng = hf.Range.Duplicate
            fRng.SetRange(baseStart + pos, baseStart + pos + token.length)
            if (fRng.Fields && typeof fRng.Fields.Add === 'function') fRng.Fields.Add(fRng, field)
            else if (hf.Range.Fields && typeof hf.Range.Fields.Add === 'function') hf.Range.Fields.Add(fRng, field)
        }
        return
    }
    // 兼容精简 Mock（无 Duplicate/SetRange）
    r.Text = ''
    for (const seg of segments) {
        if (!seg) continue
        if (seg.field) {
            if (r.Fields && typeof r.Fields.Add === 'function') r.Fields.Add(r, seg.field)
        } else if (seg.text) {
            r.Text = String(r.Text || '') + seg.text
        }
    }
}

/**
 * 统一读取目录域条目、页码、残余空行、域错误文本与各节页脚页码域状态（供 layout / review 复用）。
 *
 * 设计约束：`emptyTocs` 仅在宿主确实暴露了合法 `toc.Range` 范围（`s >= 0 && e > s`）时才判空，
 * 避免精简 Mock 或旧版宿主未展开域范围时产生假阳性误报。
 */
export function readTocAndFieldDetails(doc, itemsOpt = null, estimatedPagesOpt = null) {
    const items = itemsOpt || readAllParagraphs(doc)
    const tocCount = countTocs(doc)
    const estimatedPages = Number.isFinite(Number(estimatedPagesOpt)) && Number(estimatedPagesOpt) >= 1
        ? Number(estimatedPagesOpt)
        : estimateDocPages(doc, items)

    const tocErrorRe = /错误！\s*未找到目录项|Error!\s*Bookmark not defined|错误！\s*未定义书签|未找到目录项/i
    const tocPageTailRe = /(?:\t|\.{2,}|…+|→|\s{2,})\s*(\d+)\s*$/
    const tocStyleRe = /^(?:目录|toc)\s*[1-9]\d*$/i
    const headings = items.filter((it) => it.level >= 1 && it.level <= 6 && it.text.trim())
    const headingNormSet = new Set(headings.map((h) => normMatchText(h.text)))
    // 检测带 Word 自动编号（ListType > 0）的标题：WPS 会把自动编号拼进目录显示文本（如「三． 一、引言」），造成双重编号
    const autoNumberedHeadings = []
    for (const h of headings) {
        let lt = 0
        try { lt = Number(h.ref && h.ref.Range && h.ref.Range.ListFormat && h.ref.Range.ListFormat.ListType) || 0 } catch { lt = 0 }
        if (lt > 0) {
            autoNumberedHeadings.push({ index: h.index, level: h.level, listType: lt, text: h.text.trim().slice(0, 40) })
        }
    }

    const tocSpans = []
    const tocs = []
    const residualEmptyParagraphs = []
    const fieldErrors = []
    const staleEntries = []
    const emptyTocs = []

    for (const it of items) {
        if (tocErrorRe.test(it.text)) {
            fieldErrors.push({ index: it.index, preview: it.text.trim().slice(0, 60) })
        }
    }

    for (let i = 1; i <= tocCount; i++) {
        let t = null
        try { t = doc.TablesOfContents.Item(i) } catch { t = null }
        if (!t) continue
        const s = t.Range && Number.isFinite(Number(t.Range.Start)) ? Number(t.Range.Start) : -1
        const e = t.Range && Number.isFinite(Number(t.Range.End)) ? Number(t.Range.End) : -1
        if (s >= 0 && e > s) tocSpans.push({ start: s, end: e })

        const upper = Number(t.UpperHeadingLevel) || 1
        const lower = Number(t.LowerHeadingLevel) || 3
        const entries = []
        let emptyInside = 0
        for (const it of items) {
            const inRange = s >= 0 && e > s && it.start >= s && it.start < e
            if (!inRange) continue
            const trimmed = it.text.trim()
            if (!trimmed) {
                emptyInside++
                residualEmptyParagraphs.push({ index: it.index, style: it.style || '', reason: '目录域内残留空段' })
                continue
            }
            // 真机踩坑：WPS 的 toc.Range.End 常越界覆盖紧随目录之后的正文标题或副标题（如 style:"正文"/「标题 1」且无页码导引符）。
            // 真目录条目必然具备「目录 N」样式、或含页码导引符、或含域错误文本；其余一律视为被越界囊括的正文段落予以跳过。
            const stTrim = String(it.style || '').trim()
            const isTocStyled = tocStyleRe.test(stTrim)
            const mPg = tocPageTailRe.exec(trimmed)
            const hasTocErr = tocErrorRe.test(trimmed)
            if (!isTocStyled && !mPg && !hasTocErr) continue
            const isHeadingNotToc = it.level >= 1 && it.level <= 6 && !isTocStyled
            if (isHeadingNotToc) continue
            const page = mPg ? Number(mPg[1]) : null
            const titlePart = mPg ? trimmed.slice(0, mPg.index).trim() : trimmed
            const fullNormTitle = normMatchText(titlePart)
            const mLv = /([1-9])\s*$/.exec(String(it.style || ''))
            entries.push({
                index: it.index,
                level: mLv ? Number(mLv[1]) : 1,
                text: titlePart.slice(0, 60),
                ...(titlePart.length > 60 ? { truncated: true, fullLength: titlePart.length } : {}),
                ...(page !== null ? { page } : {}),
                style: it.style || '',
                _fullNorm: fullNormTitle
            })
            if (page !== null && page > estimatedPages) {
                staleEntries.push({ index: it.index, reason: 'page_exceeds_doc', page, estimatedPages, text: titlePart.slice(0, 60), ...(titlePart.length > 60 ? { truncated: true, fullLength: titlePart.length } : {}) })
            }
            if (headingNormSet.size > 0 && titlePart && !headingNormSet.has(fullNormTitle) && !tocErrorRe.test(titlePart)) {
                const tpNorm = fullNormTitle
                const autoMatch = autoNumberedHeadings.find((ah) => {
                    const hn = normMatchText(ah.text)
                    return hn && tpNorm.endsWith(hn) && tpNorm.length > hn.length
                })
                if (autoMatch) {
                    staleEntries.push({
                        index: it.index,
                        reason: 'auto_numbered_heading_duplicate',
                        headingIndex: autoMatch.index,
                        listType: autoMatch.listType,
                        text: titlePart.slice(0, 60),
                        ...(titlePart.length > 60 ? { truncated: true, fullLength: titlePart.length } : {}),
                        message: `标题 P${autoMatch.index} 带有 Word 自动编号（listTypeCode=${autoMatch.listType}），导致目录出现双重编号；请先调 manage_lists({ action: "remove", paragraphs: [${autoMatch.index}] }) 再 update_fields。`
                    })
                } else {
                    staleEntries.push({ index: it.index, reason: 'heading_not_found', text: titlePart.slice(0, 60), ...(titlePart.length > 60 ? { truncated: true, fullLength: titlePart.length } : {}) })
                }
            }
        }
        const expectedHeadings = headings.filter((h) => h.level >= upper && h.level <= lower)
        // 若真机 Mock 或宿主未展开 toc.Range，但文档中已有目录条目样式行，避免误报空目录
        const hasAnyTocStyleLine = items.some((it) => tocStyleRe.test(String(it.style || '').trim()) && it.text.trim())
        if (entries.length === 0 && expectedHeadings.length > 0 && s >= 0 && e > s) {
            emptyTocs.push({ tocIndex: i, upperLevel: upper, lowerLevel: lower, expectedHeadings: expectedHeadings.length })
        } else if (entries.length > 0 && expectedHeadings.length > 0) {
            // 使用未截断的 _fullNorm 比对，防止 >60 字长标题因展示截断被误报 heading_missing_from_toc
            const entryNormSet = new Set(entries.map((en) => en._fullNorm || normMatchText(en.text)))
            for (const h of expectedHeadings) {
                if (!entryNormSet.has(normMatchText(h.text))) {
                    const ht = h.text.trim()
                    staleEntries.push({ index: h.index, reason: 'heading_missing_from_toc', text: ht.slice(0, 60), ...(ht.length > 60 ? { truncated: true, fullLength: ht.length } : {}) })
                }
            }
        }
        const cleanEntries = entries.slice(0, 40).map(({ _fullNorm, ...rest }) => rest)
        const hasTruncatedEntryText = cleanEntries.some((en) => en.truncated)
        tocs.push({
            index: i,
            upperLevel: upper,
            lowerLevel: lower,
            includePageNumbers: t.IncludePageNumbers !== false,
            entryCount: entries.length,
            hasStyledEntries: entries.length > 0 || hasAnyTocStyleLine,
            emptyLinesCount: emptyInside,
            entries: cleanEntries,
            truncatedEntries: entries.length > 40,
            hasTruncatedEntryText,
            truncationNote: 'truncatedEntries 表示目录条目总数超 40 条被截断；单条文本超 60 字截断见 entries[].truncated 与 hasTruncatedEntryText。'
        })
    }

    // 检出目录域外的残余「目录 N」空行或孤立静态目录行
    const orphanFakeTocParagraphs = []
    if (tocCount > 0) {
        for (const it of items) {
            const inAnyToc = tocSpans.some((sp) => it.start >= sp.start && it.start < sp.end)
            if (inAnyToc) continue
            const st = String(it.style || '').trim()
            if (!tocStyleRe.test(st)) continue
            if (!it.text.trim()) {
                residualEmptyParagraphs.push({ index: it.index, style: st, reason: '目录域外残留「目录」样式空段' })
            } else {
                orphanFakeTocParagraphs.push(it.index)
            }
        }
    } else {
        for (const it of items) {
            const st = String(it.style || '').trim()
            if (tocStyleRe.test(st) && !it.text.trim()) {
                residualEmptyParagraphs.push({ index: it.index, style: st, reason: '残留「目录」样式空段（无目录域）' })
            }
        }
    }

    // 检查各节页脚/页眉中的 PAGE / NUMPAGES 域渲染预览
    const footerPreviews = []
    const unupdatedPageFields = []
    const secCount = countSections(doc)
    for (let s = 1; s <= secCount; s++) {
        let sec = null
        try { sec = doc.Sections && doc.Sections.Item ? doc.Sections.Item(s) : null } catch { sec = null }
        if (!sec) continue
        const col = sec.Footers
        let hf = null
        try { hf = typeof col === 'function' ? col(1) : (col && col.Item ? col.Item(1) : null) } catch { hf = null }
        if (!hf || !hf.Range) continue
        const slot = readHeaderFooterSlot(hf, { includePageNumbers: true, estimatedPages })
        if (!slot) continue
        if (slot.text || slot.fieldCount > 0) {
            footerPreviews.push({ section: s, ...slot })
        }
        if (slot.fieldCount > 0 && (!slot.text || /^\D*0\D*$/.test(slot.text))) {
            unupdatedPageFields.push({ section: s, text: slot.text, reason: '页码域结果为空或为 0，可能未刷新' })
        }
    }

    let fieldsTotal = 0
    try { fieldsTotal = Number(doc.Fields && doc.Fields.Count) || 0 } catch { fieldsTotal = 0 }
    const { fieldsBreakdown, internalTocHyperlinkFields, userHyperlinkFields, truncated: fieldsBreakdownTruncated } = readBodyFieldsBreakdown(doc, fieldsTotal)
    const hasHyperlinkBreakdown = (internalTocHyperlinkFields + userHyperlinkFields) > 0
    const residualCleanupHint = residualEmptyParagraphs.length
        ? `可调用 delete_paragraphs({ paragraphs: [${residualEmptyParagraphs.map((x) => x.index).join(', ')}] }) 清理残余空段。`
        : ''
    return {
        tocCount,
        estimatedPages,
        fieldsTotal,
        fieldsBreakdown,
        ...(hasHyperlinkBreakdown ? { hyperlinkFieldBreakdown: { userHyperlinkFields, internalTocHyperlinkFields } } : {}),
        ...(fieldsBreakdownTruncated ? { fieldsBreakdownTruncated: true } : {}),
        fieldsBreakdownNote: 'doc.Fields 仅统计正文域；目录每条同时含外层 HYPERLINK 域（指向 _Toc* 内部书签，非正文用户超链接，详见 hyperlinkFieldBreakdown）与内层 PAGEREF 域，三者之和等于 fieldsTotal（真实嵌套域总数）；页眉/页脚域独立计入 footerPreviews。',
        tocs,
        autoNumberedHeadings,
        residualEmptyParagraphs,
        ...(residualCleanupHint ? { residualCleanupHint } : {}),
        orphanFakeTocParagraphs,
        fieldErrors,
        emptyTocs,
        staleEntries: staleEntries.slice(0, 30),
        footerPreviews,
        unupdatedPageFields
    }
}

/** 抓取段落/表格基础状态，用于撤销与基线检测。 */
export const _wordUndoStack = []
export const _wordUndoMeta = { dropped: 0 }
export const _wordBaselines = new Map()
export const MAX_UNDO_STACK = 50

export const docKey = (doc) => String((doc && (doc.FullName || doc.Name)) || 'untitled')

export function recordBaseline(doc, items, force = false) {
    if (!doc) return null
    const k = docKey(doc)
    const words = countBodyWords(items)
    const headings = items.filter((it) => it.level > 0 && it.text.trim()).map((it) => it.text.trim())
    const prev = _wordBaselines.get(k)
    if (!prev || force || (words > prev.words * 1.1 && items.length >= prev.paragraphs)) {
        const next = { doc: String(doc.Name || ''), paragraphs: items.length, words, headings, tocCount: countTocs(doc) }
        _wordBaselines.set(k, next)
        return next
    }
    return prev
}

export function resetDocBaseline() {
    try {
        const doc = activeDoc()
        return recordBaseline(doc, readAllParagraphs(doc), true)
    } catch {
        _wordBaselines.clear()
        return null
    }
}
