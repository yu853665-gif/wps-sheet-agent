/**
 * tool-normalize.js —— 表格工具参数宽容归一化与公式全角标点容错
 *
 * 从 tools.js 拆出，专注运行在 assertKnownArgs 之前的无歧义小模型参数别名归一与公式清洗，零外部依赖。
 */

/**
 * 少数工具支持但没写进常驻 schema 的别名/内部参数（瘦身底座的同时保持完全兼容）。
 */
export const EXTRA_ARGS = {
    sort_range: ['by', 'col'],
    fill_formula: ['anchor', 'book'],
    set_formula: ['book'],
    fill_series: ['book'],
    coerce_numbers: ['book'],
    find_cells: ['book'],
    locate_extent: ['book'],
    inspect_sheet: ['book'],
    filter_to_sheet: ['book', 'address', 'addresses', 'where', 'targetBook', 'autoStyle', 'sortGroups', 'maxSheets', 'blankLabel', 'createSheet', 'backup', 'header', 'columns', 'headroomRows', 'fallbackStatic', 'sourceSheets'],
    copy_range: ['address'],
    write_range: ['clear', 'backup'],
    read_range: ['maxCells', 'verify'],
    profile_range: ['exclude', 'skipEmpty', 'pivot', 'asTable'],
    analyze_sheet: ['sortBy', 'sortDir', 'topN', 'book', 'spec', 'outSheet', 'exclude', 'verify'],
    trace_formula: ['sheets', 'maxScan'],
    lint_range: ['recalculate'],
    verify_text_claims: ['tolerance'],
    list_sheets: ['limit', 'minutes'],
    manage_sheet: ['activate', 'backup'],
    manage_chart: ['source', 'path', 'filePath'],
    manage_image: ['imagePath', 'filePath', 'url', 'fit', 'lockAspect', 'targetSheet', 'linkToFile', 'saveWithDoc'],
    calculate: ['expr', 'items']
}

/** 可把独立 sheet 参数合并进 address 的工具集合（排除本来就有独立 sheet 参数的工具）。 */
const TOOLS_FOLD_SHEET_INTO_ADDRESS = new Set([
    'read_range', 'write_range', 'set_formula', 'fill_formula', 'fill_series',
    'paste_values', 'clear_range', 'replace_cells', 'remove_duplicates',
    'set_filter', 'format_range', 'merge_cells', 'audit_range', 'coerce_numbers',
    'inspect_sheet', 'profile_range', 'find_cells', 'locate_extent', 'sort_range',
    'insert_delete', 'auto_fit', 'trace_formula', 'lint_range', 'read_format',
    'verify_text_claims'
])

/** format_range.format 合法样式键（小模型常把它们平铺在顶层 args）。 */
const FORMAT_STYLE_KEYS = new Set([
    'numberFormat', 'bold', 'italic', 'size', 'fontName', 'color', 'bgColor',
    'align', 'wrapText', 'columnWidth', 'rowHeight', 'border', 'conditional'
])

/**
 * 归一化小模型在 Excel 公式里偶发的全角标点与反引号包裹：
 *  - 去首尾反引号：`=SUM(A1:A5)` → =SUM(A1:A5)
 *  - 首字全角等号：＝SUM(...) → =SUM(...)
 *  - 字符串字面量外的全角括号/逗号/弯引号：（ → (, ） → ), ， → ,, “/” → "
 * 绝不改动普通非公式文本；且调用方在 asText:true 时跳过。
 */
export function normalizeExcelFormula(raw, opt = {}) {
    if (typeof raw !== 'string') return raw
    let s = raw.trim()
    if (s.length >= 2 && s.startsWith('`') && s.endsWith('`')) {
        const inner = s.slice(1, -1).trim()
        if (opt.force || /^[=＝]/.test(inner)) s = inner
    }
    const isFormula = opt.force || /^[=＝]/.test(s)
    if (!isFormula) return raw
    if (s.startsWith('＝')) s = '=' + s.slice(1)
    // 剥离误写双等号 ==SUM(...) -> =SUM(...)
    if (s.startsWith('==')) s = '=' + s.replace(/^=+/, '')
    let out = ''
    /** 字符串状态：'' 表示不在字符串内，'"' 表示 ASCII 双引号打开，'“' 表示中文弯引号打开 */
    let strQuote = ''
    /** 单引号工作表名状态：'2025预算（含税）'!B2 中的中文括号/逗号绝不能被改写 */
    let inSingleQuote = false
    for (let i = 0; i < s.length; i++) {
        const ch = s[i]
        if (inSingleQuote) {
            out += ch
            if (ch === "'") {
                if (s[i + 1] === "'") { out += s[++i]; continue }
                inSingleQuote = false
            }
            continue
        }
        if (strQuote) {
            if (strQuote === '"') {
                if (ch === '"') {
                    out += ch
                    if (s[i + 1] === '"') { out += s[++i]; continue }
                    strQuote = ''
                } else {
                    // ASCII 双引号内部的中文弯引号（如 "达到“优秀”标准"）保持原样，不误闭合字符串
                    out += ch
                }
            } else {
                // 由弯引号打开的字符串：遇到配对的 ” 或 “ 闭合为 ASCII "
                if (ch === '”' || ch === '“') {
                    out += '"'
                    strQuote = ''
                } else {
                    out += ch
                }
            }
            continue
        }
        if (ch === "'") {
            inSingleQuote = true
            out += ch
            continue
        }
        if (ch === '"') {
            strQuote = '"'
            out += ch
            continue
        }
        if (ch === '“' || ch === '”') {
            strQuote = '“'
            out += '"'
            continue
        }
        if (ch === '（') { out += '('; continue }
        if (ch === '）') { out += ')'; continue }
        if (ch === '，' || ch === '；') { out += ','; continue }
        if (ch === '＜') { out += '<'; continue }
        if (ch === '＞') { out += '>'; continue }
        if (ch === '＋') { out += '+'; continue }
        if (ch === '－') { out += '-'; continue }
        out += ch
    }
    return out
}

/**
 * 轻量公式语法校验（双引号与括号配平；忽略单引号表名与字符串字面量内部字符）。
 * @param {string} raw
 * @returns {{ ok: boolean, reason?: string }}
 */
export function validateFormulaSyntax(raw) {
    if (typeof raw !== 'string') return { ok: true }
    const s = raw.trim()
    if (!s.startsWith('=')) return { ok: true }
    let inDouble = false
    let inSingle = false
    let depth = 0
    for (let i = 0; i < s.length; i++) {
        const ch = s[i]
        if (inSingle) {
            if (ch === "'") {
                if (s[i + 1] === "'") { i++; continue }
                inSingle = false
            }
            continue
        }
        if (inDouble) {
            if (ch === '"') {
                if (s[i + 1] === '"') { i++; continue }
                inDouble = false
            }
            continue
        }
        if (ch === "'") { inSingle = true; continue }
        if (ch === '"') { inDouble = true; continue }
        if (ch === '(') depth++
        else if (ch === ')') {
            depth--
            if (depth < 0) return { ok: false, reason: `括号不配对：第 ${i + 1} 位出现多余的 ")"` }
        }
    }
    if (inDouble) return { ok: false, reason: '双引号未闭合' }
    if (inSingle) return { ok: false, reason: '表名单引号未闭合' }
    if (depth > 0) return { ok: false, reason: `括号未闭合：少了 ${depth} 个 ")"` }
    return { ok: true }
}

/**
 * 为公式里含空格/括号/横线或数字开头的裸工作表名自动补单引号（如 =2026 销售!A1 -> ='2026 销售'!A1）。
 * @param {string} formula
 * @param {string[]} existingSheetNames
 * @returns {string}
 */
export function autoQuoteSheetNamesInFormula(formula, existingSheetNames = []) {
    if (typeof formula !== 'string' || !formula.trimStart().startsWith('=')) return formula
    if (!Array.isArray(existingSheetNames) || !existingSheetNames.length) return formula
    const needQuote = existingSheetNames
        .map((n) => String(n || ''))
        .filter((n) => n && (/[\s\-()（）+*/&^,;]/.test(n) || /^\d/.test(n)))
        .sort((a, b) => b.length - a.length)
    if (!needQuote.length) return formula

    let out = ''
    let inDouble = false
    let inSingle = false
    let i = 0
    while (i < formula.length) {
        const ch = formula[i]
        if (inSingle) {
            out += ch
            if (ch === "'") {
                if (formula[i + 1] === "'") { out += formula[i + 1]; i += 2; continue }
                inSingle = false
            }
            i++; continue
        }
        if (inDouble) {
            out += ch
            if (ch === '"') {
                if (formula[i + 1] === '"') { out += formula[i + 1]; i += 2; continue }
                inDouble = false
            }
            i++; continue
        }
        if (ch === "'") { inSingle = true; out += ch; i++; continue }
        if (ch === '"') { inDouble = true; out += ch; i++; continue }

        const prev = i > 0 ? formula[i - 1] : ''
        if (!/[A-Za-z0-9_'\]]/.test(prev)) {
            let matched = false
            for (const sn of needQuote) {
                const seg = formula.slice(i, i + sn.length + 1)
                if (seg === `${sn}!`) {
                    // 确保不是已被引号包裹的表名
                    out += `'${sn.replace(/'/g, "''")}'!`
                    i += sn.length + 1
                    matched = true
                    break
                }
            }
            if (matched) continue
        }
        out += ch
        i++
    }
    return out
}

/**
 * 小模型参数宽容归一化（运行在 assertKnownArgs 之前）。
 * 只处理语义 100% 无歧义的常见小模型别名与扁平化失误，绝不吞掉真正拼错的未知参数。
 */
export function normalizeToolArgs(name, rawArgs) {
    if (!rawArgs || typeof rawArgs !== 'object' || Array.isArray(rawArgs)) return rawArgs
    const out = { ...rawArgs }

    // 1. range / target → address（跳过本身有 target 参数的工具）
    const hasOwnTarget = name === 'freeze_panes' || name === 'filter_to_sheet' || name === 'create_pivot'
    if (TOOLS_FOLD_SHEET_INTO_ADDRESS.has(name)) {
        if (out.address === undefined && typeof out.range === 'string') {
            out.address = out.range
            delete out.range
        }
        if (!hasOwnTarget && out.address === undefined && typeof out.target === 'string') {
            out.address = out.target
            delete out.target
        }
        // 2. sheet + address 合并为带表名前缀的地址
        if (typeof out.sheet === 'string' && out.sheet.trim()) {
            const sn = out.sheet.trim().replace(/^'|'$/g, '')
            const pref = /\s|[!'\[\]]/.test(sn) ? `'${sn.replace(/'/g, "''")}'` : sn
            if (typeof out.address === 'string' && out.address.trim()) {
                if (!out.address.includes('!')) {
                    out.address = `${pref}!${out.address.trim()}`
                }
                // address 已带表名时（如 sheet:"销售明细" + address:"销售明细!A1:D10"）去掉冗余 sheet，避免误报未知参数
                delete out.sheet
            } else if (out.address === undefined && !Array.isArray(out.addresses)) {
                // verify_text_claims 传了内联 text 时，勿把 sheet 强折成 address 覆盖内联模式
                if (name === 'verify_text_claims' && out.text !== undefined) {
                    delete out.sheet
                } else {
                    // 仅传 { sheet: "表名" } 未传 address 时：写锚点工具落 A1，读/体检/统计/格式化工具保留整张表（裸表名）
                    out.address = (name === 'write_range' || name === 'set_formula' || name === 'locate_extent')
                        ? `${pref}!A1`
                        : sn
                    delete out.sheet
                }
            }
        }
    }

    // 2b. sort_range: col → column
    if (name === 'sort_range' && out.column === undefined && out.col !== undefined) {
        out.column = out.col
        delete out.col
    }

    // 3. fill_formula: formula → template
    if (name === 'fill_formula' && out.template === undefined && typeof out.formula === 'string') {
        out.template = out.formula
        delete out.formula
    }

    // 4. write_range: data/rows → value；非广播时数组形 values → value
    if (name === 'write_range') {
        if (out.value === undefined && out.data !== undefined) {
            out.value = out.data
            delete out.data
        }
        if (out.value === undefined && Array.isArray(out.rows)) {
            out.value = out.rows
            delete out.rows
        }
        if (out.value === undefined && Array.isArray(out.values) && !Array.isArray(out.sheets)) {
            out.value = out.values
            delete out.values
        }
    }

    // 5. format_range: 顶层样式键提升进 format，清理 # 颜色前缀与 middle 对齐
    if (name === 'format_range') {
        const hoisted = {}
        let hasHoisted = false
        for (const k of Object.keys(out)) {
            if (FORMAT_STYLE_KEYS.has(k)) {
                hoisted[k] = out[k]
                delete out[k]
                hasHoisted = true
            }
        }
        if (hasHoisted || (out.format && typeof out.format === 'object')) {
            const fmt = { ...hoisted, ...(out.format && typeof out.format === 'object' ? out.format : {}) }
            for (const ck of ['color', 'bgColor']) {
                if (typeof fmt[ck] === 'string' && /^#[0-9a-f]{6}$/i.test(fmt[ck].trim())) {
                    fmt[ck] = fmt[ck].trim().slice(1).toUpperCase()
                }
            }
            // 归一化条件格式小模型常见方言（OpenXML cellIs + operator + fontColor）
            const normCondRule = (rule) => {
                if (!rule || typeof rule !== 'object') return rule
                const r = { ...rule }
                if (r.fontColor !== undefined && r.color === undefined) {
                    r.color = r.fontColor
                    delete r.fontColor
                }
                const tLow = String(r.type || '').toLowerCase()
                if ((tLow === 'cellis' || tLow === 'cell') && r.operator !== undefined) {
                    const opMap = {
                        '>': 'greater', gt: 'greater', greater: 'greater', greaterthan: 'greater',
                        '>=': 'greaterEqual', gte: 'greaterEqual', greaterequal: 'greaterEqual',
                        '<': 'less', lt: 'less', less: 'less', lessthan: 'less',
                        '<=': 'lessEqual', lte: 'lessEqual', lessequal: 'lessEqual',
                        '=': 'equal', '==': 'equal', eq: 'equal', equal: 'equal',
                        '!=': 'notEqual', '<>': 'notEqual', ne: 'notEqual', notequal: 'notEqual',
                        between: 'between'
                    }
                    const mapped = opMap[String(r.operator).trim().toLowerCase()]
                    if (mapped) {
                        r.type = mapped
                        delete r.operator
                    }
                }
                if (typeof r.formula === 'string') {
                    r.formula = normalizeExcelFormula(r.formula, { force: true })
                }
                return r
            }
            if (fmt.conditional && typeof fmt.conditional === 'object') {
                fmt.conditional = Array.isArray(fmt.conditional)
                    ? fmt.conditional.map(normCondRule)
                    : normCondRule(fmt.conditional)
            }
            if (typeof fmt.align === 'string' && fmt.align.trim().toLowerCase() === 'middle') {
                fmt.align = 'center'
            }
            if (fmt.conditional && typeof fmt.conditional === 'object') {
                const cf = { ...fmt.conditional }
                for (const ck of ['color', 'bgColor']) {
                    if (typeof cf[ck] === 'string' && /^#[0-9a-f]{6}$/i.test(cf[ck].trim())) {
                        cf[ck] = cf[ck].trim().slice(1).toUpperCase()
                    }
                }
                fmt.conditional = cf
            }
            out.format = fmt
        }
    }

    // 6. profile_range / read_range / analyze_sheet: where 单对象包装 + aggs 别名归一化
    if ((name === 'profile_range' || name === 'read_range') && out.where && !Array.isArray(out.where) && typeof out.where === 'object') {
        out.where = [out.where]
    }

    // 6b. manage_chart: 常见列名别名归一化 & 单字符串转数组
    if (name === 'manage_chart') {
        if (out.categoryColumn === undefined) {
            for (const alias of ['xColumn', 'xAxis', 'category']) {
                if (out[alias] !== undefined) { out.categoryColumn = out[alias]; delete out[alias]; break }
            }
        }
        if (out.valueColumns === undefined) {
            for (const alias of ['yColumns', 'yColumn']) {
                if (out[alias] !== undefined) { out.valueColumns = out[alias]; delete out[alias]; break }
            }
        }
        if (typeof out.valueColumns === 'string' && out.valueColumns.trim()) {
            out.valueColumns = [out.valueColumns.trim()]
        }
        if (out.secondarySeries === undefined && out.secondary !== undefined) {
            out.secondarySeries = out.secondary
            delete out.secondary
        }
        if (typeof out.secondarySeries === 'string' && out.secondarySeries.trim()) {
            out.secondarySeries = [out.secondarySeries.trim()]
        }
        if (out.yTitle === undefined && out.yAxisTitle !== undefined) {
            out.yTitle = out.yAxisTitle; delete out.yAxisTitle
        }
        if (out.xTitle === undefined && out.xAxisTitle !== undefined) {
            out.xTitle = out.xAxisTitle; delete out.xAxisTitle
        }
    }
    if ((name === 'profile_range' || name === 'analyze_sheet') && Array.isArray(out.aggs)) {
        const fnMap = {
            mean: 'avg', average: 'avg',
            weighted_avg: 'wavg', weightedavg: 'wavg', 'weighted-avg': 'wavg',
            count_if: 'countif', sum_if: 'sumif', avg_if: 'avgif'
        }
        out.aggs = out.aggs.map((a) => {
            if (!a || typeof a !== 'object') return a
            const next = { ...a }
            if (next.column === undefined && next.col !== undefined) { next.column = next.col; delete next.col }
            if (next.fn === undefined && (next.func !== undefined || next.agg !== undefined)) {
                next.fn = next.func ?? next.agg
                delete next.func
                delete next.agg
            }
            if (typeof next.fn === 'string') {
                const low = next.fn.trim().toLowerCase()
                if (fnMap[low]) next.fn = fnMap[low]
            }
            if (next.weightColumn === undefined && (next.weight !== undefined || next.weightCol !== undefined)) {
                next.weightColumn = next.weight ?? next.weightCol
                delete next.weight
                delete next.weightCol
            }
            return next
        })
    }

    // 7. sort_range: order 别名归一化
    if (name === 'sort_range') {
        const normOrder = (v) => {
            const s = String(v ?? '').trim().toLowerCase()
            if (s === 'descending' || s === '降序' || s === 'down') return 'desc'
            if (s === 'ascending' || s === '升序' || s === 'up') return 'asc'
            return v
        }
        if (out.order !== undefined) out.order = normOrder(out.order)
        if (Array.isArray(out.keys)) {
            out.keys = out.keys.map((k) => (k && typeof k === 'object' && k.order !== undefined ? { ...k, order: normOrder(k.order) } : k))
        }
    }

    // 8. freeze_panes: target 常见自然语言别名
    if (name === 'freeze_panes' && out.target !== undefined) {
        const s = String(out.target).trim().toLowerCase()
        if (s === 'first_row' || s === 'firstrow' || s === '首行' || s === '1' || s === 'top') out.target = 'row'
        else if (s === 'first_col' || s === 'firstcol' || s === '首列') out.target = 'col'
        else if (s === 'unfreeze' || s === 'off' || s === '取消' || s === 'clear') out.target = 'none'
    }

    // 9. remove_duplicates: column / key → columns
    if (name === 'remove_duplicates' && out.columns === undefined) {
        if (out.column !== undefined) {
            out.columns = Array.isArray(out.column) ? out.column : [out.column]
            delete out.column
        } else if (out.key !== undefined) {
            out.columns = Array.isArray(out.key) ? out.key : [out.key]
            delete out.key
        }
    }

    // 9b. filter_to_sheet: 多源合并/按列拆表/去重/动态联动常见小模型别名归一化
    if (name === 'filter_to_sheet') {
        if (out.sources === undefined && Array.isArray(out.sourceSheets)) {
            out.sources = out.sourceSheets
            delete out.sourceSheets
        }
        if (out.sources === undefined && Array.isArray(out.addresses)) {
            out.sources = out.addresses
            delete out.addresses
        }
        if (out.sources === undefined && Array.isArray(out.source)) {
            out.sources = out.source
            delete out.source
        }
        if (out.linkMode === undefined && (out.link_mode !== undefined || out.link !== undefined || out.formulaLink !== undefined || out.dynamicLink !== undefined)) {
            const rawLm = out.link_mode ?? out.link ?? out.formulaLink ?? out.dynamicLink
            if (rawLm === true) out.linkMode = out.splitBy ? 'filter' : 'vstack'
            else if (typeof rawLm === 'string' && rawLm.trim()) out.linkMode = rawLm.trim().toLowerCase()
            delete out.link_mode; delete out.link; delete out.formulaLink; delete out.dynamicLink
        }
        if (out.splitBy === undefined && (out.split_by !== undefined || out.groupBy !== undefined)) {
            out.splitBy = out.split_by ?? out.groupBy
            delete out.split_by
            delete out.groupBy
        }
        if (out.dedupeBy === undefined && (out.dedupe !== undefined || out.dedupe_by !== undefined || out.uniqueBy !== undefined || out.key !== undefined)) {
            out.dedupeBy = out.dedupe ?? out.dedupe_by ?? out.uniqueBy ?? out.key
            delete out.dedupe; delete out.dedupe_by; delete out.uniqueBy; delete out.key
        }
        if (out.sourceColumn === undefined && (out.source_column !== undefined || out.sourceCol !== undefined)) {
            out.sourceColumn = out.source_column ?? out.sourceCol
            delete out.source_column; delete out.sourceCol
        }
        if (out.target === undefined && out.targetSheet !== undefined) {
            out.target = out.targetSheet
            delete out.targetSheet
        }
    }

    // 10. 公式/算式全角标点与反引号容错（绝不碰 asText:true 的字面文本）
    if (name === 'set_formula' && typeof out.formula === 'string') {
        out.formula = normalizeExcelFormula(out.formula, { force: true })
    } else if (name === 'fill_formula' && typeof out.template === 'string') {
        out.template = normalizeExcelFormula(out.template, { force: true })
    } else if (name === 'calculate') {
        if (typeof out.expression === 'string') {
            out.expression = normalizeExcelFormula(out.expression, { force: true })
        }
        if (Array.isArray(out.expressions)) {
            out.expressions = out.expressions.map((it) => {
                if (typeof it === 'string') return normalizeExcelFormula(it, { force: true })
                if (it && typeof it === 'object' && typeof (it.expression ?? it.expr) === 'string') {
                    return { ...it, expression: normalizeExcelFormula(it.expression ?? it.expr, { force: true }) }
                }
                return it
            })
        }
    } else if (name === 'format_range' && out.format?.conditional && typeof out.format.conditional.formula === 'string') {
        out.format = {
            ...out.format,
            conditional: { ...out.format.conditional, formula: normalizeExcelFormula(out.format.conditional.formula, { force: true }) }
        }
    } else if (name === 'write_range' && !out.asText) {
        const normCell = (v) => (typeof v === 'string' && /^\s*`?[=＝]/.test(v) ? normalizeExcelFormula(v) : v)
        const normVal = (val) => {
            if (typeof val === 'string') return normCell(val)
            if (Array.isArray(val)) return val.map((r) => (Array.isArray(r) ? r.map(normCell) : normCell(r)))
            return val
        }
        if (out.value !== undefined) out.value = normVal(out.value)
        if (out.values !== undefined && !Array.isArray(out.values) && typeof out.values === 'object' && out.values !== null) {
            const mapped = {}
            for (const [k, v] of Object.entries(out.values)) mapped[k] = normVal(v)
            out.values = mapped
        }
    }

    return out
}
