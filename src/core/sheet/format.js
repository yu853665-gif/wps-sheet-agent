/**
 * format.js —— 单元格格式、边框、条件格式、合并、列宽自适应与冻结窗格
 *
 * 从 write.js 拆出（严格无环 DAG：仅依赖 base.js 与 backup.js）。
 */
import {
    BACKUP_PREFIX, app, assertWritable, bookByName, bookKey, bookLabel, bookOfSheet,
    codedError, parseTarget, range, rangeBounds, sheet, sheetIn, sheetName, truncTail, workbook
} from './base.js'
import { backupSourceOf, clipToUsed } from './backup.js'

/**
 * 格式化区域。
 * 支持 numberFormat / bold / size / color / bgColor / align / wrapText /
 * columnWidth / rowHeight，以及 border 与 conditional。
 */
export function format(target, fmt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    /* 备份表只读：设个格式也会让「原样还原」变味，直接拦下并指向原表 */
    if (String(sn).startsWith(BACKUP_PREFIX)) {
        throw codedError('EBACKUPSHEET', `「${sn}」是自动备份表，不能改格式`, {
            hint: `备份必须保持原样。要给原表设格式请写「${backupSourceOf(sn)}」。`
        })
    }
    // 整列设格式前先收缩到数据区，否则给 104 万格逐个刷格式会卡住 WPS
    const c = clipToUsed(ws, r, rangeBounds(r))
    const t = c.r

    /*
     * 逐项回报「哪些真的做了、哪些没认出来」。
     * 以前只回 {border:"thin"}，另外四项落没落地完全无法核对 ——
     * 用户只能靠眼睛看，模型也只能瞎猜。
     */
    const applied = []
    const skipped = []
    const known = ['numberFormat', 'bold', 'italic', 'size', 'fontName', 'color',
        'bgColor', 'align', 'wrapText', 'columnWidth', 'rowHeight', 'border', 'conditional']
    for (const k of Object.keys(fmt || {})) if (!known.includes(k)) skipped.push(k)

    if (fmt.numberFormat !== undefined) { t.NumberFormat = fmt.numberFormat; applied.push('numberFormat') }
    if (fmt.bold !== undefined) { t.Font.Bold = !!fmt.bold; applied.push('bold') }
    if (fmt.italic !== undefined) { t.Font.Italic = !!fmt.italic; applied.push('italic') }
    if (fmt.size !== undefined) { t.Font.Size = Number(fmt.size); applied.push('size') }
    if (fmt.fontName !== undefined) { t.Font.Name = fmt.fontName; applied.push('fontName') }
    if (fmt.color !== undefined) { t.Font.Color = toBgr(fmt.color); applied.push('color') }
    if (fmt.bgColor !== undefined) { t.Interior.Color = toBgr(fmt.bgColor); applied.push('bgColor') }
    if (fmt.align !== undefined) {
        const map = { left: -4131, center: -4108, right: -4152 }
        t.HorizontalAlignment = map[String(fmt.align).toLowerCase()] ?? -4108
        applied.push('align')
    }
    if (fmt.wrapText !== undefined) { t.WrapText = !!fmt.wrapText; applied.push('wrapText') }
    if (fmt.columnWidth !== undefined) { t.ColumnWidth = Number(fmt.columnWidth); applied.push('columnWidth') }
    if (fmt.rowHeight !== undefined) { t.RowHeight = Number(fmt.rowHeight); applied.push('rowHeight') }

    const extra = {}
    if (fmt.border !== undefined) {
        extra.border = applyBorder(t, fmt.border)
        applied.push('border')
    }
    if (fmt.conditional !== undefined) {
        const n = applyConditional(t, fmt.conditional)
        // 回规则原文，而不是只回一个数字
        extra.conditional = {
            rules: n,
            rule: typeof fmt.conditional === 'string'
                ? fmt.conditional
                : (fmt.conditional && (fmt.conditional.formula || JSON.stringify(fmt.conditional)))
        }
        applied.push('conditional')
    }

    return {
        sheet: sn,
        /* 跨簿设格式后要能核对落在哪本簿 */
        ...(book ? { book } : {}),
        address: addr,
        /*
         * 格式类工具与读/写用同一套截断字段：
         * 整列设格式会被收缩到数据区，这同样属于「只做了一部分」，
         * 不能只有 clippedTo 一个私有字段，否则模型要记第二套规则。
         */
        ...truncTail({
            truncated: !!c.clipped,
            // 这里不给 nextAddress：收缩后「做完的区域」就是 c.clipped，
            // 把它当「下一段」会指回已经做完的地方
            note: c.clipped
                ? `整列/整行已收缩到数据区 ${c.clipped}（避免给百万空格外刷格式），只有该区域被设了格式。`
                : ''
        }),
        applied,
        ...(skipped.length ? {
            skipped,
            skippedNote: `这些格式项不认识，已原样忽略：${skipped.join('、')}。可用项：${known.join('、')}`
        } : {}),
        ...extra,
        ...(c.clipped ? { clippedTo: c.clipped } : {})
    }
}


/**
 * 十六进制 RGB -> WPS 使用的 BGR 数值。
 * WPS/Excel 的 Color 属性为 BGR 顺序：0xBBGGRR
 */
export function toBgr(hex) {
    if (typeof hex === 'number') return hex
    const s = String(hex).replace('#', '').trim()
    if (!/^[0-9a-fA-F]{6}$/.test(s)) {
        throw new Error(`非法颜色值：${hex}（应为 6 位十六进制，如 FF0000）`)
    }
    const r = parseInt(s.slice(0, 2), 16)
    const g = parseInt(s.slice(2, 4), 16)
    const b = parseInt(s.slice(4, 6), 16)
    return (b << 16) | (g << 8) | r
}


/** 合并 / 取消合并单元格。 */
export function merge(target, on = true) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)

    // 单格合并：真机 WPS 允许（等于空操作），不再拦截。
    // 之前加的「至少两格」校验属于过度防御 —— 模型先合并 A1:C1 再合并 A1
    // 这种写法会直接报错，反而打断正常流程。
    if (on) r.Merge()
    else r.UnMerge()
    return { sheet: sn, ...(book ? { book } : {}), address: addr, merged: !!on }
}


/**
 * 自适应行高或列宽。
 * @param {string} target 区域
 * @param {object} [opt]
 * @param {'col'|'row'|'both'} [opt.axis] 默认 col
 */
export function autoFit(target, opt = {}) {
    const { r, addr, sheetName: sn, book } = range(target)
    const axis = String(opt.axis || 'col').toLowerCase()
    if (axis.startsWith('row')) {
        r.EntireRow.AutoFit()
    } else if (axis === 'both' || axis === 'all') {
        r.EntireColumn.AutoFit()
        r.EntireRow.AutoFit()
    } else {
        r.EntireColumn.AutoFit()
    }
    return { sheet: sn, ...(book ? { book } : {}), address: addr, axis }
}


/**
 * 冻结窗格 / 取消冻结。
 *
 * @param {string} target "row" 冻结首行、"col" 冻结首列、"both" 两者、
 *                        "none" 取消，或具体单元格地址（如 "B2" = 冻结第 1 行与第 1 列）
 * @param {string} [sheetRef] 目标工作表名；地址里带 "表名!" 时可省略
 */
export function freezePanes(target = 'row', sheetRef, opt = {}) {
    const A = app()
    const win = A.ActiveWindow
    if (!win) throw new Error('当前窗口不可用，无法冻结窗格')

    const raw = String(target ?? '').trim()
    const low = raw.toLowerCase()

    if (!raw || low === 'none' || low === 'off' || low === '取消') {
        const fb = opt.book ? bookByName(opt.book) : null
        if (fb) { try { fb.Activate() } catch { /* ignore */ } }
        if (sheetRef) {
            try {
                const ws = fb ? sheetIn(fb, sheetRef) : sheet(sheetRef)
                ws.Activate()
            } catch { /* ignore */ }
        }
        try { win.FreezePanes = false } catch { /* ignore */ }
        try {
            win.SplitRow = 0
            win.SplitColumn = 0
        } catch { /* ignore */ }
        return { frozen: false, ...(sheetRef ? { sheet: sheetRef } : {}), ...(fb ? { book: bookLabel(fb) } : {}) }
    }

    let addr = raw
    if (low === 'row' || low === '首行') addr = 'A2'
    else if (low === 'col' || low === '首列') addr = 'B1'
    else if (low === 'both' || low === '行列') addr = 'B2'

    const t = parseTarget(addr, sheetRef)
    const cleanAddr = String(t.addr || '').trim().replace(/\$/g, '')
    if (!/^[A-Za-z]+\d+(?::[A-Za-z]+\d+)?$/.test(cleanAddr)) {
        throw new Error(
            `无法识别的冻结目标：${raw}。` +
            `可用 row（冻结首行）/ col（首列）/ both / none，或单元格地址如 B2（也支持 Sheet!B2 / $B$2）。`
        )
    }
    addr = cleanAddr
    /*
     * 跨簿冻结：先按 book 定位，再让那张表 Activate。
     * 先校验并定位目标簿/表，确认有效后再解除冻结，避免传错参数时把当前活动表的冻结破坏掉。
     */
    const fb = opt.book ? bookByName(opt.book) : null
    /* 必须在 Activate 之前判断：切过去之后 workbook() 就已经是目标簿了 */
    const switchedBook = !!fb && bookKey(fb) !== bookKey(workbook())
    const ws = fb ? sheetIn(fb, t.sheetName || sheetRef) : sheet(t.sheetName || sheetRef)
    /* 跨簿时必须先激活那本簿，再激活表：只 Activate 表不会把簿切到前台 */
    if (fb) { try { fb.Activate() } catch { /* 下面统一校验 */ } }
    // 先解除目标窗口已有冻结，再按需要设置，避免叠加出错
    try { win.FreezePanes = false } catch { /* ignore */ }
    const wantName = sheetName(ws)
    const targetBook = bookLabel(fb || bookOfSheet(ws))

    // 冻结作用于「当前窗口显示的那张表」，所以必须先真正切过去。
    // 早期 Activate() 失败被吞掉，结果 FreezePanes 冻在了别的表上
    // （真机现象：冻结跑到了刚新建的 __空表对照__ 上）。
    try { ws.Activate() } catch { /* 下面统一校验 */ }

    let activeName = ''
    try { activeName = sheetName(fb ? fb.ActiveSheet : workbook().ActiveSheet) } catch { activeName = '' }
    if (activeName && activeName !== wantName) {
        throw new Error(
            `无法切换到工作表「${wantName}」（当前活动表是「${activeName}」），` +
            `此时冻结会冻错表。请先手动切到该表，或改用「${wantName}!B2」形式指定。`
        )
    }

    const b = rangeBounds(ws.Range(t.addr || 'A1'))

    try {
        win.SplitRow = b.row1 > 1 ? b.row1 - 1 : 0
        win.SplitColumn = b.col1 > 1 ? b.col1 - 1 : 0
        win.FreezePanes = true
    } catch (err) {
        throw new Error(`冻结窗格失败：${String(err?.message || err)}`)
    }

    return {
        frozen: true,
        sheet: wantName,
        ...(targetBook ? { book: targetBook } : {}),
        ...(switchedBook ? {
            switchedBook: true,
            switchedNote: `冻结需要把「${targetBook}」切到前台，当前活动簿已变成它。`
        } : {}),
        splitRow: win.SplitRow,
        splitColumn: win.SplitColumn,
        address: t.addr || 'A1'
    }
}



/** 边框线型（xlContinuous=1, xlDash=4, xlDot=-4118, xlDouble=-4119）。 */
const LINE_STYLES = { thin: 1, medium: 1, thick: 1, dash: 4, dot: -4118, double: -4119 }

/** 边框粗细（xlThin=2, xlMedium=-4138, xlThick=4）。 */
const LINE_WEIGHTS = { thin: 2, medium: -4138, thick: 4, dash: 2, dot: 2, double: 2 }

/** 条件格式样式落盘辅助。 */
function applyCondStyle(cond, s) {
    if (s.bgColor !== undefined) cond.Interior.Color = toBgr(s.bgColor)
    if (s.color !== undefined) cond.Font.Color = toBgr(s.color)
    if (s.bold !== undefined) cond.Font.Bold = !!s.bold
}

/** 条件格式比较符（xlCellValue 系列）。 */
const CF_OPERATORS = {
    greater: 5, greaterthan: 5,
    less: 6, lessthan: 6,
    between: 1, notbetween: 2,
    equal: 3, notequal: 4,
    greaterequal: 7, lessequal: 8
}

/** 给区域加边框。 */
export function applyBorder(r, spec) {
    const s = spec === true ? {} : (spec || {})
    const name = String(s.style || 'thin').toLowerCase()
    const lineStyle = LINE_STYLES[name]
    if (!lineStyle) {
        throw new Error(`不支持的边框样式：${s.style}（可用 thin / medium / thick / dash / dot / double）`)
    }
    try {
        r.Borders.LineStyle = lineStyle
        r.Borders.Weight = LINE_WEIGHTS[name] ?? 2
        if (s.color !== undefined) r.Borders.Color = toBgr(s.color)
    } catch (err) {
        throw new Error(`设置边框失败：${String(err?.message || err)}`)
    }
    return name
}

/** 给区域加条件格式。 */
export function applyConditional(r, spec) {
    if (String(spec) === 'clear') {
        try { r.FormatConditions.Delete() } catch { /* 本来就没有 */ }
        return 0
    }
    const list = Array.isArray(spec) ? spec : [spec]
    let added = 0
    for (const s of list) {
        const type = String(s.type || 'greater').toLowerCase().replace(/[^a-z]/g, '')
        if (type === 'formula' || type === 'expression') {
            if (!s.formula) {
                throw new Error(
                    `条件格式 type=formula 需要 formula 字段（相对引用，如 "$G2<2.5"）。` +
                    `作用于整行时区域写 A2:H5000、公式写 $G2<2.5（列绝对、行相对）。`
                )
            }
            applyCondStyle(r.FormatConditions.Add(2, undefined, s.formula), s)
            added++
            continue
        }
        const op = CF_OPERATORS[type]
        if (!op) {
            throw new Error(
                `不支持的条件类型：${s.type}。可用 greater / less / between / equal / notEqual / ` +
                `greaterEqual / lessEqual（配 value，between 还需 value2），` +
                `或 formula（配 formula，如 "$G2<2.5"，用于整行染色）`
            )
        }
        applyCondStyle(r.FormatConditions.Add(1, op, s.value, s.value2), s)
        added++
    }
    return added
}

