/**
 * transform.js —— 清洗、去重与筛选导出
 *
 * 文本转数值（coerceNumbers）、去重（removeDuplicates）、筛选导出（filterToSheet）与自动筛选（setFilter）。
 */
import {
    addrBox, app, asArrayArg, assertWritable, attachBook, bookByName, bookGuards, bookLabel, boxAddr, cellAt, cellRef, codedError, colToNum, hasSheet, isBlankValue, looksLikeAddr, normAddr, numToCol, parseTarget, range, rangeBounds, readMatrix, sameBookName, sheet, sheetListText, sheetName, sheetNames, sheetOrCreateIn, usedBounds, workbook
} from './base.js'
import {
    NUMERIC_TEXT_RE, normHeader, visibleRowFlags
} from './read.js'
import {
    autoFit, boxHasContent, clipToUsed, format, freezePanes, getCellFormulaSmart,
    maybeBackup, setCellFormulaSmart, shiftRelativeRefs, snapshotRange, withCalcOff
} from './write.js'

export function coerceNumbers(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const b = rangeBounds(r)
    const bk = maybeBackup(ws, b, opt, '文本数字转换')
    const vals = readMatrix(ws, r, b, 'value', b.rows)
    const fmls = (() => { try { return readMatrix(ws, r, b, 'formula', b.rows) } catch { return [] } })()

    const samples = []
    let scanned = 0
    let converted = 0
    let skippedFormulas = 0
    for (let i = 0; i < vals.length; i++) {
        for (let j = 0; j < (vals[i] || []).length; j++) {
            const v = vals[i][j]
            const f = (fmls[i] || [])[j]
            scanned++
            if (typeof v !== 'string' || !NUMERIC_TEXT_RE.test(v.trim())) continue
            // 严禁把公式单元格覆写成静态数字，避免摧毁动态联动（应改源头单元格或显式 paste_values）
            if (typeof f === 'string' && f.trimStart().startsWith('=')) {
                skippedFormulas++
                continue
            }
            const t = v.trim()
            const rawNum = t.replace(/,/g, '')
            const n = rawNum.endsWith('%')
                ? Number(rawNum.slice(0, -1)) / 100
                : Number(rawNum)
            if (!Number.isFinite(n)) continue
            const cell = ws.Range(cellRef(b.row1 + i, b.col1 + j))
            try {
                cell.NumberFormat = 'General'
                cell.Value2 = n
                converted++
                if (samples.length < 3) samples.push(`${cellRef(b.row1 + i, b.col1 + j)}: "${t}"→${n}`)
            } catch { /* 受保护的单格跳过，不影响其它格 */ }
        }
    }

    return {
        sheet: sn, address: addr,
        ...bk.fields,
        scanned,
        converted,
        ...(skippedFormulas ? { skippedFormulas } : {}),
        ...(samples.length ? { samples } : {}),
        note: (() => {
            const parts = []
            if (converted) parts.push(`已转换 ${converted} 个文本型数字，并把单元格格式改为 General`)
            else parts.push('没有发现文本型数字')
            if (skippedFormulas) parts.push(`已保护跳过 ${skippedFormulas} 个公式单元格（未破坏公式联动；若结果呈文本型数字请先修正源表单元格格式或改用 VALUE()/paste_values）`)
            return parts.join('；')
        })()
    }
}


/**
 * 按指定列去重（保留第一次出现的行）。
 * 不用 Range.RemoveDuplicates：列参数语义各版本不一致，返回的删除数也无法核对。
 * @param {Array<string|number>} [opt.columns] 依据哪些列去重，默认全部列；"A"/1
 */
export function removeDuplicates(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const c = clipToUsed(ws, r, rangeBounds(r))
    const b = c.b
    const hasHeader = opt.header !== false
    if (b.rows < (hasHeader ? 2 : 1)) {
        throw codedError('EARGS', `区域 ${addr} 只有表头，没有可去重的数据行`, { hint: '请扩大范围包含数据行，或若首行即数据请传 header:false。' })
    }

    const matrix = readMatrix(ws, c.r, b, 'value', b.rows)
    // 在写回前全量读取公式，避免按目的格旧公式跳过或漏读 >5000 行
    let origFormulas = []
    try { origFormulas = readMatrix(ws, c.r, b, 'formula', b.rows) } catch { origFormulas = [] }
    /*
     * 判重列允许写表头名。
     *
     * profile_range 的 groupBy 认「学号」，去重却只认「A」或 1 ——
     * 同一个概念两套写法，模型必然试错一轮（真机上就吃过这个报错）。
     * 现在两者口径一致：表头名 > 列字母 > 区域内序号。
     */
    const cols = resolveKeyColumns(opt.columns, b, addr, hasHeader ? (matrix[0] || []) : null)
    const start = hasHeader ? 1 : 0
    const seen = new Set()
    const keep = []
    const keepSrcRowIdx = []

    for (let i = start; i < matrix.length; i++) {
        const key = cols.map((col) => String(matrix[i][col - b.col1] ?? '').trim()).join('\u0001')
        if (seen.has(key)) continue
        seen.add(key)
        keep.push(matrix[i])
        keepSrcRowIdx.push(i)
    }

    const removed = matrix.length - (hasHeader ? 1 : 0) - keep.length
    if (!removed) {
        return {
            sheet: sn, address: addr, removed: 0, kept: keep.length,
            columns: cols.map(numToCol), keyColumns: cols.map((n) => n - b.col1 + 1),
            requested: { rows: matrix.length - (hasHeader ? 1 : 0), cells: (matrix.length - (hasHeader ? 1 : 0)) * b.cols },
            written: { rows: keep.length, cells: keep.length * b.cols },
            truncated: false
        }
    }

    // 去重会删行并上移数据，动手前先留快照
    const bk = maybeBackup(ws, b, opt, '去重')

    /*
     * 写回保留行，再把尾部多出来的行清空。
     *
     * ⚠ 空值也必须显式清掉：早期版本 `if (v === '' || v == null) continue` 直接跳过，
     * 而保留行是被「上移」到目标位置的 —— 目标格子里还留着上一行（即将被覆盖的行）
     * 的旧数据，跳过就等于把别人的值留在了这里。真机上表现为「去重后原本空的格子
     * 突然冒出一个人名」，极难追查。
     */
    /*
     * 整块写回优先，逐格只是兜底。
     *
     * 原来是 for 行 × for 列 逐格 Value2 = …，929 行 × 3 列就是 2787 次
     * 跨进程调用 —— 真机上直接撞 15 秒超时（实测：「等待加载项响应超时」，
     * 929 行的去重失败）。而其他写入路径一直是整块 Range.Value2 = matrix，
     * 这里漏了。
     *
     * 不能无条件整块写：目标区里若有公式格，写值会把公式变成文本。
     * 所以先花一次读确认「这区里有没有公式」，没有就走快路径。
     */
    let hasFormula = false
    for (let i = start; i < origFormulas.length && !hasFormula; i++) {
        if ((origFormulas[i] || []).some((v) => typeof v === 'string' && v.trimStart().startsWith('='))) {
            hasFormula = true
        }
    }

    if (keep.length) {
        const out = keep.map((row, idx) => {
            const srcI = keepSrcRowIdx[idx]
            const fRow = origFormulas[srcI] || []
            const line = []
            for (let j = 0; j < b.cols; j++) {
                const fv = fRow[j]
                const isF = typeof fv === 'string' && fv.trimStart().startsWith('=')
                if (isF) line.push(null)
                else line.push(row[j] === undefined || isBlankValue(row[j]) ? null : row[j])
            }
            return line
        })
        const isSingle = out.length === 1 && b.cols === 1
        const dstR = isSingle
            ? ws.Range(cellRef(b.row1 + start, b.col1))
            : ws.Range(`${cellRef(b.row1 + start, b.col1)}:${cellRef(b.row1 + start + out.length - 1, b.col2)}`)
        dstR.Value2 = isSingle ? out[0][0] : out
        if (hasFormula) {
            for (let i = 0; i < keep.length; i++) {
                const srcI = keepSrcRowIdx[i]
                const fRow = origFormulas[srcI] || []
                const dRow = (start + i) - srcI
                for (let j = 0; j < b.cols; j++) {
                    const fv = fRow[j]
                    if (typeof fv === 'string' && fv.trimStart().startsWith('=')) {
                        const shifted = dRow ? shiftRelativeRefs(fv, dRow, 0) : fv
                        setCellFormulaSmart(cellAt(ws, b.row1 + start + i, b.col1 + j), shifted)
                    }
                }
            }
        }
    }
    const tailFrom = b.row1 + start + keep.length
    if (tailFrom <= b.row2) {
        ws.Range(`${cellRef(tailFrom, b.col1)}:${cellRef(b.row2, b.col2)}`).ClearContents()
    }

    const finalRow2 = Math.max(b.row1, b.row1 + start + keep.length - 1)
    const actualRange = `${cellRef(b.row1, b.col1)}:${cellRef(finalRow2, b.col2)}`
    return {
        sheet: sn, ...(book ? { book } : {}), address: addr, actualRange, removed, kept: keep.length,
        columns: cols.map(numToCol),
        keyColumns: cols.map((n) => n - b.col1 + 1),
        ...bk.fields,
        note: `去重已完成：删除 ${removed} 行重复，保留 ${keep.length} 行唯一记录（当前有效区 ${actualRange}），无需重复调用 remove_duplicates。`,
        requested: { rows: matrix.length - (hasHeader ? 1 : 0), cells: (matrix.length - (hasHeader ? 1 : 0)) * b.cols },
        written: { rows: keep.length, cells: keep.length * b.cols },
        truncated: false
    }
}


/**
 * 解析去重依据的列。
 * 数字 = 区域内相对序号；字母 = 绝对列号（不在区域内时退一步按相对解释）。
 * 全都解析不出来就报错，绝不像早期那样 filter 掉之后悄悄按全部列去重。
 * @returns {number[]} 绝对列号数组
 */
function resolveKeyColumns(spec, b, addr, headRow = null) {
    spec = asArrayArg(spec)
    const all = Array.from({ length: b.cols }, (_, i) => b.col1 + i)
    if (!Array.isArray(spec) || !spec.length) return all

    const firstCol = numToCol(b.col1)
    const lastCol = numToCol(b.col2)
    const picked = []
    const bad = []

    for (const s of spec) {
        if (typeof s === 'number' && Number.isFinite(s)) {
            const n = b.col1 + Math.floor(s) - 1
            if (n >= b.col1 && n <= b.col2) picked.push(n)
            else bad.push(s)
            continue
        }
        const raw = String(s ?? '').trim()
        if (!raw) continue
        /* 表头名优先：和 profile_range 的 groupBy 同一套口径 */
        if (headRow && headRow.length) {
            const hits = []
            const want = normHeader(raw)
            for (let i = 0; i < Math.min(b.cols, headRow.length); i++) {
                if (normHeader(headRow[i]) === want) hits.push(i)
            }
            if (hits.length > 1) {
                throw codedError('EAMBIG', `表头「${raw}」在区域 ${addr} 里出现了 ${hits.length} 次`, {
                    hint: `分别在第 ${hits.map((i) => numToCol(b.col1 + i)).join('、')} 列；请改用列字母。`
                })
            }
            if (hits.length === 1) { picked.push(b.col1 + hits[0]); continue }
        }
        const txt = raw.toUpperCase()
        const abs = colToNum(txt)
        if (abs >= b.col1 && abs <= b.col2) { picked.push(abs); continue }
        // 绝对列号落在区域外：再按「区域内第几列」解释一次（A → 第一列）
        if (abs >= 1 && b.col1 + abs - 1 <= b.col2) { picked.push(b.col1 + abs - 1); continue }
        bad.push(s)
    }

    if (!picked.length) {
        const heads = headRow && headRow.length
            ? headRow.map((h) => String(h ?? '').trim()).filter(Boolean).slice(0, 12)
            : []
        throw codedError('EARGS', `columns 里的列都落在区域 ${addr} 之外：${bad.join('、')}`, {
            hint: `该区域是第 ${firstCol}~${lastCol} 列。可用表头名（${heads.length ? heads.join('、') : '无表头'}）、` +
                `列字母（如 ${firstCol}）或区域内序号（1~${b.cols}）；留空表示按全部列去重。`
        })
    }

    const uniq = [...new Set(picked)].sort((x, y) => x - y)
    return uniq
}


/**
 * 筛选条件的原子比较符。
 *
 * 顺序有讲究：多词操作符必须排在单词前面，否则 `not contains` 会被
 * `contains` 先截走，右值里留下一个 "not"。
 */
const FILTER_OPS = [
    'is not blank', 'is blank',
    'not contains', 'contains', 'startswith', 'endswith',
    '>=', '<=', '<>', '!=', '==', '=', '>', '<'
]


/** 把条件里的一侧解析成列偏移（相对区域第一列）。 */
function resolveFilterColumn(token, headerRow, b, expr) {
    const raw = String(token ?? '').trim().replace(/^\((.*)\)$/, '$1').trim()
    if (!raw) {
        throw codedError('EARGS', `筛选条件缺少列名：${expr}`, {
            hint: '列可以写字母（C）或表头名（学院），如 学院="计算机"。'
        })
    }

    // 纯列引用：C / $C / C2 / $C$2 都当作「这一行的 C 列」。
    // 带数字的一律按列引用；不带数字的先看表头 —— 否则像 GPA、SUM 这种
    // 三字母表头会被当成列号（GPA 会被算成一个天文数字）而报「不在数据区」。
    const bare = raw.replace(/\$/g, '')
    const hasDigit = /\d/.test(bare)
    const headerMatch = headerRow.findIndex((h) => String(h ?? '').trim() === raw)
    if (headerMatch >= 0 && !hasDigit) return headerMatch

    if (/^[A-Za-z]{1,3}\d*$/.test(bare)) {
        const n = colToNum(bare.replace(/\d+/g, '').toUpperCase())
        if (n < b.col1 || n > b.col2) {
            throw codedError('ERANGE', `筛选条件的列 ${raw} 不在数据区 ${boxAddr(b)} 内`, {
                hint: `可用列：${numToCol(b.col1)}~${numToCol(b.col2)}` +
                    (headerRow.length
                        ? `；也可以直接用表头名：${headerRow.map((h) => String(h ?? '').trim()).filter(Boolean).join('、')}`
                        : '')
            })
        }
        return n - b.col1
    }

    // 表头名：必须精确匹配（去掉引号后）
    const name = raw.replace(/^["']|["']$/g, '').trim()
    const at = headerRow.findIndex((h) => String(h ?? '').trim() === name)
    if (at >= 0) return at
    {
        throw codedError('EARGS', `找不到名为「${name}」的列`, {
            hint: `可用表头：${headerRow.map((h) => String(h ?? '').trim()).filter(Boolean).join('、') || '（该区域没有表头，请用列字母）'}`
        })
    }
}


/** 解析条件右侧的字面量。 */
function parseFilterValue(text) {
    const t = String(text ?? '').trim()
    if (!t) return ''
    if ((t.startsWith('"') && t.endsWith('"') && t.length >= 2) ||
        (t.startsWith("'") && t.endsWith("'") && t.length >= 2)) {
        return t.slice(1, -1)
    }
    if (/^-?\d+(\.\d+)?$/.test(t)) return Number(t)
    if (/^(true|false)$/i.test(t)) return t.toLowerCase() === 'true'
    if (/^null$/i.test(t)) return null
    return t
}


/** 数字或 null（用于大小比较）。 */
function asComparable(v) {
    if (typeof v === 'number') return Number.isFinite(v) ? v : null
    if (typeof v === 'string' && v.trim()) {
        const n = Number(v.trim())
        return Number.isFinite(n) ? n : null
    }
    return null
}


/** 把单个原子条件编译成 (row) => boolean。 */
function compileFilterAtom(atom, headerRow, b) {
    /*
     * 左值尽量贪婪到操作符之前，右值取剩余部分。
     * 用「按位置找第一个操作符」而不是一个巨大正则，是为了让
     * 表头名里带空格（如「所属 学院」）也能正确切分。
     */
    const text = String(atom).trim()
    let opAt = -1
    let op = ''
    const lower = text.toLowerCase()
    for (const candidate of FILTER_OPS) {
        const idx = lower.indexOf(candidate)
        if (idx <= 0) continue
        // 必须有空白或直接贴边（C2>=60 允许无空格）
        if (opAt < 0 || idx < opAt || (idx === opAt && candidate.length > op.length)) {
            opAt = idx
            op = candidate
        }
    }
    if (opAt < 0) {
        throw codedError('EARGS', `筛选条件无法解析：${atom}`, {
            hint: '支持 = != > < >= <= contains / startsWith / endsWith / is blank / is not blank，' +
                '多个条件用 && 或 || 连接。'
        })
    }

    const colOffset = resolveFilterColumn(text.slice(0, opAt), headerRow, b, atom)
    const rhsRaw = text.slice(opAt + op.length).trim()
    const opKey = op.toLowerCase().replace(/\s+/g, ' ')
    const rhs = parseFilterValue(rhsRaw)
    const str = (v) => String(v ?? '')

    return (row) => {
        const cell = row[colOffset]

        if (opKey === 'is blank') return isBlankValue(cell)
        if (opKey === 'is not blank') return !isBlankValue(cell)

        if (opKey === 'contains' || opKey === 'not contains' ||
            opKey === 'startswith' || opKey === 'endswith') {
            if (isBlankValue(cell)) return opKey === 'not contains'
            const hay = str(cell).toLowerCase()
            const needle = str(rhs).toLowerCase()
            const hit = opKey === 'contains' ? hay.includes(needle)
                : opKey === 'not contains' ? !hay.includes(needle)
                    : opKey === 'startswith' ? hay.startsWith(needle)
                        : hay.endsWith(needle)
            return hit
        }

        if (opKey === '=' || opKey === '==') {
            if (isBlankValue(cell)) return isBlankValue(rhs) || rhs === ''
            if (typeof rhs === 'boolean') return str(cell).trim().toLowerCase() === String(rhs)
            const nc = asComparable(cell)
            const nr = typeof rhs === 'number' ? rhs : asComparable(rhs)
            if (nc !== null && nr !== null) return nc === nr
            return str(cell).trim() === str(rhs).trim()
        }

        if (opKey === '<>' || opKey === '!=') {
            if (isBlankValue(cell)) return !(isBlankValue(rhs) || rhs === '')
            if (typeof rhs === 'boolean') return str(cell).trim().toLowerCase() !== String(rhs)
            const nc = asComparable(cell)
            const nr = typeof rhs === 'number' ? rhs : asComparable(rhs)
            if (nc !== null && nr !== null) return nc !== nr
            return str(cell).trim() !== str(rhs).trim()
        }

        // 大小比较：空值一律不匹配，避免「空 < 3」这种反直觉结果
        if (isBlankValue(cell)) return false
        const nc = asComparable(cell)
        const nr = asComparable(rhs)
        let d
        if (nc !== null && nr !== null) d = nc - nr
        else d = str(cell).trim().localeCompare(str(rhs).trim(), 'zh-Hans-CN')
        if (opKey === '>') return d > 0
        if (opKey === '>=') return d >= 0
        if (opKey === '<') return d < 0
        return d <= 0
    }
}


/**
 * 编译筛选表达式。
 *
 * 语法（够用且好解释）：
 *   原子：C2>=60、学院="计算机"、姓名 contains "张"、备注 is blank
 *   组合：&& 且、|| 或（&& 优先）
 * 不支持括号 —— 需要复杂逻辑时请分两次导出。
 */
function compileFilter(expr, headerRow, b) {
    const text = String(expr || '').trim()
    if (!text) throw codedError('EARGS', '缺少筛选条件 filter', { hint: '示例：filter:"C2>=60" 或 filter:"部门=\\"销售\\" && 金额>1000"。' })
    const orGroups = text.split('||').map((s) => s.trim()).filter(Boolean)
    if (!orGroups.length) throw codedError('EARGS', `筛选条件为空：${expr}`, { hint: '请去掉多余的 ||，填写至少一个有效条件表达式。' })

    const groups = orGroups.map((group) => {
        const atoms = group.split('&&').map((s) => s.trim()).filter(Boolean)
        if (!atoms.length) throw codedError('EARGS', `筛选条件里有空的分支：${group}`, { hint: '请检查 && / || 两侧是否都写了条件（如 A2>0 && B2="是"）。' })
        return atoms.map((a) => compileFilterAtom(a, headerRow, b))
    })
    return (row) => groups.some((ands) => ands.every((fn) => fn(row)))
}


/** 解析导出的列：字母、表头名、或 A:C 范围。 */
function resolveExportColumns(spec, headerRow, b) {
    const all = Array.from({ length: b.cols }, (_, i) => i)
    if (spec === undefined || spec === null) return all
    const list = Array.isArray(spec) ? spec : String(spec).split(',')
    const picked = []
    for (const item of list) {
        const t = String(item ?? '').trim()
        if (!t) continue
        const rangeMatch = /^([A-Za-z]{1,3})\s*:\s*([A-Za-z]{1,3})$/.exec(t)
        if (rangeMatch) {
            const from = colToNum(rangeMatch[1].toUpperCase())
            const to = colToNum(rangeMatch[2].toUpperCase())
            for (let n = Math.min(from, to); n <= Math.max(from, to); n++) {
                if (n >= b.col1 && n <= b.col2) picked.push(n - b.col1)
            }
            continue
        }
        picked.push(resolveFilterColumn(t, headerRow, b, t))
    }
    return picked.length ? [...new Set(picked)].sort((x, y) => x - y) : all
}


/** 清洗非法工作表名字符并限长 31 字符。 */
function sanitizeSplitSheetName(raw, usedSet, srcSheetSet) {
    let name = String(raw ?? '').trim().replace(/[\\/?*\[\]:：]/g, '_').replace(/^'+|'+$/g, '')
    if (!name) name = '未分类'
    if (name.length > 31) name = name.slice(0, 31)
    if (srcSheetSet.has(name)) {
        const suffix = '_筛选'
        name = name.slice(0, 31 - suffix.length) + suffix
    }
    let cand = name
    let seq = 2
    while (usedSet.has(cand.toLowerCase())) {
        const tag = `_${seq++}`
        cand = name.slice(0, 31 - tag.length) + tag
    }
    usedSet.add(cand.toLowerCase())
    return cand
}

/** 安全引用跨表公式里的表名（始终单引号包裹，内部单引号双写）。 */
function quoteSheetForFormula(name) {
    return `'${String(name ?? '').replace(/'/g, "''")}'`
}

/** 安全转义公式内双引号字符串字面量。 */
function quoteFormulaLiteral(val) {
    return `"${String(val ?? '').replace(/"/g, '""')}"`
}

/**
 * 探测当前 WPS 是否支持给定动态数组公式：
 *  1) 优先经 Formula2 写入，防止 WPS 365 静默加 @ 隐式交集；
 *  2) 同时读 cell.Text 与 cell.Value2（真实 WPS 错误格在 Text 里显示 #NAME?，Value2 常为 null）；
 *  3) 检测是否被静默降级成 =@FILTER( / =@VSTACK( / =@LET( 隐式交集（不支持动态溢出的老版特征）。
 */
function probeDynamicFormulaCell(ws, cellAddress, formula) {
    const cell = ws.Range(cellAddress)
    const apiUsed = setCellFormulaSmart(cell, formula)
    try { if (typeof ws.Calculate === 'function') ws.Calculate() } catch { /* ignore */ }
    try {
        const A = app()
        if (A && typeof A.Calculate === 'function') A.Calculate()
    } catch { /* ignore */ }
    let val = null
    let txt = ''
    let writtenFormula = ''
    try { val = cell.Value2 } catch { val = null }
    try { txt = String(cell.Text ?? '') } catch { txt = '' }
    try { writtenFormula = getCellFormulaSmart(cell) } catch { writtenFormula = '' }
    const sv = String(val ?? '').trim().toUpperCase()
    const st = txt.trim().toUpperCase()
    const implicitIntersection = /^=\s*@(?:\s*(?:FILTER|VSTACK|LET)\s*\()/i.test(writtenFormula)
    const isNameErr = sv === '#NAME?' || st === '#NAME?'
    return {
        supported: !isNameErr && !implicitIntersection,
        reason: isNameErr ? '#NAME?' : (implicitIntersection ? 'implicit_intersection_@' : ''),
        apiUsed,
        value: val,
        text: txt
    }
}

/** 裁掉源表右侧「表头与全部数据行都为空」的幽灵空列，避免 A1:H220 只有 4 列数据时造出假列「列5..列8」。 */
function trimTrailingBlankColumns(values) {
    if (!Array.isArray(values) || !values.length) return values
    let maxCol = 0
    for (let i = 0; i < values.length; i++) {
        const row = values[i] || []
        for (let j = row.length - 1; j >= maxCol; j--) {
            if (!isBlankValue(row[j])) { maxCol = j + 1; break }
        }
    }
    if (maxCol <= 0) return values
    const curW = Math.max(...values.map((r) => (r ? r.length : 0)))
    if (maxCol >= curW) return values
    return values.map((r) => (r ? r.slice(0, maxCol) : []))
}

/** 对已写入的目标表一键套用轻盈美观的表头样式、列宽自适应与冻结首行（全程不抛错）。 */
function styleExportedSheet(wb, targetName, rowCount, colCount, startRow = 1, startCol = 1, hasHeader = true) {
    if (!rowCount || !colCount) return
    const endCol = numToCol(startCol + colCount - 1)
    const startColL = numToCol(startCol)
    const prefix = /\s|[!'\[\]]/.test(targetName) ? `'${targetName.replace(/'/g, "''")}'` : targetName
    const bk = bookLabel(wb)
    try {
        if (hasHeader) {
            format(attachBook(`${prefix}!${startColL}${startRow}:${endCol}${startRow}`, bk), {
                bold: true, bgColor: 'D9E1F2', align: 'center'
            })
        }
    } catch { /* ignore */ }
    try {
        autoFit(attachBook(`${prefix}!${startColL}${startRow}:${endCol}${startRow + Math.min(rowCount - 1, 200)}`, bk), { axis: 'col' })
    } catch { /* ignore */ }
    try {
        if (hasHeader && startRow === 1 && startCol === 1) {
            freezePanes('row', targetName, bk ? { book: bk } : {})
        }
    } catch { /* ignore */ }
}

/**
 * 按条件筛选、多表合并去重、或按列一键拆分成多张工作表（纯静态值，秒级完成，不动源表）。
 *
 * 支持三种高效模式（均在 withCalcOff({ recalc:false }) 中执行，绝不触发全簿重算卡死）：
 *   1. 单源筛选导出：source + filter + target（完全向后兼容）
 *   2. 多源合并去重导出：sources/addresses + [filter] + [dedupeBy] + [sourceColumn] + target
 *   3. 按列一键拆分为多张表：source/sources + splitBy + [filter] + [dedupeBy] + [sourceColumn] + [autoStyle]
 */
export function filterToSheet(source, opt = {}) {
    const rawSources = Array.isArray(opt.sources) && opt.sources.length
        ? opt.sources
        : (Array.isArray(opt.addresses) && opt.addresses.length
            ? opt.addresses
            : (Array.isArray(source) ? source : (source ? [source] : [])))

    if (!rawSources.length) {
        throw codedError('EARGS', '缺少源数据区域 source 或 sources', {
            hint: '单表传 source:"Sheet1!A1:H100"；多表合并拆分传 sources:["团队报名!A1:H1791","个人报名!A1:H220"]。'
        })
    }

    const header = opt.header === undefined ? true : !!opt.header
    const splitBySpec = String(opt.splitBy ?? '').trim()
    const rawLinkMode = String(opt.linkMode ?? '').trim().toLowerCase()
    const linkMode = (rawLinkMode === 'filter' || rawLinkMode === 'vstack' || rawLinkMode === 'static')
        ? rawLinkMode
        : (rawLinkMode ? (() => {
            throw codedError('EARGS', `不支持的 linkMode：${rawLinkMode}`, {
                hint: '可用值："filter"（总表→各分表，每分表仅 1 个 =FILTER 公式格）、"vstack"（各分表→总表，仅 1 个 =VSTACK 公式格）或 "static"（默认纯值同步）。'
            })
        })() : 'static')
    const dedupeSpecs = asArrayArg(opt.dedupeBy)
    const hasDedupe = Array.isArray(dedupeSpecs) ? dedupeSpecs.length > 0 : !!(dedupeSpecs !== undefined && dedupeSpecs !== null && String(dedupeSpecs).trim() !== '')
    const sourceColName = String(opt.sourceColumn ?? '').trim()
    const expr = String(opt.filter ?? opt.where ?? '').trim()
    const isMultiSource = rawSources.length > 1

    if (linkMode === 'filter' && !splitBySpec) {
        throw codedError('EARGS', 'linkMode:"filter"（总表→分表动态联动）必须指定 splitBy 拆分列', {
            hint: '示例：filter_to_sheet({ sources:["团队报名!A1:H1791","个人报名!A1:H220"], dedupeBy:["学号","姓名"], splitBy:"省份", target:"总表", linkMode:"filter" })。'
        })
    }

    if (!expr && !splitBySpec && !isMultiSource && !hasDedupe && linkMode === 'static') {
        throw codedError('EARGS', '缺少筛选条件 filter（或传 splitBy 按列拆表 / sources 多表合并 / dedupeBy 去重）', {
            hint: '按条件筛选：filter:"学院=\\"计算机\\"" + target:"结果"；按列拆多表：splitBy:"省份"（支持 sources 多表合并与 dedupeBy 去重）。'
        })
    }

    // ① 读取所有源区域并统一表头列映射
    const loadedSources = []
    const srcSheetNames = new Set()
    let unionHeaders = []
    let unionHeaderIndex = new Map()
    let primaryBox = null
    let primaryBook = ''
    let primarySheet = ''
    let totalScanned = 0

    for (const srcAddr of rawSources) {
        const { ws, r, addr, sheetName: sn, book: srcBook } = range(srcAddr)
        const c = clipToUsed(ws, r, rangeBounds(r))
        const b = c.b
        const rawVals = readMatrix(ws, c.r, b, 'value', b.rows)
        const values = trimTrailingBlankColumns(rawVals)
        if (!values.length) {
            if (!isMultiSource) throw codedError('ERANGE', `源区域 ${addr} 没有数据`, { hint: '请先用 inspect_sheet 或 locate_extent 确认有数据的区域范围。' })
            continue
        }
        const trimmedCols = values[0] ? values[0].length : b.cols
        const effBox = trimmedCols < b.cols
            ? { ...b, col2: b.col1 + trimmedCols - 1, cols: trimmedCols }
            : b
        srcSheetNames.add(sn)
        if (!primaryBox) {
            primaryBox = effBox
            primaryBook = srcBook || bookLabel(workbook())
            primarySheet = sn
        }
        const srcHeader = header ? (values[0] || []) : []
        if (header) {
            for (let j = 0; j < srcHeader.length; j++) {
                const rawH = String(srcHeader[j] ?? '').trim()
                const key = normHeader(rawH) || `__col_${j}`
                if (!unionHeaderIndex.has(key)) {
                    unionHeaderIndex.set(key, unionHeaders.length)
                    unionHeaders.push(rawH || `列${j + 1}`)
                }
            }
        } else if (!unionHeaders.length) {
            unionHeaders = Array.from({ length: effBox.cols }, (_, i) => '')
        }
        loadedSources.push({
            sn,
            book: srcBook || bookLabel(workbook()),
            box: effBox,
            addr: boxAddr(effBox),
            srcHeader,
            values
        })
    }

    if (!loadedSources.length) {
        throw codedError('ERANGE', '所有源区域均为空，没有可处理的数据')
    }

    // 合成统一二维数据行（按表头对齐；可选追加 sourceColumn 记录来源工作表名）
    const appendSourceCol = !!sourceColName
    const finalHeaders = header
        ? (appendSourceCol ? [...unionHeaders, sourceColName] : [...unionHeaders])
        : (appendSourceCol ? [...unionHeaders, sourceColName] : [...unionHeaders])
    const mergedBox = {
        row1: 1,
        col1: isMultiSource ? 1 : primaryBox.col1,
        row2: 1,
        col2: (isMultiSource ? 1 : primaryBox.col1) + finalHeaders.length - 1,
        rows: 1,
        cols: finalHeaders.length
    }

    const mergedRows = []
    for (const src of loadedSources) {
        const dataStart = header ? 1 : 0
        // 计算源列 → 统一列索引映射
        const colMap = []
        if (header && isMultiSource) {
            for (let j = 0; j < src.srcHeader.length; j++) {
                const rawH = String(src.srcHeader[j] ?? '').trim()
                const key = normHeader(rawH) || `__col_${j}`
                colMap.push(unionHeaderIndex.get(key))
            }
        }
        for (let i = dataStart; i < src.values.length; i++) {
            const rawRow = src.values[i] || []
            // 跳过完全空白行
            if (rawRow.every((cell) => isBlankValue(cell))) continue
            totalScanned++
            let aligned
            if (header && isMultiSource) {
                aligned = new Array(unionHeaders.length).fill(null)
                for (let j = 0; j < colMap.length; j++) {
                    const dst = colMap[j]
                    if (dst !== undefined) aligned[dst] = rawRow[j] === undefined ? null : rawRow[j]
                }
            } else {
                aligned = new Array(unionHeaders.length).fill(null)
                for (let j = 0; j < Math.min(rawRow.length, unionHeaders.length); j++) {
                    aligned[j] = rawRow[j] === undefined ? null : rawRow[j]
                }
            }
            if (appendSourceCol) aligned.push(src.sn)
            mergedRows.push(aligned)
        }
    }

    // ② 条件筛选（可选）
    const predicate = expr ? compileFilter(expr, header ? finalHeaders : [], mergedBox) : null
    const afterFilter = predicate ? mergedRows.filter(predicate) : mergedRows

    // ③ 跨源复合主键去重（可选）
    let rowsReady = afterFilter
    let dedupedCount = 0
    const dedupeSamples = []
    if (hasDedupe) {
        const specList = Array.isArray(dedupeSpecs) ? dedupeSpecs : [dedupeSpecs]
        const dedupeOffsets = specList.map((tok) => resolveFilterColumn(tok, header ? finalHeaders : [], mergedBox, String(tok)))
        const seen = new Set()
        const kept = []
        for (const row of afterFilter) {
            const k = dedupeOffsets.map((idx) => String(row[idx] ?? '').trim()).join('\u0001')
            if (seen.has(k)) {
                dedupedCount++
                if (dedupeSamples.length < 5) dedupeSamples.push(dedupeOffsets.map((idx) => String(row[idx] ?? '').trim()).join(' / '))
                continue
            }
            seen.add(k)
            kept.push(row)
        }
        rowsReady = kept
    }

    const colOffsets = resolveExportColumns(opt.columns, header ? finalHeaders : [], mergedBox)
    const wb = opt.targetBook ? bookByName(opt.targetBook) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    assertWritable(wb)

    // ④ 模式 A：按 splitBy 列一键拆分为多张工作表（支持 linkMode:"filter" 动态数组联动 或 默认纯值静态拆分）
    if (splitBySpec) {
        const splitOffset = resolveFilterColumn(splitBySpec, header ? finalHeaders : [], mergedBox, splitBySpec)
        const blankLabel = String(opt.blankLabel || '未分类').trim() || '未分类'
        const groupsMap = new Map()
        for (const row of rowsReady) {
            const rawVal = row[splitOffset]
            const blank = isBlankValue(rawVal)
            const key = blank ? blankLabel : String(rawVal).trim()
            if (!groupsMap.has(key)) {
                groupsMap.set(key, {
                    key,
                    isBlank: blank,
                    allNumeric: !blank && typeof rawVal === 'number' && Number.isFinite(rawVal),
                    numVal: !blank && typeof rawVal === 'number' && Number.isFinite(rawVal) ? rawVal : null,
                    rows: []
                })
            }
            const g = groupsMap.get(key)
            if (g.allNumeric && !(typeof rawVal === 'number' && Number.isFinite(rawVal) && rawVal === g.numVal)) {
                g.allNumeric = false
            }
            g.rows.push(row)
        }
        const entries = [...groupsMap.entries()].map(([k, g]) => [k, g.rows, g])
        const sortMode = String(opt.sortGroups || 'count_desc').toLowerCase()
        if (sortMode === 'name_asc') {
            entries.sort((a, b) => a[0].localeCompare(b[0], 'zh-Hans-CN'))
        } else {
            entries.sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0], 'zh-Hans-CN'))
        }
        const maxSheets = Number.isFinite(Number(opt.maxSheets)) && Number(opt.maxSheets) > 0 ? Math.floor(Number(opt.maxSheets)) : 60
        if (entries.length > maxSheets) {
            throw codedError('ELIMIT', `按「${splitBySpec}」拆分将产生 ${entries.length} 张工作表，超出单次上限 ${maxSheets} 张`, {
                hint: '请确认拆分列是否选错（如误选了姓名/学号）；如确需拆更多张，请显式提高 maxSheets 参数。',
                groupCount: entries.length,
                samples: entries.slice(0, 8).map(([k, arr]) => `${k}(${arr.length}行)`)
            })
        }

        const autoStyle = opt.autoStyle !== false
        let fallbackNote = ''

        // ④-1 动态联动模式（总表 → N 张分表，每表仅在 A2 写 1 个 =FILTER 动态溢出公式）
        if (linkMode === 'filter' && entries.length) {
            const splitColOutIdx = colOffsets.indexOf(splitOffset)
            if (splitColOutIdx < 0) {
                throw codedError('EARGS', `columns 列表未包含拆分列「${splitBySpec}」，无法建立 FILTER 联动`)
            }
            const requestedMaster = String(opt.target ?? '').trim().replace(/^'|'$/g, '').split('!')[0]
            // 若用户指定了非连续列子集 columns，必须建/重排总表（或保证列顺序与 colOffsets 一致），否则 FILTER($A:$C) 会和表头列错位
            const isContiguousPrefix = colOffsets.every((off, idx) => off === idx) && colOffsets.length === loadedSources[0].box.cols
            const needBuildMaster = isMultiSource || hasDedupe || !!expr || !isContiguousPrefix ||
                (!!requestedMaster && !srcSheetNames.has(requestedMaster))
            const masterName = needBuildMaster
                ? (requestedMaster && !srcSheetNames.has(requestedMaster) ? requestedMaster : (srcSheetNames.has(requestedMaster || '总表') ? `${requestedMaster || '总表'}_联动源` : (requestedMaster || '总表')))
                : primarySheet
            const masterExisted = hasSheet(wb, masterName)

            let masterStartRow = header ? 2 : 1
            let masterDataEnd = (header ? 1 : 0) + rowsReady.length
            let masterColStart = 1
            let masterColEnd = colOffsets.length
            let masterSplitColNum = splitColOutIdx + 1

            if (needBuildMaster) {
                withCalcOff(() => {
                    const ms = sheetOrCreateIn(wb, masterName, true)
                    if (masterExisted) {
                        try {
                            const used = usedBounds(ms)
                            if (used && used.row2 >= 1 && used.col2 >= 1) {
                                ms.Range(`A1:${cellRef(used.row2, used.col2)}`).ClearContents()
                            }
                        } catch { /* ignore */ }
                    }
                    const masterRows = []
                    if (header) masterRows.push(colOffsets.map((j) => (finalHeaders[j] === undefined ? null : finalHeaders[j])))
                    for (const row of rowsReady) {
                        masterRows.push(colOffsets.map((j) => (row[j] === undefined ? null : row[j])))
                    }
                    if (masterRows.length) {
                        const mBox = (masterRows.length === 1 && colOffsets.length === 1)
                            ? ms.Range('A1')
                            : ms.Range(`A1:${cellRef(masterRows.length, colOffsets.length)}`)
                        mBox.Value2 = (masterRows.length === 1 && colOffsets.length === 1) ? masterRows[0][0] : masterRows
                    }
                    if (autoStyle) {
                        styleExportedSheet(wb, masterName, masterRows.length, colOffsets.length, 1, 1, header)
                    }
                }, { recalc: false })
                srcSheetNames.add(masterName)
            } else {
                const pb = loadedSources[0].box
                masterStartRow = pb.row1 + (header ? 1 : 0)
                masterDataEnd = pb.row2
                masterColStart = pb.col1
                masterColEnd = pb.col1 + colOffsets.length - 1
                masterSplitColNum = pb.col1 + splitOffset
            }

            const headroom = Number.isFinite(Number(opt.headroomRows)) && Number(opt.headroomRows) > 0
                ? Math.min(20000, Math.floor(Number(opt.headroomRows)))
                : Math.max(500, Math.ceil(rowsReady.length * 0.5))
            const formulaEndRow = Math.min(45000, Math.max(masterDataEnd + 100, masterDataEnd + headroom))
            const mBook = needBuildMaster ? bookLabel(wb) : primaryBook
            const mCross = mBook && !sameBookName(mBook, bookLabel(wb))
            const mRef = quoteSheetForFormula(mCross ? `[${mBook}]${masterName}` : masterName)
            const dataSpan = `${mRef}!$${numToCol(masterColStart)}$${masterStartRow}:$${numToCol(masterColEnd)}$${formulaEndRow}`
            const critCol = numToCol(masterSplitColNum)
            const critSpan = `${mRef}!$${critCol}$${masterStartRow}:$${critCol}$${formulaEndRow}`
            const buildFilterFormula = (groupVal, meta) => {
                if (meta && meta.isBlank) return `=FILTER(${dataSpan},(${critSpan}=""),"")`
                if (meta && meta.allNumeric && Number.isFinite(meta.numVal)) {
                    return `=FILTER(${dataSpan},${critSpan}=${meta.numVal},"")`
                }
                return `=FILTER(${dataSpan},${critSpan}=${quoteFormulaLiteral(groupVal)},"")`
            }

            const usedLinkNames = new Set()
            const firstGroup = entries[0]
            const firstSheetName = sanitizeSplitSheetName(firstGroup[0], usedLinkNames, srcSheetNames)
            const firstExisted = hasSheet(wb, firstSheetName)
            const firstDs = sheetOrCreateIn(wb, firstSheetName, true)
            if (firstExisted) {
                try {
                    const used = usedBounds(firstDs)
                    if (used && used.row2 >= 1 && used.col2 >= 1) {
                        firstDs.Range(`A1:${cellRef(used.row2, used.col2)}`).ClearContents()
                    }
                } catch { /* ignore */ }
            }
            const hdrRow = colOffsets.map((j) => (finalHeaders[j] === undefined ? null : finalHeaders[j]))
            if (header && hdrRow.length) {
                const hRange = hdrRow.length === 1 ? firstDs.Range('A1') : firstDs.Range(`A1:${cellRef(1, hdrRow.length)}`)
                hRange.Value2 = hdrRow.length === 1 ? hdrRow[0] : [hdrRow]
            }
            const firstFormula = buildFilterFormula(firstGroup[0], firstGroup[2])
            const probe = probeDynamicFormulaCell(firstDs, header ? 'A2' : 'A1', firstFormula)

            if (!probe.supported) {
                try { firstDs.Range(header ? 'A2' : 'A1').ClearContents() } catch { /* ignore */ }
                if (opt.fallbackStatic === false) {
                    throw codedError('EUNSUPPORTED', `当前 WPS 版本不支持 FILTER 动态数组溢出（探针：${probe.reason}）`, {
                        hint: '请省略 linkMode 改用纯值一键同步（filter_to_sheet 默认模式），或升级至 WPS 365。'
                    })
                }
                fallbackNote = `当前 WPS 版本不支持 FILTER 动态数组溢出（探针：${probe.reason}），已自动降级为纯值同步${needBuildMaster ? `（总表「${masterName}」已同步建好）` : ''}；后续修改总表后说一句「重新同步分表」即可 1 秒刷新。`
            } else {
                let sheetsCreated = firstExisted ? 0 : 1
                let sheetsUpdated = firstExisted ? 1 : 0
                const groupSummary = [{
                    value: firstGroup[0],
                    sheet: firstSheetName,
                    expectedRows: firstGroup[1].length,
                    formulaCell: header ? 'A2' : 'A1',
                    action: firstExisted ? 'updated' : 'created'
                }]
                const writtenSheetTargets = [{ name: firstSheetName, rows: Math.min(firstGroup[1].length + 1, 200) }]

                withCalcOff(() => {
                    let prevActive = null
                    try { prevActive = app().ActiveSheet } catch { prevActive = null }
                    const prevName = prevActive ? (() => { try { return sheetName(prevActive) } catch { return '' } })() : ''

                    for (let idx = 1; idx < entries.length; idx++) {
                        const [groupVal, groupRows, groupMeta] = entries[idx]
                        const targetSheetName = sanitizeSplitSheetName(groupVal, usedLinkNames, srcSheetNames)
                        const existed = hasSheet(wb, targetSheetName)
                        const ds = sheetOrCreateIn(wb, targetSheetName, true)
                        if (existed) {
                            sheetsUpdated++
                            try {
                                const used = usedBounds(ds)
                                if (used && used.row2 >= 1 && used.col2 >= 1) {
                                    ds.Range(`A1:${cellRef(used.row2, used.col2)}`).ClearContents()
                                }
                            } catch { /* ignore */ }
                        } else {
                            sheetsCreated++
                        }
                        if (header && hdrRow.length) {
                            const hRange = hdrRow.length === 1 ? ds.Range('A1') : ds.Range(`A1:${cellRef(1, hdrRow.length)}`)
                            hRange.Value2 = hdrRow.length === 1 ? hdrRow[0] : [hdrRow]
                        }
                        setCellFormulaSmart(ds.Range(header ? 'A2' : 'A1'), buildFilterFormula(groupVal, groupMeta))
                        writtenSheetTargets.push({ name: targetSheetName, rows: Math.min(groupRows.length + 1, 200) })
                        groupSummary.push({
                            value: groupVal,
                            sheet: targetSheetName,
                            expectedRows: groupRows.length,
                            formulaCell: header ? 'A2' : 'A1',
                            action: existed ? 'updated' : 'created'
                        })
                    }

                    if (prevName && hasSheet(wb, prevName)) {
                        try { wb.Sheets.Item(prevName).Activate() } catch { /* ignore */ }
                    }
                }, { recalc: true })

                // 等 withCalcOff 收尾触发重算、FILTER 动态数组溢出完成后再统一美化与 autoFit，避免列宽只按空溢出区被压窄
                if (autoStyle) {
                    for (const t of writtenSheetTargets) {
                        styleExportedSheet(wb, t.name, t.rows, colOffsets.length, 1, 1, header)
                    }
                }

                const targetBook = bookLabel(wb)
                return {
                    mode: 'split_link_filter',
                    linkDirection: `${masterName} → ${groupSummary.length} 张分表（单向实时联动）`,
                    masterSheet: masterName,
                    masterBuilt: needBuildMaster,
                    masterRows: rowsReady.length,
                    formulaRange: dataSpan,
                    formulaCount: groupSummary.length,
                    formulaSample: firstFormula,
                    sources: loadedSources.map((s) => `[${s.book}]${s.sn}!${s.addr}`),
                    splitBy: splitBySpec,
                    ...(hasDedupe ? { dedupeBy: Array.isArray(dedupeSpecs) ? dedupeSpecs : [dedupeSpecs], deduped: dedupedCount } : {}),
                    ...(appendSourceCol ? { sourceColumn: sourceColName } : {}),
                    ...(targetBook ? { targetBook } : {}),
                    header,
                    columnHeaders: header ? colOffsets.map((j) => String(finalHeaders[j] ?? '').slice(0, 40)) : [],
                    scanned: totalScanned,
                    matched: rowsReady.length,
                    sheetCount: groupSummary.length,
                    sheetsCreated,
                    sheetsUpdated,
                    autoStyled: autoStyle,
                    groups: groupSummary,
                    note: `已建立「${masterName} → ${groupSummary.length} 张分表」单向动态联动：${masterName} 为唯一数据源（共 ${rowsReady.length} 行，公式覆盖至第 ${formulaEndRow} 行预留新增空间），每张分表仅在 ${header ? 'A2' : 'A1'} 写 1 个 =FILTER 动态溢出公式（全簿仅 ${groupSummary.length} 个公式格，秒算零卡顿）。修改「${masterName}」后各分表自动更新；请勿直接在分表溢出区手工改写以免触发 #SPILL!。`
                }
            }
        }

        const usedNames = new Set()
        let sheetsCreated = 0
        let sheetsUpdated = 0
        const groupSummary = []
        let totalWrittenRows = 0

        withCalcOff(() => {
            let prevActive = null
            try { prevActive = app().ActiveSheet } catch { prevActive = null }
            const prevName = prevActive ? (() => { try { return sheetName(prevActive) } catch { return '' } })() : ''

            for (const [groupVal, groupRows] of entries) {
                const targetSheetName = sanitizeSplitSheetName(groupVal, usedNames, srcSheetNames)
                const existed = hasSheet(wb, targetSheetName)
                const ds = sheetOrCreateIn(wb, targetSheetName, true)
                if (existed) {
                    sheetsUpdated++
                    try {
                        const used = usedBounds(ds)
                        if (used && used.row2 >= 1 && used.col2 >= 1) {
                            ds.Range(`A1:${cellRef(used.row2, used.col2)}`).ClearContents()
                        }
                    } catch { /* ignore */ }
                } else {
                    sheetsCreated++
                }
                const outRows = []
                if (header) outRows.push(colOffsets.map((j) => (finalHeaders[j] === undefined ? null : finalHeaders[j])))
                for (const row of groupRows) {
                    outRows.push(colOffsets.map((j) => (row[j] === undefined ? null : row[j])))
                }
                if (outRows.length) {
                    const box = (outRows.length === 1 && colOffsets.length === 1)
                        ? ds.Range('A1')
                        : ds.Range(`A1:${cellRef(outRows.length, colOffsets.length)}`)
                    box.Value2 = (outRows.length === 1 && colOffsets.length === 1) ? outRows[0][0] : outRows
                }
                if (autoStyle) {
                    styleExportedSheet(wb, targetSheetName, outRows.length, colOffsets.length, 1, 1, header)
                }
                totalWrittenRows += groupRows.length
                groupSummary.push({
                    value: groupVal,
                    sheet: targetSheetName,
                    rows: groupRows.length,
                    action: existed ? 'updated' : 'created'
                })
            }

            if (prevName && hasSheet(wb, prevName)) {
                try { wb.Sheets.Item(prevName).Activate() } catch { /* ignore */ }
            }
        }, { recalc: false })

        const targetBook = bookLabel(wb)
        return {
            mode: 'split',
            ...(fallbackNote ? { dynamicArrayFallback: true, fallbackReason: fallbackNote } : {}),
            sources: loadedSources.map((s) => `[${s.book}]${s.sn}!${s.addr}`),
            splitBy: splitBySpec,
            ...(expr ? { filter: expr } : {}),
            ...(hasDedupe ? { dedupeBy: Array.isArray(dedupeSpecs) ? dedupeSpecs : [dedupeSpecs], deduped: dedupedCount, ...(dedupeSamples.length ? { dedupeSamples } : {}) } : {}),
            ...(appendSourceCol ? { sourceColumn: sourceColName } : {}),
            ...(targetBook ? { targetBook } : {}),
            header,
            columnHeaders: header ? colOffsets.map((j) => String(finalHeaders[j] ?? '').slice(0, 40)) : [],
            scanned: totalScanned,
            matched: rowsReady.length,
            totalWrittenRows,
            sheetCount: groupSummary.length,
            sheetsCreated,
            sheetsUpdated,
            autoStyled: autoStyle,
            groups: groupSummary,
            note: fallbackNote || `已按「${splitBySpec}」一次纯值拆分为 ${groupSummary.length} 张独立工作表（新建 ${sheetsCreated} / 覆写 ${sheetsUpdated}，共写入 ${totalWrittenRows} 行，去重 ${dedupedCount} 行）。源表未改动，目标表不含公式，无需再逐表写公式或重读核对。`
        }
    }

    // ⑤ 模式 B：单目标表输出（支持 linkMode:"vstack" 各分表→总表单格动态汇总，或纯值筛选/合并去重）
    const targetRaw = String(opt.target ?? (linkMode === 'vstack' ? '总表' : '')).trim()
    if (!targetRaw) {
        throw codedError('EARGS', '缺少目标表 target（或传 splitBy:"列名" 按列拆分为多张表）', {
            hint: '单表输出传 target:"筛选结果"；按列拆多表传 splitBy:"省份"。'
        })
    }
    const sn = primarySheet
    const bang = targetRaw.lastIndexOf('!')
    let targetName
    let targetBookArg = ''
    let startAddr = 'A1'
    if (targetRaw.startsWith('[')) {
        const close = targetRaw.indexOf(']')
        const after = close > 0 ? targetRaw.slice(close + 1).trim() : ''
        if (after && !after.includes('!') && !looksLikeAddr(after)) {
            targetBookArg = targetRaw.slice(1, close).trim()
            targetName = after
            startAddr = 'A1'
        } else {
            const pt = parseTarget(targetRaw, sn)
            targetBookArg = pt.book
            targetName = pt.sheetName || sn
            startAddr = pt.addr || 'A1'
        }
    } else if (bang >= 0) {
        targetName = targetRaw.slice(0, bang).trim().replace(/^'|'$/g, '') || sn
        const rest = targetRaw.slice(bang + 1).trim()
        if (rest) startAddr = normAddr(rest)
    } else {
        targetName = targetRaw
    }

    const outWb = targetBookArg ? bookByName(targetBookArg) : wb
    if (!outWb) throw codedError('ENOWB', '当前没有打开的表格文档')
    if (!targetBookArg && srcSheetNames.has(targetName)) {
        throw codedError('EARGS', `目标表不能是源表本身（${targetName}）`, {
            hint: '筛选/合并是为了另存一份，请换一个目标表名；确需原地筛选请用 set_filter。'
        })
    }
    const existed = !!(targetName && hasSheet(outWb, targetName))
    if (!existed && opt.createSheet === false) {
        throw codedError('ENOENT', `目标工作表不存在：「${targetName}」`, {
            hint: `传 createSheet:true 自动新建。现有表：${sheetListText(sheetNames(outWb))}`
        })
    }

    let targetBackup = null
    let outRowsCount = 0
    let vstackFallbackNote = ''

    // ⑤-1 动态汇总模式（N 张分表 → 总表，总表仅在 A2 写 1 个 =LET(..., FILTER(VSTACK(...))) 动态溢出公式）
    if (linkMode === 'vstack') {
        const headroom = Number.isFinite(Number(opt.headroomRows)) && Number(opt.headroomRows) > 0
            ? Math.min(5000, Math.floor(Number(opt.headroomRows)))
            : 150
        const maxWidth = Math.max(...loadedSources.map((s) => s.box.cols))
        const headerWarnings = []
        const mismatchSheets = []

        // 严格校验多源列序一致：VSTACK 是按位置堆叠，若某表列序不同直接堆叠会静默串列毁数据！
        if (header && loadedSources.length > 1) {
            const baseNorm = loadedSources[0].srcHeader.map((h) => normHeader(h))
            for (let si = 1; si < loadedSources.length; si++) {
                const s = loadedSources[si]
                const sNorm = s.srcHeader.map((h) => normHeader(h))
                const minLen = Math.min(baseNorm.length, sNorm.length)
                let badCol = -1
                for (let j = 0; j < minLen; j++) {
                    if (baseNorm[j] && sNorm[j] && baseNorm[j] !== sNorm[j]) {
                        badCol = j
                        break
                    }
                }
                if (badCol >= 0) {
                    mismatchSheets.push(`「${s.sn}」第 ${badCol + 1} 列是「${s.srcHeader[badCol]}」（主表「${loadedSources[0].sn}」为「${loadedSources[0].srcHeader[badCol]}」）`)
                }
            }
        }

        if (mismatchSheets.length) {
            if (opt.fallbackStatic === false) {
                throw codedError('EHEADER_MISMATCH',
                    `无法使用 linkMode:"vstack"：各源表列顺序不一致，按位置堆叠会导致严重串列（${mismatchSheets.slice(0, 3).join('；')}）。`, {
                    hint: '异构列多表汇总请改用默认纯值合并（按列名自动对齐并集），或改用「总表→分表」模式：filter_to_sheet({ sources:[...], splitBy:"省份", target:"总表", linkMode:"filter" })。'
                })
            }
            vstackFallbackNote = `检测到各源表列顺序不一致（${mismatchSheets.slice(0, 2).join('；')}），为避免 VSTACK 按位置堆叠串列，已自动改用按列名对齐的纯值合并到「${targetName}」；若要动态联动，请先统一各表列序或改用「总表→分表」linkMode:"filter"。`
        } else {
            const parts = []
            for (const s of loadedSources) {
                const startR = s.box.row1 + (header ? 1 : 0)
                const endR = Math.min(20000, Math.max(s.box.row2 + headroom, Math.ceil(s.box.row2 * 1.4)))
                const c1 = numToCol(s.box.col1)
                const c2 = numToCol(s.box.col1 + maxWidth - 1)
                const sCross = s.book && !sameBookName(s.book, bookLabel(outWb))
                parts.push(`${quoteSheetForFormula(sCross ? `[${s.book}]${s.sn}` : s.sn)}!${c1}${startR}:${c2}${endR}`)
                if (header) {
                    const emptyIdx = []
                    for (let j = 0; j < s.box.cols; j++) {
                        if (isBlankValue(s.srcHeader[j])) emptyIdx.push(numToCol(s.box.col1 + j))
                    }
                    if (emptyIdx.length) {
                        headerWarnings.push(`「${s.sn}」第 ${s.box.row1} 行表头在 ${emptyIdx.join('/')} 列为空`)
                    }
                }
            }

            // 挑选非空判行条件列：绝不能只看第 1 列（如团队/个人混表时第 1 列「宣传组名称」对个人行是空的，只看第 1 列会误删全部个人行！）
            const colFill = new Array(maxWidth).fill(0)
            for (const s of loadedSources) {
                const dStart = header ? 1 : 0
                for (let i = dStart; i < s.values.length; i++) {
                    const row = s.values[i] || []
                    for (let j = 0; j < Math.min(maxWidth, row.length); j++) {
                        if (!isBlankValue(row[j])) colFill[j]++
                    }
                }
            }
            const rankedCols = colFill
                .map((cnt, idx) => ({ col1Based: idx + 1, cnt }))
                .sort((a, b) => b.cnt - a.cnt || a.col1Based - b.col1Based)
            const checkCols = rankedCols.slice(0, Math.min(3, maxWidth)).map((x) => x.col1Based)
            if (!checkCols.length) checkCols.push(1)
            const nonBlankPred = checkCols.length === 1
                ? `INDEX(_d,,${checkCols[0]})<>""`
                : `(${checkCols.map((c) => `(INDEX(_d,,${c})<>"")`).join('+')})>0`

            const vstackExpr = parts.length === 1 ? parts[0] : `VSTACK(${parts.join(',')})`
            const vstackFormula = `=LET(_d,${vstackExpr},FILTER(_d,${nonBlankPred},""))`
            const ds = sheetOrCreateIn(outWb, targetName, opt.createSheet !== false)
            if (existed) {
                const used = usedBounds(ds)
                const sb = addrBox(startAddr) || { row1: 1, col1: 1 }
                const cleanBox = {
                    row1: sb.row1, col1: sb.col1,
                    row2: Math.max(used.row2, sb.row1), col2: Math.max(used.col2, sb.col1),
                    rows: Math.max(used.row2, sb.row1) - sb.row1 + 1,
                    cols: Math.max(used.col2, sb.col1) - sb.col1 + 1
                }
                if (boxHasContent(ds, cleanBox) && opt.backup !== false) {
                    targetBackup = snapshotRange(ds, cleanBox)
                }
                try { ds.Range(boxAddr(cleanBox)).ClearContents() } catch { /* ignore */ }
            }
            const sb = addrBox(startAddr) || { row1: 1, col1: 1 }
            const hdrRow = loadedSources[0].srcHeader.slice(0, maxWidth).map((h, i) => (isBlankValue(h) ? `列${i + 1}` : h))
            while (hdrRow.length < maxWidth) hdrRow.push(`列${hdrRow.length + 1}`)
            if (header) {
                const hBox = hdrRow.length === 1
                    ? ds.Range(cellRef(sb.row1, sb.col1))
                    : ds.Range(`${cellRef(sb.row1, sb.col1)}:${cellRef(sb.row1, sb.col1 + hdrRow.length - 1)}`)
                hBox.Value2 = hdrRow.length === 1 ? hdrRow[0] : [hdrRow]
            }
            const formulaCellAddr = cellRef(sb.row1 + (header ? 1 : 0), sb.col1)
            const probe = probeDynamicFormulaCell(ds, formulaCellAddr, vstackFormula)
            if (!probe.supported) {
                try { ds.Range(formulaCellAddr).ClearContents() } catch { /* ignore */ }
                if (opt.fallbackStatic === false) {
                    throw codedError('EUNSUPPORTED', `当前 WPS 版本不支持 LET/VSTACK/FILTER 动态数组溢出（探针：${probe.reason}）`, {
                        hint: '请省略 linkMode 改用纯值一键合并同步，或改用「总表→分表」模式，或升级至 WPS 365。'
                    })
                }
                vstackFallbackNote = `当前 WPS 版本不支持 VSTACK/LET 动态数组溢出（探针：${probe.reason}），已自动降级为纯值一键合并到总表；后续改动分表后说一句「刷新总表」即可 1 秒重同步。`
            } else {
                if (opt.autoStyle !== false) {
                    styleExportedSheet(outWb, targetName, Math.min(rowsReady.length + 1, 200), hdrRow.length, sb.row1, sb.col1, header)
                }
                const targetBook = bookLabel(outWb)
                return {
                    mode: 'merge_link_vstack',
                    linkDirection: `${loadedSources.length} 张分表 → ${targetName}（单向实时汇总）`,
                    sources: loadedSources.map((s) => `[${s.book}]${s.sn}!${s.addr}`),
                    sourceCount: loadedSources.length,
                    target: `[${targetBook}]${targetName}!${startAddr}`,
                    formulaCell: `${targetName}!${formulaCellAddr}`,
                    formulaCount: 1,
                    nonBlankCheckCols: checkCols,
                    formulaSample: vstackFormula.slice(0, 320),
                    expectedRows: rowsReady.length,
                    header,
                    columnHeaders: hdrRow.map((x) => String(x ?? '').slice(0, 40)),
                    ...(headerWarnings.length ? { headerWarnings: headerWarnings.slice(0, 8) } : {}),
                    ...(targetBackup ? { targetBackup } : {}),
                    ...(!existed ? { createdSheet: true } : {}),
                    note: `已建立「${loadedSources.length} 张分表 → ${targetName}」单向动态联动：${targetName} 仅在 ${formulaCellAddr} 写 1 个 =LET(...,VSTACK+FILTER) 动态溢出公式（按第 ${checkCols.join('/')} 列联合判非空，避免首列为空的行被误过滤；每表按实际行数+${headroom}行安全预留）。修改任意分表后总表自动更新；请勿在总表溢出区手工改写以免触发 #SPILL!。`
                }
            }
        }
    }

    withCalcOff(() => {
        let prevActive = null
        try { prevActive = app().ActiveSheet } catch { prevActive = null }
        const ds = sheetOrCreateIn(outWb, targetName, opt.createSheet !== false)
        const prevName = prevActive ? (() => { try { return sheetName(prevActive) } catch { return '' } })() : ''
        if (prevName && prevName !== targetName) {
            try { prevActive.Activate() } catch { /* ignore */ }
        }

        if (existed) {
            const used = usedBounds(ds)
            const sb = addrBox(startAddr) || { row1: 1, col1: 1 }
            const cleanBox = {
                row1: sb.row1,
                col1: sb.col1,
                row2: Math.max(used.row2, sb.row1),
                col2: Math.max(used.col2, sb.col1),
                rows: Math.max(used.row2, sb.row1) - sb.row1 + 1,
                cols: Math.max(used.col2, sb.col1) - sb.col1 + 1
            }
            if (boxHasContent(ds, cleanBox)) {
                if (opt.backup === false) {
                    targetBackup = { skipped: true }
                } else {
                    targetBackup = snapshotRange(ds, cleanBox)
                }
            }
            try { ds.Range(boxAddr(cleanBox)).ClearContents() } catch { /* 空表/受保护就跳过 */ }
        }

        const start = ds.Range(startAddr)
        const outRows = []
        if (header) outRows.push(colOffsets.map((j) => (finalHeaders[j] === undefined ? null : finalHeaders[j])))
        for (const row of rowsReady) {
            outRows.push(colOffsets.map((j) => (row[j] === undefined ? null : row[j])))
        }
        outRowsCount = outRows.length

        if (outRows.length) {
            const box = (outRows.length === 1 && colOffsets.length === 1)
                ? start
                : ds.Range(`${cellRef(start.Row, start.Column)}:${cellRef(start.Row + outRows.length - 1, start.Column + colOffsets.length - 1)}`)
            box.Value2 = (outRows.length === 1 && colOffsets.length === 1) ? outRows[0][0] : outRows
        }
        if (opt.autoStyle === true) {
            styleExportedSheet(outWb, targetName, outRows.length, colOffsets.length, start.Row, start.Column, header)
        }
    }, { recalc: false })

    const targetBook = bookLabel(outWb)
    const primaryLoaded = loadedSources[0]
    return {
        ...(isMultiSource ? { mode: 'merge', sources: loadedSources.map((s) => `[${s.book}]${s.sn}!${s.addr}`) } : {}),
        source: `[${primaryLoaded.book}]${primaryLoaded.sn}!${primaryLoaded.addr}`,
        sourceSheet: primaryLoaded.sn,
        target: `[${targetBook}]${targetName}!${startAddr}`,
        ...(targetBook ? { targetBook } : {}),
        ...bookGuards(targetBook, targetName, !!targetBookArg),
        ...(expr ? { filter: expr } : {}),
        ...(hasDedupe ? { dedupeBy: Array.isArray(dedupeSpecs) ? dedupeSpecs : [dedupeSpecs], deduped: dedupedCount, ...(dedupeSamples.length ? { dedupeSamples } : {}) } : {}),
        ...(appendSourceCol ? { sourceColumn: sourceColName } : {}),
        header,
        columns: colOffsets.map((j) => numToCol(mergedBox.col1 + j)),
        columnHeaders: header ? colOffsets.map((j) => String(finalHeaders[j] ?? '').slice(0, 40)) : [],
        scanned: totalScanned,
        matched: rowsReady.length,
        skipped: Math.max(0, totalScanned - rowsReady.length),
        cells: outRowsCount * colOffsets.length,
        ...(targetBackup && !targetBackup.skipped ? {
            targetBackup,
            targetBackupNote: `目标表原有内容已备份到「${targetBackup.sheet}」。`
        } : {}),
        ...(targetBackup && targetBackup.skipped ? { targetBackupSkipped: true } : {}),
        ...(!existed ? { createdSheet: true } : {}),
        ...(vstackFallbackNote ? { dynamicArrayFallback: true, fallbackReason: vstackFallbackNote } : {}),
        note: vstackFallbackNote || '源表未做任何修改；目标表是静态值副本（不含公式）。'
    }
}


/**
 * 打开 / 关闭自动筛选。
 *
 * @param {string} target 区域（只取左上角与列宽，筛选按钮落在首行）
 * @param {boolean} [on] 默认 true
 */
export function setFilter(target, on = true, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const b = rangeBounds(r)
    if (!on) {
        try { ws.AutoFilterMode = false } catch { /* ignore */ }
        return { sheet: sn, ...(book ? { book } : {}), filter: false, address: addr }
    }
    const filterAddr = `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
    const hasCriteria = opt.criteria !== undefined && opt.criteria !== null && String(opt.criteria) !== ''
    try {
        const rg = ws.Range(filterAddr)
        if (hasCriteria) {
            // 带条件的筛选：Field 是「筛选区域内第几列」，从 1 开始（与 Excel 一致）
            const field = Number(opt.field) > 0 ? Math.floor(Number(opt.field)) : 1
            /*
             * 字段号必须落在区域列数内。
             *
             * 以前只钳了下限：field:9 打到一张 3 列的表上，多数版本不会报错，
             * 而是按「第 9 列不存在」筛出一个空结果 —— 回报里只有 hiddenRows=全部，
             * 看起来像「筛选后确实没有数据」。模型据此得出「这一列没有 90 分」，
             * 错得毫无痕迹。
             */
            if (field > b.cols) {
                throw codedError(
                    'ERANGE',
                    `筛选字段号 ${field} 超出范围：${filterAddr} 只有 ${b.cols} 列，field 只能取 1~${b.cols}。`,
                    { hint: 'field 按「筛选区域内第几列」计数，从 1 开始；区域要包含表头所在行。' }
                )
            }
            rg.AutoFilter(field, opt.criteria)
            const flags = visibleRowFlags(ws, b)
            const hiddenRows = flags ? flags.filter((f) => !f).length : null
            return {
                sheet: sn, filter: true, address: addr, range: filterAddr,
                field, criteria: String(opt.criteria),
                ...(hiddenRows === null
                    ? { visibilityUnknown: true, note: '已按条件筛选，但读不到隐藏行数；读取时可能仍会带回全部行' }
                    : { hiddenRows }),
                ...(hiddenRows === 0
                    ? { note: '筛选已开启，但没有行被隐藏（条件可能全部匹配，或该版本未真正执行筛选）' }
                    : { note: '已按条件筛选；读取时默认只返回可见行（可用 visibleOnly:false 读全部）' })
            }
        }
        // 参数都省略：在当前区域首行加筛选按钮，与用户点「筛选」一致
        rg.AutoFilter()
    } catch (err) {
        // 参数类的错误（字段号越界等）已经是结构化错误，再包一层会丢掉 code，
        // 而且前缀「打开筛选失败」会把人往错误的方向引 —— 它不是打开失败，是参数不对。
        if (err && err.code) throw err
        throw new Error(`打开筛选失败：${String(err?.message || err)}`)
    }
    return { sheet: sn, ...(book ? { book } : {}), filter: true, address: addr, range: filterAddr }
}
