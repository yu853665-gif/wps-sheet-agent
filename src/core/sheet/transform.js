/**
 * transform.js —— 清洗、去重与筛选导出
 *
 * 文本转数值（coerceNumbers）、去重（removeDuplicates）、筛选导出（filterToSheet）与自动筛选（setFilter）。
 */
import {
    addrBox, app, asArrayArg, assertWritable, bookByName, bookGuards, bookLabel, boxAddr, cellAt, cellRef, codedError, colToNum, isBlankValue, looksLikeAddr, normAddr, numToCol, parseTarget, range, rangeBounds, readMatrix, sheet, sheetListText, sheetName, sheetNames, sheetOrCreateIn, usedBounds, workbook
} from './base.js'
import {
    NUMERIC_TEXT_RE, normHeader, visibleRowFlags
} from './read.js'
import {
    boxHasContent, clipToUsed, maybeBackup, snapshotRange
} from './write.js'

export function coerceNumbers(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    const b = rangeBounds(r)
    const bk = maybeBackup(ws, b, opt, '文本数字转换')
    const vals = readMatrix(ws, r, b, 'value', b.rows)

    const samples = []
    let scanned = 0
    let converted = 0
    for (let i = 0; i < vals.length; i++) {
        for (let j = 0; j < (vals[i] || []).length; j++) {
            const v = vals[i][j]
            scanned++
            if (typeof v !== 'string' || !NUMERIC_TEXT_RE.test(v.trim())) continue
            const t = v.trim()
            const n = t.endsWith('%')
                ? Number(t.slice(0, -1)) / 100
                : Number(t)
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
        ...(samples.length ? { samples } : {}),
        note: converted
            ? `已转换 ${converted} 个文本型数字，并把单元格格式改为 General`
            : '没有发现文本型数字'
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
        throw new Error(`区域 ${addr} 只有表头，没有可去重的数据行`)
    }

    const matrix = readMatrix(ws, c.r, b, 'value', b.rows)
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

    for (let i = start; i < matrix.length; i++) {
        const key = cols.map((col) => String(matrix[i][col - b.col1] ?? '').trim()).join('\u0001')
        if (seen.has(key)) continue
        seen.add(key)
        keep.push(matrix[i])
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
    let hasFormula = true
    try {
        const fm = readMatrix(ws, c.r, b, 'formula', Math.min(b.rows, 5000))
        hasFormula = fm.some((row) => (row || []).some((v) => typeof v === 'string' && v.startsWith('=')))
    } catch { /* 读不到就按有公式处理，走慢但安全的路 */ }

    if (!hasFormula && keep.length) {
        const out = keep.map((row) => {
            const line = row.slice()
            while (line.length < b.cols) line.push(null)
            return line.slice(0, b.cols)
        })
        ws.Range(`${cellRef(b.row1 + start, b.col1)}:${cellRef(b.row1 + start + out.length - 1, b.col2)}`).Value2 = out
    } else {
        for (let i = 0; i < keep.length; i++) {
            for (let j = 0; j < b.cols; j++) {
                const cell = cellAt(ws, b.row1 + start + i, b.col1 + j)
                const v = keep[i][j]
                if (isBlankValue(v)) {
                    // 公式格不碰：清掉公式等于毁数据
                    const f = String(cell.Formula ?? '')
                    if (!f.startsWith('=')) {
                        if (typeof cell.ClearContents === 'function') cell.ClearContents()
                        else cell.Value2 = ''
                    }
                    continue
                }
                const f = String(cell.Formula ?? '')
                if (f.startsWith('=')) continue
                cell.Value2 = v
            }
        }
    }
    const tailFrom = b.row1 + start + keep.length
    if (tailFrom <= b.row2) {
        ws.Range(`${cellRef(tailFrom, b.col1)}:${cellRef(b.row2, b.col2)}`).ClearContents()
    }

    return {
        sheet: sn, ...(book ? { book } : {}), address: addr, removed, kept: keep.length,
        columns: cols.map(numToCol),
        keyColumns: cols.map((n) => n - b.col1 + 1),
        ...bk.fields,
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
    'not contains', 'contains', 'startsWith', 'endsWith',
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
    if (!text) throw codedError('EARGS', '缺少筛选条件 filter')
    const orGroups = text.split('||').map((s) => s.trim()).filter(Boolean)
    if (!orGroups.length) throw codedError('EARGS', `筛选条件为空：${expr}`)

    const groups = orGroups.map((group) => {
        const atoms = group.split('&&').map((s) => s.trim()).filter(Boolean)
        if (!atoms.length) throw codedError('EARGS', `筛选条件里有空的分支：${group}`)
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


/**
 * 按条件筛选并导出到一张新表（静态值副本，不改源表）。
 *
 * 以前只能加辅助列 + 排序 + 按行号引用，既要固公式又破坏原表；
 * 这里读源区 → 逐行判断 → 写目标表，一次完成。
 */
export function filterToSheet(source, opt = {}) {
    const { ws, r, addr, sheetName: sn, book: srcBook } = range(source)
    const c = clipToUsed(ws, r, rangeBounds(r))
    const b = c.b
    const header = opt.header === undefined ? true : !!opt.header
    const values = readMatrix(ws, c.r, b, 'value', b.rows)
    if (!values.length) throw codedError('ERANGE', `源区域 ${addr} 没有数据`)

    const headerRow = header ? (values[0] || []) : []
    const expr = String(opt.filter ?? opt.where ?? '').trim()
    if (!expr) {
        throw codedError('EARGS', '缺少筛选条件 filter', {
            hint: '例如 C2>=60、学院="计算机"、C2>=60 && D2<3.5'
        })
    }

    const predicate = compileFilter(expr, headerRow, b)
    const colOffsets = resolveExportColumns(opt.columns, headerRow, b)
    const dataStart = header ? 1 : 0

    const matched = []
    for (let i = dataStart; i < values.length; i++) {
        const row = values[i] || []
        if (predicate(row)) matched.push(row)
    }

    // 目标表：纯表名时从 A1 写；也接受 "结果!B2"
    const targetRaw = String(opt.target ?? '').trim()
    if (!targetRaw) {
        throw codedError('EARGS', '缺少目标表 target', { hint: '如 target:"筛选结果"；不存在会自动新建。' })
    }
    const bang = targetRaw.lastIndexOf('!')
    let targetName
    let targetBookArg = ''
    let startAddr = 'A1'
    if (targetRaw.startsWith('[')) {
        /*
         * 跨簿导出：[学院B.xlsx]筛选结果 或 [学院B.xlsx]筛选结果!A1
         *
         * 不带 `!` 时，`]` 后面就是表名 —— 但 parseTarget 在「没有 !」时会把它
         * 当成地址去 normAddr，失败后回落到 defaultSheet（源表名），
         * 于是在目标簿里建出一张和源表同名的空表，再报「不支持的地址」。
         * 这里先自己判断：后面那段不像地址就是表名。
         */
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
        // 不带感叹号的一律当表名。
        // ⚠ 不能把 "x1" 这类当成本表地址：那会把「目标」解析回源表，
        //   随后「清空目标已用区域」就把源表清掉了（本用例真的踩到过）。
        targetName = targetRaw
    }

    const wb = targetBookArg ? bookByName(targetBookArg) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    if (!targetBookArg && targetName === sn) {
        throw codedError('EARGS', `目标表不能是源表本身（${sn}）`, {
            hint: '筛选是为了另存一份，请换一个目标表名；确需原地筛选请用 set_filter。'
        })
    }
    const existed = !!(targetName && wb.Sheets.Item(targetName))
    if (!existed && opt.createSheet === false) {
        throw codedError('ENOENT', `目标工作表不存在：「${targetName}」`, {
            hint: `传 createSheet:true 自动新建。现有表：${sheetListText(sheetNames(wb))}`
        })
    }
    // 新建目标表会把它设为活动表；记下原来的，建完立刻还回去，
    // 否则紧接着不带表名的读写都会落到导出表上
    let prevActive = null
    try { prevActive = app().ActiveSheet } catch { prevActive = null }
    const ds = sheetOrCreateIn(wb, targetName, opt.createSheet !== false)
    const prevName = prevActive ? (() => { try { return sheetName(prevActive) } catch { return '' } })() : ''
    if (prevName && prevName !== targetName) {
        try { prevActive.Activate() } catch { /* ignore */ }
    }

    /*
     * 目标表已有内容：只清「从写入起点到右下角」这一块，并先备份。
     *
     * 以前清的是整张已用区域：往 `思政!P1` 导出一块，会把同一张表 A1 的
     * 学号/姓名一起清掉 —— 用户只是想把筛选结果放到右边的空位，结果整表数据没了。
     * 缩小到起点右下方，既保住左侧无关数据，又能清掉「上次导出比这次多出来的行」。
     */
    let targetBackup = null
    let cleanedTo = null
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
        cleanedTo = `${cellRef(cleanBox.row1, cleanBox.col1)}:${cellRef(cleanBox.row2, cleanBox.col2)}`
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
    if (header) outRows.push(colOffsets.map((j) => (headerRow[j] === undefined ? null : headerRow[j])))
    for (const row of matched) {
        outRows.push(colOffsets.map((j) => {
            const v = row[j]
            return v === undefined ? null : v
        }))
    }

    if (outRows.length) {
        const box = (outRows.length === 1 && colOffsets.length === 1)
            ? start
            : ds.Range(`${cellRef(start.Row, start.Column)}:${cellRef(start.Row + outRows.length - 1, start.Column + colOffsets.length - 1)}`)
        box.Value2 = (outRows.length === 1 && colOffsets.length === 1) ? outRows[0][0] : outRows
    }

    const scanned = Math.max(0, values.length - dataStart)
    /* 目标簿名必须出现在回报里：裸表名同名时，只回 "汇总!A1" 无法核对落点 */
    const targetBook = bookLabel(wb)
    return {
        /* 源簿必须是数据真正的来源，不能拿活动簿名凑（否则回源核对会查错文件） */
        source: `[${srcBook || bookLabel(workbook())}]${sn}!${boxAddr(b)}`,
        sourceSheet: sn,
        target: `[${targetBook}]${targetName}!${startAddr}`,
        ...(targetBook ? { targetBook } : {}),
        ...bookGuards(targetBook, targetName, !!targetBookArg),
        filter: expr,
        header,
        columns: colOffsets.map((j) => numToCol(b.col1 + j)),
        columnHeaders: header ? colOffsets.map((j) => String(headerRow[j] ?? '').slice(0, 40)) : [],
        scanned,
        matched: matched.length,
        skipped: Math.max(0, scanned - matched.length),
        cells: matched.length * colOffsets.length + (header ? colOffsets.length : 0),
        ...(targetBackup && !targetBackup.skipped ? {
            targetBackup,
            targetBackupNote: `目标表原有内容已备份到「${targetBackup.sheet}」。`
        } : {}),
        ...(targetBackup && targetBackup.skipped ? { targetBackupSkipped: true } : {}),
        ...(!existed ? { createdSheet: true } : {}),
        note: '源表未做任何修改；目标表是静态值副本（不含公式）。'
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
