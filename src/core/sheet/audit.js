/**
 * audit.js —— 体检、对账与核对
 *
 * 公式静态体检（lintRange）、表间对账（reconcile）、一键复检（recheck）、
 * 文字数字核对（verifyTextClaims）与脏数据体检（auditRange）。
 */
import {
    BACKUP_PREFIX, ERR_RE, asArrayArg, attachBook, bookByName, boxAddr, cellRef, codedError, colToNum, isBlankValue, mergeAreasOf, numToCol, range, rangeBounds, rangeRefsIn, readMatrix, roundSignificant, sheet, sheetIn, sheetListText, sheetName, sheetNames, sheetRefName, shrinkToUsed, splitBookSheet, workbook
} from './base.js'
import {
    NUMERIC_TEXT_RE, headerSanity, headerSpec, normHeader, read
} from './read.js'
import {
    recalculate
} from './write.js'

/**
 * IFERROR 的第二个参数是不是「把错吞掉」。
 *
 * 不能用 `/IFERROR\(.*,\s*(0|"")\s*\)/`：`.*` 会跨过嵌套括号，
 * `=IFERROR(VLOOKUP(...,4,0),"查无")` 里的 `,0)` 会被当成 IFERROR 的兜底值，
 * 于是「查无」也被报成吞错。这里按括号配对取第二个实参再判断。
 */
function iferrorSwallows(formula) {
    const text = String(formula || '')
    const re = /IFERROR\s*\(/gi
    let m
    while ((m = re.exec(text))) {
        const start = m.index + m[0].length
        let depth = 1
        let i = start
        let inStr = false
        for (; i < text.length && depth > 0; i++) {
            const ch = text[i]
            if (ch === '"') inStr = !inStr
            if (inStr) continue
            if (ch === '(') depth++
            else if (ch === ')') depth--
        }
        if (depth !== 0) continue
        const inner = text.slice(start, i - 1)
        /* 顶层逗号切分 */
        const args = []
        let cur = ''
        let d2 = 0
        let q = false
        for (const ch of inner) {
            if (ch === '"') q = !q
            if (!q && ch === '(') d2++
            if (!q && ch === ')') d2--
            if (!q && d2 === 0 && ch === ',') { args.push(cur); cur = ''; continue }
            cur += ch
        }
        args.push(cur)
        if (args.length < 2) continue
        const fallback = args[1].trim()
        if (fallback === '0' || fallback === '""' || fallback === "''") return true
    }
    return false
}



/**
 * 取每个 IF( 的第一个实参（支持嵌套）。
 * 只用于「没有 AND/OR 的裸条件」，避免和 AND/OR 扫描重复计数。
 */
function ifConditions(formula) {
    const out = []
    const text = String(formula || '')
    const re = /\bIFS?\s*\(/gi
    let m
    while ((m = re.exec(text))) {
        const from = m.index + m[0].length
        let depth = 1
        let i = from
        let inStr = false
        for (; i < text.length && depth > 0; i++) {
            const ch = text[i]
            if (ch === '"') inStr = !inStr
            if (inStr) continue
            if (ch === '(') depth++
            else if (ch === ')') depth--
        }
        if (depth !== 0) continue
        const inner = text.slice(from, i - 1)
        let cut = inner.length
        let d2 = 0
        let q = false
        for (let k = 0; k < inner.length; k++) {
            const ch = inner[k]
            if (ch === '"') q = !q
            if (q) continue
            if (ch === '(') d2++
            else if (ch === ')') d2--
            else if (ch === ',' && d2 === 0) { cut = k; break }
        }
        const cond = inner.slice(0, cut).trim()
        if (cond) out.push(cond)
    }
    return out
}


/** 公式写法体检。 */
export function lintRange(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(attachBook(target, opt.book))
    let b = rangeBounds(r)
    if (b.rows > 2000) {
        const nb = shrinkToUsed(ws, b)
        if (nb) b = { ...nb, rows: nb.row2 - nb.row1 + 1, cols: nb.col2 - nb.col1 + 1 }
    }
    b = { ...b, rows: Math.min(b.rows, 2000) }
    const targetRange = ws.Range(boxAddr(b))
    const formulas = readMatrix(ws, targetRange, b, 'formula', b.rows)
    let values = readMatrix(ws, targetRange, b, 'value', b.rows)
    /*
     * 公式格读回空值 = 值还没算出来（刚写完/未求值/易失函数过期）。
     * 死分支判定靠这些值，不重算就等于「读不到就跳过」。
     * 只在公式格不多时自动重算一次，避免在大表上卡住。
     */
    const formulaTotal = formulas.flat().filter((x) => typeof x === 'string' && x.trimStart().startsWith('=')).length
    const blankFormula = formulas.reduce((n, row, i) => n + (row || []).filter((f, j) =>
        typeof f === 'string' && f.trimStart().startsWith('=') && isBlankValue((values[i] || [])[j])).length, 0)
    let recalculated = null
    if (opt.recalculate === true || (blankFormula > 0 && formulaTotal <= 5000 && opt.recalculate !== false)) {
        try {
            recalculate(true)
            values = readMatrix(ws, targetRange, b, 'value', b.rows)
            recalculated = true
        } catch { recalculated = false }
    }

    /*
     * 条件里引用的列常常不在体检区域内（N 列的 IF 引用 D、G 列）。
     * 先把所有 AND/OR 里的列扫出来，一次性读一块「宽区域」，
     * 逐行代入时才有数可用 —— 否则只能看到自己那一列，死分支永远查不出来。
     */
    let wide = values
    let wideCol1 = b.col1
    let wideCols = b.cols
    {
        let c1 = b.col1
        let c2 = b.col2
        for (const row of formulas) {
            for (const f of row || []) {
                if (typeof f !== 'string' || !/\bIFS?\s*\(/i.test(f)) continue
                for (const cm of f.matchAll(/\b(?:AND|OR)\s*\(([^()]*)\)/gi)) {
                    for (const piece of cm[1].split(',')) {
                        const mm = /^\s*\$?([A-Z]{1,3})\$?\d+\s*(?:>=|<=|<>|>|<|=)\s*-?\d/.exec(piece)
                        if (!mm) continue
                        const c = colToNum(mm[1])
                        if (c < c1) c1 = c
                        if (c > c2) c2 = c
                    }
                }
                /*
                 * 裸条件（IF(B2>=0.9,…)）引用的列也要读进来。
                 * 以前宽区域只按 AND/OR 的列扩，裸条件引用的列直接落到范围外，
                 * 于是「这个分支从没成立」被静默跳过。
                 */
                for (const cond of ifConditions(f)) {
                    if (/\b(?:AND|OR)\s*\(/i.test(cond)) continue
                    for (const piece of cond.split(/[+*]/)) {
                        const mm = /^\s*\$?([A-Z]{1,3})\$?\d+\s*(?:>=|<=|<>|>|<|=)\s*-?\d/.exec(piece)
                        if (!mm) continue
                        const c = colToNum(mm[1])
                        if (c < c1) c1 = c
                        if (c > c2) c2 = c
                    }
                }
            }
        }
        if (c1 !== b.col1 || c2 !== b.col2) {
            const box2 = {
                row1: b.row1, col1: c1, row2: b.row1 + b.rows - 1, col2: c2,
                rows: b.rows, cols: c2 - c1 + 1
            }
            try {
                wide = readMatrix(ws, ws.Range(boxAddr(box2)), box2, 'value', b.rows)
                wideCol1 = c1
                wideCols = box2.cols
            } catch { wide = values; wideCol1 = b.col1; wideCols = b.cols }
        }
    }

    let issues = []
    const add = (it) => { if (issues.length < 60) issues.push(it) }
    const branchGroups = new Map()
    const literalCount = new Map()
    const deadConds = new Map()
    let deadCheckSkipped = 0
    let deadCheckedConds = 0
    /* 逐行跳过数：表头行/空行/#N/A 不计入判定，但要如实说 */
    let deadRowsSkipped = 0
    let deadCheckedRows = 0
    /* 判不了的条件按形状记下来：宁可说「没查成」，也不能静默当没问题 */
    const deadUnverified = new Map()
    const noteUnverified = (cond, why) => {
        const shape = String(cond).replace(/([A-Z]{1,3})\d+/g, '$1#')
        const g = deadUnverified.get(shape) || { condition: shape, sample: String(cond), n: 0, why }
        g.n++
        deadUnverified.set(shape, g)
    }
    /**
     * 把一组比较条件逐行代入数据区。
     * @returns {{usableRows:number, sat:number}} 可代入行数与满足行数
     */
    const evalAtoms = (atoms, isAnd, fixedRow = null) => {
        let sat = 0
        let usableRows = 0
        const rowList = fixedRow === null
            ? wide.map((_, i) => wide[i])
            : [wide[fixedRow - (b.row1)]]
        for (const row of rowList) {
            const rowVals = atoms.map((a) => numOf((row || [])[a.col - wideCol1]))
            if (rowVals.some((v) => v === null)) { deadRowsSkipped++; continue }
            usableRows++
            const oks = atoms.map((a, k2) => {
                const v = rowVals[k2]
                switch (a.op) {
                    case '>=': return v >= a.val
                    case '<=': return v <= a.val
                    case '>': return v > a.val
                    case '<': return v < a.val
                    case '=': return v === a.val
                    case '<>': return v !== a.val
                    default: return false
                }
            })
            const ok = isAnd ? oks.every(Boolean) : oks.some(Boolean)
            if (ok) sat++
        }
        return { usableRows, sat }
    }

    for (let i = 0; i < formulas.length; i++) {
        for (let j = 0; j < (formulas[i] || []).length; j++) {
            const f = formulas[i][j]
            if (typeof f !== 'string' || !f.trimStart().startsWith('=')) continue
            const cell = cellRef(b.row1 + i, b.col1 + j)
            const v = (values[i] || [])[j]

            /*
             * ① 阈值写死在公式里：=IF(D4>=0.5343,…)
             *
             * 判定看「小数位数」而不是「有效数字个数」：
             * 以前 `0.5343` 报、`0.60` 漏 —— 因为 "60" 只有 2 位数字。
             * 但 0.60 和 0.5343 一样是「从数据里算出来再写死的」，
             * 漏报比报错危险：它不会出现在任何清单里，人默认它没问题。
             * 规则：小数 ≥2 位（0.25/0.60/0.5343）或整数 ≥1000（100000）。0.5 不报。
             */
            for (const m of f.matchAll(/([<>]=?|<>)\s*(\d+(?:\.\d+)?)(%?)/g)) {
                const num = Number(m[2])
                if (!Number.isFinite(num)) continue
                const dec = /\.(\d+)$/.exec(m[2])
                const decLen = dec ? dec[1].length : 0
                const worth = decLen ? decLen >= 2 : Number(m[2]) >= 1000
                if (!worth && !m[3]) continue
                const key = m[2] + (m[3] || '')
                literalCount.set(key, (literalCount.get(key) || 0) + 1)
            }

            /* ② RANK/SUMIF/COUNTIF/VLOOKUP/MATCH 的区间没锁死（必须首尾行列都带 $，拦截半锁如 $A$1:A10） */
            if (/\b(RANK(?:\.EQ|\.AVG)?|SUMIFS?|COUNTIFS?|AVERAGEIFS?|VLOOKUP|HLOOKUP|MATCH|INDEX)\s*\(/i.test(f)) {
                for (const ref of rangeRefsIn(f)) {
                    const locked = /^\$[A-Za-z]{1,3}\$\d+\s*:\s*\$[A-Za-z]{1,3}\$\d+$/.test(String(ref.text || '').trim())
                    if (!locked) {
                        add({
                            kind: 'relativeRange', severity: 'warn', cell, formula: f,
                            detail: `区间 ${ref.text} 不是全绝对引用（$A$1:$A$9）`,
                            hint: '排序/插行/填充都会让区间整体漂移，统计结果会静默变。改成绝对引用。'
                        })
                        break
                    }
                }
            }

            /* ③ IFERROR 吞错 */
            if (/IFERROR\s*\(/i.test(f) && iferrorSwallows(f)) {
                add({
                    kind: 'swallowedError', severity: 'info', cell, formula: f,
                    detail: 'IFERROR(…, 0/"") 把错误变成了合法值',
                    hint: '下游会把 0 当真实数据继续算；至少改成 IFERROR(…,"查无") 并在体检里单列。'
                })
            }

            /*
             * ④ 分支从不命中（静态版）：按同行的实际取值算一遍条件。
             *
             * 「双高」这种分支之所以危险，是因为它写在公式里、看起来可能出现，
             * 但两个阈值在这个数据范围内永远不可能同时成立 —— 靠肉眼看 21 行
             * 数字发现不了。这里直接拿区域里的值逐行代入 AND/OR 条件，0 行成立就点名。
             */
            if (/\bIFS?\s*\(/i.test(f)) {
                /*
                 * 支持百分比字面量：`IF(AND(D4>=53.43%,G4>=35.16%),"双高",…)`
                 * 也是真实写法。以前只认纯数字，遇到 `%` 就 `continue`，
                 * 于是「双高」这种真死分支消失得无声无息。
                 */
                for (const cm of f.matchAll(/\b(AND|OR)\s*\(([^()]*)\)/gi)) {
                    const atoms = cm[2].split(',').map((piece) => {
                        const mm = /^\s*\$?([A-Z]{1,3})\$?(\d+)\s*(>=|<=|<>|>|<|=)\s*(-?\d+(?:\.\d+)?)\s*(%?)\s*$/.exec(piece)
                        if (!mm) return null
                        return {
                            col: colToNum(mm[1]),
                            row: Number(mm[2]),
                            op: mm[3],
                            val: mm[5] ? Number(mm[4]) / 100 : Number(mm[4])
                        }
                    })
                    if (!atoms.length || atoms.some((a) => !a)) continue
                    if (atoms.some((a) => a.col < wideCol1 || a.col >= wideCol1 + wideCols)) {
                        noteUnverified(cm[0], '条件引用的列不在已读范围内')
                        continue
                    }
                    const verdict = evalAtoms(atoms, cm[1].toUpperCase() === 'AND')
                    if (verdict.usableRows >= 5) {
                        deadCheckedRows = Math.max(deadCheckedRows, verdict.usableRows)
                        deadCheckedConds++
                        if (verdict.sat === 0) {
                            const shape = cm[0].replace(/([A-Z]{1,3})\d+/g, '$1#')
                            const g = deadConds.get(shape) || {
                                shape, sample: cm[0], cell, condition: cm[0], n: 0,
                                rows: verdict.usableRows
                            }
                            g.n++
                            g.rows = Math.max(g.rows, verdict.usableRows)
                            deadConds.set(shape, g)
                        }
                    } else {
                        deadCheckSkipped++
                        noteUnverified(cm[0], `可代入的数值行只有 ${verdict.usableRows} 行`)
                    }
                }

                /*
                 * 裸条件：`IF(D4>=0.5343,"双高",…)` —— 没有 AND/OR 包裹。
                 *
                 * 以前只扫 AND/OR，这种写法连条件都提取不到，等于「永不检查」。
                 * 只取 IF 的第一个实参，且要求里面没有 AND/OR（那部分上面已处理），
                 * 免得同一条件被算两遍。
                 */
                for (const cond of ifConditions(f)) {
                    if (/\b(?:AND|OR)\s*\(/i.test(cond)) continue
                    const pieces = cond.split(/[+*]/)
                    if (pieces.length > 4) continue
                    const atoms = pieces.map((piece) => {
                        const mm = /^\s*\$?([A-Z]{1,3})\$?(\d+)\s*(>=|<=|<>|>|<|=)\s*(-?\d+(?:\.\d+)?)\s*(%?)\s*$/.exec(piece)
                        if (!mm) return null
                        return {
                            col: colToNum(mm[1]),
                            row: Number(mm[2]),
                            op: mm[3],
                            val: mm[5] ? Number(mm[4]) / 100 : Number(mm[4]),
                            absoluteRow: /\$\d+/.test(piece),
                            absoluteCol: /\$[A-Z]{1,3}/.test(piece)
                        }
                    })
                    if (!atoms.length || atoms.some((a) => !a)) continue
                    if (atoms.some((a) => a.col < wideCol1 || a.col >= wideCol1 + wideCols)) continue
                    /*
                     * 绝对行（$A$1）只该按那一行的值判一次，不能拿整列值逐行代入 ——
                     * 否则「A1 永远是 0」会被算成「有 20 行成立」，反过来也会误报死分支。
                     */
                    const sameRow = atoms.every((a) => a.row === atoms[0].row)
                    const allAbsRow = atoms.every((a) => a.absoluteRow) && sameRow
                    const verdict = allAbsRow
                        ? evalAtoms(atoms, !cond.includes('+'), atoms[0].row)
                        : evalAtoms(atoms, !cond.includes('+'))
                    /*
                     * 绝对行条件只判 1 行：要么判成了（usableRows=1），
                     * 要么那一行不在区域内/不是数字 —— 后者必须记「判不了」，
                     * 不能让 checkedConds 加了 1 而 checkedRows 还是 0。
                     */
                    if (verdict.usableRows >= 5 || (allAbsRow && verdict.usableRows >= 1)) {
                        deadCheckedRows = Math.max(deadCheckedRows, verdict.usableRows)
                        deadCheckedConds++
                        if (verdict.sat === 0) {
                            const shape = cond.replace(/([A-Z]{1,3})\d+/g, '$1#')
                            const g = deadConds.get(shape) || {
                                shape, sample: cond, cell, condition: cond, n: 0,
                                rows: verdict.usableRows
                            }
                            g.n++
                            g.rows = Math.max(g.rows, verdict.usableRows)
                            deadConds.set(shape, g)
                        }
                    } else {
                        deadCheckSkipped++
                        noteUnverified(cond, `可代入的数值行只有 ${verdict.usableRows} 行`)
                    }
                }
            }

            /* ④' 分支从不命中（观察版）：按结果取值看某个字面量分支有没有出现过 */
            if (/\bIFS?\s*\(/i.test(f)) {
                const norm = f.replace(/\d+/g, '#').replace(/\s+/g, '')
                const key = `${numToCol(b.col1 + j)}|${norm}`
                const g = branchGroups.get(key) || { col: numToCol(b.col1 + j), branches: new Set(), seen: new Set(), cells: [] }
                for (const m of f.matchAll(/"([^"]*)"/g)) if (m[1]) g.branches.add(m[1])
                if (typeof v === 'string' && v.trim() && !ERR_RE.test(v.trim())) g.seen.add(v.trim())
                if (g.cells.length < 5) g.cells.push(cell)
                branchGroups.set(key, g)
            }
        }
    }

    for (const g of deadConds.values()) {
        add({
            kind: 'deadBranch', severity: 'warn', cells: g.n, cell: g.cell,
            condition: g.shape,
            detail: `${g.n} 个公式的条件 ${g.sample} 在 ${g.rows} 行里一次都没成立`,
            hint: '这个分支是「永不执行的代码」：写进公式看着像会出现，实际不可能命中。' +
                '要么阈值组合错了，要么该分支可以从口径里删掉。'
        })
    }

    for (const [lit, n] of [...literalCount.entries()].sort((a, b) => b[1] - a[1])) {
        add({
            kind: 'hardcodedThreshold',
            /* 小数阈值（0.5343）几乎一定是算出来的均值；整数阈值（60/100000）常是业务规则 */
            severity: /\.\d{3,}$/.test(lit) ? 'high' : 'info',
            cells: n, literal: lit,
            detail: `${n} 个公式用固定常量 ${lit} 当判定阈值`,
            hint: '源数据一变，判定结果不会跟着变。改成引用合计行/均值单元格（如 $B$25）。'
        })
    }
    for (const g of branchGroups.values()) {
        if (!g.branches.size || g.seen.size < 2) continue
        const dead = [...g.branches].filter((x) => !g.seen.has(x))
        if (!dead.length) continue
        add({
            kind: 'unusedBranch', severity: 'info', col: g.col,
            branches: dead.slice(0, 4), observed: [...g.seen].slice(0, 6),
            detail: `${g.col} 列里分支 ${dead.map((x) => `「${x}」`).join('、')} 从未出现` +
                `（实际只出现 ${[...g.seen].slice(0, 6).map((x) => `「${x}」`).join('、')}）`,
            hint: '要么阈值组合不可能同时成立，要么数据还没覆盖到。按「永不执行的代码」处理，别在汇报里写成可能出现。'
        })
    }

    /*
     * 同类问题按「写法」聚合。
     *
     * RANK 区间没锁、IFERROR 吞错这类是**同一个写法**的问题：逐格报 21 条，
     * 真正的差异（比如另一列是别的写法）反而被淹掉。死分支已经是聚合的，
     * 这两类也统一成一条 + 命中格数 + 样例行。
     */
    {
        const grouped = new Map()
        const rest = []
        for (const it of issues) {
            if (it.kind !== 'relativeRange' && it.kind !== 'swallowedError') { rest.push(it); continue }
            const key = `${it.kind}|${it.detail}`
            const g = grouped.get(key) || { ...it, cells: 0, samples: [] }
            g.cells++
            if (g.samples.length < 3 && !g.samples.includes(it.cell)) g.samples.push(it.cell)
            grouped.set(key, g)
        }
        issues = [...rest, ...grouped.values()]
    }

    const byKind = {}
    for (const it of issues) byKind[it.kind] = (byKind[it.kind] || 0) + 1
    return {
        ...(book ? { book } : {}), sheet: sn, address: addr, rows: b.rows, cols: b.cols,
        formulaCells: formulas.flat().filter((x) => typeof x === 'string' && x.trimStart().startsWith('=')).length,
        issues: issues.slice(0, 40),
        issueCount: issues.length,
        byKind,
        ...(issues.length > 40 ? { issuesTruncated: true } : {}),
        /*
         * 「查了」和「没查成」必须分开说，不能互相顶掉。
         *
         * 以前 checked 分支只在「发现死分支」时写 checkedRows，于是
         * 「有 20 行代入了、0 行成立」这种正常结论会回 checkedRows:0，
         * 和 rowsSkipped:20 摆在一起自相矛盾。现在两个计数各记各的：
         * 查过的条件数/行数、判不了的条件数/行次，谁有就报谁。
         */
        ...(deadCheckedConds ? {
            deadBranchChecked: true,
            deadBranchCheckedConds: deadCheckedConds,
            deadBranchCheckedRows: deadCheckedRows,
            ...(deadRowsSkipped ? {
                deadBranchRowsSkipped: deadRowsSkipped,
                deadBranchRowsNote: `判定时跳过 ${deadRowsSkipped} 行次读不到数字的行（表头/空行/错误值；` +
                    '同一行在多个条件里会各计一次），其余行按列代入了。'
            } : {}),
            ...(deadCheckSkipped ? {
                deadBranchPartial: true,
                deadBranchSkippedConds: deadCheckSkipped,
                deadBranchPartialNote: `另有 ${deadCheckSkipped} 处条件判不了（可代入的数值行不足 5 行），` +
                    '已逐条列在 deadBranchUnverified 里 —— 那几条不能当成「没问题」。'
            } : {})
        } : (deadCheckSkipped ? {
            deadBranchSkipped: true,
            deadBranchSkippedConds: deadCheckSkipped,
            deadBranchNote: `有 ${deadCheckSkipped} 处条件死分支检查已跳过：可代入的数值行不足 5 行` +
                '（表头/空行/文本列，或工作表未求值）。这不等同于「没有死分支」；' +
                '先 recalculate({full:true}) 或把值固化后再体检。'
        } : {})),
        ...(deadUnverified.size ? {
            deadBranchUnverified: [...deadUnverified.values()].slice(0, 10),
            deadBranchUnverifiedNote: '这些条件读不到可代入的数值，没能判定真假；不要当成「一定不会发生」。'
        } : {}),
        ...(recalculated !== null ? { recalculated } : {}),
        note: !formulas.flat().some((x) => typeof x === 'string' && x.trimStart().startsWith('='))
            ? '这个区域没有公式（全是常量），lint 不适用；要查脏数据用 audit_range。'
            : issues.length
                ? '体检只看公式文本与结果取值，不替代业务口径判断；high 项优先处理。'
                : '没有发现硬编码阈值、未锁区间、IFERROR 吞错或从不命中的分支。'
    }
}


/** 取一块区域的数值统计（文本型数字也认）。 */
function numericStatsOf(target, opt = {}) {
    const out = read(target, { maxRows: 20000, noBudget: true })
    /* header:true 时跳过表头行：否则「2024/2025/2026」会被算进 sum/min/max */
    const rows = opt.skipFirst ? (out.values || []).slice(1) : (out.values || [])
    const nums = []
    for (const row of rows) {
        for (const v of row || []) {
            if (typeof v === 'number' && Number.isFinite(v)) { nums.push(v); continue }
            if (typeof v !== 'string') continue
            const s = v.trim()
            if (!/^-?\d+(?:\.\d+)?%?$/.test(s)) continue
            nums.push(s.endsWith('%') ? Number(s.slice(0, -1)) / 100 : Number(s))
        }
    }
    if (!nums.length) return { count: 0, sum: 0, avg: 0, min: 0, max: 0, firstRowNumeric: 0 }
    const sum = nums.reduce((a, c) => a + c, 0)
    const firstRow = (out.values || [])[0] || []
    return {
        count: nums.length, sum, avg: sum / nums.length,
        min: Math.min(...nums), max: Math.max(...nums),
        /* 首行有几格是数字：用来猜「这个 range 是不是把表头也算进去了」 */
        firstRowNumeric: firstRow.filter((v) => typeof v === 'number').length,
        firstRowFilled: firstRow.filter((v) => !isBlankValue(v)).length
    }
}


/**
 * 核对文字结论里的数字。
 *
 * 「各专业分析」底部几十行结论全是手写文本（「升学率 41.9%–51.9%」），
 * 和上方公式区没有任何联动 —— 数据一变，结论还是原样，而它看起来最权威。
 * 这里按 label 找到那句结论，抽出数字/区间，和指定区域的 min/max/avg/sum 比。
 */
/** 单元格值 -> 数字（文本型数字、百分比一起认）。非数字返回 null。 */
function numOf(v) {
    if (typeof v === 'number') return Number.isFinite(v) ? v : null
    if (typeof v !== 'string') return null
    const s = v.trim()
    if (!/^-?\d+(?:\.\d+)?%?$/.test(s)) return null
    const pct = s.endsWith('%')
    const n = Number(pct ? s.slice(0, -1) : s)
    if (!Number.isFinite(n)) return null
    return pct ? n / 100 : n
}


/** 读一块区域成矩阵，并带回行列坐标（子集统计要按绝对行对齐过滤列）。 */
function valueBoxOf(target, book) {
    const { ws, r, addr, sheetName: sn, book: resolvedBook } = range(attachBook(target, book || ''))
    const b = rangeBounds(r)
    const maxRows = Math.min(b.rows, 20000)
    let values = []
    try { values = readMatrix(ws, r, b, 'value', maxRows) } catch { values = [] }
    return {
        values,
        row1: b.row1,
        row2: b.row1 + Math.max(0, values.length) - 1,
        rows: values.length,
        col1: b.col1,
        cols: b.cols,
        book: resolvedBook || book || '',
        sheet: sn,
        addr
    }
}


/** 统计一块（可带行掩码）。返回 count/sum/avg/min/max，供「整列」与「子集」共用。 */
function statsOfBox(box, opt = {}) {
    let count = 0
    let sum = 0
    let min = Infinity
    let max = -Infinity
    let firstRowFilled = 0
    let firstRowNumeric = 0
    for (let i = 0; i < box.values.length; i++) {
        const row = box.values[i] || []
        if (i === 0) {
            for (const v of row) {
                if (!isBlankValue(v)) firstRowFilled++
                if (typeof v === 'number') firstRowNumeric++
            }
        }
        if (opt.skipFirst && i === 0) continue
        if (opt.mask && !opt.mask[i]) continue
        for (const v of row) {
            const n = numOf(v)
            if (n === null) continue
            count++
            sum += n
            if (n < min) min = n
            if (n > max) max = n
        }
    }
    if (!count) return { count: 0, sum: 0, avg: 0, min: 0, max: 0, firstRowFilled, firstRowNumeric }
    return { count, sum, avg: sum / count, min, max, firstRowFilled, firstRowNumeric }
}


/** 把 where / subset 统一成 {col, eq|in, text}。 */
function normalizeWhere(w) {
    if (!w) return null
    if (typeof w === 'string') {
        const m = /^(.+?)(?:==|=|＝)\s*(.+)$/.exec(w.trim())
        if (!m) return { col: w.trim(), text: w.trim() }
        return { col: m[1].trim(), eq: m[2].trim(), text: `${m[1].trim()}=${m[2].trim()}` }
    }
    if (typeof w !== 'object') return null
    const col = String(w.col || w.column || '').trim()
    if (!col) return null
    if (Array.isArray(w.in)) {
        const list = w.in.map((x) => String(x).trim())
        return { col, in: list, text: `${col}∈{${list.join('、')}}` }
    }
    const eq = w.eq !== undefined ? w.eq : w.equals !== undefined ? w.equals : w.value
    if (eq === undefined) return null
    return {
        col,
        eq: String(eq).trim(),
        text: `${col}=${String(eq).trim()}`,
        ...(w.header !== undefined ? { header: w.header } : {})
    }
}


/** 按 where 生成「参与统计的行」掩码（行按绝对行号对齐）。 */
function whereMask(where, dataBox, book) {
    let colSpec = where.col
    const autoClippedCol = /^[A-Za-z]{1,3}$/.test(colSpec)
    if (autoClippedCol) {
        colSpec = `${colSpec}${dataBox.row1}:${colSpec}${dataBox.row1 + Math.max(0, dataBox.values.length) - 1}`
    }
    if (!colSpec.includes('!') && !colSpec.startsWith('[')) colSpec = `${dataBox.sheet}!${colSpec}`
    const fb = valueBoxOf(colSpec, book || '')
    const map = new Map()
    for (let i = 0; i < fb.values.length; i++) {
        const v = (fb.values[i] || [])[0]
        map.set(fb.row1 + i, v === null || v === undefined ? '' : String(v).trim())
    }
    const want = where.in ? where.in : [String(where.eq).trim()]
    /*
     * 过滤列自己也可能带表头。
     *
     * `where:{col:"E2:E24"}` 里没有表头时不用管；写成 `col:"E"`（整列、含第 3 行表头）
     * 时，表头那格的值会混进 distinct，也会让「命中 0 行」的报错里出现「分型」这类词。
     * 注意：若 col 是裸列字母且已随 dataBox.row1（>1）裁切到数据首行，绝不能再误删数据首行！
     * header:true 跳过过滤列首行（仅在包含表头行时）；header:3 跳过第 3 行（绝对行号）。
     */
    const headerSkipRow = where.header === true
        ? (autoClippedCol && dataBox.row1 > 1 ? null : fb.row1)
        : (Number.isFinite(Number(where.header)) && Number(where.header) >= 1 ? Math.floor(Number(where.header)) : null)
    if (headerSkipRow !== null) map.delete(headerSkipRow)
    const mask = []
    let rows = 0
    for (let i = 0; i < dataBox.values.length; i++) {
        const v = map.get(dataBox.row1 + i) || ''
        const hit = want.includes(v)
        mask.push(hit)
        if (hit) rows++
    }
    return { mask, rows, distinct: [...new Set([...map.values()].filter(Boolean))] }
}


/**
 * 解析一句结论里的数字。
 *
 * 关键是把「区间」和「并列值」分开：
 *   `41.9%–51.9%`  → 区间（数字之间是 – — ~ ～ - 至 到）
 *   `思政3.76、俄语3.62` → 并列值（数字之间是顿号/文字）
 * 以前两者都当区间比，于是 GPA 被拿去和升学率比，报出「不一致」。
 */
function parseClaim(text) {
    const norm = String(text || '')
        .replace(/％/g, '%')
        /* 区间连字符先归一：`41.9% - 51.9` 的 `-` 不是负号 */
        /* 半角/全角/数学减号都当区间连接符：`41.9%－51.9%` 也是真实写法 */
        .replace(/([0-9%)）])\s*[-−－﹣]\s*(?=\d)/g, '$1–')
    const nums = []
    const re = /(-?\d+(?:\.\d+)?)\s*(%?)/g
    let m
    while ((m = re.exec(norm))) {
        const val = Number(m[1])
        if (!Number.isFinite(val)) continue
        /* 带 % 的数一律折成小数：41.9% -> 0.419，和数据区的 0.42 才能直接比 */
        nums.push({
            val: m[2] ? val / 100 : val,
            pct: !!m[2],
            raw: `${m[1]}${m[2]}`,
            start: m.index,
            end: m.index + m[0].length
        })
    }
    let isRange = false
    if (nums.length >= 2) {
        const between = norm.slice(nums[0].end, nums[1].start)
        isRange = /^\s*[–—~～\-−－﹣至到]\s*$/.test(between)
    }
    return { nums, isRange }
}


/**
 * 判定一句结论与一组统计是否一致。
 *
 * 返回 status：
 *   ok / mismatch         —— 能比，结论对/错
 *   notRange              —— 写着 stat:"range" 但这段是并列值（顿号、文字），不比
 *   otherMetric           —— 量级差 5 倍以上，多半不是同一个指标，交给人工确认
 *   noNumber              —— 这段没有数字
 */
function judgeClaim(cell, stats, opt = {}) {
    const stat = String(opt.stat || 'range').toLowerCase()
    const tol = Number.isFinite(opt.tol) ? opt.tol : 0.001
    const cmp = (v, expect) => Math.abs(v - expect) <= tol + 1e-9
    const nums = (cell.nums || []).map((n) => ({ ...n }))
    if (!nums.length) return { status: 'noNumber' }

    /* 数据是小数、文字写 41.9（没带 %）：按百分比解释 —— 只在确有百分比迹象时 */
    const ratioScale = Math.abs(stats.max) <= 1.001 && Math.abs(stats.min) <= 1.001
    const pctHint = !!opt.pctHint || nums.some((n) => n.pct)
    if (ratioScale && pctHint) {
        for (const n of nums) {
            if (!n.pct && Math.abs(n.val) > 1.5 && Math.abs(n.val) <= 100) {
                n.val = n.val / 100
                n.inferredPct = true
            }
        }
    }

    const magRatio = (a, b) => {
        const x = Math.abs(a)
        const y = Math.abs(b)
        if (x < 1e-9 || y < 1e-9) return 0
        return Math.max(x, y) / Math.min(x, y)
    }
    const fmt = (v, asPct) => (asPct ? `${(v * 100).toFixed(1)}%` : String(Number(v.toFixed(4))))

    if (stat === 'range') {
        if (nums.length >= 2) {
            if (!cell.isRange) {
                return {
                    status: 'notRange',
                    note: '这段里的数字是并列值（顿号/文字分隔），不是区间，已跳过比对。' +
                        '确实要比就用 stat:"avg"/"sum"，或把结论改成区间写法。'
                }
            }
            const lo = Math.min(nums[0].val, nums[1].val)
            const hi = Math.max(nums[0].val, nums[1].val)
            const asPct = ratioScale
            const ok = cmp(lo, stats.min) && cmp(hi, stats.max)
            const claimed = `${nums[0].raw}–${nums[1].raw}`
            const actual = `${fmt(stats.min, asPct)}–${fmt(stats.max, asPct)}`
            /*
             * 只有「数据本身是百分比/小数」时才用量级差判「不是同一个指标」。
             * 人数求和 6130 vs 结论 75 也是 80 倍，但那是真的写错了 ——
             * 数据不是 0~1 量级时一律按 mismatch 报。
             */
            if (!ok && ratioScale && (magRatio(lo, stats.min) > 5 || magRatio(hi, stats.max) > 5)) {
                return {
                    status: 'otherMetric', claimed, actual,
                    note: `文字里的区间与数据区量级差 ${Math.max(magRatio(lo, stats.min), magRatio(hi, stats.max)).toFixed(1)} 倍，` +
                        '多半不是同一个指标（如 GPA 对升学率）。请先确认 range 选对了，不要直接改文字。'
                }
            }
            return {
                status: ok ? 'ok' : 'mismatch', claimed, actual,
                delta: ok ? 0 : Number(Math.max(Math.abs(lo - stats.min), Math.abs(hi - stats.max)).toFixed(6))
            }
        }
        /* 单值 + stat:range：只要落在区间内就算对，不再拿平均值硬比 */
        const v = nums[0].val
        const asPct = ratioScale
        const within = v >= stats.min - tol - 1e-9 && v <= stats.max + tol + 1e-9
        const actual = `${fmt(stats.min, asPct)}–${fmt(stats.max, asPct)}`
        if (!within && ratioScale && (magRatio(v, stats.min) > 5 || magRatio(v, stats.max) > 5)) {
            return {
                status: 'otherMetric', claimed: nums[0].raw, actual,
                note: '文字里的数字与数据区量级差 5 倍以上，多半不是同一个指标；先确认 range。'
            }
        }
        return {
            status: within ? 'ok' : 'mismatch',
            claimed: nums[0].raw, actual,
            statUsed: 'withinRange',
            delta: within ? 0 : Number(Math.min(Math.abs(v - stats.min), Math.abs(v - stats.max)).toFixed(6))
        }
    }

    const one = nums[0]
    const expect = stat === 'min' ? stats.min : stat === 'max' ? stats.max
        : stat === 'sum' ? stats.sum : stats.avg
    const ok = cmp(one.val, expect)
    const asPct = one.pct || one.inferredPct
    const actual = fmt(expect, asPct)
    if (!ok && ratioScale && magRatio(one.val, expect) > 5) {
        return {
            status: 'otherMetric', claimed: one.raw, actual,
            note: `${stat} 与文字量级差 ${magRatio(one.val, expect).toFixed(1)} 倍，多半不是同一个指标；先确认 range。`
        }
    }
    return {
        status: ok ? 'ok' : 'mismatch',
        claimed: one.raw, actual,
        delta: ok ? 0 : Number(Math.abs(one.val - expect).toFixed(6))
    }
}


/**
 * 自动找「能对上结论的子集」。
 *
 * 结论「升学率 41.9%–51.9%」只针对升学型，而数据区是整列（含就业型、双低）——
 * 整列 min 是 18.9%，于是正确结论被判成错的。这里在数据区左右扫一遍
 * 低基数列（分型/类别），逐个取值切子集试算；能对上就回报「按哪一列哪一类」，
 * 而不是让人去改本来正确的文字。
 */
function findMatchingSubset(dataBox, book, cell, judge, cache = {}) {
    const n = dataBox.values.length
    if (n < 5 || n > 3000) return null
    /*
     * 一块数据区只扫一次候选项。
     *
     * 结论区常有 10 条以上同一指标的句子，每条都去读一遍 20 多列的宽区域，
     * 真机上就是十几次跨进程读取。候选列（分型/类别）只取决于数据区，
     * 与具体结论无关 —— 缓存住，后续按列取子集即可。
     */
    if (!cache.built) {
        cache.built = true
        cache.cols = []
        const c1 = Math.max(1, dataBox.col1 - 12)
        const c2 = Math.min(16384, Math.max(dataBox.col1 + dataBox.cols - 1, dataBox.col1) + 8)
        if (c2 > c1) {
            let wide = null
            try {
                wide = valueBoxOf(`${dataBox.sheet}!${cellRef(dataBox.row1, c1)}:${cellRef(dataBox.row1 + n - 1, c2)}`, book)
            } catch { wide = null }
            const width = wide && wide.values[0] ? wide.values[0].length : 0
            for (let j = 0; j < width && cache.cols.length < 8; j++) {
                const absCol = c1 + j
                if (absCol >= dataBox.col1 && absCol <= dataBox.col1 + dataBox.cols - 1) continue
                const strs = wide.values.map((row) => {
                    const v = (row || [])[j]
                    return v === null || v === undefined ? '' : String(v).trim()
                })
                const uniq = [...new Set(strs.filter(Boolean))]
                if (uniq.length < 2 || uniq.length > 12) continue
                const counts = new Map()
                for (const v of strs) counts.set(v, (counts.get(v) || 0) + 1)
                if ([...counts.values()].filter((x) => x >= 3).length < 2) continue
                cache.cols.push({ absCol, strs, uniq, counts })
            }
        }
    }
    for (const cand of cache.cols || []) {
        for (const val of cand.uniq) {
            /* 至少 3 行才算一类：2 行的子集太容易「碰巧」对上，那不叫证据 */
            if ((cand.counts.get(val) || 0) < 3) continue
            const mask = cand.strs.map((v) => v === val)
            const stats = statsOfBox(dataBox, { mask })
            if (!stats.count) continue
            const verdict = judge(cell, stats)
            if (verdict.status === 'ok') {
                return {
                    column: numToCol(cand.absCol),
                    value: val,
                    rows: mask.filter(Boolean).length,
                    stats,
                    verdict
                }
            }
        }
    }
    return null
}


/**
 * 汇总 vs 分项 的对账。
 *
 * @param {object} [opt]
 * @param {string} [opt.total] 汇总区域（一行或一列；多行多列会要求拆开）
 * @param {string[]} [opt.parts] 分项区域，需与 total 同形状
 * @param {string} [opt.partsAt] 各分表共用相对区域（配合 sheets 展开）
 * @param {string[]} [opt.sheets] 分项表名列表（配合 partsAt 使用）
 * @param {string} [opt.book] 目标工作簿名
 * @param {'sum'|'count'|'max'|'min'} [opt.op] 默认 sum
 * @param {number} [opt.tolerance] 绝对容差，默认 1e-6
 * @param {string} [opt.labels] 标签区域（默认取汇总区左边一列 / 上方一行）
 * @returns {object}
 */
export function reconcile(opt = {}) {
    const op = String(opt.op || 'sum').toLowerCase()
    if (!['sum', 'count', 'max', 'min'].includes(op)) {
        throw codedError('EARGS', `不认识的 op：${opt.op}`, { hint: '可用：sum（默认）、count、max、min。' })
    }
    if (!opt.total) throw codedError('EARGS', '缺少 total：汇总数在哪个区域？例如 "汇总!B3:B10"', { hint: '请传入一行或一列的汇总区域地址，如 total:"汇总!B3:B10"。' })

    const tBox = valueBoxOf(opt.total, opt.book)
    const tVals = tBox.values
    if (!tVals.length) throw codedError('ENODATA', `汇总区 ${opt.total} 没有读到任何值`)

    /* 方向：一行=横向指标，一列=纵向指标。二维块要求拆开，避免「按列还是按行加」的歧义 */
    const rows = tVals.length
    const cols = tBox.cols
    if (rows > 1 && cols > 1) {
        throw codedError('EARGS', `汇总区 ${opt.total} 是 ${rows}×${cols} 的二维块，无法确定逐项对齐方式`, {
            hint: '请一次对一列（或一行）：total:"汇总!B2:B10"。多个指标就分几次对账，或把每列各自调一次。'
        })
    }
    const horizontal = rows === 1 && cols > 1
    const n = horizontal ? cols : rows
    const totals = horizontal ? (tVals[0] || []) : tVals.map((row) => (row || [])[0])

    /*
     * parts 必须是数组。
     * 传字符串时以前会「帮你包成一项」——于是 ["汇总!B2:B3"] 这种自比
     * 也能算出 verdict:"ok"，看起来像对过账，其实只是拿自己比自己。
     * 静默容错的代价在这里是假结论，宁可报错。
     */
    if (opt.parts !== undefined && opt.parts !== null && !Array.isArray(opt.parts)) {
        throw codedError('EARGS', `parts 要是数组（哪怕只有一项）：["行管!B2:B10"]，收到的是 ${typeof opt.parts}`, {
            hint: '只对一张表也要写 ["行管!B2:B10"]；若每张表取同一个地址，改用 partsAt:"B2:B10" + sheets:[…]。'
        })
    }
    const parts = Array.isArray(opt.parts) ? opt.parts.filter(Boolean) : []
    /*
     * 「同一个地址 × 一堆表」的简写。
     *
     * 21 张专业表的汇总几乎都是这个形状：汇总!B3 统计各表的 B3，
     * 表名就写在汇总表最左列（INDIRECT 拼出来的）。让模型手写 21 个地址，
     * 既费 token 又容易抄错；直接给表名列 + 一个地址，工具自己展开。
     */
    if (!parts.length && opt.partsAt) {
        let names = Array.isArray(opt.sheets) ? opt.sheets.filter(Boolean).map(String) : null
        if (!names && opt.sheetNamesFrom) {
            try {
                const nb = valueBoxOf(opt.sheetNamesFrom, opt.book)
                names = nb.values.map((row) => String((row || [])[0] ?? '').trim()).filter(Boolean)
            } catch { names = null }
        }
        if (names && names.length) {
            /* 用**汇总所在那本簿**的表清单判存在性：多簿并行时活动簿可能是另一本 */
            let wbCheck = null
            try { wbCheck = bookByName(range(attachBook(opt.total, opt.book || '')).book) } catch { wbCheck = null }
            let live = []
            try { live = wbCheck ? sheetNames(wbCheck) : [] } catch { live = [] }
            const missing = live.length ? names.filter((n) => !live.includes(n)) : []
            const usable = live.length ? names.filter((n) => live.includes(n)) : names
            if (missing.length) {
                return {
                    op,
                    ok: false,
                    missingSheets: missing,
                    note: `这些表在工作簿里不存在：${missing.join('、')}。` +
                        '对账时漏表正是「汇总对不上」最常见的原因，先把表名改对或把缺的表补上。'
                }
            }
            for (const n of usable) parts.push(`${sheetRefName(n)}!${String(opt.partsAt)}`)
        }
    }
    if (!parts.length) {
        throw codedError('EARGS', '缺少 parts：要相加的分项在哪？例如 ["行管!B2:B10","环工!B2:B10"]', {
            hint: '分项可以来自多本簿：写成 "[学院A.xlsx]行管!B2:B10"。'
        })
    }

    /* 逐块读入；形状必须一致，否则「加起来」这件事本身就没有意义 */
    const partBoxes = []
    const shapeErrors = []
    for (const p of parts) {
        let box = null
        try { box = valueBoxOf(p, opt.book) } catch (e) {
            shapeErrors.push({ part: p, error: String(e && e.message || e) })
            continue
        }
        const pr = box.values.length
        const pc = horizontal ? (box.values[0] || []).length : box.cols
        const got = horizontal ? pc : pr
        if (got !== n) {
            shapeErrors.push({
                part: p,
                error: `长度 ${got} 与汇总区 ${n} 不一致（${horizontal ? '列' : '行'}数不同）`,
                rows: pr, cols: box.cols
            })
            continue
        }
        partBoxes.push({ part: p, box })
    }
    if (shapeErrors.length) {
        return {
            op,
            total: { address: opt.total, sheet: tBox.sheet, count: n },
            ok: false,
            shapeErrors,
            note: '有分项的长度与汇总区对不上，先对齐区域再对账（形状不一致时相加没有意义）。'
        }
    }
    if (!partBoxes.length) throw codedError('ENODATA', '没有可用的分项区域')

    /*
     * 「漏表」是汇总对不上最常见的原因，而工具拿到的分项清单是**人给的那一份** ——
     * 少列的那张表不会自己说话。这里用工作簿里真实的表清单反查：
     * 哪些业务表在「同一个位置」也有数、却没参与对账。
     * 只比位置不看表名：「结论」「说明」这类表在 B14:D14 上是空的，不会被误报。
     */
    const coverage = (() => {
        if (!partBoxes.length) return null
        let wb = null
        try { wb = bookByName(range(attachBook(opt.total, opt.book || '')).book) } catch { wb = null }
        if (!wb) return null
        let live = []
        try { live = sheetNames(wb) } catch { return null }
        if (!live.length) return null
        const used = new Set()
        for (const p of parts) {
            try {
                used.add(String(p).replace(/^'?\[[^\]]*\]/, '').replace(/'/g, '').split('!')[0].trim())
            } catch { /* ignore */ }
        }
        const probe = partBoxes[0].box
        const addr = (probe.rows === 1 && probe.cols === 1)
            ? cellRef(probe.row1, probe.col1)
            : `${cellRef(probe.row1, probe.col1)}:${cellRef(probe.row1 + probe.rows - 1, probe.col1 + probe.cols - 1)}`
        const candidates = []
        for (const n of live) {
            if (used.has(n) || n === tBox.sheet || String(n).startsWith(BACKUP_PREFIX)) continue
            if (candidates.length >= 8) break
            try {
                const ws2 = sheetIn(wb, n)
                const box = { row1: probe.row1, col1: probe.col1, row2: probe.row1 + probe.rows - 1, col2: probe.col1 + probe.cols - 1, rows: probe.rows, cols: probe.cols }
                const vals = readMatrix(ws2, ws2.Range(addr), box, 'value', box.rows)
                if (vals.some((row) => (row || []).some((v) => !isBlankValue(v)))) candidates.push(n)
            } catch { /* 读不到就不算候选 */ }
        }
        if (!candidates.length) return null
        return {
            countedSheets: used.size,
            notIncluded: candidates,
            note: `这 ${candidates.length} 张表在 ${addr} 上也有数、却没参与对账：${candidates.join('、')}。` +
                '漏表正是「汇总对不上」最常见的原因，确认它们该不该算进去。'
        }
    })()


    /*
     * 自比：分项里有一项就是汇总区本身。
     * `reconcile({total:"汇总!B2:B3", parts:["汇总!B2:B3"]})` 必然「对得上」，
     * 但那不是对账，是照镜子 —— 必须说破，否则会被当成「已核对无误」。
     */
    const keyOf = (box) => `${String(box.book || '').toLowerCase()}|${box.sheet}!${String(box.addr || '').toUpperCase()}`
    const totalKey = keyOf(tBox)
    const selfParts = partBoxes.filter((p) => keyOf(p.box) === totalKey)
    if (selfParts.length === partBoxes.length) {
        return {
            op,
            ok: false,
            selfCompare: true,
            total: { address: opt.total, sheet: tBox.sheet, count: n },
            note: '分项和汇总区是同一块，这次是「自己跟自己比」，结果没有核对意义。' +
                'parts 要填**分表**的区域（如 ["行管!B2:B4","环工!B2:B4"]），或用 partsAt + sheets 一次展开。'
        }
    }

    /* 标签：优先用显式 labels，否则取汇总区左侧一列 / 上方一行 */
    let labelVals = []
    try {
        const tBook = tBox.book || opt.book || ''
        if (opt.labels) {
            const lb = valueBoxOf(opt.labels, opt.book)
            labelVals = horizontal ? (lb.values[0] || []) : lb.values.map((r) => (r || [])[0])
        } else if (horizontal) {
            if (tBox.row1 > 1) {
                const lb = valueBoxOf(`${tBox.sheet}!${cellRef(tBox.row1 - 1, tBox.col1)}:${cellRef(tBox.row1 - 1, tBox.col1 + cols - 1)}`, tBook)
                labelVals = lb.values[0] || []
            }
        } else if (tBox.col1 > 1) {
            const lb = valueBoxOf(`${tBox.sheet}!${cellRef(tBox.row1, tBox.col1 - 1)}:${cellRef(tBox.row1 + rows - 1, tBox.col1 - 1)}`, tBook)
            labelVals = lb.values.map((r) => (r || [])[0])
        }
    } catch { labelVals = [] }

    const computedLabel = op === 'count' ? '分项个数' : op === 'max' ? '分项最大值' : op === 'min' ? '分项最小值' : '分项合计'
    const absTol = Number.isFinite(Number(opt.tolerance)) ? Math.abs(Number(opt.tolerance)) : 1e-6
    const pick = (box, i) => {
        if (horizontal) return (box.values[0] || [])[i]
        return (box.values[i] || [])[0]
    }

    const out = []
    let okCount = 0
    let badCount = 0
    let nonNumeric = 0
    let blankTotal = 0
    for (let i = 0; i < n; i++) {
        const tv = numOf(totals[i])
        const label = labelVals[i] === undefined || labelVals[i] === null ? '' : String(labelVals[i])
        const raw = []
        let computed = op === 'count' ? 0 : op === 'max' ? -Infinity : op === 'min' ? Infinity : 0
        let nn = 0
        for (const { box } of partBoxes) {
            const v = pick(box, i)
            if (isBlankValue(v)) continue
            const parsed = numOf(v)
            if (parsed === null) { nonNumeric++; continue }
            nn++
            if (op === 'count') computed++
            else if (op === 'max') computed = Math.max(computed, parsed)
            else if (op === 'min') computed = Math.min(computed, parsed)
            else computed += parsed
            raw.push(parsed)
        }
        if (op === 'count') computed = nn
        else if (!nn) computed = 0
        if (op === 'max' && !nn) computed = 0
        if (op === 'min' && !nn) computed = 0

        if (tv === null) {
            blankTotal++
            out.push({ index: i, label, total: totals[i] ?? null, computed: roundSignificant(computed), status: 'missing' })
            badCount++
            continue
        }
        const diff = computed - tv
        const tol = Math.max(absTol, 1e-9 * Math.max(Math.abs(tv), Math.abs(computed)))
        const same = Math.abs(diff) <= tol
        if (same) okCount++
        else badCount++
        out.push({
            index: i,
            label,
            total: roundSignificant(tv),
            computed: roundSignificant(computed),
            ...(same ? {} : {
                diff: roundSignificant(diff),
                relDiff: tv ? roundSignificant(diff / Math.abs(tv)) : null
            }),
            status: same ? 'ok' : 'mismatch'
        })
    }

    /* 行太多时只回异常行 + 前 3 行，别把 200 行的结论全吐出来 */
    const bad = out.filter((r) => r.status !== 'ok')
    const shown = out.length <= 20 ? out : [...out.slice(0, 3), ...bad].slice(0, 30)
    const biggest = bad
        .filter((r) => r.status === 'mismatch' && Number.isFinite(r.diff))
        .sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff))
        .slice(0, 3)

    return {
        op,
        total: { address: opt.total, sheet: tBox.sheet, count: n },
        parts: partBoxes.map((p) => p.part),
        ...(coverage ? { coverage } : {}),
        compared: n,
        okCount,
        mismatchCount: out.filter((r) => r.status === 'mismatch').length,
        missingCount: out.filter((r) => r.status === 'missing').length,
        ...(selfParts.length ? {
            selfCompareNote: `分项里有 ${selfParts.length} 项就是汇总区本身（${selfParts.map((p) => p.part).join('、')}），` +
                '这部分不构成核对证据。'
        } : {}),
        ...(nonNumeric ? {
            nonNumeric,
            nonNumericNote: `${nonNumeric} 个分项格不是数字（文本/空串等），已按空值跳过 —— ` +
                '它们会让 computed 偏小，先确认这些格是不是「—」「/」这类占位符。'
        } : {}),
        ...(blankTotal ? { blankTotalNote: `${blankTotal} 个汇总格是空的（status:"missing"），无从对账` } : {}),
        tolerance: absTol,
        rows: shown,
        ...(out.length > shown.length ? { rowsOmitted: out.length - shown.length } : {}),
        ...(biggest.length ? {
            biggestGaps: biggest,
            biggestNote: `差得最多的：${biggest.map((r) => `${r.label || `第 ${r.index + 1} 项`} 汇总 ${r.total} / ${computedLabel} ${r.computed} / 差 ${r.diff}`).join('；')}`
        } : {}),
        verdict: out.every((r) => r.status === 'missing') ? 'incomplete' : (badCount === 0 ? 'ok' : 'mismatch'),
        verdictNote: out.every((r) => r.status === 'missing')
            /* 汇总格全空时说「对不上」是误导：根本没有数可比 */
            ? `${n} 个汇总格全是空的，没有可对账的数。先确认 total 指向的区域对不对（是不是指到了标题行/空列）。`
            : (badCount === 0
                ? `${n} 项全部对得上（容差 ${absTol}）。`
                : `${n} 项里 ${okCount} 项对得上、${badCount} 项对不上。` +
                  '注意：分项之和与汇总数不一致，可能是汇总格引用了别的范围/漏了一张表，也可能是分表多算了一次。')
    }
}


/* ------------------------------------------------------------------ *
 * 复检（改完之后的一道闸）
 *
 * 「改完再确认一遍」在真实使用里是最贵的环节：体检、对账、结论各调一次，
 * 三次都要自己读回执再拼结论，而轮次是最先耗尽的资源。
 * 这里把四件事合成一次，只回「哪几类还有问题、各几条、最严重的三条」。
 * ------------------------------------------------------------------ */
export function recheck(opt = {}) {
    const book = opt.book ? String(opt.book) : ''
    const ranges = Array.isArray(opt.ranges) ? opt.ranges.filter(Boolean) : (opt.ranges ? [opt.ranges] : [])
    const errors = []
    const brief = (e) => String(e && e.message || e).split('\n')[0].slice(0, 160)

    const lintIssues = []
    const auditIssues = []
    for (const rg of ranges) {
        try {
            const l = lintRange(attachBook(rg, book), {})
            for (const it of (l.issues || [])) {
                lintIssues.push({
                    where: rg,
                    kind: it.kind,
                    /* lint 的说明在 detail/hint 上，不在 note —— 只取 note 会得到空字符串 */
                    note: it.note || it.detail || it.hint || '',
                    ...(it.address ? { address: it.address } : {}),
                    ...(it.cell ? { cell: it.cell } : {}),
                    ...(it.cells ? { cells: it.cells } : {}),
                    ...(it.literal ? { literal: it.literal } : {}),
                    ...(it.severity ? { severity: it.severity } : {})
                })
            }
        } catch (e) { errors.push({ step: 'lint', range: rg, error: brief(e) }) }
        try {
            const a = auditRange(attachBook(rg, book), {})
            for (const it of (a.issues || [])) {
                auditIssues.push({
                    where: rg,
                    kind: it.kind || it.type || 'issue',
                    note: it.note || it.message || '',
                    ...(it.column ? { column: it.column } : {}),
                    ...(it.rows ? { rows: it.rows } : {}),
                    ...(it.count ? { count: it.count } : {})
                })
            }
        } catch (e) { errors.push({ step: 'audit', range: rg, error: brief(e) }) }
    }

    let claims = null
    if (opt.claims && opt.claims.address && Array.isArray(opt.claims.checks) && opt.claims.checks.length) {
        try {
            const c = verifyTextClaims(attachBook(opt.claims.address, book), {
                checks: opt.claims.checks,
                tolerance: opt.claims.tolerance
            })
            const results = c.results || []
            claims = {
                address: opt.claims.address,
                checked: opt.claims.checks.length,
                ok: results.filter((x) => x && x.status === 'ok').length,
                mismatch: (c.mismatches || []).length,
                ...((c.needsReview || []).length ? { needsReview: c.needsReview.length } : {}),
                ...((c.skipped || []).length ? { skipped: c.skipped.length } : {}),
                ...((c.errors || []).length ? { errors: (c.errors || []).slice(0, 3) } : {}),
                worst: (c.mismatches || []).slice(0, 3)
            }
        } catch (e) { errors.push({ step: 'claims', error: brief(e) }) }
    }

    let recon = null
    if (opt.reconcile && opt.reconcile.total) {
        try {
            const r = reconcile({ ...opt.reconcile, book: book || opt.reconcile.book })
            recon = {
                total: r.total && r.total.address,
                compared: r.compared,
                okCount: r.okCount,
                mismatchCount: r.mismatchCount,
                verdict: r.verdict || (r.ok === false ? 'invalid' : undefined),
                ...(r.biggestGaps ? { biggestGaps: r.biggestGaps.slice(0, 3) } : {}),
                ...(r.missingSheets ? { missingSheets: r.missingSheets } : {}),
                ...(r.note ? { note: r.note } : {})
            }
        } catch (e) { errors.push({ step: 'reconcile', error: brief(e) }) }
    }

    const ran = []
    if (ranges.length) ran.push('lint', 'audit')
    if (claims) ran.push('claims')
    if (recon) ran.push('reconcile')

    const problems = []
    if (lintIssues.length) problems.push(`${lintIssues.length} 处公式隐患`)
    if (auditIssues.length) problems.push(`${auditIssues.length} 类脏数据`)
    if (claims && claims.mismatch) problems.push(`${claims.mismatch} 条结论对不上`)
    /*
     * 「没比对」不能算通过。
     * verify_text_claims 自己就这么说（没比对不等于没问题）；
     * recheck 若把它吞掉，就等于用「全部通过」替一条没验证的结论背书。
     */
    if (claims && claims.skipped) problems.push(`${claims.skipped} 条结论没比对（文字里没抽到数）`)
    if (recon && recon.mismatchCount) problems.push(`${recon.mismatchCount} 项对账差额`)
    if (recon && recon.missingSheets) problems.push(`对账缺表（${recon.missingSheets.join('、')}）`)
    if (errors.length) problems.push(`${errors.length} 步没跑成`)

    return {
        ok: problems.length === 0 && ran.length > 0,
        ran,
        ...(ranges.length ? {
            lint: { issues: lintIssues.length, byKind: countBy(lintIssues, 'kind'), top: lintIssues.slice(0, 3) },
            audit: { issues: auditIssues.length, byKind: countBy(auditIssues, 'kind'), top: auditIssues.slice(0, 3) }
        } : {}),
        ...(claims ? { claims } : {}),
        ...(recon ? { reconcile: recon } : {}),
        ...(errors.length ? { errors } : {}),
        digest: ran.length === 0
            ? '什么都没配：至少给 ranges（体检）或 reconcile（对账）或 claims（结论核对）。'
            : (problems.length ? `还有问题：${problems.join('、')}。` : `${ran.join(' / ')} 全部通过，没发现残留问题。`),
        ...(problems.length ? {
            nextHint: '按 digest 里的顺序修：先修「脏数据/缺陷」，再修「对账差额」，最后改「文字结论」——' +
                '改完再跑一次 recheck 确认。'
        } : {})
    }
}


/** 按字段计数（{kind: 次数}），给 recheck 的摘要用。 */
function countBy(list, key) {
    const out = {}
    for (const it of list) {
        const k = String(it && it[key] !== undefined ? it[key] : '其他')
        out[k] = (out[k] || 0) + 1
    }
    return out
}


export function verifyTextClaims(target, opt = {}) {
    const hasInlineText = opt.text !== undefined && opt.text !== null &&
        (Array.isArray(opt.text) ? opt.text.some((x) => String(x || '').trim()) : String(opt.text).trim().length > 0)
    const useInline = hasInlineText && (!target || !String(target).trim())
    let b = null
    let addr = ''
    let sn = ''
    let book = opt.book || ''
    let textOut = null
    if (useInline) {
        const lines = (Array.isArray(opt.text) ? opt.text : String(opt.text).split(/\r?\n/))
            .map((x) => String(x ?? '').trim())
            .filter(Boolean)
        textOut = { values: lines.map((line) => [line]) }
        addr = '(inline text)'
        try {
            const wb = book ? bookByName(book) : workbook()
            sn = sheetName(wb.ActiveSheet)
        } catch { sn = '' }
    } else {
        const resolved = range(attachBook(target, opt.book))
        b = rangeBounds(resolved.r)
        addr = resolved.addr
        sn = resolved.sheetName
        book = resolved.book
        textOut = read(attachBook(target, opt.book), { maxRows: 500, noBudget: true })
    }
    const checks = Array.isArray(opt.checks) ? opt.checks : []
    if (!checks.length) {
        throw codedError('EARGS', 'verify_text_claims 需要 checks', {
            hint: '例如 checks:[{label:"升学率", range:"G4:G24", where:{col:"E4:E24", eq:"升学型"}}]；' +
                '也支持传 text:"..." 直接核对表外文字；where 可选。'
        })
    }
    const tol = Number.isFinite(opt.tolerance) && opt.tolerance > 0 ? opt.tolerance : 0.001
    const results = []
    const headerHints = []
    const resolvedRanges = []
    const subsetHits = []
    const appliedWheres = []

    for (const chk of checks) {
        const label = String(chk.label || '').trim()
        if (!label) continue
        const stat = String(chk.stat || 'range').toLowerCase()
        const statRange = String(chk.range || '').trim()
        if (!statRange) { results.push({ label, error: '缺少 range' }); continue }
        /* 数据区没写表名就按文字区所在的表（内联文本则按活动表）算 */
        const scoped = (statRange.includes('!') || statRange.startsWith('[') || !sn)
            ? statRange
            : `${sn}!${statRange}`
        const where = normalizeWhere(chk.where || chk.subset)
        resolvedRanges.push({ label, range: scoped, ...(where ? { where: where.text } : {}) })

        let dataBox = null
        try {
            dataBox = valueBoxOf(scoped, book || '')
        } catch (e) {
            results.push({ label, range: statRange, error: `数据区读不到：${String(e?.message || e)}` })
            continue
        }
        let mask = null
        let whereApplied = null
        if (where) {
            try {
                const m = whereMask(where, dataBox, book || '')
                /*
                 * 命中多少行、一共多少行 —— 「未参与比对的数据」也要有个数字。
                 * 只给一个 ok/mismatch，看的人不知道这份结论覆盖了整列还是某一类。
                 */
                whereApplied = { where: where.text, rows: m.rows, totalRows: dataBox.values.length }
                if (!m.rows) {
                    results.push({
                        label, range: statRange,
                        error: `过滤条件 ${where.text} 命中 0 行；这一列里出现过的值：${m.distinct.slice(0, 8).join('、') || '（无）'}`
                    })
                    continue
                }
                mask = m.mask
            } catch (e2) {
                results.push({ label, range: statRange, error: `过滤列读不到：${String(e2?.message || e2)}` })
                continue
            }
        }

        const stats = statsOfBox(dataBox, { mask, skipFirst: chk.header === true })
        if (whereApplied) whereApplied.excludedRows = Math.max(0, whereApplied.totalRows - whereApplied.rows)
        if (whereApplied) appliedWheres.push(whereApplied)
        if (!stats.count) {
            results.push({ label, range: statRange, error: `数据区 ${statRange} 里没有数字（是空的，或全是文本）` })
            continue
        }
        /*
         * range 首行全是文字、后面又有数字：十有八九把表头算进来了。
         * 不替用户改口径（可能那行真是文字数据），但必须提醒一句。
         */
        if (chk.header !== true && stats.firstRowFilled && !stats.firstRowNumeric) {
            headerHints.push({
                label, range: statRange,
                hint: '该区域首行没有数字、后面有：可能把表头算进了统计。确认后加 header:true 跳过首行。'
            })
        }

        const cells = []
        for (let i = 0; i < (textOut.values || []).length; i++) {
            const row = textOut.values[i]
            for (let j = 0; j < (row || []).length; j++) {
                const txt = row[j]
                if (typeof txt !== 'string' || !txt.includes(label)) continue
                /*
                 * 只取这个 label 之后、下一个分句之前的那一段。
                 *
                 * 同格多句很常见：「升学率 41.9%–51.9%；签约率 54.1%–66.3%」。
                 * 整格取数会拿第一个和最后一个数字组成 41.9–66.3，两条都错。
                 */
                const at = txt.indexOf(label)
                let norm = txt.slice(at + label.length)
                while (/(\d),(?=\d{3}(?!\d))/.test(norm)) {
                    norm = norm.replace(/(\d),(?=\d{3}(?!\d))/g, '$1')
                }
                const segment = norm.split(/[；;。，,\n]/)[0]
                const claim = parseClaim(segment)
                cells.push({
                    cell: useInline ? `text#${i + 1}` : cellRef(b.row1 + i, b.col1 + j),
                    text: txt.slice(0, 120),
                    nums: claim.nums,
                    isRange: claim.isRange
                })
            }
        }
        if (!cells.length) { results.push({ label, error: `文本区里没有出现「${label}」` }); continue }

        const pctHint = /率|占比|比例|百分比|percent|ratio/i.test(label) ||
            String(chk.as || '').toLowerCase() === 'percent'
        const judge = (cell, st) => judgeClaim(cell, st, { stat, tol, pctHint })
        /* 同一 check 的候选列只扫一次 */
        const subsetCache = {}

        for (const c of cells) {
            const v = judge(c, stats)
            if (v.status === 'mismatch' && !where) {
                const found = findMatchingSubset(dataBox, book || '', c, judge, subsetCache)
                if (found) {
                    results.push({
                        label, cell: c.cell, status: 'ok',
                        claimed: v.claimed, actual: found.verdict.actual, delta: 0,
                        matchedSubset: { column: found.column, value: found.value, rows: found.rows },
                        text: c.text,
                        note: `整列对不上；只取 ${found.column} 列 = ${found.value} 的 ${found.rows} 行后一致` +
                            `（${found.verdict.actual}）。结论没错，是口径只针对这一类 —— ` +
                            '要固定口径下次传 where:{col:"' + found.column + '", eq:"' + found.value + '"}。'
                    })
                    subsetHits.push({ label, cell: c.cell, column: found.column, value: found.value, rows: found.rows })
                    continue
                }
            }
            results.push({ label, cell: c.cell, text: c.text, ...v })
        }
    }

    const mismatches = results.filter((x) => x.status === 'mismatch')
    const needsReview = results.filter((x) => x.status === 'otherMetric')
    /*
     * 「提到」不等于「没核对」。
     *
     * 结论区第一行常是标题（「2026 届就业质量小结」），里面就有「就业」两个字但没有数。
     * 以前它会被记成 skipped ——于是「就业 35 人」明明比对过了、结论也对，
     * 回执却仍写着「1 处没比对」，看起来像还有一条没查。
     * 只有**这个 label 一处都没比对成**时，noNumber 才算 skipped。
     */
    const decisive = new Set(results.filter((x) => x.status === 'ok' || x.status === 'mismatch').map((x) => x.label))
    const isSkipped = (x) => x.status === 'notRange' || (x.status === 'noNumber' && !decisive.has(x.label))
    const skipped = results.filter(isSkipped)
    const errors = results.filter((x) => x.error)
    const byLabel = []
    for (const chk of checks) {
        const label = String(chk.label || '').trim()
        if (!label) continue
        const mine = results.filter((x) => x.label === label)
        if (!mine.length) continue
        const notCompared = mine.filter(isSkipped).length
        byLabel.push({
            label,
            cells: mine.length,
            ok: mine.filter((x) => x.status === 'ok').length,
            mismatch: mine.filter((x) => x.status === 'mismatch').length,
            /* 没比对的必须计数：ok:0 / mismatch:0 又不说跳过了几处，等于沉默 */
            ...(notCompared ? { skipped: notCompared } : {}),
            ...(mine.some((x) => x.status === 'otherMetric') ? { otherMetric: mine.filter((x) => x.status === 'otherMetric').length } : {}),
            ...(mine.some((x) => x.status === 'notRange') ? { notRange: mine.filter((x) => x.status === 'notRange').length } : {}),
            ...(mine.some((x) => x.matchedSubset) ? { viaSubset: mine.filter((x) => x.matchedSubset).length } : {})
        })
    }

    const verifiedCount = results.filter((x) => x.status === 'ok').length
    const isUnverified = mismatches.length === 0 && errors.length === 0 && verifiedCount === 0
    const isPartial = mismatches.length === 0 && errors.length === 0 && verifiedCount > 0 && (skipped.length > 0 || needsReview.length > 0)
    const verifyStatus = errors.length
        ? 'error'
        : (mismatches.length ? 'mismatch' : (isUnverified ? 'unverified' : (isPartial ? 'partial' : 'verified')))
    const verifyWarning = isUnverified
        ? `本轮 0 处完成数字比对（跳过 ${skipped.length} 处、待复核 ${needsReview.length} 处），严禁汇报「已核验」或「与数据一致」！`
        : (isPartial
            ? `仅部分完成比对（一致 ${verifiedCount} 处，另有跳过 ${skipped.length} 处 / 待复核 ${needsReview.length} 处），汇报时必须如实说明未比对项。`
            : '')

    return {
        ...(book ? { book } : {}), sheet: sn, address: addr,
        checks: checks.length,
        tolerance: tol,
        resolvedRanges,
        matchedCells: results.length,
        verifiedCount,
        status: verifyStatus,
        // 0 处实际比对成功绝不能返回 ok:true，防止汇总阶段把「没比对」包装成「与数据一致」
        ok: mismatches.length === 0 && errors.length === 0 && verifiedCount > 0,
        ...(isUnverified ? { unverified: true } : {}),
        ...(isPartial ? { partial: true } : {}),
        ...(verifyWarning ? { warning: verifyWarning } : {}),
        ...(byLabel.length ? { byLabel } : {}),
        mismatchCount: mismatches.length,
        ...(skipped.length ? { skippedCount: skipped.length } : {}),
        ...(appliedWheres.length ? { whereApplied: appliedWheres } : {}),
        ...(needsReview.length ? { needsReviewCount: needsReview.length } : {}),
        ...(subsetHits.length ? { matchedSubsets: subsetHits } : {}),
        ...(headerHints.length ? { headerHints } : {}),
        mismatches: mismatches.slice(0, 20),
        ...(needsReview.length ? { needsReview: needsReview.slice(0, 20) } : {}),
        ...(skipped.length ? { skipped: skipped.slice(0, 20) } : {}),
        ...(errors.length ? { errors: errors.slice(0, 20) } : {}),
        results: results.filter((x) => !x.error).slice(0, 40),
        note: (() => {
            if (errors.length) return `有 ${errors.length} 个 check 无法执行（${errors.map((e) => e.error).slice(0, 2).join('；')}）。`
            if (mismatches.length) {
                return `有 ${mismatches.length} 处文字数字与数据区不一致（容差 ${tol}）。` +
                    (needsReview.length ? `另有 ${needsReview.length} 处量级差太大，已放进 needsReview，先确认指标对不对再改文字。` : '') +
                    (subsetHits.length ? `还有 ${subsetHits.length} 处整列对不上、但按某一类子集能对上（matchedSubsets）—— 结论本身没错。` : '') +
                    (skipped.length ? `另有 ${skipped.length} 处没比对（并列值或没数字），见 skipped —— 没比对不等于没问题。` : '') +
                    '这些是手写结论，不会随公式重算 —— 要么改文字，要么把结论改成引用公式。'
            }
            if (needsReview.length) {
                return `没有直接判错的；有 ${needsReview.length} 处量级差 5 倍以上，可能不是同一个指标（看 needsReview），不要据此改文字。` +
                    (skipped.length ? `另有 ${skipped.length} 处没比对（并列值或没数字），见 skipped。` : '')
            }
            if (subsetHits.length) return `${subsetHits.length} 处结论按整列不符、按子集一致（matchedSubsets）；口径已写明，结论不用改。`
            if (skipped.length) {
                return `${verifiedCount} 处一致，${skipped.length} 处没比对` +
                    `（${[...new Set(skipped.map((x) => (x.status === 'notRange' ? '并列值不是区间' : '这段没有数字')))].join('、')}），` +
                    (verifiedCount === 0
                        ? '看 skipped 逐条确认 —— 本次实际未完成比对，严禁汇报为「已核验」或「与数据一致」。'
                        : '看 skipped 逐条确认 —— 没比对不等于没问题。')
            }
            return `全部 ${results.filter((x) => !x.error).length} 处文字数字与数据区一致（容差 ${tol}）。`
        })()
    }
}


export function auditRange(target, opt = {}) {
    /*
     * 一次体检多张同构表。
     *
     * 21 张专业表逐张 audit_range 是 21 次调用；地址传数组后一次扫完，
     * 结论按表归类 —— 与 profile_range 的 addresses 同一套写法，模型不用记两种。
     */
    if (Array.isArray(target)) return auditMany(target, opt)
    /* 保留用户原始写法（"行管!A:G"），它和展开后的 A1:G1048576 是两件事 */
    const requestedRaw = typeof target === 'string' ? String(target).trim() : ''
    const { ws, r, addr, sheetName: sn, book } = range(attachBook(target, opt.book))
    /*
     * 整列/整行地址先收缩到实际数据区。
     *
     * 实测用户传 `行管!A:G`，回报「rows: 1048575 × 21 表 = 2200 万行」，
     * 然后用 1 秒给了 clean:true —— 数字和耗时互相矛盾，这个 clean 不能当凭据。
     * 现在按 UsedRange 收缩，回报里写清「实际扫描 A1:G38」，
     * rows 也只数真正读到并检查过的行。
     */
    const requestedAddr = addr
    let b = rangeBounds(r)
    let shrunkNote = null
    if (b.rows > 20000 || b.cols > 256) {
        const nb = shrinkToUsed(ws, b)
        if (nb) {
            const scanned = `${cellRef(nb.row1, nb.col1)}:${cellRef(nb.row2, nb.col2)}`
            shrunkNote = `请求的是整列/整行（${requestedAddr}），实际按数据区扫描 ${scanned}`
            b = nb
        }
    }
    /* 上限 20000 行：再大就该先分块，硬读会把跨进程通道拖死 */
    const LIMIT = 20000
    const vals = readMatrix(ws, r, b, 'value', Math.min(b.rows, LIMIT))
    const hs = headerSpec(opt.header, vals, b)
    const hasHeader = hs.on && vals.length > hs.rel
    const headerRow = hs.on ? (vals[hs.rel - 1] || []) : []
    const from = hs.rel
    const mergeInfo = mergeAreasOf(ws, b)
    const merges = mergeInfo.areas
    const headerWarn = hasHeader ? headerSanity(headerRow, vals[hs.rel] || [], b.cols) : (
        hs.on ? `区域只有 ${vals.length} 行，header:${hs.rel} 指到的那一行后面没有数据行` : null
    )

    const headOf = (j) => {
        const h = hasHeader ? headerRow[j] : null
        return isBlankValue(h) ? '' : String(h).trim().slice(0, 20)
    }
    const label = (j) => {
        const col = numToCol(b.col1 + j)
        const h = headOf(j)
        return h ? `${col}「${h}」` : col
    }
    /* 表头名 -> 块内列下标。认三种写法：表头名、列字母、从 1 开始的序号 */
    const colIndex = (spec) => {
        if (typeof spec === 'number' && Number.isFinite(spec) && spec >= 1 && spec <= b.cols) return Math.floor(spec) - 1
        const s = String(spec == null ? '' : spec).trim()
        if (!s) return -1
        const hits = []
        const want = normHeader(s)
        for (let i = 0; i < Math.min(b.cols, headerRow.length); i++) {
            if (!isBlankValue(headerRow[i]) && normHeader(headerRow[i]) === want) hits.push(i)
        }
        if (hits.length > 1) {
            throw codedError('EAMBIG', `表头「${s}」在区域 ${addr} 里出现了 ${hits.length} 次`, {
                hint: `分别在第 ${hits.map((i) => numToCol(b.col1 + i)).join('、')} 列；key/required 无法按名字确定，改用列字母。`
            })
        }
        if (hits.length === 1) return hits[0]
        if (/^[A-Za-z]{1,3}$/.test(s)) {
            const abs = colToNum(s.toUpperCase())
            if (abs >= b.col1 && abs <= b.col2) return abs - b.col1
        }
        return -1
    }

    const issues = []
    const columns = []
    /*
     * 编号类列：学号/工号/身份证/手机号/邮编/卡号…
     *
     * 这些列「看着是数字」，但转成数值是错的：会丢前导零（"001"→1），
     * 18 位身份证超过双精度能精确表示的位数（末几位被改写）。
     * 不识别的话，体检会把它们报成 textNumber，模型照着「修」就是一次数据损坏。
     */
    const ID_COL_RE = /学号|工号|编号|序号|账号|帐号|卡号|身份证|证件|手机|电话|联系方式|邮编|代码|条码|^id$|_id$|\bid\b/i

    for (let j = 0; j < b.cols; j++) {
        const byValue = new Map()
        const textNumRows = []
        const textNumSamples = []
        const spaceRows = []
        const spaceSamples = []
        let filled = 0
        let blanks = 0
        let textNumCount = 0
        let spaceCount = 0
        for (let i = from; i < vals.length; i++) {
            const v = vals[i] ? vals[i][j] : null
            if (isBlankValue(v)) { blanks++; continue }
            filled++
            const rowNo = b.row1 + i
            if (typeof v === 'string') {
                if (NUMERIC_TEXT_RE.test(v.trim())) {
                    textNumCount++
                    if (textNumRows.length < 5) textNumRows.push(rowNo)
                    if (textNumSamples.length < 3) textNumSamples.push(v.trim())
                }
                if (v !== v.trim()) {
                    spaceCount++
                    if (spaceRows.length < 5) spaceRows.push(rowNo)
                    if (spaceSamples.length < 3) spaceSamples.push(JSON.stringify(v).slice(0, 28))
                }
            }
            const k = String(v).trim()
            const rec = byValue.get(k) || { n: 0, s: 0 }
            if (typeof v === 'number') rec.n++
            else rec.s++
            byValue.set(k, rec)
        }

        const mixed = [...byValue.entries()].filter(([, c]) => c.n && c.s).map(([k]) => k)
        const idCol = ID_COL_RE.test(headOf(j))
        columns.push({
            col: numToCol(b.col1 + j), header: headOf(j) || null, filled, blanks, distinct: byValue.size,
            ...(idCol && textNumCount
                ? { keepText: true, note: '编号类列：看着是数字，但转成数值会丢前导零/精度，保持文本才对' }
                : {})
        })

        if (textNumCount && !idCol) {
            issues.push({
                kind: 'textNumber', col: label(j), cells: textNumCount,
                rows: textNumRows, samples: textNumSamples,
                note: '看着是数字、实际存成文本；按数值比较会出错（"9" > "10" 为真）'
            })
        }
        if (spaceCount) {
            issues.push({
                kind: 'whitespace', col: label(j), cells: spaceCount,
                rows: spaceRows, samples: spaceSamples,
                note: '首尾有多余空格；按值匹配、去重、筛选都会漏'
            })
        }
        if (mixed.length) {
            issues.push({
                kind: 'mixedType', col: label(j), values: mixed.slice(0, 3), count: mixed.length,
                note: '同一个值既有数值型又有文本型，统计时会被算成两类'
            })
        }
    }

    /* 行级判重：给了 key 就按那几列，否则按整行 */
    /*
     * 判重列同样要能接受 '["序号"]' 这种被序列化的数组。
     * 真机上模型传数组却回来「判重列不存在：["序号"]」，就是这里没还原。
     */
    const keyArg = asArrayArg(opt.key)
    const keySpecs = keyArg === undefined || keyArg === null || keyArg === ''
        ? null
        : (Array.isArray(keyArg) ? keyArg : [keyArg])
    const keyIdx = keySpecs ? keySpecs.map(colIndex) : null
    /*
     * required：必须非空的列。
     *
     * 「总人数 4985 对不上 4986」的根因就是某行状态为空，而判重列往往传的是序号
     * （那一列从不为空）—— 检查它永远查不出来。把「哪些列不能空」交给调用方点明，
     * 一次就能给出具体行号。
     */
    const reqArg = asArrayArg(opt.required)
    const reqSpecs = reqArg === undefined || reqArg === null || reqArg === ''
        ? null
        : (Array.isArray(reqArg) ? reqArg : [reqArg])
    const reqIdx = reqSpecs ? reqSpecs.map(colIndex) : null
    const checkIdx = reqIdx && reqIdx.every((i) => i >= 0) ? reqIdx : keyIdx
    if (keyIdx && keyIdx.some((i) => i < 0)) {
        const missing = keySpecs.filter((s, i) => keyIdx[i] < 0).map(String)
        issues.push({
            kind: 'keyNotFound', keys: missing,
            note: `判重列不存在：${missing.join('、')}。可用列：` +
                columns.map((c) => (c.header ? `${c.col}「${c.header}」` : c.col)).join('、')
        })
    } else {
        if (reqIdx && reqIdx.some((i) => i < 0)) {
            const missing = reqSpecs.filter((s, i) => reqIdx[i] < 0).map(String)
            issues.push({
                kind: 'requiredNotFound', keys: missing,
                note: `required 里的列不存在：${missing.join('、')}。可用列：` +
                    columns.map((c) => (c.header ? `${c.col}「${c.header}」` : c.col)).join('、') +
                    '。这次已退回按 key 的空值检查。'
            })
        }
        const groups = new Map()
        /*
         * 判重列里为空的行单独点名。
         *
         * 这是「汇总对不上总数」的常见原因：某一行别的列都有值，只有状态/学院空着。
         * 以前它会被 `整行空白不算重复` 一并跳过，回报只有一句 clean ——
         * 用户实测「4985 对 4986」，靠人工找了一整轮才定位到储运!E11。
         */
        const blankKeyRows = []
        let blankKeyCount = 0
        for (let i = from; i < vals.length; i++) {
            const row = vals[i] || []
            const parts = []
            const hasData = row.slice(0, b.cols).some((v) => !isBlankValue(v))
            /** 判重列里是否有空（只对「本行有数据」的行计数） */
            const keyBlank = checkIdx ? checkIdx.some((j) => isBlankValue(row[j])) : false
            if (keyIdx) {
                for (const j of keyIdx) {
                    const v = row[j]
                    parts.push(isBlankValue(v) ? '' : String(v).trim())
                }
            } else {
                for (let j = 0; j < b.cols; j++) {
                    const v = row[j]
                    parts.push(isBlankValue(v) ? '' : String(v).trim())
                }
            }
            if (keyBlank && hasData) {
                blankKeyCount++
                if (blankKeyRows.length < 5) blankKeyRows.push(b.row1 + i)
            }
            const k = parts.join('\u0001')
            if (!k.replace(/\u0001/g, '')) continue   // 整行空白不算重复
            const arr = groups.get(k) || []
            arr.push(b.row1 + i)
            groups.set(k, arr)
        }
        if (blankKeyCount) {
            issues.push({
                kind: 'blankKey',
                cols: (checkIdx || []).map((j) => label(j)),
                count: blankKeyCount,
                rows: blankKeyRows,
                note: `共 ${blankKeyCount} 行有数据，但 ${(checkIdx || []).map((j) => label(j)).join('、')} 是空的。` +
                    '汇总/去重会把它们算成另一类，导致总人数对不上；按 rows 里的行号补上再汇总。'
            })
        }
        const dups = [...groups.entries()].filter(([, rows]) => rows.length > 1)
        if (dups.length) {
            issues.push({
                kind: 'duplicateRows',
                groups: dups.length,
                extraRows: dups.reduce((s, [, rows]) => s + rows.length - 1, 0),
                samples: dups.slice(0, 4).map(([, rows]) => rows),
                by: keyIdx ? keySpecs.map(String).join('+') : '整行',
                note: keyIdx
                    ? `按 ${keySpecs.map(String).join('+')} 判重`
                    : '整行完全相同才算重复；只想按某一列判重就传 key'
            })
        }
    }

    /*
     * 行数只数「真正读过并逐格检查过的行」。
     * 以前用 b.rows（整列时是 1048575），于是 1 秒内给 clean 时，
     * 回报里的行数与耗时不匹配，结论也就不敢信。
     */
    const scannedRows = vals.length
    const total = Math.max(0, scannedRows - (hs.on ? hs.rel : 0))
    /*
     * 有行不等于有数据：整块空白时 clean:true 会被读成「数据没问题」。
     * 单独数一下「真正有内容的行」，并在全空时明确说这块没有数据。
     */
    const dataRows = vals.slice(hs.rel).filter((row) => (row || []).slice(0, b.cols).some((v) => !isBlankValue(v))).length
    const blankRows = Math.max(0, total - dataRows)
    const scannedAddr = `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
    return {
        ...(book ? { book } : {}),
        sheet: sn, address: scannedAddr,
        ...(requestedRaw && requestedRaw !== scannedAddr ? {
            requested: requestedRaw,
            ...(shrunkNote ? { shrunkNote } : {})
        } : {}),
        rows: total, cols: b.cols,
        scannedRows: total,
        dataRows,
        ...(blankRows ? { blankRows, blankRowsNote: `这 ${blankRows} 行在区域内但整行是空的` } : {}),
        ...(dataRows === 0 ? {
            empty: true,
            emptyNote: '这个区域没有数据（除表头外全空）。clean 只表示「没有发现脏数据」，不代表数据合格。'
        } : {}),
        headerRow: hs.on ? (b.row1 + hs.rel - 1) : null,
        ...(hs.on ? { headerRel: hs.rel, headerMode: hs.interpreted || (hs.auto ? 'auto' : 'first') } : {}),
        ...(hs.on ? { headerOk: !headerWarn && hasHeader } : {}),
        ...(headerWarn ? { headerWarning: headerWarn } : {}),
        ...(hs.auto ? { headerAuto: hs.note } : {}),
        ...(hs.note && !hs.auto ? { headerNote: hs.note } : {}),
        header: hasHeader ? headerRow.map((h) => (isBlankValue(h) ? null : String(h).trim())).slice(0, 40) : null,
        ...(merges.length ? {
            merges,
            mergeCount: merges.length,
            mergeStatus: 'known',
            mergeNote: '这些合并块会影响写值/表头识别：合并区只有左上角能写，其余格读回 null。'
        } : (mergeInfo.known ? { mergeCount: 0, mergeStatus: 'known' } : {
            merges: null, mergeCount: null, mergeStatus: 'unknown',
            mergeNote: '读不到合并区：null 是「未知」，不是「没有合并」。'
        })),
        columns,
        issues,
        clean: issues.length === 0,
        /*
         * 逐项回执：说清每类「查了、结果是几个」。
         *
         * 只给一句 clean 时，模型不信 —— 实测它又整表读了 3 遍、
         * 还往 J5 写 =SUMPRODUCT((ISTEXT(...))*1) 去数文本格，多花 10 次调用。
         * 给成「学号 0 重复 / 文本型数字 0 个 / 首尾空格 0 个」这种可复述的结论，
         * 它才有依据直接答复用户。
         */
        checks: {
            scope: `已扫描全部 ${total} 行 × ${b.cols} 列（${scannedAddr}），其中有数据 ${dataRows} 行`,
            duplicateRows: { found: issues.filter((i) => i.kind === 'duplicateRows').reduce((s, i) => s + i.extraRows, 0), by: keyIdx ? keySpecs.map(String).join('+') : '整行' },
            textNumber: { found: issues.filter((i) => i.kind === 'textNumber').reduce((s, i) => s + i.cells, 0) },
            whitespace: { found: issues.filter((i) => i.kind === 'whitespace').reduce((s, i) => s + i.cells, 0) },
            blankKey: {
                found: issues.filter((i) => i.kind === 'blankKey').reduce((s, i) => s + (i.count ?? i.rows.length), 0),
                ...(issues.filter((i) => i.kind === 'blankKey').length
                    ? { rows: issues.filter((i) => i.kind === 'blankKey').flatMap((i) => i.rows).slice(0, 8) }
                    : {})
            },
            keepTextCols: columns.filter((c) => c.keepText).map((c) => c.col)
        },
        verdictNote: '以上是这一区域的全量扫描结果，不必再读表核对，也不要用公式试着数一遍。' +
            '用户说的某项如果显示 0，就是真的没有；如实说明即可。',
        ...(issues.length
            ? {
                fixHint: '去空格：replace_cells 找 " " 与 "　" 各一次（按 issues 里的行号定位）；' +
                    '转数字：coerce_numbers 指定那一列（只对 textNumber 的列做）；' +
                    '删重复：remove_duplicates（先跟用户确认判重列）；' +
                    '判重列为空的行：按 issues 里 blankKey.rows 的行号补值，别用默认值猜。' +
                    '标了 keepText 的编号列不要转数值。'
            }
            : { cleanNote: '未发现重复行、文本型数字、首尾空格或同值异型' }),
        ...(vals.length < b.rows
            ? { sampled: true, scannedRows: vals.length, sampledNote: `只扫描前 ${vals.length} 行（共 ${b.rows} 行）` }
            : {})
    }
}


/**
 * 把「文本型数字」就地转成真正的数值。
 * 文本型数字看起来正常，但 `>=3.5` 会按文本走（"9" > "10" 为真）。
 * 转换时必须同时把格式设成 General —— 格式仍是文本时写数字还是存成文本。
 */
/**
 * 多表体检：逐张调用 auditRange，按表归类结论。
 *
 * 返回刻意做「薄」：21 张表的 columns 全量列出来会是几千 token，
 * 而模型真正需要的是「哪几张表有问题、什么问题、几处」。
 */
function auditMany(addresses, opt = {}) {
    const list = (Array.isArray(addresses) ? addresses : [addresses])
        .map((s) => String(s === null || s === undefined ? '' : s).trim())
        .filter(Boolean)
    if (!list.length) {
        throw codedError('EARGS', 'addresses 是空数组', { hint: '传区域数组，如 ["行管!A1:G244","环工!A1:G244"]。' })
    }
    const bookArg = String(opt.book === null || opt.book === undefined ? '' : opt.book).trim()
    const results = []
    const issues = []
    const failed = []
    for (const addr of list) {
        const where = attachBook(addr, bookArg)
        const split = splitBookSheet(where)
        try {
            const one = auditRange(where, { ...opt, book: undefined })
            results.push(one)
            /* 跨簿时同名表会在两份结果里都叫「行管」，issue 必须带 book 才分得清 */
            for (const it of one.issues) {
                issues.push({
                    ...(one.book ? { book: one.book } : {}),
                    sheet: one.sheet, ...it
                })
            }
        } catch (e) {
            failed.push({
                ...(split.book ? { book: split.book } : {}),
                sheet: split.sheet,
                address: addr,
                error: e && e.message ? e.message : String(e)
            })
        }
    }
    if (!results.length) {
        throw codedError('ENODATA', `体检失败：${list.length} 个区域一个都没读成功`, {
            hint: failed.slice(0, 3).map((f) => `${f.address}：${f.error}`).join('；') +
                `。可用表名：${sheetListText(sheetNames(workbook()), 16)}`
        })
    }
    // 跨表主键判重：当多表体检显式传入实体主键或复合键（排除单纯局部行号「序号/编号/No/#」）时，核查跨表重复
    const keyArgMulti = asArrayArg(opt.key)
    const keySpecsMulti = keyArgMulti === undefined || keyArgMulti === null || keyArgMulti === ''
        ? null
        : (Array.isArray(keyArgMulti) ? keyArgMulti : [keyArgMulti])
    const isLocalRowNumberKey = keySpecsMulti && keySpecsMulti.length === 1 &&
        /^(?:序号|编号|no\.?|#|行号|index|seq)$/i.test(String(keySpecsMulti[0] ?? '').trim())
    let crossSheetDupCount = 0
    const crossSheetDupSamples = []
    if (keySpecsMulti && keySpecsMulti.length && !isLocalRowNumberKey && results.length >= 2) {
        const seenGlobal = new Map() // keyStr -> { sheet, row }
        for (const addr of list) {
            try {
                const parsedOne = range(attachBook(addr, bookArg))
                const { ws, r, sheetName: sn, book: sBook } = parsedOne
                let b = rangeBounds(r)
                const nb = shrinkToUsed(ws, b)
                if (nb) b = nb
                const sheetKey = `${sBook || ''}|${sn}`
                const rowsMax = Math.min(b.rows, 20000)
                const vals = readMatrix(ws, ws.Range(boxAddr({ ...b, row2: b.row1 + rowsMax - 1, rows: rowsMax })), { ...b, row2: b.row1 + rowsMax - 1, rows: rowsMax }, 'value', rowsMax)
                if (!vals.length) continue
                const hSpec = headerSpec(opt.header, vals, b)
                const hIdx = hSpec.on ? Math.max(0, hSpec.rel - 1) : -1
                const hRow = hIdx >= 0 ? (vals[hIdx] || []) : []
                const resolveK = (spec) => {
                    if (typeof spec === 'number' && Number.isFinite(spec) && spec >= 1 && spec <= b.cols) return Math.floor(spec) - 1
                    const raw = String(spec ?? '').trim()
                    if (!raw) return -1
                    const want = normHeader(raw)
                    const hi = hRow.findIndex((h) => normHeader(h) === want)
                    if (hi >= 0) return hi
                    if (/^[A-Za-z]{1,3}$/.test(raw)) {
                        const c = colToNum(raw.toUpperCase())
                        if (c >= b.col1 && c <= b.col2) return c - b.col1
                    }
                    return -1
                }
                const kIdxs = keySpecsMulti.map(resolveK)
                if (kIdxs.some((i) => i < 0)) continue
                const startI = hIdx >= 0 ? hIdx + 1 : 0
                for (let i = startI; i < vals.length; i++) {
                    const row = vals[i] || []
                    if (row.every((v) => isBlankValue(v))) continue
                    const parts = kIdxs.map((idx) => String(row[idx] ?? '').trim())
                    if (parts.every((p) => !p)) continue
                    const k = parts.join('\u0001')
                    const first = seenGlobal.get(k)
                    if (!first) {
                        seenGlobal.set(k, { sheet: sn, sheetKey, row: b.row1 + i })
                    } else if (first.sheetKey !== sheetKey) {
                        crossSheetDupCount++
                        if (crossSheetDupSamples.length < 10) {
                            crossSheetDupSamples.push({
                                key: parts.join(' / '),
                                first: `${first.sheet}!第${first.row}行`,
                                duplicate: `${sn}!第${b.row1 + i}行`
                            })
                        }
                    }
                }
            } catch { /* 单表读取异常不阻断汇总 */ }
        }
        if (crossSheetDupCount > 0) {
            issues.push({
                sheet: '跨表',
                kind: 'crossSheetDuplicate',
                keys: keySpecsMulti.map(String),
                count: crossSheetDupCount,
                samples: crossSheetDupSamples,
                detail: `跨表重复主键（按 ${keySpecsMulti.join('+')}）：共 ${crossSheetDupCount} 条记录同时出现在多张源表中（如 ${crossSheetDupSamples[0].key}：${crossSheetDupSamples[0].first} 与 ${crossSheetDupSamples[0].duplicate}）`
            })
        }
    }

    const sum = (kind) => issues.filter((i) => i.kind === kind)
    const dupRows = sum('duplicateRows').reduce((s, i) => s + (Number(i.extraRows) || 0), 0)
    const textNumber = sum('textNumber').reduce((s, i) => s + (Number(i.cells) || 0), 0)
    const whitespace = sum('whitespace').reduce((s, i) => s + (Number(i.cells) || 0), 0)
    const blankKey = sum('blankKey').reduce((s, i) => s + (Number(i.count) || (i.rows ? i.rows.length : 0)), 0)
    const dirty = results.filter((r) => r.issues.length > 0).map((r) => r.sheet)
    return {
        sheets: results.length,
        addresses: list,
        clean: issues.length === 0 && failed.length === 0,
        issueCount: issues.length,
        issues: issues.slice(0, 60),
        bySheet: results.map((r) => ({
            ...(r.book ? { book: r.book } : {}),
            sheet: r.sheet, address: r.address, rows: r.rows, issues: r.issues.length,
            /* 多表体检时每张表的表头判定必须一起给：否则 6 张表哪张表头取错看不出来 */
            ...(r.headerRow !== undefined && r.headerRow !== null ? { headerRow: r.headerRow } : {}),
            ...(r.headerMode ? { headerMode: r.headerMode } : {}),
            ...(r.headerOk !== undefined ? { headerOk: r.headerOk } : {}),
            ...(r.headerWarning ? { headerWarning: r.headerWarning } : {}),
            ...(r.mergeStatus === 'known' ? { mergeCount: r.mergeCount, merges: (r.merges || []).slice(0, 3) } : {
                ...(r.mergeStatus === 'unknown' ? { mergeStatus: 'unknown' } : {})
            }),
            ...(r.issues.length ? { kinds: [...new Set(r.issues.map((i) => i.kind))] } : {})
        })),
        checks: {
            scope: `已扫描 ${results.length} 张表，共 ${results.reduce((s, r) => s + (Number(r.rows) || 0), 0)} 行` +
                (results.some((r) => r.dataRows !== undefined)
                    ? `（其中有数据 ${results.reduce((s, r) => s + (Number(r.dataRows) || 0), 0)} 行）`
                    : ''),
            duplicateRows: { found: dupRows },
            ...(keySpecsMulti && results.length >= 2 ? {
                crossSheetDuplicates: {
                    found: crossSheetDupCount,
                    checkedAcrossSheets: true,
                    keys: keySpecsMulti.map(String),
                    ...(crossSheetDupSamples.length ? { samples: crossSheetDupSamples } : {})
                }
            } : {}),
            textNumber: { found: textNumber },
            whitespace: { found: whitespace },
            blankKey: { found: blankKey },
            ...(results.some((r) => r.empty) ? { emptySheets: results.filter((r) => r.empty).map((r) => r.sheet) } : {})
        },
        ...(issues.length > 60 ? { issuesTruncated: true, shown: 60, note: `共 ${issues.length} 条问题，只列前 60 条；按 bySheet 里的表名单独查那一张。` } : {}),
        ...(failed.length ? { failed, failedNote: '这些区域没扫到，按 error 修正后单独重试即可。' } : {}),
        ...(dirty.length || crossSheetDupCount > 0 ? { dirtySheets: dirty } : { cleanNote: '所有表都未发现重复行、跨表重复主键、文本型数字、首尾空格或同值异型' }),
        verdictNote: '以上是多表一次扫描的结论，不必再逐表 audit 或读表核对；某一项显示 0 就是真的没有。'
    }
}
