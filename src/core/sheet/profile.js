/**
 * profile.js —— 列画像、分组聚合（groupSummary）与格式读取（readFormat）
 *
 * 从 read.js 拆出（严格无环 DAG：profile.js → read.js → base.js）。
 */
import {
    BACKUP_PREFIX, BULK_CELL_LIMIT, ERR_RE, SPEC_SHEET, app, asArrayArg, attachBook, bookGuards, bookKey, bookLabel, books, boxAddr, cellAt, cellRef, codedError, colToNum, detectSheetStructure, headPreview, isBlankValue, mergeAreasOf, normAddr, numToCol, patchErrorCells, range, rangeBounds, readMatrix, roundSignificant, savedNote, sheet, sheetName, sheetNames, shrinkToUsed, splitBackups, truncTail, usedBounds, workbook
} from './base.js'
import {
    NUMERIC_TEXT_RE, detectHeaderRow, evalCondition, filterState, find, headerSanity, headerSpec, keyDupInfo, keyDupNote, normHeader, read, titleRowAhead, toNumberish, visibleRowFlags
} from './read.js'

export { toNumberish }

/** 画像最多扫多少行 / 列（超出按数据区收缩），以及频次榜长度。 */
const PROFILE_MAX_ROWS = 20000

const PROFILE_MAX_COLS = 60

const PROFILE_TOP_N = 20


export const round3 = (v) => (Number.isFinite(v) ? Math.round(v * 1000) / 1000 : v)


/**
 * 分组聚合：按一列分组，对若干列求 count / sum / avg / min / max。
 *
 * 为什么必须有：profile 只能对**单列**给频次。要「按学院算平均 GPA」时，
 * 模型只能给每个学院建临时表 → 筛选 → 再 profile（实测 20 次调用、
 * 5 张垃圾表、最后轮次耗尽）。这里一次调用出结果，且能直接给二维表喂 write_range。
 *
 * count = 组内行数（含空值行）；avg/sum 只算能转成数字的格子。
 *
 * @param {string} target 区域
 * @param {object} opt
 * @param {string|number} opt.groupBy 分组列（表头名 / 列字母 / 1 起的序号）
 * @param {Array} opt.aggs [{column, fn, digits, as}]
 * @param {string} [opt.sortBy] 排序字段（聚合别名 / key / rows）
 * @param {string} [opt.sortDir] asc|desc
 * @param {boolean} [opt.asTable] 返回可直接写入的二维数组
 * @param {boolean} [opt.header] 首行是否表头，默认 true
 */
/**
 * 把多个区域的读取结果拼成一张长表。
 *
 * 多表汇总（12 个部门表、12 个月份表）是真实办公里最常见的需求，而原来的
 * profile_range 只认一个地址。模型于是自己想办法：逐表 copy_range 到一张临时表、
 * 写 928 行 COUNTIF、再排序去重 —— 实测跑成 4 分 11 秒，其中 remove_duplicates
 * 还超时失败了。它要的只是「把这 10 张表的 F 列一起去重计数」。
 *
 * 列的对应关系按表头名匹配（不是按列号），所以即使某张表多了/少了一列，
 * 也不会把「学院」的数并进「专业」里。表头对不上的列按位置兜底，并在 notes 里说明。
 */
export function mergeRegions(addresses, opt = {}) {
    const rawHeader = opt.header
    const headerOn = rawHeader === false ? false : true
    const notes = []
    let baseHead = null
    let baseHeadNorm = []
    let cols = 0
    const rows = []
    const skipped = []

    addresses.forEach((rawAddr, k) => {
        let parsed
        try {
            parsed = range(rawAddr)
        } catch (e) {
            skipped.push(`${rawAddr}（${e.message}）`)
            return
        }
        const { ws, r, addr } = parsed
        let b = rangeBounds(r)
        const nb = shrinkToUsed(ws, b)
        if (nb) b = nb
        const mRaw = readMatrix(ws, r, b, 'value', b.rows)
        if (!mRaw.length) { skipped.push(`${addr}（空表）`); return }
        // 每源表独立过滤隐藏行（筛选态下 mergeRegions 以前未跳过隐藏行）
        let m = mRaw
        if (filterState(ws).on) {
            const flags = visibleRowFlags(ws, b)
            if (flags) {
                const kept = []
                for (let ri = 0; ri < mRaw.length; ri++) {
                    if (flags[ri] === false) continue
                    kept.push(mRaw[ri])
                }
                m = kept
                if (!m.length) { skipped.push(`${addr}（筛选后无可见行）`); return }
            }
        }

        // 每源独立解析表头行：支持 header:false / 1 / 2 / "auto" / "merge+2" / [2, 1] 异构表头
        let head = []
        let data = m
        if (headerOn) {
            const srcHdrOpt = Array.isArray(rawHeader) ? rawHeader[k] : rawHeader
            let rel = 1
            if (srcHdrOpt === 'auto' || String(srcHdrOpt).toLowerCase() === 'auto') {
                rel = titleRowAhead(m) ? 2 : headerSpec('auto', m, b).rel
            } else if (srcHdrOpt !== undefined && srcHdrOpt !== true && srcHdrOpt !== 1 && srcHdrOpt !== '1') {
                const numHdr = typeof srcHdrOpt === 'number' ? srcHdrOpt : (/^\d+$/.test(String(srcHdrOpt).trim()) ? Number(srcHdrOpt) : null)
                if (numHdr !== null && numHdr >= 2) {
                    if (b.row1 >= numHdr) {
                        // 传入地址已从第 numHdr 行起始（如 A2:N2005 + header:2），首行即真表头
                        rel = 1
                    } else if (titleRowAhead(m)) {
                        rel = Math.min(m.length, numHdr - b.row1 + 1)
                    } else if (b.row1 === 1 && baseHeadNorm.length &&
                        (m[0] || []).filter((c) => normHeader(c) && baseHeadNorm.includes(normHeader(c))).length >
                        (m[Math.min(m.length - 1, numHdr - 1)] || []).filter((c) => normHeader(c) && baseHeadNorm.includes(normHeader(c))).length) {
                        // 次表首行与主表存在同名表头列而第 numHdr 行无同名列，自动保护按第 1 行对齐
                        rel = 1
                        notes.push(`${addr} 首行与主表表头匹配，自动按第 1 行对齐（未跳行）`)
                    } else if (b.row1 === 1 && !headerSanity(m[0], m[1], b.cols) &&
                        m[numHdr - 1] && !!headerSanity(m[numHdr - 1], m[numHdr], b.cols)) {
                        // 多表混用 header:2 但本表首行已是有效表头（如外派表 A1:J421），自动保护不误跳过首行
                        rel = 1
                        notes.push(`${addr} 首行已是有效表头，自动按第 1 行对齐（未跳行）`)
                    } else {
                        rel = headerSpec(srcHdrOpt, m, b).rel
                    }
                } else {
                    rel = headerSpec(srcHdrOpt, m, b).rel
                }
            } else if (srcHdrOpt === undefined && titleRowAhead(m)) {
                // 未显式传 header 且本表首行是合并大标题时自动下移到第 2 行表头
                rel = 2
                notes.push(`${addr} 首行为标题行，已自动下移至第 ${b.row1 + 1} 行作表头`)
            }
            const hIdx = Math.max(0, Math.min(rel - 1, m.length - 1))
            head = m[hIdx] || []
            data = m.slice(hIdx + 1)
        }

        if (!baseHead) {
            baseHead = head.slice()
            baseHeadNorm = baseHead.map((h) => normHeader(h))
            cols = Math.max(b.cols, baseHead.length, ...data.map((row) => row.length))
        }

        /* 按规范化表头名对齐并集（异构列自动追加，不发生错列串值）；0 命中时才回退位置映射 */
        let colMap = null
        if (headerOn && baseHead && baseHead.length) {
            const headNorm = head.map((h) => normHeader(h))
            const same = headNorm.length === baseHeadNorm.length &&
                headNorm.every((hn, i) => hn === baseHeadNorm[i])
            if (!same) {
                const overlap = headNorm.filter((hn) => hn && baseHeadNorm.includes(hn)).length
                if (overlap > 0) {
                    colMap = []
                    for (let j = 0; j < head.length; j++) {
                        const hn = headNorm[j]
                        let dst = hn ? baseHeadNorm.indexOf(hn) : -1
                        if (dst < 0) {
                            // 异构源的新增列：追加到并集表头尾部
                            dst = baseHead.length
                            baseHead.push(head[j])
                            baseHeadNorm.push(hn)
                            cols = Math.max(cols, baseHead.length)
                        }
                        colMap.push(dst)
                    }
                    const missing = baseHead.filter((h, i) => i < baseHeadNorm.length && baseHeadNorm[i] && !headNorm.includes(baseHeadNorm[i]))
                        .map((h) => String(h ?? '').trim() || '（空）')
                    if (missing.length) {
                        notes.push(`${addr} 的表头与第 1 处不同，按列名对齐并集；该表缺少的列留空：${missing.slice(0, 5).join('、')}`)
                    } else {
                        notes.push(`${addr} 的列顺序与第 1 处不同，已按列名对齐`)
                    }
                } else {
                    notes.push(`${addr} 与第 1 处无同名列，按位置对齐`)
                }
            }
        }

        for (const row of data) {
            let out
            if (colMap) {
                out = new Array(cols).fill(null)
                for (let j = 0; j < colMap.length; j++) {
                    const dst = colMap[j]
                    if (dst !== undefined && dst >= 0) out[dst] = row[j] === undefined ? null : row[j]
                }
            } else {
                out = row.slice()
                while (out.length < cols) out.push(null)
            }
            rows.push(out)
        }
    })

    // 若后续异构表追加了新列，把前面已收进来的行补齐列宽
    if (cols > 0) {
        for (const r of rows) {
            while (r.length < cols) r.push(null)
        }
    }

    return {
        matrix: headerOn && baseHead ? [baseHead, ...rows] : rows,
        cols,
        notes,
        skipped,
        sources: addresses.length - skipped.length
    }
}


/**
 * 列被切在区域外时，给出「在哪、叫什么、地址改成什么」。
 *
 * 场景：地址 B1:G244，aggs 却引用 A 列的「序号」。
 * 原提示只列区域内的表头，看起来像列名写错，实际是地址少切了一列。
 *
 * @returns {{where:string, hint:string}|null} 不在区域外时返回 null
 */
export function outOfRangeColumn(ws, b, raw, hs) {
    try {
        const used = usedBounds(ws)
        if (!used) return null
        const headAbs = hs && hs.on ? b.row1 + hs.rel - 1 : b.row1
        const readHead = (c) => {
            try {
                const v = cellAt(ws, headAbs, c).Value2
                return String(v === null || v === undefined ? '' : v).trim()
            } catch { return '' }
        }
        let targetCol = /^[A-Za-z]{1,3}$/.test(raw) ? colToNum(raw.toUpperCase()) : null
        if (targetCol === null) {
            /*
             * 只在区域「紧邻」的列里找。
             *
             * 原来扫整个 UsedRange，结果区域右侧的分析块（J 列里也有「去向」）
             * 会被当成「被切掉的列」，提示用户把 address 扩到 J —— 那会把结果块
             * 一起卷进数据区，比原来的错误更糟。真正要救的场景只有两种：
             * 地址少写了左边几列（B1:G244 切掉了 A），或多写了右边一列。
             */
            const near = []
            for (let d = 1; d <= 3; d++) if (b.col1 - d >= used.col1) near.push(b.col1 - d)
            for (let d = 1; d <= 1; d++) if (b.col2 + d <= used.col2) near.push(b.col2 + d)
            for (const c of near) {
                if (readHead(c) === raw) { targetCol = c; break }
            }
        }
        if (targetCol === null || (targetCol >= b.col1 && targetCol <= b.col2)) return null
        const colLetter = numToCol(targetCol)
        const headText = readHead(targetCol) || '（该列表头为空）'
        const side = targetCol < b.col1 ? '左边' : '右边'
        const suggest = `${numToCol(Math.min(b.col1, targetCol))}${b.row1}:${numToCol(b.col2)}${b.row2}`
        return {
            where: `${colLetter} 列在区域${side}（表头「${headText}」），被地址从 ${numToCol(b.col1)} 列开始切掉了`,
            hint: `把 address 改成 ${suggest} 再试一次（这样 ${colLetter} 列才在区域内）；` +
                '或者改用区域里已有的列。不是列名写错，不用换别的列名试。'
        }
    } catch { return null }
}


export function groupSummary(target, opt = {}) {
    /*
     * address 允许传数组：多张同构表一次分组，不必先拼成一张长表。
     *
     * 实测痛点：10 张部门表求「去向分布」，模型只能逐表 copy_range 到临时表、
     * 写 928 行 COUNTIF、排序、再 remove_duplicates —— 4 分 11 秒，最后一步还超时。
     * 它真正需要的只是把这 10 张表的同一列放在一起数一遍。
     */
    const multi = Array.isArray(target) ? target.filter((x) => x !== null && x !== undefined && String(x).trim()) : null
    const headerOn = opt.header === undefined ? true : opt.header !== false
    let ws, r, addr, sn, b, matrix
    let merged = null
    /* 跨簿时要点明「这个结论来自哪本簿」——同名表在两本簿里很常见 */
    let bookName = ''
    if (multi && multi.length > 1) {
        merged = mergeRegions(multi, { header: opt.header })
        matrix = merged.matrix
        /* ws 只用于 exclude，合并模式下取第一处，语义上仍成立 */
        const first = range(multi[0])
        ws = first.ws
        r = first.r
        sn = ''
        addr = `${multi[0]} 等 ${multi.length} 处`
        b = { row1: 1, col1: 1, row2: matrix.length, col2: merged.cols, rows: matrix.length, cols: merged.cols }
    } else {
        const one = multi && multi.length === 1 ? multi[0] : target
        const parsed = range(one)
        ws = parsed.ws
        r = parsed.r
        addr = parsed.addr
        sn = parsed.sheetName
        bookName = parsed.book || ''
        b = rangeBounds(r)
        const nb = shrinkToUsed(ws, b)
        if (nb) b = nb
        matrix = readMatrix(ws, r, b, 'value', b.rows)
    }
    if (!matrix.length) {
        throw codedError('ENODATA', `分组聚合的区域是空的：${addr}`, {
            hint: '确认地址是否写错；空表无法分组。'
        })
    }
    /*
     * 「有行但全是空格」和「没有行」对模型是同一件事，但报错完全不同：
     * 空区域继续走下去会报「找不到列「状态」→ 表头是（无表头）」，
     * 看起来像列名写错，实际是这块根本没数据。这里先拦住。
     */
    if (!matrix.some((row) => (row || []).some((v) => !isBlankValue(v)))) {
        const used = `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
        throw codedError('ENODATA', `区域没有数据：${sn ? `${sn}!` : ''}${addr}` +
            (used !== addr ? `（按实际数据区收缩后只剩 ${used}）` : '') + '，整块都是空单元格', {
            hint: '先确认表名/地址是否正确；整块为空时无法分组。要看结构用 profile_range，不要用 groupBy。'
        })
    }
    const hs = (multi && multi.length > 1) ? { on: headerOn, rel: headerOn ? 1 : 0, abs: null, auto: false } : headerSpec(opt.header, matrix, b)
    const headRow = hs.on ? (matrix[hs.rel - 1] || []) : []
    const dataStart = hs.rel
    /*
     * 「表头行其实是数据行」的提示。
     *
     * 用户传 header:2 但地址从 A2 开始时，第 2 行是张三而不是表头 ——
     * 于是分组列找不到，报错只说「找不到列」，看不出是 header 数错了。
     * 表头行里过半是数字，基本就能确定它是一行数据（列名极少全是数字）。
     */
    let headerWarning = null
    if (hs.on && matrix[hs.rel]) {
        const cells = headRow.filter((v) => !isBlankValue(v))
        const numeric = cells.filter((v) => typeof v === 'number' ||
            (typeof v === 'string' && /^-?\d+(\.\d+)?%?$/.test(v.trim()))).length
        if (cells.length && numeric / cells.length >= 0.5 && (numeric >= 2 || numeric / cells.length > 0.5)) {
            headerWarning = `第 ${b.row1 + hs.rel - 1} 行看起来是数据行（${cells.length} 格里有 ${numeric} 格是数字）。` +
                `如果表头在上一行，把 header 改成 ${Math.max(1, hs.rel - 1)}，或把 address 往上扩一行（如 A1:…）。`
        }
    }

    /** 列名解析：表头名优先，其次列字母，最后 1 起的序号。 */
    const resolveCol = (spec, label) => {
        const raw = String(spec ?? '').trim()
        if (!raw) {
            throw codedError('EARGS', `${label} 未指定列`, {
                hint: '传表头名（如「学院」）、列字母（如 C）或序号（1 起的第几列）。'
            })
        }
        if (hs.on) {
            const hits = []
            const want = normHeader(raw)
            for (let i = 0; i < Math.min(b.cols, headRow.length); i++) {
                if (normHeader(headRow[i]) === want) hits.push(i)
            }
            /*
             * 同名多列不能静默取第一个。
             * 双层表头/合并表头里「人数」出现两次很常见，取第一个会把另一个
             * 列的数据算进同一个组 —— 结果看起来完全正常。
             */
            if (hits.length > 1) {
                throw codedError('EAMBIG', `表头「${raw}」在区域 ${addr} 里出现了 ${hits.length} 次`, {
                    hint: `分别在第 ${hits.map((i) => numToCol(b.col1 + i)).join('、')} 列。` +
                        '按列名无法唯一确定：改用列字母（如 C）或区域内序号（1 起的第几列）。'
                })
            }
            if (hits.length === 1) return hits[0]
        }
        const byNum = /^\d+$/.test(raw) ? Number(raw) - 1 : null
        if (byNum !== null && byNum >= 0 && byNum < b.cols) return byNum
        if (/^[A-Za-z]{1,3}$/.test(raw)) {
            const abs = colToNum(raw.toUpperCase())
            const rel = abs - b.col1
            if (rel >= 0 && rel < b.cols) return rel
        }
        /*
         * 列被切在区域外 —— 这是真机上最常见的一次性错误。
         *
         * 用户给的是 B1:G244（从 B 列开始），aggs 却引用 A 列的「序号」。
         * 原报错只说「找不到列」，并列出区域内的表头 —— 看起来像列名写错了，
         * 实际是地址少切了一列。模型于是去改列名，撞三次熔断。
         * 这里直接算出「那一列在区域左边/右边、叫什么、地址该改成什么」。
         */
        const outside = outOfRangeColumn(ws, b, raw, hs)
        if (outside) {
            throw codedError('ENOENT', `找不到列「${raw}」（${label}）—— ${outside.where}`, {
                hint: outside.hint
            })
        }
        let altHeaderHint = ''
        if (matrix.length >= 2) {
            let foundRow = -1
            const want = normHeader(raw)
            for (let ri = 0; ri < Math.min(6, matrix.length); ri++) {
                if (ri === hs.rel - 1) continue
                const rowCells = matrix[ri] || []
                if (rowCells.some((c) => normHeader(c) === want)) { foundRow = ri + 1; break }
            }
            if (foundRow > 0) {
                const absR = b.row1 + foundRow - 1
                const cands = (matrix[foundRow - 1] || []).filter((x) => !isBlankValue(x)).slice(0, 12).map((x) => String(x).trim()).join('、')
                altHeaderHint = `\n⚠ 疑似真表头在第 ${absR} 行（列名：${cands}），请传 header:${absR} 或调整地址起始行。`
            } else {
                const det = detectHeaderRow(matrix, 6)
                if (det && det.rel !== hs.rel) {
                    const absR = b.row1 + det.rel - 1
                    const cands = (matrix[det.rel - 1] || []).filter((x) => !isBlankValue(x)).slice(0, 12).map((x) => String(x).trim()).join('、')
                    altHeaderHint = `\n⚠ ${det.note}；真实候选列名：${cands}（请传 header:${absR}）。`
                }
            }
        }
        throw codedError('ENOENT', `找不到列「${raw}」（${label}）`, {
            hint: `区域 ${addr} 当前按第 ${b.row1 + hs.rel - 1} 行取到的表头是：${headRow.slice(0, 12).map((x) => String(x ?? '')).filter(Boolean).join('、') || '（无表头）'}` +
                '。可用表头名、列字母（A/B/C）或序号（1、2、3）。' +
                (raw.includes('[') ? '\n多列分组请传数组本身（groupBy:["课程","学期"]），不要序列化成字符串。' : '') +
                (headerWarning ? `\n⚠ ${headerWarning}` : '') +
                altHeaderHint
        })
    }

    /*
     * groupBy 支持数组：`['课程','学期']` 一次给出「每门课每学期」。
     *
     * 实测里模型为了做「行是课程、列是学期」的二维表，先用单列分组拿到课程、
     * 再单独画像学期、然后两次 8 步 batch 写 AVERAGEIFS、反复 recalculate 与
     * 回读，20 次调用都没算出来。多列分组让它在第 2 次调用就拿到全部组合。
     *
     * 但模型会把它序列化成字符串传（groupBy: '["课程","学期"]'）——
     * 和 write_range 的 value 是同一个毛病。能解析就用真数组，
     * 解析不了也要在报错里说清「别转字符串」。
     */
    opt = { ...opt, groupBy: asArrayArg(opt.groupBy), aggs: asArrayArg(opt.aggs) }
    const rawGroupKeys = Array.isArray(opt.groupBy) ? opt.groupBy : (opt.groupBy ? [opt.groupBy] : [])
    const allInOne = !rawGroupKeys.length || (rawGroupKeys.length === 1 && String(rawGroupKeys[0]).trim() === '__ALL__')
    if (allInOne && !(Array.isArray(opt.aggs) && opt.aggs.length) && !opt.where) {
        throw codedError('EARGS', 'groupBy 至少要指定一列（或传 aggs/where 做全表条件汇总）', { hint: '传表头名、列字母或序号；全表条件计数可传 aggs:[{column:"绩点",fn:"countif",op:">=",value:3.5}]。' })
    }
    const keyIdxs = allInOne ? [] : rawGroupKeys.map((k, i) => resolveCol(k, i === 0 ? 'groupBy' : `groupBy[${i}]`))
    /** 分组列的表头名（用于输出与 sortBy 容错） */
    const keyHeads = allInOne ? ['全部'] : keyIdxs.map((ki) => String(headRow[ki] ?? '').trim() || numToCol(b.col1 + ki))
    const keySpecs = allInOne ? ['全部'] : rawGroupKeys

    const WEIGHT_COL_RE = /(?:学分|权重|权值|人数|数量|份额|占比|系数|课时|credit|weight)/i
    const AGGS = {
        count: (nums, all) => all.length,
        counta: (nums, all) => all.filter((v) => !isBlankValue(v)).length,
        sum: (nums) => nums.reduce((a, v) => a + v, 0),
        avg: (nums) => (nums.length ? nums.reduce((a, v) => a + v, 0) / nums.length : null),
        min: (nums) => (nums.length ? Math.min(...nums) : null),
        max: (nums) => (nums.length ? Math.max(...nums) : null),
        countif: (nums, all, sp) => all.filter((v) => evalCondition(v, sp.op, sp.value)).length,
        sumif: (nums, all, sp) => all.filter((v) => evalCondition(v, sp.op, sp.value)).map(toNumberish).filter((x) => x !== null).reduce((a, v) => a + v, 0),
        avgif: (nums, all, sp) => {
            const matched = all.filter((v) => evalCondition(v, sp.op, sp.value)).map(toNumberish).filter((x) => x !== null)
            return matched.length ? matched.reduce((a, v) => a + v, 0) / matched.length : null
        },
        wavg: (nums, all, sp, weights) => {
            let numSum = 0
            let denSum = 0
            for (let j = 0; j < all.length; j++) {
                const v = toNumberish(all[j])
                const w = toNumberish(weights ? weights[j] : null)
                if (v !== null && w !== null) {
                    numSum += v * w
                    denSum += w
                }
            }
            return denSum !== 0 ? numSum / denSum : null
        }
    }

    const specs = (Array.isArray(opt.aggs) ? opt.aggs : []).map((a) => {
        const rawFn = String((a && a.fn) || 'count').toLowerCase()
        const fn = (rawFn === 'weighted_avg' || rawFn === 'weightedavg') ? 'wavg' : rawFn
        const rawCol = a && (a.column ?? a.col)
        const isStarCount = fn === 'count' && (rawCol === undefined || rawCol === null || String(rawCol).trim() === '' || String(rawCol).trim() === '*')
        const colIdx = isStarCount ? (keyIdxs.length ? keyIdxs[0] : 0) : resolveCol(rawCol, 'aggs.column')
        if (!AGGS[fn]) {
            throw codedError('EARGS', `不支持的聚合函数：${rawFn}`, {
                hint: '可用：count（行数）、counta（非空格数）、sum、avg（算术平均）、wavg（加权平均，需 weightColumn）、min、max、countif、sumif、avgif。'
            })
        }
        let weightColIdx = null
        let weightHead = null
        if (fn === 'wavg') {
            const wcRaw = a && (a.weightColumn ?? a.weightCol ?? a.weight)
            if (wcRaw === undefined || wcRaw === null || String(wcRaw).trim() === '') {
                const cands = headRow.slice(0, 12).map((x) => String(x ?? '').trim()).filter(Boolean).join('、')
                throw codedError('EARGS', 'wavg（加权平均）必须指定 weightColumn 权重列', {
                    hint: `示例：{ column: "${String(headRow[colIdx] ?? '值').trim()}", fn: "wavg", weightColumn: "学分" }。可用表头：${cands || '（无）'}。`
                })
            }
            weightColIdx = resolveCol(wcRaw, 'aggs.weightColumn')
            weightHead = String(headRow[weightColIdx] ?? '').trim() || numToCol(b.col1 + weightColIdx)
        }
        const isCond = fn === 'countif' || fn === 'sumif' || fn === 'avgif'
        const op = isCond ? String((a && a.op) || '=').trim() : null
        const value = isCond ? (a && a.value) : undefined
        const digits = Number.isFinite(a && a.digits) ? Math.max(0, Math.min(10, a.digits)) : null
        const headName = String(headRow[colIdx] ?? '').trim() || numToCol(b.col1 + colIdx)
        const condSuffix = isCond ? `(${op}${value !== undefined ? value : ''})` : ''
        const label = String((a && (a.as || a.name)) || '').trim() ||
            `${fn === 'count' ? '行数' : fn === 'counta' ? `${headName}非空` : fn === 'wavg' ? `加权平均${headName}` : fn === 'countif' ? `${headName}满足${condSuffix}数` : fn === 'sumif' ? `${headName}条件合计${condSuffix}` : fn === 'avgif' ? `${headName}条件均值${condSuffix}` : `${fn === 'avg' ? '平均' : fn === 'sum' ? '合计' : fn === 'min' ? '最小' : '最大'}${headName}`}`
        return { colIdx, fn, weightColIdx, weightHead, op, value, digits, label }
    })
    const usedArithAvg = specs.some((s) => s.fn === 'avg' || s.fn === 'avgif')
    const weightCandidates = headRow.slice(0, b.cols).map((h) => String(h ?? '').trim()).filter((h) => h && WEIGHT_COL_RE.test(h))
    const usedWeighted = specs.filter((s) => s.fn === 'wavg')
    if (!specs.length) {
        specs.push({ colIdx: allInOne ? 0 : keyIdxs[0], fn: 'count', digits: null, label: '行数' })
    }
    const whereRaw = Array.isArray(opt.where) ? opt.where : (opt.where && typeof opt.where === 'object' ? [opt.where] : [])
    const whereConds = whereRaw.map((c) => ({ colIdx: resolveCol(c.column ?? c.col, 'where.column'), op: c.op, value: c.value }))

    const excludedBoxes = []
    const excludeList = Array.isArray(opt.exclude)
        ? opt.exclude
        : String(opt.exclude || '').split(/[,，;；]/)
    for (const item of excludeList) {
        const text = String(item || '').trim()
        if (!text) continue
        const local = text.includes('!') ? text.split('!').pop() : text
        try { excludedBoxes.push(rangeBounds(ws.Range(normAddr(local)))) } catch { /* 无效地址忽略 */ }
    }

    const flags = (!merged && filterState(ws).on) ? visibleRowFlags(ws, b) : null
    const skipEmpty = opt.skipEmpty !== false
    const groups = new Map()
    let rows = 0
    let blankKeys = 0
    let skippedHidden = 0
    let skippedEmptyRows = 0
    let skippedByWhere = 0

    for (let i = dataStart; i < matrix.length; i++) {
        const absRow = b.row1 + i
        if (flags && flags[i] === false) { skippedHidden++; continue }
        const line = matrix[i] || []
        if (skipEmpty && line.every(isBlankValue)) { skippedEmptyRows++; continue }
        if (excludedBoxes.some((eb) => absRow >= eb.row1 && absRow <= eb.row2 &&
            b.col1 + (keyIdxs[0] || 0) >= eb.col1 && b.col1 + (keyIdxs[0] || 0) <= eb.col2)) continue
        if (whereConds.length && !whereConds.every((c) => evalCondition(line[c.colIdx], c.op, c.value))) {
            skippedByWhere++
            continue
        }

        const keyVals = allInOne ? ['全部'] : keyIdxs.map((ki) => {
            const v = line[ki]
            return isBlankValue(v) ? '（空）' : String(v).trim()
        })
        if (keyVals.some((v) => v === '（空）')) blankKeys++
        rows++

        const key = keyVals.join(' | ')
        let g = groups.get(key)
        if (!g) {
            g = { key, keys: keyVals, rows: 0, cells: specs.map(() => []), weights: specs.map(() => []) }
            groups.set(key, g)
        }
        g.rows++
        for (let k = 0; k < specs.length; k++) {
            const v = line[specs[k].colIdx]
            g.cells[k].push(v)
            if (specs[k].weightColIdx !== null && specs[k].weightColIdx !== undefined) {
                g.weights[k].push(line[specs[k].weightColIdx])
            }
        }
    }

    const round = (v, digits) => (digits === null || !Number.isFinite(v)
        ? v
        : Math.round(v * 10 ** digits) / 10 ** digits)

    const aggNulls = specs.map(() => 0)
    let list = [...groups.values()].map((g) => {
        const out = { key: g.key, ...(keyIdxs.length > 1 ? { keys: g.keys } : {}), rows: g.rows }
        for (let k = 0; k < specs.length; k++) {
            const sp = specs[k]
            const all = g.cells[k]
            const wts = g.weights[k]
            const nums = all.map(toNumberish).filter((x) => x !== null)
            let val = AGGS[sp.fn](nums, all, sp, wts)
            if ((sp.fn === 'avg' || sp.fn === 'wavg') && val === null) aggNulls[k]++
            if (typeof val === 'number') val = round(val, sp.digits)
            out[sp.label] = val
        }
        return out
    })

    if (opt.sortBy) {
        const raw = String(opt.sortBy).trim()
        const dir = String(opt.sortDir || 'desc').toLowerCase().startsWith('asc') ? 1 : -1
        /*
         * 排序字段的容错。
         *
         * 实测里模型写 sortBy:"GPA" —— 它以为分组结果的字段名就是原列名，
         * 实际字段叫 key。直接报「字段不存在」会白跑一轮，所以：
         *   分组列的任意写法（表头名 / key / keys）→ 一律排 key
         *   聚合字段按别名匹配，再退一步按「列名 + 默认别名」模糊匹配
         */
        const known = Object.keys(list[0] || { key: 0, rows: 0 })
        /*
         * 分组列有四种写法都可能被用来排序：表头名、列字母、序号、key。
         * 全部映射到同一个字段，否则「按学院排」会因为字段名对不上白跑一轮。
         */
        const keyAliases = new Set([
            ...keyHeads,
            ...keySpecs.map((x) => String(x).trim()),
            ...keyIdxs.map((ki) => numToCol(b.col1 + ki)),
            'key', 'keys', '分组'
        ])
        let key = raw
        if (keyAliases.has(raw) || keyAliases.has(raw.toUpperCase())) key = 'key'
        /*
         * 「行数」这类计数别名映射到 rows。
         *
         * 提示词里写着「没指定 as 时默认名是「行数」」，模型就真去写 sortBy:"行数" ——
         * 可一旦它同时传了 aggs，结果里的字段叫「人数」，于是报「字段不存在」，白跑一轮。
         * 计数这个概念的叫法太多（行数/条数/记录数/次数/count），统一认下来。
         */
        if (/^(行数|条数|记录数|次数|组内行数|count)$/i.test(raw) && 'rows' in (list[0] || {})) key = 'rows'
        if (!(key in (list[0] || {}))) {
            // 直接写函数名（sortBy:"avg"）时，取第一个用该函数的聚合
            const byFn = specs.find((sp) => sp.fn === raw.toLowerCase())
            if (byFn) key = byFn.label
        }
        if (!(key in (list[0] || {}))) {
            // 让 "GPA" 也能匹配到 "平均GPA" / "avgGPA" 这类默认别名
            const fuzzy = known.find((k) => k !== 'key' && k !== 'keys' && k !== 'rows' && k.includes(raw))
            if (fuzzy) key = fuzzy
        }
        if (!(key in (list[0] || {}))) {
            throw codedError('ENOENT', `排序字段「${raw}」不在结果里`, {
                hint: `可用字段：${known.join('、')}。分组列请写 key；聚合列用 as 指定的名字（没指定时是「平均GPA」「行数」这类默认名）。`
            })
        }
        list = list.slice().sort((a, c) => {
            const x = a[key]
            const y = c[key]
            if (typeof x === 'number' && typeof y === 'number') return (x - y) * dir
            return String(x ?? '').localeCompare(String(y ?? ''), 'zh') * dir
        })
    }

    const MAX_GROUPS = 200
    /*
     * topN：按主指标取前 N 组。
     *
     * 以前分组模式完全不认 topN —— 传了被忽略，回来的是插入顺序的前 200 组。
     * 模型问「人数最多的 5 个去向」，拿到 5 个随机组，判定工具没按它说的做，
     * 于是 sortBy、topN:8、拆成两半各算一次…… 一个本该一次调用的问题跑了 7 次。
     * 「前 N 个」必须真的按频次排，这是 topN 这个词的全部含义。
     */
    const totalGroups = list.length
    const topN = Number.isFinite(opt.topN) && opt.topN > 0 ? Math.floor(opt.topN) : 0
    if (topN && !opt.sortBy) {
        const metric = specs.length ? specs[0].label : 'rows'
        list = list.slice().sort((a, c) => Number(c[metric] ?? 0) - Number(a[metric] ?? 0))
    }
    /* 透视要用全量，不能让 topN 把方阵切残 */
    const listForPivot = list
    const truncatedByTopN = topN > 0 && totalGroups > topN
    if (truncatedByTopN) list = list.slice(0, topN)

    const truncatedGroups = list.length > MAX_GROUPS
    const shown = truncatedGroups ? list.slice(0, MAX_GROUPS) : list

    const table = [
        [...keyHeads, ...specs.map((s) => s.label)],
        ...shown.map((g) => [...(g.keys || [g.key]), ...specs.map((s) => g[s.label])])
    ]

    /*
     * 分组键的「同值异型」体检。
     *
     * 真机上 学院 列同时存在「文理学院／文化艺术学院」和「文理学院」，
     * 归一化后仍不同（是缩写），但全角/半角斜杠、全角空格、不间断空格这类
     * 差异是可以自动认出来的 —— 它们会让同一个专业被拆成两组，
     * 透视时更会多出一列、后面的值整体错位一格。
     * 这里只报告、不擅自合并（合并要用户确认），但会阻止输出透视表。
     */
    const normKeyText = (v) => {
        let s = String(v ?? '')
        /* 老 CEF 可能没有 normalize；退回 trim + 去空白，仍能抓到大部分写法差异 */
        try { s = s.normalize('NFKC') } catch { /* ignore */ }
        return s.replace(/[\s\u3000\u00a0]+/g, '').trim()
    }
    let keyVariants = null
    if (keyIdxs.length) {
        const byNorm = new Map()
        for (const g of listForPivot) {
            const vals = Array.isArray(g.keys) ? g.keys : [g.key]
            for (let k = 0; k < vals.length; k++) {
                const raw = String(vals[k] ?? '')
                const norm = normKeyText(raw)
                if (!norm) continue
                const set = byNorm.get(`${k}\u0001${norm}`) || new Set()
                set.add(raw)
                byNorm.set(`${k}\u0001${norm}`, set)
            }
        }
        const bad = []
        for (const [key, set] of byNorm) {
            if (set.size > 1) {
                const [k, norm] = key.split('\u0001')
                bad.push({
                    column: keyHeads[Number(k)] || keySpecs[Number(k)],
                    values: [...set].slice(0, 4),
                    normalized: norm
                })
            }
        }
        if (bad.length) {
            keyVariants = {
                count: bad.length,
                details: bad.slice(0, 6),
                note: `分组列里有 ${bad.length} 组「写法不同、归一化后相同」的值（全角/半角、空格差异）。` +
                    '它们会被当成不同分组，导致同一对象出现两行、透视表多出一列并整体错位。' +
                    '先用 replace_cells 统一写法，再重新分组。'
            }
        }
    }

    /*
     * 两级分组时，第二列的值如果挂在多个第一列下，通常不是「业务上真的跨学院」，
     * 而是学院名写法不统一（「商马学院」vs「工商管理学院／马克思主义学院」）。
     * 这正是用户看到的「同一专业同时出现在两个学院下」——
     * 透视前必须让他知道，否则方阵里同一列会出现两个非空格。
     */
    let keyConflicts = null
    if (keyIdxs.length >= 2) {
        const parents = new Map()
        for (const g of listForPivot) {
            const keys = Array.isArray(g.keys) ? g.keys : [g.key]
            const child = String(keys[1] ?? '')
            const parent = String(keys[0] ?? '')
            if (!child) continue
            const set = parents.get(child) || new Set()
            set.add(parent)
            parents.set(child, set)
        }
        const multi = [...parents.entries()].filter(([, set]) => set.size > 1)
        if (multi.length) {
            keyConflicts = {
                count: multi.length,
                details: multi.slice(0, 6).map(([child, set]) => ({
                    value: child, under: [...set].slice(0, 4)
                })),
                note: `有 ${multi.length} 个「${keyHeads[1] || keySpecs[1]}」同时挂在多个「${keyHeads[0] || keySpecs[0]}」下。` +
                    '如果不是业务上真的跨学院/跨部门，就是上级列写法不统一 —— 先统一再分组，否则同一对象会被拆成两行。'
            }
        }
    }

    /*
     * 两列分组时顺手给一份透视表。
     *
     * 「行是课程、列是学期」这类需求本质是二维分组，但用户最终要的是一张表。
     * 让模型自己把 10 行长表转成 5×3 的方阵，它会去写 AVERAGEIFS、反复重算 ——
     * 实测 20 次调用都没算出来。这里直接给成品，空位用 null（写进表就是空格）。
     *
     * ⚠ 多区域合并时默认不给透视表。
     *
     * 21 张表拼出来的列名只要差一个空格/全角字符，透视就会多一列，
     * 从那一列起所有数值整体错位一格 —— 用户实测「338 落在会计列」。
     * 错位的方阵比没有危险得多：它看着像成品，会被直接写进表。
     * 所以合并模式下要显式传 pivot:true，且归一化有冲突时直接拒绝输出。
     */
    let pivot = null
    let pivotSkipped = null
    if (keyIdxs.length === 2 && listForPivot.length) {
        const wantPivot = opt.pivot === true
        const autoOk = !merged && opt.pivot !== false
        if (!wantPivot && !autoOk) {
            pivotSkipped = {
                reason: 'merged',
                note: '多区域合并后不给透视表：列名有一处差异就会整体错位一格，' +
                    '而错位方阵会被直接写进表。用返回的 table（长表）做数据源；' +
                    '确实需要方阵时传 pivot:true，并先在源表统一列名写法。'
            }
        } else if (keyVariants) {
            pivotSkipped = {
                reason: 'keyVariants',
                note: `分组列存在 ${keyVariants.count} 组同值异型写法，透视会多出列、整体错位，已拒绝输出。` +
                    '先统一写法（看 keyVariants.details），再传 pivot:true 重试。'
            }
        } else {
            const valueLabel = specs[0].label
            const rowKeys = [...new Set(listForPivot.map((g) => g.keys[0]))]
            const colKeys = [...new Set(listForPivot.map((g) => g.keys[1]))]
            const cell = new Map(listForPivot.map((g) => [`${g.keys[0]}\u0001${g.keys[1]}`, g[valueLabel]]))
            const table2d = [
                [keyHeads[0], ...colKeys],
                ...rowKeys.map((r) => [r, ...colKeys.map((c) => {
                    const v = cell.get(`${r}\u0001${c}`)
                    return v === undefined ? null : v
                })])
            ]
            /*
             * 自检：只允许「行数×列数」个格子，且非空格数不能超过分组数。
             * 越界说明键里混进了重复写法 —— 宁可报错，也不给一张会错位的表。
             */
            const filled = table2d.slice(1).reduce((s, row) => s + row.slice(1).filter((v) => v !== null).length, 0)
            if (filled !== listForPivot.length) {
                pivotSkipped = {
                    reason: 'selfCheckFailed',
                    note: `透视自检未通过（方阵非空格 ${filled} 个，分组 ${listForPivot.length} 个），已拒绝输出；请用 table。`
                }
            } else {
                pivot = {
                    rowHeader: keyHeads[0],
                    colHeader: keyHeads[1],
                    value: valueLabel,
                    table: table2d,
                    pivotNote: `按「${keyHeads[0]}×${keyHeads[1]}」透视，值是 ${valueLabel}；table 可直接写入（空位为 null）。`
                }
            }
        }
    }

    return {
        ...(bookName ? { book: bookName } : {}),
        sheet: sn,
        address: addr,
        ...(merged ? {
            mergedFrom: merged.sources,
            mergedNote: `已把 ${merged.sources} 处区域按列名拼成一张长表再分组，共 ${rows} 行数据。`,
            ...(merged.notes.length ? { mergedWarnings: merged.notes } : {}),
            ...(merged.skipped.length ? { mergedSkipped: merged.skipped } : {})
        } : {}),
        groupBy: keyHeads.length > 1 ? keyHeads : keyHeads[0],
        headerRow: hs.on ? (b.row1 + hs.rel - 1) : null,
        ...(hs.on ? { headerRel: hs.rel, headerMode: hs.interpreted || (hs.auto ? 'auto' : 'first') } : {}),
        ...(headerWarning ? { headerWarning } : {}),
        ...(hs.auto ? { headerAuto: hs.note } : {}),
        ...(hs.note && !hs.auto ? { headerNote: hs.note } : {}),
        /* 组数报「一共有几组」，而不是「返回了几组」—— 后者会让模型以为数据就这么点 */
        groupCount: totalGroups,
        ...(truncatedByTopN ? {
            topN,
            returnedGroups: list.length,
            topNNote: `共 ${totalGroups} 组，按${specs.length ? specs[0].label : '行数'}从大到小只返回前 ${topN} 组。`
        } : {}),
        groups: shown,
        coverage: {
            rows,
            ...(whereConds.length ? { whereApplied: true, skippedByWhere } : {}),
            ...(skippedEmptyRows ? { skippedEmptyRows, emptyRowsNote: `已自动跳过 ${skippedEmptyRows} 行全空行；如需计入空行请传 skipEmpty:false。` } : {}),
            ...(usedArithAvg ? { avgBasis: 'arithmetic_mean' } : {}),
            ...(blankKeys ? { blankKeys, blankNote: `${blankKeys} 行的分组列为空，已归入「（空）」` } : {}),
            ...(skippedHidden ? { skippedHidden } : {}),
            ...(aggNulls.some((n) => n) ? { aggsWithoutNumbers: specs.filter((_, k) => aggNulls[k]).map((s) => s.label) } : {})
        },
        ...(whereConds.length ? { whereApplied: true, where: whereRaw, skippedByWhere } : {}),
        ...(specs.some((s) => s.fn === 'count') ? { countNote: 'count 统计的是非全空数据行数（若该列存在空格会被计入）；仅计某列非空值请改用 fn:"counta"。' } : {}),
        ...(usedArithAvg ? {
            avgNote: weightCandidates.length
                ? `⚠ 本次 avg 为等权算术平均（非加权平均）；检测到潜在权重列「${weightCandidates.join('、')}」，若需加权口径请改用 fn:"wavg" 并传 weightColumn:"${weightCandidates[0]}"。`
                : 'avg 为等权算术平均（非加权平均）；如需加权平均请改用 fn:"wavg" 并传 weightColumn。'
        } : {}),
        ...(usedWeighted.length ? {
            weightBasis: usedWeighted.map((s) => `${s.label}=加权(${s.weightHead})`)
        } : {}),
        /*
         * 默认给 table（首行表头），因为它可以直接当 write_range 的 value ——
         * 分组聚合的用途就是「算完写出去」，再让模型自己拼二维数组只会多一轮。
         * 需要逐组读字段时传 asTable:false，换回 groups。
         */
        ...(keyVariants ? { keyVariants } : {}),
        ...(keyConflicts ? { keyConflicts } : {}),
        ...(pivot ? { pivot } : {}),
        ...(pivotSkipped ? { pivotSkipped } : {}),
        ...(opt.asTable === false ? { groups: shown } : {
            table,
            /*
             * 模型拿到 table 后经常还要「再加工」：改写成 COUNTIF/AVERAGEIF 公式、
             * 或者加一行合计。用户没要求就别加 —— 这里把「下一步是什么」写明。
             */
            tableNote: 'table 已基于全量数据算完，可直接作为 write_range 的 value 写入（首行是表头），无需再逐表 read_range 核验。' +
                '用户没要求「随源表自动更新」时就直接写这些值，不要改写成公式；' +
                '也不要自行加合计行 —— 需要会在需求里说。'
        }),
        ...(truncatedGroups ? { truncated: true, shownGroups: MAX_GROUPS, note: `分组过多，只列前 ${MAX_GROUPS} 个；建议先缩小区域或加筛选。` } : {})
    }
}


/**
 * 区域画像：逐列给出非空/空值数、去重值频次、数值列的 min/max/avg。
 *
 * @param {string} target 区域；留空=整张已用区域
 * @param {object} [opt]
 * @param {number} [opt.topN] 频次榜长度，默认 20（去重值 ≤ 50 时全给）
 */
export function profile(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    const total = rangeBounds(r)

    /*
     * 排除区域：表右侧常驻一块「旁注小统计」，它会让 UsedRange 一路长到 Q 列，
     * 于是 M、Q 这类占位列也会被采样，样本里混进 "380"、"4986" 这种数字，
     * 看起来像列里真有这些值。exclude 接受地址数组（同表），命中的格子
     * 在统计时整格跳过，并在回报里给出实际跳过的格数。
     */
    const excludeBoxes = []
    const excludeList = Array.isArray(opt.exclude)
        ? opt.exclude
        : String(opt.exclude || '').split(/[,，;；]/)
    for (const item of excludeList) {
        const text = String(item || '').trim()
        if (!text) continue
        // 只支持同表：跨表排除容易误伤，且调用方本来就该传本表地址
        const local = text.includes('!') ? text.split('!').pop() : text
        try {
            const er = ws.Range(normAddr(local))
            excludeBoxes.push(rangeBounds(er))
        } catch { /* 地址非法就忽略，不让一个坏参数毁掉整个统计 */ }
    }
    const excluded = (row, col) => excludeBoxes.some((eb) =>
        row >= eb.row1 && row <= eb.row2 && col >= eb.col1 && col <= eb.col2)

    // 整列/整行先收缩到实际数据区
    let b = total
    if (b.rows > PROFILE_MAX_ROWS || b.cols > PROFILE_MAX_COLS) {
        const used = usedBounds(ws)
        b = {
            ...b,
            row2: Math.min(b.row2, Math.max(used.row2, b.row1)),
            col2: Math.min(b.col2, Math.max(used.col2, b.col1))
        }
        b.rows = b.row2 - b.row1 + 1
        b.cols = b.col2 - b.col1 + 1
    }

    /*
     * 表头口径必须统一：以前 distinct 把「年份」算进去、numeric 又排掉表头，
     * 同一份输出里两套标准，模型没法判断这列到底有几个值。
     * 现在统一「header 默认 true → 首行整行排除」并回报 headerRow。
     *
     * header 支持数字与 "auto"：汇总表第 1 行常是合并标题，真表头在第 2 行，
     * 布尔表达不了「第 2 行」，只能给数字。
     */
    let hs
    /* 表头行判定要用到前几行；header 显式给了就不读 */
    let headMatrix = null
    const needScan = opt.header === 'auto' || opt.header === undefined || opt.header === null || opt.header === true
    if (needScan && b.rows > 2) {
        const scan = Math.min(b.rows, 6)
        const box = { ...b, row2: b.row1 + scan - 1, rows: scan }
        try {
            headMatrix = readMatrix(
                ws, ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(box.row2, b.col2)}`),
                box, 'value', scan
            )
        } catch { headMatrix = null }
    }
    let titleSkipped = false
    if (opt.header === 'auto') {
        hs = headerSpec('auto', headMatrix, b)
    } else {
        hs = headerSpec(opt.header, null, b)
        /*
         * 默认 header:true 且首行是合并大标题 → 把表头下移一行。
         * 只动「本来就是错的口径」：首行 1 格、次行 ≥3 格且多为文字。
         * 用户显式写 header:1 时不动 —— 那是他的判断，不是我们该改的。
         */
        const isDefault = opt.header === undefined || opt.header === null || opt.header === true
        if (isDefault && hs.on && hs.rel === 1 && titleRowAhead(headMatrix, b.cols)) {
            hs = { ...hs, rel: 2, abs: b.row1 + 1, auto: true, note: '首行是合并大标题，表头按第 2 行处理' }
            titleSkipped = true
        }
    }
    const headerRowNum = (hs.on && b.rows > 1) ? hs.abs : null
    const dataRow1 = hs.on ? b.row1 + hs.rel : b.row1
    /*
     * 列名。
     *
     * profile 以前只回 A/B/C 这种列字母：想知道「哪一列是签约率」还得
     * 先 read 一遍表头，或者靠猜。表头行已经定位好了（hs.abs），
     * 顺手读一行就能把名字带上 —— 这一行是整次统计里最便宜的调用。
     */
    let headCells = null
    if (hs.on && b.rows > 1) {
        try {
            const hb = { row1: hs.abs, col1: b.col1, row2: hs.abs, col2: b.col2, rows: 1, cols: b.cols }
            headCells = (readMatrix(ws, ws.Range(boxAddr(hb)), hb, 'value', 1)[0] || [])
        } catch { headCells = null }
    }
    const dataRowCount = Math.max(0, b.rows - (hs.on ? hs.rel : 0))

    /*
     * 筛选状态下必须只统计可见行。
     *
     * profile 的结论会被模型直接拿去下判断：屏幕筛出 90 分以上，
     * 统计却把隐藏的 75 分算进 min/avg —— 结论和视图对不上，还不报错。
     * flags 为 null（读不到可见性）时不假装知道：照常统计但明确警告。
     */
    const filter = filterState(ws)
    const flags = filter.on ? visibleRowFlags(ws, b) : null
    const flagBase = dataRow1 - b.row1
    let hiddenRows = 0
    if (flags) {
        for (let i = 0; i < dataRowCount; i++) {
            if (flags[flagBase + i] === false) hiddenRows++
        }
    }
    /** 隐藏行里被跳过的非空格数（让「为什么样本变少了」有据可查） */
    let skippedHidden = 0
    const hidden = (i) => !!(flags && flags[flagBase + i] === false)

    const rows = Math.min(dataRowCount, PROFILE_MAX_ROWS)
    const cols = Math.min(b.cols, PROFILE_MAX_COLS)
    const topN = Number.isFinite(opt.topN) && opt.topN > 0 ? Math.floor(opt.topN) : PROFILE_TOP_N
    const columns = []
    const emptyCols = []

    for (let j = 0; j < cols; j++) {
        const colNum = b.col1 + j
        const colLetter = numToCol(colNum)
        const colRange = ws.Range(`${cellRef(dataRow1, colNum)}:${cellRef(dataRow1 + rows - 1, colNum)}`)
        // 按列整块读：5000 行 × 1 列在一次跨进程调用里拿回来，
        // 比整块读 5 列再回落逐格快一个数量级（BULK_CELL_LIMIT 会拦掉超大整块）
        const vals = readMatrix(
            ws, colRange,
            { row1: dataRow1, col1: colNum, row2: dataRow1 + rows - 1, col2: colNum, rows, cols: 1 },
            'value', rows
        )

        const counts = new Map()
        /** 同名不同型：3.97（数值）和 "3.97"（文本）合并后必须标出来。 */
        const types = new Map()
        let filled = 0
        let blanks = 0
        let first = null
        let numCount = 0
        let sum = 0
        let min = null
        let max = null
        /** 被 exclude 跳过的格子数（非空才算） */
        let skipped = 0
        /** 文本型数字：值看着是数，类型却是文本 */
        let numericText = 0
        const numericTextSamples = []

        for (let i = 0; i < vals.length; i++) {
            const v = vals[i] ? vals[i][0] : null
            if (isBlankValue(v)) { blanks++; continue }
            if (hidden(i)) { skippedHidden++; continue }
            if (excluded(dataRow1 + i, colNum)) { skipped++; continue }
            filled++
            if (first === null) first = v
            if (typeof v === 'string' && NUMERIC_TEXT_RE.test(v.trim())) {
                numericText++
                if (numericTextSamples.length < 3) numericTextSamples.push(v.trim())
            }
            const key = typeof v === 'number' ? String(round3(v)) : String(v).trim()
            counts.set(key, (counts.get(key) || 0) + 1)
            const t = typeof v === 'number' ? 'n' : 's'
            const prevTypes = types.get(key) || ''
            if (!prevTypes.includes(t)) types.set(key, prevTypes + t)
            if (typeof v === 'number' && Number.isFinite(v)) {
                numCount++
                sum += v
                if (min === null || v < min) min = v
                if (max === null || v > max) max = v
            }
        }

        if (!filled) {
            emptyCols.push(colLetter)
            continue
        }

        const sorted = [...counts.entries()].sort((a, c) => c[1] - a[1])
        /* 列名先取出来：下面的重复判定要用它，info 里也还要放一次 */
        const headName = headCells && !isBlankValue(headCells[j])
            ? String(headCells[j]).trim().slice(0, 40)
            : null
        const keyDup = keyDupInfo(headName, filled, counts.size)
        const info = {
            col: colLetter,
            /* 恒定给 name 键：null=空列名/无表头，缺键会让消费方把「无表头」当成「工具没实现」 */
            name: headName,
            first: first === null ? null : String(first).slice(0, 40),
            filled,
            blanks,
            distinct: counts.size,
            ...(keyDup ? {
                keyRows: keyDup.rows,
                keyDistinct: keyDup.distinct,
                duplicateRows: keyDup.duplicateRows,
                duplicateNote: keyDupNote(headName, keyDup)
            } : {}),
            ...(skipped ? { excludedCells: skipped } : {}),
            ...(numericText ? {
                numericText,
                numericTextSamples,
                numericTextNote: '这些格是文本型数字，min/max 只统计了真正的数值格；按数值比较它们会出错'
            } : {})
        }

        // 同值异型：3.97（数值）与 "3.97"（文本）会被合并成一条，
        // 不标出来用户就以为这列是干净的
        const mixedKeys = [...types.entries()]
            .filter(([, t]) => t.includes('n') && t.includes('s'))
            .map(([k]) => k)
        if (mixedKeys.length) {
            info.typeMixed = true
            info.mixedValues = mixedKeys.slice(0, 3)
        }

        // 频次榜只在有参考价值时给：
        // 去重值很少（分类列）→ 全列；否则只列「出现次数 > 1」的（重复才有意义）；
        // 像「序号」这种 5000 行 5000 个不同值、每个只出现 1 次的，给了也是噪音，
        // 换成 3 个样本值 + 一句说明，省下来的 token 留给真正的统计结果。
        if (counts.size <= 60) {
            // topN 必须严格生效：并列值单独用 tieOverflow 说明，
            // 而不是「传 topN:1 却回了 3 条」
            const top = sorted.slice(0, topN)
            info.top = top.map(([k, n]) => [k.slice(0, 40), n])
            info.listed = top.length
            if (top.length < counts.size) {
                // 以前只靠一句 note，字段里看不出「这里被砍过」。
                // 90 个去重值给 21 个时，模型会以为这列只有 21 种取值。
                info.valuesTruncated = true
                info.omittedValues = counts.size - top.length
                info.note = `去重 ${counts.size} 个，只列了前 ${top.length} 个；flag: valuesTruncated=true`
            }
            const cutCount = top.length ? top[top.length - 1][1] : 0
            const overflow = sorted.slice(topN).filter(([, n]) => n === cutCount).length
            if (overflow) info.tieOverflow = overflow
        } else {
            const repeated = sorted.filter(([, n]) => n > 1).slice(0, topN)
            if (repeated.length) {
                info.top = repeated.map(([k, n]) => [k.slice(0, 40), n])
                info.listed = repeated.length
                info.valuesTruncated = true
                info.omittedValues = counts.size - repeated.length
                info.note = `去重 ${counts.size} 个，仅列出现次数 > 1 的前 ${repeated.length} 个；flag: valuesTruncated=true`
            } else {
                info.sample = [...counts.keys()].slice(0, 3).map((k) => k.slice(0, 40))
                info.listed = info.sample.length
                info.valuesTruncated = true
                info.omittedValues = counts.size - info.sample.length
                info.note = `去重 ${counts.size} 个，无重复值；sample 为前 3 个；flag: valuesTruncated=true`
            }
        }

        if (numCount) {
            info.numeric = {
                count: numCount,
                min: round3(min),
                max: round3(max),
                avg: round3(sum / numCount)
            }
        }
        columns.push(info)
    }

    /*
     * profile 也要喊「表头可能取错了」。
     *
     * 它是唯一一个完全不报警的工具：header 指到空行时 names 全 null、
     * 真表头行还被当成数据算进 filled/distinct —— 输出看起来完全正常。
     * 与 audit 用同一个 headerSanity，口径才一致。
     */
    let profileHeaderWarn = null
    let duplicateHeaders = null
    if (hs.on) {
        const firstData = (() => {
            try {
                const db = { row1: dataRow1, col1: b.col1, row2: dataRow1, col2: b.col2, rows: 1, cols: b.cols }
                return (readMatrix(ws, ws.Range(boxAddr(db)), db, 'value', 1)[0] || [])
            } catch { return [] }
        })()
        profileHeaderWarn = headCells
            ? headerSanity(headCells, firstData, b.cols)
            : `表头行（第 ${hs.abs} 行）读不到内容，列名只能给列字母`
        if (headCells) {
            const seen = new Map()
            for (let i = 0; i < Math.min(b.cols, headCells.length); i++) {
                const n2 = String(headCells[i] ?? '').trim()
                if (!n2) continue
                seen.set(n2, [...(seen.get(n2) || []), numToCol(b.col1 + i)])
            }
            const dups = [...seen.entries()].filter(([, cols2]) => cols2.length > 1)
            if (dups.length) duplicateHeaders = dups.map(([n2, cols2]) => ({ name: n2, columns: cols2 }))
        }
    }

    return {
        sheet: sn,
        address: addr,
        rows,
        cols,
        totalRows: total.rows,
        // 两种截断要分开说：行被截（只扫了前 N 行）和值被截（频次榜只给前 N 个）
        truncated: total.rows > rows + (hs.on ? hs.rel : 0),
        ...(total.rows > rows + (hs.on ? hs.rel : 0)
            ? {
                rowsTruncated: true,
                rowLimit: rows,
                rowsNote: `只统计了前 ${rows} 行（共 ${total.rows} 行），结论不能当成全表结论`
            }
            : {}),
        headerRow: headerRowNum,
        ...(titleSkipped ? {
            titleRowSkipped: true,
            titleRowNote: `第 1 行是合并大标题，已把第 ${b.row1 + 1} 行当表头，统计从第 ${b.row1 + 2} 行起；` +
                '要按第 1 行当表头请显式传 header:1。'
        } : {}),
        ...(hs.on ? { headerOk: !profileHeaderWarn } : {}),
        ...(profileHeaderWarn ? { headerWarning: profileHeaderWarn } : {}),
        ...(duplicateHeaders ? {
            duplicateHeaders,
            duplicateHeaderNote: '同名多列：按列名分组/体检会报 EAMBIG；请用列字母。'
        } : {}),
        ...(hs.auto ? { headerAuto: hs.note } : {}),
        ...(hs.note && !hs.auto ? { headerNote: hs.note } : {}),
        columns,
        /* 筛选状态单独一块：看不见这个，统计结论会被误当成全表结论 */
        ...(filter.on
            ? {
                filter: {
                    active: true,
                    ...(filter.criteria.length ? { criteria: filter.criteria } : {}),
                    ...(flags
                        ? { hiddenRows, visibleRows: dataRowCount - hiddenRows }
                        : { hiddenRows: null, visibilityUnknown: true }),
                    ...(skippedHidden ? { skippedHiddenCells: skippedHidden } : {})
                },
                ...(flags
                    ? {
                        visibilityNote: hiddenRows
                            ? `本区域有 ${hiddenRows} 行被筛选隐藏，统计只算了 ${dataRowCount - hiddenRows} 行可见数据；要全量统计请先清除筛选（set_filter on:false）`
                            : '筛选已开启，但当前没有行被隐藏，统计覆盖全部数据'
                    }
                    : {
                        visibilityWarning: '筛选处于开启状态，但读不到每行的可见性；本次统计**可能包含隐藏行**，结论不可当作可见数据的统计'
                    })
            }
            : {}),
        ...(excludeBoxes.length
            ? { excluded: excludeBoxes.map((eb) => boxAddr(eb)), excludedNote: '这些区域已整格跳过，不参与任何列的统计' }
            : {}),
        ...(emptyCols.length ? { emptyCols } : {})
    }
}


/** 版式：合并区、数字格式、列宽、条件格式、冻结。 */
export function readFormat(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(attachBook(target, opt.book))
    let b = rangeBounds(r)
    if (b.rows > 200 || b.cols > 60) {
        const nb = shrinkToUsed(ws, b)
        if (nb) b = { ...nb, rows: nb.row2 - nb.row1 + 1, cols: nb.col2 - nb.col1 + 1 }
    }

    const unavailable = []
    const mergeInfo = mergeAreasOf(ws, b)
    const merges = mergeInfo.areas
    const mergeSource = !mergeInfo.known ? 'none' : (merges.length ? 'sheetIndex' : 'range')
    /*
     * 「读不到」和「没有合并」必须分开。
     * 以前读不到时返回 mergeCount:0 —— 20 列的大标题看起来就是「没合并」，
     * 于是「先确认 merges 再动」这句提醒反而引导人去信一个错结论。
     */
    if (!mergeInfo.known) unavailable.push('merges（当前版本没有 MergeArea，也读不到工作表合并索引）')

    const numberFormats = []
    const seenFmt = new Set()
    /*
     * 采样行：首行、首个数据行、中点、末行。
     *
     * 以前只抽前两行 —— 表头在第 3 行、数据从第 4 行开始的表，
     * 永远只会读到 General，然后断言「这表没设格式」，
     * 而 C4:C20 明明是 #,##0.00。多点采样才能看见数据区的真实格式。
     */
    const mid = b.row1 + Math.floor((b.rows - 1) / 2)
    const sampleRows = [...new Set([b.row1, Math.min(b.row1 + 1, b.row2), mid, b.row2])]
        .filter((x) => x >= b.row1 && x <= b.row2)
    const fmtCols = Math.min(b.col2, b.col1 + 39)
    for (let c = b.col1; c <= fmtCols; c++) {
        for (const row of sampleRows) {
            try {
                const s = String(ws.Range(cellRef(row, c)).NumberFormat ?? 'General')
                const key = `${numToCol(c)}|${s}`
                if (seenFmt.has(key)) continue
                seenFmt.add(key)
                numberFormats.push({ column: numToCol(c), row, format: s, ...(s === 'General' ? {} : { custom: true }) })
            } catch { /* ignore */ }
        }
    }

    const widths = []
    for (let c = b.col1; c <= Math.min(b.col2, b.col1 + 40); c++) {
        try {
            const w = ws.Columns.Item(c).ColumnWidth
            if (w !== undefined && w !== null) widths.push({ column: numToCol(c), width: Number(w) })
        } catch { /* 假对象/旧版本没有 Columns.Item */ }
    }
    /* 空数组有两种含义：都没设过、或者根本读不到。必须分开说。 */
    if (!widths.length) unavailable.push('columnWidths（当前版本读不到 Columns.Item）')

    let condFormats = null
    try {
        const fc = r.FormatConditions
        const rawCount = Number(fc.Count)
        /* 假对象没有 Count，但有 _rules —— 读得到就说，读不到才进 unavailable */
        const n = Number.isFinite(rawCount) ? rawCount
            : (Array.isArray(fc._rules) ? fc._rules.length : NaN)
        if (Number.isFinite(n) && n > 0) {
            const rules = []
            for (let i = 1; i <= Math.min(n, 10); i++) {
                try {
                    const it = typeof fc.Item === 'function' ? fc.Item(i) : fc._rules[i - 1]
                    if (!it) continue
                    /* 真机是 Type/Formula1（大写），某些实现是小写，两种都认 */
                    const t = it.Type !== undefined ? it.Type : it.type
                    const f1 = it.Formula1 !== undefined ? it.Formula1 : it.formula1
                    const f2 = it.Formula2 !== undefined ? it.Formula2 : it.formula2
                    rules.push({
                        type: t === undefined ? null : Number(t),
                        operator: Number(it.Operator !== undefined ? it.Operator : it.operator),
                        formula1: f1 === undefined ? null : String(f1),
                        formula2: f2 === undefined ? null : String(f2)
                    })
                } catch { /* ignore */ }
            }
            condFormats = { count: n, rules }
        }
    } catch { condFormats = null }
    if (condFormats === null) {
        try {
            const fc = r.FormatConditions
            /* 能读到 Count 或规则数组就说明「读得到，只是没有规则」 */
            const readable = fc && (fc.Count !== undefined || Array.isArray(fc._rules))
            if (!readable) unavailable.push('conditionalFormats（当前版本读不到格式条件）')
        } catch { unavailable.push('conditionalFormats（当前版本读不到格式条件）') }
    }

    let frozen = null
    try {
        const win = ws.Parent && ws.Parent.Windows ? ws.Parent.Windows(1) : null
        if (win) frozen = { rows: Number(win.SplitRow) || 0, cols: Number(win.SplitColumn) || 0 }
    } catch { frozen = null }

    return {
        ...(book ? { book } : {}), sheet: sn, address: addr, rows: b.rows, cols: b.cols,
        ...(mergeInfo.known
            ? { merges: merges.slice(0, 20), mergeCount: merges.length, mergeStatus: 'known' }
            : {
                merges: null, mergeCount: null, mergeStatus: 'unknown',
                mergesNote: '读不到合并区：null 是「未知」，不是「没有合并」。' +
                    '要确认请换支持 MergeArea 的版本，或看工作表里的合并按钮状态。'
            }),
        mergeSource,
        numberFormats: numberFormats.slice(0, 40),
        numberFormatSample: { rows: sampleRows, columns: `${numToCol(b.col1)}:${numToCol(fmtCols)}` },
        columnWidths: widths,
        ...(condFormats ? { conditionalFormats: condFormats } : {
            conditionalFormatsNote: '只查了请求的整块区域；写在更小范围（如 C5:C20）上的规则可能不在这里。' +
                '要确认子区域规则，单独 read_format 那个子区域。'
        }),
        ...(frozen ? { frozen } : {}),
        ...(unavailable.length ? {
            unavailable,
            unavailableNote: `以下项在当前版本读不到（不代表没设置）：${unavailable.join('、')}。`
        } : {}),
        note: '版式只读不改。合并区存在时，直接往合并区中间写会报错或只写进左上角 —— 先确认 merges 再动。' +
            (mergeSource === 'sheetIndex' ? '（合并区来自工作表索引，当前版本无 MergeArea。）' : '')
    }
}
