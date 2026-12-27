/**
 * backup.js —— 自动备份、还原、单元格快照与动态数组公式保护
 *
 * 从 write.js 拆出（严格无环 DAG：仅依赖 base.js，供 write.js / format.js / transform.js 共用）。
 */
import {
    BACKUP_PREFIX, app, assertWritable, attachBook, bookByName, bookLabel, bookOfSheet,
    boxAddr, cellAt, cellRef, codedError, isBlankValue, range, rangeBounds, readMatrix,
    sheet, sheetIn, sheetListText, sheetName, sheetNames, shrinkToUsed, splitBackups, workbook
} from './base.js'
import { createRecoveryCatchTracker } from '../common.js'

/** 现代动态数组函数：在 WPS 365 / Excel 365 里必须经 Range.Formula2 写入，用 .Formula 会被静默改写成 @ 隐式交集导致无法溢出。 */
const DYNAMIC_ARRAY_FN_RE = /\b(?:FILTER|VSTACK|HSTACK|LET|UNIQUE|SORT|SORTBY|SEQUENCE|XLOOKUP|XMATCH|TOCOL|TOROW|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|EXPAND)\s*\(/i

/** 判断公式中（忽略字符串字面量后）是否包含现代动态数组函数。 */
export function hasDynamicArrayFn(formula) {
    const s = String(formula || '').trimStart()
    if (!s.startsWith('=')) return false
    const stripped = s.replace(/"(?:""|[^"])*"/g, '""')
    return DYNAMIC_ARRAY_FN_RE.test(stripped)
}

/** 向单元格写入公式：命中现代动态数组函数时优先走 Formula2，避免 WPS/Excel 静默加 @ 破坏动态溢出。 */
export function setCellFormulaSmart(cell, formula) {
    if (hasDynamicArrayFn(formula)) {
        try {
            if ('Formula2' in cell) {
                cell.Formula2 = formula
                return 'Formula2'
            }
        } catch { /* 老版 WPS 无 Formula2 时回落 Formula */ }
    }
    cell.Formula = formula
    return 'Formula'
}

/** 读出单元格公式文本：优先 Formula2（含完整动态数组公式），回落 Formula。 */
export function getCellFormulaSmart(cell) {
    try {
        if ('Formula2' in cell && cell.Formula2) return String(cell.Formula2)
    } catch { /* ignore */ }
    try { return String(cell.Formula ?? '') } catch { return '' }
}


/**
 * 把超大区域收缩到实际数据区。
 *
 * clear / format 这类操作会逐格生效，对「整列」这种 104 万格的区域直接下手
 * 会把 WPS 卡住几十秒。收缩到真实数据范围，语义上也正是用户想要的
 * （「把这一列清空」= 把有内容的部分清空）。
 */
export function clipToUsed(ws, r, b, limit = 200000) {
    if (b.rows * b.cols <= limit) return { r, b, clipped: false }
    const nb = shrinkToUsed(ws, b)
    if (!nb) return { r, b, clipped: false }
    const addr = `${cellRef(nb.row1, nb.col1)}:${cellRef(nb.row2, nb.col2)}`
    return { r: ws.Range(addr), b: nb, clipped: addr }
}


/**
 * 破坏性操作前的自动快照。
 *
 * 真机上在 4986 行的表上直接排序，公式被固化、原行序丢失，而回报里只有
 * 一句 formulasFrozen —— 事后提示没有意义，动手前必须留可还原的副本。
 * 做法：原生 Copy 到 `_备份_<表名>_<月日-时分秒>`（快，且保留公式与格式）；
 * 每表最多 3 份，删不掉就留着，绝不弹对话框卡住请求。
 */
/** 备份前缀 BACKUP_PREFIX 由 base.js 提供。 */


/** 每张源表保留几份快照。 */
const BACKUP_KEEP = 3


/** 生成快照表名（≤31 字符，去掉工作表名非法字符）。 */
/**
 * 本会话内已经发出去的备份名。
 *
 * 只比对「当前存在的表」不够：prune 删掉旧备份后，腾出的名字会在同一秒内
 * 被新备份复用 —— 用户按第 1 次回执里的名字去恢复，拿到的是第 5 次的内容。
 * 发过的名字不再发第二次，回执就始终指向它当时代表的那张表。
 */
const ISSUED_BACKUPS = new Set()


function backupNameFor(sourceName, names) {
    const d = new Date()
    const p = (n) => String(n).padStart(2, '0')
    const stamp = `${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`
    const base = `${BACKUP_PREFIX}${sourceName}_${stamp}`
        .replace(/[\\/:*?"<>|[\]]/g, '_')
        .slice(0, 31)
    let name = base
    let i = 2
    while (names.includes(name) || ISSUED_BACKUPS.has(name)) {
        const suffix = `_${i++}`
        if (i > 500) break
        name = `${base.slice(0, 31 - suffix.length)}${suffix}`
    }
    ISSUED_BACKUPS.add(name)
    return name
}


/**
 * 静默删除旧快照。
 *
 * 删除工作表在 WPS 上会弹模态框并阻塞 JS 线程，所以只在能关掉提示时做；
 * 关不掉就直接放弃清理 —— 宁可多几张备份表，也不能让一次排序卡死。
 */
function pruneBackups(wb, sourceName) {
    let names = []
    try {
        names = sheetNames(wb).filter((n) => n.startsWith(`${BACKUP_PREFIX}${sourceName}_`)).sort()
    } catch { return 0 }
    if (names.length < BACKUP_KEEP) return 0

    const A = app()
    let prev
    let ok = false
    try {
        prev = A.DisplayAlerts
        A.DisplayAlerts = false
        ok = A.DisplayAlerts === false
    } catch { ok = false }
    if (!ok) return 0

    let removed = 0
    try {
        for (const n of names.slice(0, Math.max(0, names.length - BACKUP_KEEP + 1))) {
            try { wb.Sheets.Item(n).Delete(); removed++ } catch { /* 受保护就留着 */ }
        }
    } finally {
        try { A.DisplayAlerts = prev === undefined ? true : prev } catch { /* ignore */ }
    }
    return removed
}


/**
 * 给一块区域留快照。
 *
 * @param {object} ws 源工作表
 * @param {object} b 边界 { row1, col1, row2, col2, rows, cols }
 * @returns {{sheet:string,address:string,rows:number,cols:number,cells:number}}
 */
export function snapshotRange(ws, b) {
    /* 备份表必须建在「被备份的表」所在簿，不能建到碰巧活动的那本 */
    const wb = bookOfSheet(ws)
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    const src = sheetName(ws)
    /*
     * 先定名字，再清理旧备份。
     *
     * 反过来做过：prune 先删掉一张，腾出的名字在同秒内立刻被新备份复用，
     * 于是「第 1 次回执里的备份名」在创建第 4 次后指向了新内容 ——
     * 用户照着早先的回执去恢复，拿到的是更晚的版本。
     */
    const name = backupNameFor(src, (() => { try { return sheetNames(wb) } catch { return [] } })())
    pruneBackups(wb, src)

    /*
     * 建备份表会把新表设为活动表（WPS / Excel 都是这个行为）。
     * 不还原活动表的话，紧接着任何「不带表名」的读写都会落到备份表上 ——
     * e2e 里就表现为「排序完读 G1:H4 全是 null」，其实数据好好的，
     * 只是活动表被悄悄换成了 _备份_*。
     */
    const A = app()
    let prevActive = null
    try { prevActive = A.ActiveSheet } catch { prevActive = null }
    const restoreActive = () => {
        try {
            if (prevActive && sheetName(prevActive) !== name) prevActive.Activate()
        } catch { /* 还原失败不影响操作本身 */ }
    }

    let bk = null
    let copied = false
    let valuesOnlyFallback = false
    let formulaCount = 0
    const dynamicFormulas = []
    try {
        const srcRangePre = ws.Range(boxAddr(b))
        if (b.rows * b.cols <= 50000) {
            const srcForms = readMatrix(ws, srcRangePre, b, 'formula', b.rows)
            for (let i = 0; i < srcForms.length; i++) {
                const row = srcForms[i]
                if (!Array.isArray(row)) continue
                for (let j = 0; j < row.length; j++) {
                    const f = row[j]
                    if (typeof f === 'string' && f.trimStart().startsWith('=')) {
                        formulaCount++
                        if (hasDynamicArrayFn(f)) {
                            dynamicFormulas.push({
                                cell: cellRef(b.row1 + i, b.col1 + j),
                                row: b.row1 + i,
                                col: b.col1 + j,
                                formula: f
                            })
                        }
                    }
                }
            }
        }
    } catch { /* 探测源公式失败不阻断备份 */ }

    try {
        bk = wb.Sheets.Add(null, wb.Sheets.Item(wb.Sheets.Count))
        if (!bk) throw new Error('新建工作表返回空')
        bk.Name = name

        const srcRange = ws.Range(boxAddr(b))
        /*
         * 备份**落在同一个绝对地址**（源 B2:F30 → 备份表 B2:F30）。
         *
         * 以前一律搬到 A1。这看着更整齐，却踩了复制粘贴的底层规则：
         * `Range.Copy` 会**按位移调整相对引用** —— 源 C2 的 `=B2-100` 复制到
         * 备份 C1 就变成 `=B1-100`。于是「备份里的公式」和原公式不是同一条，
         * 再复制回原地址又偏一次，还原出来的数就是错的。
         * 同地址复制位移为 0，相对引用一个字都不动，备份才真的「原样」。
         */
        const dstRange = (b.rows === 1 && b.cols === 1)
            ? bk.Range(cellRef(b.row1, b.col1))
            : bk.Range(boxAddr(b))

        try {
            // 原生复制：几千行一次调用完成，公式与格式都保留
            srcRange.Copy(dstRange)
            copied = true
        } catch {
            const vals = readMatrix(ws, srcRange, b, 'value', b.rows)
            dstRange.Value2 = (b.rows === 1 && b.cols === 1) ? vals[0][0] : vals
            valuesOnlyFallback = true
            copied = true
        }
        try { A.CutCopyMode = false } catch { /* 部分版本没有这个属性 */ }
    } catch (e) {
        try { if (bk) bk.Delete() } catch { /* ignore */ }
        restoreActive()
        throw codedError('EBACKUP', `建立备份失败：${String(e?.message || e)}`, {
            hint: '该表可能受保护，或工作簿已到工作表数量上限。' +
                '确认源数据另有备份后可传 backup:false 跳过（不建议）。'
        })
    }

    if (!copied) {
        try { bk.Delete() } catch { /* ignore */ }
        restoreActive()
        throw codedError('EBACKUP', '备份写入失败，已中止操作以保护原数据。', {
            hint: '可传 backup:false 明确跳过备份（不建议）。'
        })
    }

    restoreActive()
    /*
     * 备份会一直留在簿里。
     *
     * `_备份_数学_1207-185318` 这类表是免死金牌，但也让表清单越来越长：
     * 用户看不见它什么时候该清，工具也从没提过。攒到 2 张以上就在每次备份的
     * 回执里带一句 —— 不提就等于让用户的工作簿慢慢变成垃圾场。
     */
    let backupTotal = 0
    try { backupTotal = splitBackups(sheetNames(wb)).backups.length } catch { backupTotal = 0 }
    /*
     * 登记「这张备份是哪张表的哪一块」。
     * 备份表里的数据永远从 A1 开始，位置信息只能记在这里 ——
     * 没有它，restore_backup 就只能要求用户背出原地址。
     */
    recordBackupMeta({
        sheet: name, sourceSheet: src, address: boxAddr(b), rows: b.rows, cols: b.cols, layout: 'same',
        formulaCount, dynamicFormulas, valuesOnlyFallback
    })
    return {
        /* sheet 是备份表名；sourceSheet 才是被备份的原表 */
        sheet: name,
        ...(bookLabel(wb) ? { book: bookLabel(wb) } : {}),
        sourceSheet: src,
        address: boxAddr(b),
        /* 备份里的数据就在同地址（旧版本备份从 A1 起，restore 两种都认） */
        layout: 'same',
        /* 原区域地址：备份表自己看不出这块是从哪来的，回执里带上才还原得回去 */
        originAddress: `${src}!${boxAddr(b)}`,
        rows: b.rows,
        cols: b.cols,
        cells: b.rows * b.cols,
        ...(formulaCount ? { formulaCount } : {}),
        ...(dynamicFormulas.length ? { dynamicFormulaCount: dynamicFormulas.length } : {}),
        ...(valuesOnlyFallback ? { valuesOnlyFallback: true } : {}),
        /*
         * 有备份就提一次。
         * 以前要攒到 2 张才提：只写坏过一次的簿永远等不到提醒，
         * 而 _备份_数学_1207-185318 这种表会一直留在标签栏里。
         */
        ...(backupTotal >= 1 ? {
            backupSheets: backupTotal,
            backupTip: `这本簿已有 ${backupTotal} 张 _备份_*；确认结果无误后用 cleanup_backups({keep:1}) 清掉旧的` +
                '（默认 dryRun 只预览，传 dryRun:false 才删）。'
        } : {})
    }
}


/**
 * 按开关决定是否备份，并统一成回报字段。
 *
 * @param {object} ws
 * @param {object} b
 * @param {object} opt 工具参数（backup=false 时跳过）
 * @param {string} action 供提示文案使用
 */
export function maybeBackup(ws, b, opt = {}, action = '该操作') {
    if (opt.backup === false) {
        return {
            skip: true,
            fields: {
                backupSkipped: true,
                backupNote: `已按 backup:false 跳过备份 —— ${action}不可撤销，请确认确实不需要还原。`
            }
        }
    }
    /*
     * 目标区本来就是空的，不必备份。
     * 往空白区写 200 行也建一张 _备份_ 表的话，簿里会堆出一串空备份表：
     * 既占标签页，又让 cleanup_backups 的「保留几份」失去意义 ——
     * 备份的价值全在「里面还有旧数据」，没有旧数据就没有备份。
     */
    if (!boxHasContent(ws, b)) {
        return {
            skip: true,
            fields: {
                backupSkipped: true,
                backupSkipReason: 'empty',
                backupNote: `目标区 ${boxAddr(b)} 原本是空的，无需备份（不会覆盖任何内容）。`
            }
        }
    }
    const info = snapshotRange(ws, b)
    return {
        skip: false,
        fields: {
            backup: info,
            backupNote: `操作前的原区域已备份到「${info.sheet}」的 ${info.address}；` +
                `需要还原时调 restore_backup({backup:"${info.sheet}"}) 就能原样写回（每张表最多保留 3 份，` +
                '更早的自动轮换；要回收全部备份用 cleanup_backups）。\n' +
                '注意：备份**保留原坐标**（原区域不在 A1 时，备份表的 A1 就是空的），' +
                '所以不要用 copy_range 把备份整块搬回去 —— 那样会整体位移、表头被空行顶掉；只用 restore_backup。'
        }
    }
}


/**
 * 抓取一块区域的「值 + 公式」快照（内存内，不建表）。
 *
 * batch 事务回滚的基础：每步动手前抓一份，失败时按相反顺序写回。
 * 只抓值与公式，不抓格式 —— 格式不参与「算错数」，且逐个属性读太贵。
 *
 * @param {string} target 区域地址
 * @returns {{sheet:string,address:string,box:object,values:Array,formulas:Array}}
 */
export function captureCells(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    let b = rangeBounds(r)
    /*
     * 单格地址 + 二维数组写入时，write() 会自己扩区（R1 → R1:S2）。
     * 抓快照必须用扩区后的真实范围，否则回滚只还原左上角，
     * 右边和下边留在表上 —— 这是最像「回滚成功」的假成功。
     */
    const rows = Number(opt.rows) > 0 ? Math.floor(opt.rows) : 0
    const cols = Number(opt.cols) > 0 ? Math.floor(opt.cols) : 0
    if ((rows > 1 || cols > 1) && b.rows === 1 && b.cols === 1) {
        b = {
            ...b,
            row2: b.row1 + rows - 1,
            col2: b.col1 + cols - 1,
            rows,
            cols
        }
    }
    return {
        sheet: sn,
        ...(book ? { book } : {}),
        address: addr,
        box: { ...b },
        values: readMatrix(ws, r, b, 'value', b.rows),
        formulas: readMatrix(ws, r, b, 'formula', b.rows)
    }
}


/**
 * 把 captureCells 的快照写回原处。
 * 先整块写值（公式格写 null，等于清掉），再按「连续公式段」补回公式：
 * 逐格写公式在几千格时是几千次跨进程调用，按段通常每列一次就够。
 */
export function restoreCells(cap) {
    if (!cap || !cap.box) throw codedError('EARGS', '回滚快照无效', { hint: '请传入 captureCells 返回的有效快照对象。' })
    /*
     * 按快照里记的簿定位：跨簿写入的回滚必须回到原来那本簿。
     * 用 sheet(cap.sheet) 会在活动簿里找同名表 —— 同名表很常见，
     * 于是「回滚」把另一本簿的同名表改了，源表一点没动。
     */
    const ws = cap.book ? sheetIn(bookByName(cap.book), cap.sheet) : sheet(cap.sheet)
    assertWritable(cap.book ? bookByName(cap.book) : workbook(), ws)
    const b = cap.box
    const valueMatrix = []
    const runs = []
    for (let i = 0; i < b.rows; i++) {
        const row = []
        let run = null
        for (let j = 0; j < b.cols; j++) {
            const f = (cap.formulas[i] || [])[j]
            const v = (cap.values[i] || [])[j]
            /*
             * 只有「真公式」才按公式还原。
             * 文本格式下被存成文本的公式，Formula 和 Value2 读回来是同一串 ——
             * 当成公式写回去会把它变成会计算的真公式，等于回滚改变了原始语义。
             */
            const realFormula = typeof f === 'string' && f.startsWith('=') && String(v ?? '') !== f
            if (realFormula) {
                row.push(null)
                if (!run) {
                    run = { row: i, start: j, vals: [] }
                    runs.push(run)
                }
                run.vals.push(f)
            } else {
                row.push(v === undefined ? null : v)
                run = null
            }
        }
        valueMatrix.push(row)
    }

    const single = b.rows === 1 && b.cols === 1
    const area = single
        ? ws.Range(cellRef(b.row1, b.col1))
        : ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`)
    area.Value2 = single ? valueMatrix[0][0] : valueMatrix

    let formulas = 0
    for (const run of runs) {
        const rowNum = b.row1 + run.row
        const c1 = b.col1 + run.start
        const c2 = c1 + run.vals.length - 1
        const addr2 = run.vals.length === 1
            ? cellRef(rowNum, c1)
            : `${cellRef(rowNum, c1)}:${cellRef(rowNum, c2)}`
        const dstRng = ws.Range(addr2)
        if (run.vals.length === 1) {
            setCellFormulaSmart(dstRng, run.vals[0])
        } else {
            const needF2 = run.vals.some((f) => hasDynamicArrayFn(f))
            try {
                if (needF2 && 'Formula2' in dstRng) dstRng.Formula2 = [run.vals]
                else dstRng.Formula = [run.vals]
            } catch {
                for (let k = 0; k < run.vals.length; k++) {
                    setCellFormulaSmart(cellAt(ws, rowNum, c1 + k), run.vals[k])
                }
            }
        }
        formulas += run.vals.length
    }
    try { app().Calculate() } catch { /* 重算失败不影响回滚结果 */ }
    return { restored: b.rows * b.cols, formulas }
}


/** 从备份表名还原源表名：`_备份_Sheet1_1206-185937` → `Sheet1`。 */
export function backupSourceOf(name) {
    return String(name || '')
        .replace(new RegExp(`^${BACKUP_PREFIX}`), '')
        .replace(/_\d{4}-\d{6}(?:_\d+)?$/, '')
}


/**
 * 列出 / 清理备份表。
 * 备份自动生成又不能删，排几次序工作簿里就全是 `_备份_*`，必须有清理口子。
 * @param {number} [opt.keep] 每张源表保留最新几份，默认 1
 * @param {boolean} [opt.dryRun] 只列出不删除（默认 true）
 */
export function cleanupBackups(opt = {}) {
    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    const keep = Number.isFinite(opt.keep) && opt.keep >= 0 ? Math.floor(opt.keep) : 1
    const dryRun = opt.dryRun === undefined ? true : !!opt.dryRun
    if (!dryRun) assertWritable(wb)
    const only = opt.sheet ? String(opt.sheet) : null

    let names = []
    try {
        names = sheetNames(wb).filter((n) => String(n).startsWith(BACKUP_PREFIX))
    } catch { names = [] }

    const groups = new Map()
    for (const n of names) {
        const src = backupSourceOf(n)
        if (only && src !== only) continue
        if (!groups.has(src)) groups.set(src, [])
        groups.get(src).push(n)
    }

    const kept = []
    const victims = []
    for (const [src, list] of groups) {
        // 表名里的时间戳是 MMDD-HHMMSS，同一年内字典序即时间序
        const sorted = list.slice().sort()
        // keep=0 是「全删」：slice(-0) 会返回整段，必须单独处理，否则一张都删不掉
        const keepList = keep > 0 ? sorted.slice(-keep) : []
        kept.push(...keepList)
        victims.push(...sorted.slice(0, Math.max(0, sorted.length - keep)))
    }

    let deleted = []
    let blocked = false
    if (!dryRun && victims.length) {
        const A = app()
        let prev
        let canSilent = false
        try {
            prev = A.DisplayAlerts
            A.DisplayAlerts = false
            canSilent = A.DisplayAlerts === false
        } catch { canSilent = false }
        if (!canSilent) {
            // 关不掉确认框就绝不删：删表会弹模态框并把 JS 线程卡死
            blocked = true
        } else {
            try {
                for (const n of victims) {
                    try { wb.Sheets.Item(n).Delete(); deleted.push(n) } catch { /* 受保护就跳过 */ }
                }
            } finally {
                try { A.DisplayAlerts = prev === undefined ? true : prev } catch { /* ignore */ }
            }
        }
    }

    return {
        scanned: names.length,
        dryRun,
        keep,
        ...(only ? { sheet: only } : {}),
        kept,
        ...(dryRun
            ? { wouldDelete: victims }
            : { deleted, ...(blocked ? { blocked: true, blockedNote: '无法静默删表（DisplayAlerts 关不掉），未删除任何表；请手动删除' } : {}) }),
        ...(victims.length || kept.length
            ? { note: `备份表共 ${names.length} 张，每张源表保留最新 ${keep} 份` }
            : { note: '没有发现 _备份_* 工作表' })
    }
}


/** 备份登记簿：备份表名 → 原表/原地址/形状。localStorage 一份，内存一份兜底。 */
const BACKUP_META_KEY = 'sheet_agent_backups_v1'

let backupMetaMem = null


function backupMetaStore() {
    try {
        if (typeof window !== 'undefined' && window.localStorage) return window.localStorage
    } catch { /* 取不到就只用内存 */ }
    return null
}


function loadBackupMeta() {
    if (backupMetaMem) return backupMetaMem
    let parsed = null
    const ls = backupMetaStore()
    if (ls) {
        try { parsed = JSON.parse(ls.getItem(BACKUP_META_KEY) || 'null') } catch { parsed = null }
    }
    backupMetaMem = parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {}
    return backupMetaMem
}


function saveBackupMeta() {
    const ls = backupMetaStore()
    if (!ls || !backupMetaMem) return false
    try {
        /*
         * 只留最近 60 条：备份表本身每张源表最多 3 份，
         * 登记簿不清理的话，改过一百次的工作簿会把这个键撑爆，
         * 而写入失败被 catch 吞掉后，还原就悄悄退化成「请传 to」。
         */
        const keys = Object.keys(backupMetaMem)
        if (keys.length > 60) {
            const sorted = keys.sort((a, b) => (backupMetaMem[a].at || 0) - (backupMetaMem[b].at || 0))
            for (const k of sorted.slice(0, keys.length - 60)) delete backupMetaMem[k]
        }
        ls.setItem(BACKUP_META_KEY, JSON.stringify(backupMetaMem))
        return true
    } catch { return false }
}


function recordBackupMeta(rec) {
    if (!rec || !rec.sheet) return
    const m = loadBackupMeta()
    m[rec.sheet] = {
        sourceSheet: rec.sourceSheet,
        address: rec.address,
        rows: rec.rows,
        cols: rec.cols,
        layout: rec.layout || 'same',
        formulaCount: Number(rec.formulaCount) || 0,
        dynamicFormulas: Array.isArray(rec.dynamicFormulas) ? rec.dynamicFormulas : [],
        valuesOnlyFallback: !!rec.valuesOnlyFallback,
        at: Date.now()
    }
    saveBackupMeta()
}


export function backupMetaOf(name) {
    const m = loadBackupMeta()
    return m[String(name || '')] || null
}


/**
 * 把一份备份原样写回原区域。
 *
 * @param {object} opt
 * @param {string} [opt.backup] 备份表名；省略则按 sheet 取最新一份，两者都给不出就问
 * @param {string} [opt.sheet] 源表名（备份表名里也解析得出来）
 * @param {string} [opt.to] 还原到哪；省略时用登记簿里的原地址
 * @returns {object}
 */
export function restoreBackup(opt = {}) {
    const wb = bookByName(opt.book) || workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    const catchTracker = createRecoveryCatchTracker()

    /*
     * 先验表存在。
     * 只报「没有 _备份_*」会把「表名打错」和「真的没备份」混成一句话 ——
     * 前者该改地址，后者该换个思路，两件事不能用同一条建议。
     */
    if (opt.sheet) {
        let all = []
        try { all = sheetNames(wb) } catch { all = [] }
        const want = String(opt.sheet)
        // 若源表刚被 manage_sheet(delete) 删掉，但簿内存在对应的 _备份_<sheet>_*，允许重建并还原
        const hasBackupForDeleted = all.some((n) => String(n).startsWith(BACKUP_PREFIX) && backupSourceOf(n) === want)
        if (all.length && !all.includes(want) && !hasBackupForDeleted) {
            throw codedError('ENOSHEET', `工作表不存在：「${opt.sheet}」`, {
                hint: `该簿有：${sheetListText(all, 12)}。若要还原某张备份，也可以直接传 backup:"_备份_…"（表名要一字不差）。`
            })
        }
    }

    let names = []
    try { names = sheetNames(wb).filter((n) => String(n).startsWith(BACKUP_PREFIX)) } catch { names = [] }
    if (!names.length) {
        throw codedError('ENOBACKUP', '这本簿里没有 _备份_* 工作表，没有可还原的东西', {
            hint: '备份只在写入类工具带 backup:true 时生成。若数据已被改动而没备份，只能按你的说明重写。'
        })
    }

    const describe = (n) => {
        const meta = backupMetaOf(n)
        return {
            backup: n,
            sourceSheet: meta ? meta.sourceSheet : backupSourceOf(n),
            ...(meta ? { address: meta.address, rows: meta.rows, cols: meta.cols } : {}),
            ...(meta ? { atText: new Date(meta.at).toISOString().slice(5, 16).replace('T', ' ') } : {})
        }
    }

    let name = opt.backup == null || opt.backup === '' ? null : String(opt.backup).trim()
    if (name && !names.includes(name)) {
        throw codedError('ENOBACKUP', `找不到备份表「${name}」`, {
            hint: `现有备份：${names.slice(-5).join('、')}。名字要一字不差（含时间戳）。`
        })
    }
    if (!name) {
        const src = opt.sheet ? String(opt.sheet) : null
        const pool = src ? names.filter((n) => backupSourceOf(n) === src) : names
        if (!pool.length) {
            const owners = [...new Set(names.map((n) => backupSourceOf(n)))]
            throw codedError('ENOBACKUP', `「${src}」没有备份表`, {
                hint: `有备份的是：${owners.join('、')}。`
            })
        }
        if (!src && pool.length > 1) {
            /* 多张备份时不猜：还原错表比不还原更糟 */
            return {
                needChoice: true,
                backups: pool.slice().sort().reverse().slice(0, 6).map(describe),
                note: '这本簿有多份备份，请指明 backup（备份表名）或 sheet（源表名，取最新一份）。'
            }
        }
        name = pool.slice().sort().pop()
    }

    const meta = backupMetaOf(name)
    const srcSheet = meta ? meta.sourceSheet : backupSourceOf(name)
    const toExplicit = opt.to != null && String(opt.to).trim() !== ''
    const to = toExplicit ? String(opt.to).trim() : (meta ? `${srcSheet}!${meta.address}` : null)
    if (!to) {
        throw codedError('EARGS', `「${name}」没有登记原区域地址（可能是上一次会话留下的备份）`, {
            hint: `请显式传 to:"${srcSheet}!原区域地址"，例如 to:"${srcSheet}!B2:F30"。` +
                '备份表里只有数据本身，位置信息在会话登记簿里。'
        })
    }

    const bk = wb.Sheets.Item(name)
    /* 备份表的数据固定从 A1 开始；形状优先用登记簿（UsedRange 会漏掉纯公式算空的格子） */
    let sRows = meta && meta.rows > 0 ? meta.rows : 0
    let sCols = meta && meta.cols > 0 ? meta.cols : 0
    if (!sRows || !sCols) {
        try {
            const ur = bk.UsedRange
            sRows = ur.Rows.Count
            sCols = ur.Columns.Count
        } catch { /* 读不到就下面报错 */ }
    }
    if (!sRows || !sCols) {
        throw codedError('EBACKUP', `读不出备份「${name}」的范围`, {
            hint: '这张备份表可能是空的或被改过；也可以直接用 read_range 看看它有什么。'
        })
    }

    let recreatedSheet = null
    if (srcSheet) {
        let curNames = []
        try { curNames = sheetNames(wb) } catch { curNames = [] }
        if (!curNames.includes(srcSheet)) {
            (() => { const wsNew = wb.Sheets.Add(null, wb.Sheets.Item(wb.Sheets.Count)); wsNew.Name = srcSheet; return wsNew })()
            recreatedSheet = srcSheet
        }
    }
    const t = range(opt.book ? attachBook(to, opt.book) : to)
    assertWritable(wb, t.ws)
    const tb = rangeBounds(t.r)
    if (tb.rows !== sRows || tb.cols !== sCols) {
        throw codedError('ERANGE',
            `还原尺寸对不上：备份「${name}」是 ${sRows} 行 × ${sCols} 列，目标 ${to} 是 ${tb.rows} 行 × ${tb.cols} 列`, {
            hint: `把 to 写成 ${srcSheet}!${cellRef(tb.row1, tb.col1)}:${cellRef(tb.row1 + sRows - 1, tb.col1 + sCols - 1)}，` +
                '或者确认这次要还原的是不是另一份备份。'
        })
    }

    /*
     * 备份里数据的摆法有两种：
     *   · 同地址（新版：源 B2:F30 → 备份表 B2:F30，相对引用零位移）
     *   · 从 A1 起（旧版：源 B2:F30 → 备份表 A1:E29）
     * 先看同地址有没有内容，没有再退回 A1。
     * 直接读 A1 是危险的：旧版备份读 A1 正常，新版的 A1 是空的 ——
     * 拿空值去写目标区，等于用空白把用户的数据抹掉。
     */
    const sameAddr = (sRows === 1 && sCols === 1) ? cellRef(tb.row1, tb.col1) : boxAddr(tb)
    const a1Addr = (sRows === 1 && sCols === 1) ? 'A1' : `A1:${cellRef(sRows, sCols)}`
    const dstRange = t.ws.Range(t.addr)
    const nonBlankCount = (m) => (m || []).reduce(
        (n, row) => n + (row || []).filter((v) => !isBlankValue(v)).length, 0
    )
    let srcAddr = sameAddr
    let srcBox = { ...tb }
    let layoutUsed = (meta && meta.layout) || 'same'
    let after = null
    try { after = readMatrix(bk, bk.Range(sameAddr), srcBox, 'value', sRows) } catch { after = null }
    if (!after || nonBlankCount(after) === 0) {
        const a1Box = { row1: 1, col1: 1, row2: sRows, col2: sCols, rows: sRows, cols: sCols }
        let a1Vals = null
        try { a1Vals = readMatrix(bk, bk.Range(a1Addr), a1Box, 'value', sRows) } catch { a1Vals = null }
        if (a1Vals && nonBlankCount(a1Vals) > 0) {
            srcAddr = a1Addr
            srcBox = a1Box
            after = a1Vals
            layoutUsed = 'a1'
        }
    }
    const srcRange = bk.Range(srcAddr)
    /* 公式原文：还原后要按「公式是否一字不差」核对，不能拿算出来的值比公式 */
    let srcForms = null
    try { srcForms = readMatrix(bk, srcRange, srcBox, 'formula', sRows) } catch { srcForms = null }

    /* 还原前的现状：必须在 Copy 覆盖前同时读出值与公式原文，才能准确统计 changedBack */
    let before = null
    let beforeF = null
    try { before = readMatrix(t.ws, dstRange, tb, 'value', tb.rows) } catch { before = null }
    try { beforeF = readMatrix(t.ws, dstRange, tb, 'formula', tb.rows) } catch { beforeF = null }

    const restoreMode = String(opt.restoreMode || 'auto').trim().toLowerCase()
    if (!['auto', 'formula', 'values'].includes(restoreMode)) {
        throw codedError('EARGS', `不支持的 restoreMode="${opt.restoreMode}"`, {
            hint: '可选：auto（默认，自动保留公式与动态联动）、formula（强制按 Formula2 恢复公式）、values（仅恢复静态值）'
        })
    }

    let copied = false
    let copyError = null
    if (restoreMode === 'values') {
        try {
            const valsOut = after || readMatrix(bk, srcRange, srcBox, 'value', sRows)
            dstRange.Value2 = (sRows === 1 && sCols === 1) ? (valsOut?.[0]?.[0] ?? null) : valsOut
            copied = true
        } catch (e) {
            copyError = String(e?.message || e)
        }
    } else {
        try {
            srcRange.Copy(dstRange)
            copied = true
        } catch (e) {
            copyError = String(e?.message || e)
        }
        try { app().CutCopyMode = false } catch { /* 部分版本没有这个属性 */ }
    }
    if (!copied) {
        throw codedError('EBACKUP', `还原失败：${copyError}`, {
            hint: '目标区域可能被保护、或与合并单元格冲突。先用 read_format 看目标区有没有合并。'
        })
    }

    // 收集源表预期的动态数组联动公式（优先用备份元数据，兼容无元数据时从备份表扫描）
    const expectedDynamic = []
    if (Array.isArray(meta?.dynamicFormulas) && meta.dynamicFormulas.length) {
        for (const d of meta.dynamicFormulas) {
            if (d && d.cell && d.formula) expectedDynamic.push(d)
        }
    } else if (srcForms) {
        for (let i = 0; i < sRows; i++) {
            for (let j = 0; j < sCols; j++) {
                const f = srcForms[i] ? srcForms[i][j] : null
                if (typeof f === 'string' && hasDynamicArrayFn(f)) {
                    expectedDynamic.push({ cell: cellRef(tb.row1 + i, tb.col1 + j), row: tb.row1 + i, col: tb.col1 + j, formula: f })
                }
            }
        }
    }

    let dynamicFormulasRestored = 0
    let dynamicLost = false
    let formulaWarning = ''

    if (restoreMode !== 'values' && expectedDynamic.length) {
        const readCellFormula = (cAddr) => {
            try {
                const rg = t.ws.Range(cAddr)
                const f2 = 'Formula2' in rg ? rg.Formula2 : ''
                if (typeof f2 === 'string' && f2.trimStart().startsWith('=')) return f2
                const f1 = rg.Formula
                return typeof f1 === 'string' ? f1 : ''
            } catch { return '' }
        }
        const needsRepair = expectedDynamic.some((d) => {
            const cur = readCellFormula(d.cell).replace(/\s+/g, '')
            const exp = String(d.formula).replace(/\s+/g, '')
            return !cur.startsWith('=') || cur.startsWith('=@') || cur !== exp
        })
        if (needsRepair || restoreMode === 'formula') {
            // 先清空动态公式列起的溢出区，防止残留静态值触发 #SPILL!，同时保留上方静态行与左侧静态列
            const minDynRow = Math.min(...expectedDynamic.map((d) => Number(d.row) || tb.row1))
            const minDynCol = Math.min(...expectedDynamic.map((d) => Number(d.col) || tb.col1))
            const dynCoordSet = new Set(expectedDynamic.map((d) => `${Number(d.row)},${Number(d.col)}`))
            if (minDynRow >= tb.row1 && minDynRow <= tb.row2 && minDynCol >= tb.col1 && minDynCol <= tb.col2) {
                try {
                    const spillBox = cellRef(minDynRow, minDynCol) + ':' + cellRef(tb.row2, tb.col2)
                    t.ws.Range(spillBox).ClearContents()
                } catch { /* ignore */ }
                // 若溢出区右侧/中间混有非动态的普通静态单元格（非公式），从备份原样补回
                if (minDynCol > tb.col1 || expectedDynamic.some((d) => Number(d.col) > minDynCol)) {
                    for (let i = minDynRow - tb.row1; i < sRows; i++) {
                        for (let j = minDynCol - tb.col1; j < sCols; j++) {
                            const absR = tb.row1 + i
                            const absC = tb.col1 + j
                            if (dynCoordSet.has(`${absR},${absC}`)) continue
                            const origF = srcForms && srcForms[i] ? srcForms[i][j] : null
                            const origV = after && after[i] ? after[i][j] : null
                            if (typeof origF === 'string' && origF.trimStart().startsWith('=')) {
                                if (!hasDynamicArrayFn(origF)) {
                                    try { setCellFormulaSmart(cellAt(t.ws, absR, absC), origF) } catch (eF) { catchTracker.record(`restoreFormula(${absR},${absC})`, eF) }
                                }
                            } else if (!isBlankValue(origV) && j < expectedDynamic.reduce((m, d) => Math.min(m, (Number(d.col) || tb.col1) - tb.col1), sCols)) {
                                try { cellAt(t.ws, absR, absC).Value2 = origV } catch (eV) { catchTracker.record(`restoreValue(${absR},${absC})`, eV) }
                            }
                        }
                    }
                }
            }
            for (const d of expectedDynamic) {
                try {
                    setCellFormulaSmart(t.ws.Range(d.cell), d.formula)
                } catch (eD) {
                    catchTracker.record(`restoreDynamic(${d.cell})`, eD)
                }
            }
        }
        for (const d of expectedDynamic) {
            const cur = readCellFormula(d.cell).replace(/\s+/g, '')
            if (cur.startsWith('=') && !cur.startsWith('=@')) dynamicFormulasRestored++
        }
        if (dynamicFormulasRestored < expectedDynamic.length) {
            dynamicLost = true
            formulaWarning = `警告：源表原有 ${expectedDynamic.length} 个动态数组联动公式（如 FILTER/VSTACK），本次还原后仅恢复 ${dynamicFormulasRestored} 个，其余已降级为静态值或 @ 隐式交集；请用 read_range({formula:true}) 核对或重新用 filter_to_sheet(linkMode:"filter") 建立联动。`
        }
    } else if (restoreMode === 'values' && (expectedDynamic.length || (meta?.formulaCount || 0) > 0)) {
        dynamicLost = expectedDynamic.length > 0
        formulaWarning = `提示：本次按 restoreMode:"values" 仅恢复静态值，源表原有 ${meta?.formulaCount || expectedDynamic.length} 个公式（含 ${expectedDynamic.length} 个动态联动公式）未保留。`
    }

    /* 回读核对：复制成功不等于写对了 */
    let verified = null
    try {
        const got = readMatrix(t.ws, dstRange, tb, 'value', tb.rows)
        let gotF = null
        try { gotF = readMatrix(t.ws, dstRange, tb, 'formula', tb.rows) } catch { gotF = null }
        let diff = 0
        let formulaChecked = 0
        const samples = []
        for (let i = 0; i < sRows; i++) {
            for (let j = 0; j < sCols; j++) {
                const ef = srcForms && srcForms[i] ? srcForms[i][j] : null
                const isFormula = typeof ef === 'string' && ef.trimStart().startsWith('=')
                let same
                let expected
                let actual
                if (isFormula && gotF) {
                    formulaChecked++
                    expected = ef
                    actual = gotF[i] ? gotF[i][j] : null
                    same = String(expected).replace(/\s+/g, '') === String(actual ?? '').replace(/\s+/g, '')
                } else {
                    expected = after && after[i] ? after[i][j] : null
                    actual = got[i] ? got[i][j] : null
                    same = (typeof expected === 'number' || typeof actual === 'number')
                        ? Number(expected) === Number(actual)
                        : String(expected ?? '').trim() === String(actual ?? '').trim()
                }
                if (!same && diff < 5) {
                    samples.push({ cell: cellRef(tb.row1 + i, tb.col1 + j), expected: expected ?? null, actual: actual ?? null })
                }
                if (!same) diff++
            }
        }
        verified = {
            ok: diff === 0,
            checked: sRows * sCols,
            ...(formulaChecked ? { formulaChecked } : {}),
            ...(diff ? {
                mismatches: diff,
                samples,
                note: '备份里的内容和还原后读回来的不一致。公式格比的是公式原文（不是算出来的值），' +
                    '所以出现差异说明复制过程改了引用，请手工核对 samples 这几格。'
            } : {})
        }
    } catch { verified = null }

    /* 还原前被改动的格数：只做统计，不阻断 */
    let changedBack = 0
    if (before && after) {
        for (let i = 0; i < sRows; i++) {
            for (let j = 0; j < sCols; j++) {
                /* 公式格按公式原文比：算出来的值可能还没重算，拿值比会虚报「全变了」 */
                const bf = beforeF && beforeF[i] ? beforeF[i][j] : null
                const af = srcForms && srcForms[i] ? srcForms[i][j] : null
                const bIsF = typeof bf === 'string' && bf.trimStart().startsWith('=')
                const aIsF = typeof af === 'string' && af.trimStart().startsWith('=')
                const b0 = bIsF ? bf : (before[i] ? before[i][j] : null)
                const a0 = aIsF ? af : (after[i] ? after[i][j] : null)
                const same = (typeof b0 === 'number' || typeof a0 === 'number')
                    ? Number(b0) === Number(a0)
                    : String(b0 ?? '').trim() === String(a0 ?? '').trim()
                if (!same) changedBack++
            }
        }
    }

    // 统计实际还原后保留的普通公式数，并与备份前记录的源公式数比对
    let restoredFormulaCount = 0
    if (restoreMode !== 'values') {
        try {
            const postF = readMatrix(t.ws, dstRange, tb, 'formula', tb.rows)
            for (const row of postF || []) {
                for (const v of row || []) {
                    if (typeof v === 'string' && v.trimStart().startsWith('=')) restoredFormulaCount++
                }
            }
        } catch { /* ignore */ }
        const expectedFormulaTotal = Number(meta?.formulaCount) || 0
        if (!formulaWarning && expectedFormulaTotal > 0 && restoredFormulaCount < expectedFormulaTotal) {
            formulaWarning = `警告：备份前源表含 ${expectedFormulaTotal} 个公式，但还原后仅检出 ${restoredFormulaCount} 个公式（可能降级为静态值${meta?.valuesOnlyFallback ? '：备份时已回落为纯值' : ''}），请用 read_range({formula:true}) 核对。`
        }
    }

    return {
        restored: { sheet: t.sheetName, address: to, rows: sRows, cols: sCols, cells: sRows * sCols },
        ...(recreatedSheet ? { recreatedSheet } : {}),
        from: { backup: name, address: srcAddr, layout: layoutUsed },
        restoreMode,
        ...(restoredFormulaCount ? { restoredFormulaCount } : {}),
        ...(dynamicFormulasRestored ? {
            dynamicFormulasRestored,
            dynamicRestoredNote: `已通过 Formula2 恢复 ${dynamicFormulasRestored} 个动态数组联动公式，保持动态联动。`
        } : {}),
        ...(dynamicLost ? { dynamicLost: true } : {}),
        ...(formulaWarning ? { formulaWarning, warning: formulaWarning } : {}),
        ...(changedBack ? { changedBack, changedBackNote: `${changedBack} 格与备份不同，已改回备份里的值` } : { changedBack: 0, changedBackNote: '目标区与备份本来就一致，这次还原没有实际改动' }),
        ...(verified ? { verify: verified } : {}),
        ...(toExplicit ? {} : { addressFrom: 'registry' }),
        ...(layoutUsed === 'a1' ? {
            layoutNote: '这份备份是「从 A1 起」的旧版摆法，还原到别的地址时公式里的相对引用会被 WPS 按位移调整 —— ' +
                '还原后请用 read_range({formula:true}) 核对公式。'
        } : {}),
        note: formulaWarning
            ? `已把「${name}」的 ${srcAddr} 写回 ${to}，但存在公式/联动降级告警（见 formulaWarning）。备份表仍在，请核对后再清理。`
            : `已把「${name}」的 ${srcAddr} 写回 ${to}${dynamicFormulasRestored ? `（已保留 ${dynamicFormulasRestored} 个动态联动公式）` : ''}。备份表仍在，确认无误后用 cleanup_backups({keep:0,dryRun:false}) 清掉。`,
        ...catchTracker.summary()
    }
}


/**
 * 判断一块区域里有没有内容（用于决定「目标区要不要先备份」）。
 * 读不到时按「有内容」处理 —— 多备份一次远好过覆盖掉别人的数据。
 */
export function boxHasContent(ws, b) {
    try {
        const rg = ws.Range(boxAddr(b))
        const vals = readMatrix(ws, rg, b, 'value', b.rows)
        for (const row of vals) {
            for (const v of row) {
                if (!isBlankValue(v)) return true
            }
        }
        // 未重算或纯公式格的 Value2 可能为空，需同时检查公式文本，避免跳过备份
        const fvals = readMatrix(ws, rg, b, 'formula', b.rows)
        for (const row of fvals) {
            for (const v of row) {
                if (!isBlankValue(v)) return true
            }
        }
        return false
    } catch {
        return true
    }
}

