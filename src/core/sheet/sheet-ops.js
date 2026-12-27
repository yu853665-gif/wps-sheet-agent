/**
 * sheet-ops.js —— 工作表管理、排序、插删行列、区域复制与查找替换
 *
 * 从 write.js 拆出（严格无环 DAG：sheet-ops.js → write.js → read.js → base.js）。
 */
import { forgetBlocks, renameSheetBlocks } from '../blocks.js'
import {
    BACKUP_PREFIX, MAX_COL, addrBox, ambiguousSheets, app, assertWritable, bookByName, bookGuards, bookHead, bookKey, bookLabel, bookOfSheet, bookSheetNames, books, boxAddr, cellAt, cellRef, codedError, colToNum, contiguousBlock, destSheetOf, escapeRe, hasSheet, invalidateBookNamesCache, isBlankValue, mergeAreasOf, numToCol, parseTarget, range, rangeBounds, rangeRefsIn, readMatrix, roundSignificant, sameBookName, sameBox, sheet, sheetIn, sheetListText, sheetName, sheetNames, sheetOrCreateIn, sheetRefName, shrinkToUsed, splitBackups, splitBookSheet, truncTail, usedBounds, workbook
} from './base.js'
import { activeSheetName, headerLikely, invalidateCtxCache, read } from './read.js'
import { boxHasContent, clipToUsed, maybeBackup, backupSourceOf, snapshotRange } from './backup.js'
import { withCalcOff, pasteValues } from './write.js'

function checkSheetName(name) {
    const n = String(name ?? '').trim()
    if (!n) return n
    if (n.length > 31) {
        throw codedError('ENAME', `工作表名「${n}」有 ${n.length} 个字符，超过上限 31。`, {
            hint: `请缩短，例如「${n.slice(0, 28)}」。`
        })
    }
    if (/[\[\]:*?/\\]/.test(n)) {
        throw codedError('ENAME', `工作表名「${n}」含非法字符（[ ] : * ? / \\ 都不允许）。`, {
            hint: '请去掉这些符号，例如把「2025/软工」改成「2025 软工」。'
        })
    }
    if (n.startsWith("'") || n.endsWith("'")) {
        throw codedError('ENAME', `工作表名「${n}」不能以单引号开头或结尾。`)
    }
    return n
}


/** 把 WPS 抛出的原始错误翻译成带码的错误。 */
function translateSheetError(err, ctx) {
    const msg = String(err?.message || err)
    if (err?.code) return err
    if (/已存在|exist|重名|同名/i.test(msg)) {
        return codedError('EEXIST', `${ctx}：名称已被占用（${msg}）`, {
            hint: '换一个名字，或先用 list_sheets 看现有表名。'
        })
    }
    if (/保护|protected|权限|permission|只读|readonly/i.test(msg)) {
        return codedError('EPERM', `${ctx}：工作表受保护或无权限（${msg}）`, {
            hint: '需要先在 WPS 里撤销工作表保护，或改用其它工作表。'
        })
    }
    if (/引用|reference|依赖|depend/i.test(msg)) {
        return codedError('EREF', `${ctx}：被其它对象引用，无法完成（${msg}）`, {
            hint: '检查是否有透视表、图表或公式引用了该表。'
        })
    }
    return codedError('ESHEET', `${ctx}：${msg}`)
}


/**
 * 扫描「有哪些公式引用了指定工作表」。
 * 删掉 `数据源` 后汇总表 300 个 VLOOKUP 全变 #REF!，删之前必须把引用数点出来。
 * 只扫含公式的格子（SpecialCells(-4123)），全量读会把删表拖成几秒。
 */
function scanSheetRefs(wb, targetName) {
    const out = { total: 0, sheets: [], scanned: 0, truncated: false }
    const escTarget = escapeRe(targetName)
    const escQuotedTarget = escapeRe(String(targetName).replace(/'/g, "''"))
    // 严格按边界匹配表名（含 '' 转义），避免 "1!" 误匹配 "Sheet1!"
    const refRe = new RegExp(`(?:'(?:\\[[^\\]]+\\])?${escQuotedTarget}'|(?<![A-Za-z0-9_\\u4e00-\\u9fa5'])${escTarget})!`)
    const LIMIT = 20000
    const names = sheetNames(wb)

    for (let i = 0; i < names.length; i++) {
        const nm = names[i]
        if (nm === targetName) continue
        let ws
        try { ws = wb.Sheets.Item(i + 1) } catch { continue }
        if (!ws) continue

        let formulas
        try {
            const used = usedBounds(ws)
            if (!boxHasContent(ws, used)) continue
            const area = (used.row1 === used.row2 && used.col1 === used.col2)
                ? ws.Range(cellRef(used.row1, used.col1))
                : ws.Range(`${cellRef(used.row1, used.col1)}:${cellRef(used.row2, used.col2)}`)
            // xlCellTypeFormulas = -4123；没有公式时 WPS 会抛错，跳过即可
            formulas = area.SpecialCells(-4123)
        } catch { continue }
        if (!formulas) continue

        let cells = 0
        const samples = []
        const scanBlock = (block, baseRow, baseCol) => {
            const visits = []
            if (Array.isArray(block)) {
                if (Array.isArray(block[0])) {
                    for (let r = 0; r < block.length; r++) {
                        for (let c = 0; c < (block[r] || []).length; c++) visits.push([block[r][c], baseRow + r, baseCol + c])
                    }
                } else {
                    for (let c = 0; c < block.length; c++) visits.push([block[c], baseRow, baseCol + c])
                }
            } else {
                visits.push([block, baseRow, baseCol])
            }
            for (const [f, row, col] of visits) {
                if (out.scanned >= LIMIT) { out.truncated = true; return }
                out.scanned++
                if (typeof f !== 'string' || !f.includes('!')) continue
                const stripped = f.replace(/"(?:""|[^"])*"/g, '""')
                if (!refRe.test(stripped)) continue
                cells++
                if (samples.length < 3) samples.push(`${cellRef(row, col)}: ${f.length > 80 ? `${f.slice(0, 80)}…` : f}`)
            }
        }

        try {
            const areas = formulas.Areas
            const n = areas ? Number(areas.Count) || 1 : 1
            for (let k = 1; k <= n; k++) {
                const a = areas && areas.Item ? areas.Item(k) : formulas
                if (!a) continue
                const ab = rangeBounds(a)
                if (ab.rows * ab.cols > LIMIT * 2) { out.truncated = true; continue }
                scanBlock(a.Formula, ab.row1, ab.col1)
            }
        } catch { /* 单张表读失败不影响其它表 */ }

        if (cells) {
            out.total += cells
            out.sheets.push({ sheet: nm, cells, samples })
        }
    }
    return out
}


/**
 * 待删表里有多少数据（给「删表确认」用）。
 *
 * @param {object} ws 工作表
 * @returns {{rows:number, cols:number, nonBlank:number, used:string}}
 */
function sheetDataStats(ws) {
    try {
        const used = usedBounds(ws)
        if (!boxHasContent(ws, used)) return { rows: 0, cols: 0, nonBlank: 0, used: '' }
        return {
            rows: used.row2 - used.row1 + 1,
            cols: used.col2 - used.col1 + 1,
            nonBlank: used.rows * used.cols - countBlanks(ws, used),
            used: `${cellRef(used.row1, used.col1)}:${cellRef(used.row2, used.col2)}`
        }
    } catch {
        return { rows: 0, cols: 0, nonBlank: 0, used: '' }
    }
}


/** 统计区域内空格数（只在删表确认这种低频路径上用）。 */
function countBlanks(ws, b) {
    try {
        const area = `${cellRef(b.row1, b.col1)}:${cellRef(b.row2, b.col2)}`
        const bl = ws.Range(area).SpecialCells(4)   // xlCellTypeBlanks
        if (!bl) return 0
        const areas = bl.Areas
        const n = areas ? Number(areas.Count) || 1 : 1
        let total = 0
        for (let k = 1; k <= n; k++) {
            const a = areas && areas.Item ? areas.Item(k) : bl
            if (!a) continue
            const ab = rangeBounds(a)
            total += ab.rows * ab.cols
        }
        return total
    } catch {
        // 没有空格时 SpecialCells(4) 会抛错，就是 0
        return 0
    }
}


/**
 * 统一的工作表管理入口。
 *
 * 以前 add 失败只会抛一句「重试未成功」，模型拿不到任何可行动信息，
 * 于是连撞三次同样的错。现在：先做本地预检（重名/非法名/不存在），
 * 再翻译 WPS 的原始报错，并附上现有表名与可选新名。
 */
export function manageSheet(action, name, newName, opt = {}) {
    const act = String(action || '').toLowerCase()
    /*
     * 跨簿建表/删表：多簿协同里「在学院A 里加一张汇总表」很常见。
     * 只操作活动簿时，模型只能先让用户手动切文件 —— 一步能做对的事变成两步。
     */
    const wb = opt.book ? bookByName(opt.book) : workbook()
    if (!wb) throw codedError('ENOWB', '当前没有打开的表格文档')
    const names = sheetNames(wb)

    if (act === 'list') {
        // 备份表不混进主清单：它们只是过程产物，列出来只会稀释「有哪些业务表」
        const { normal, backups } = splitBackups(names)
        return {
            action: 'list',
            book: bookLabel(wb),
            sheets: normal,
            count: normal.length,
            ...(backups.length ? {
                backupSheets: backups,
                backupCount: backups.length,
                backupNote: `${backups.length} 张 _备份_* 自动备份表已折叠；确认无用可 cleanup_backups`
            } : {}),
            allSheets: names,
            /* 指定了 book 就必须报那本簿的活动表，不能拿活动簿的来凑 */
            activeSheet: activeSheetName(wb)
        }
    }

    if (act === 'add') {
        assertWritable(wb)
        const n = checkSheetName(name)
        if (n && names.includes(n)) {
            // 给出可用的替代名，模型不用再猜
            let i = 2
            while (names.includes(`${n}${i}`)) i++
            throw codedError('EEXIST', `工作表「${n}」已存在。`, {
                hint: `可改用「${n}${i}」，或对已有表执行 rename。现有表：${sheetListText(names)}`,
                candidates: [`${n}${i}`]
            })
        }
        try {
            const out = addSheet(n, wb)
            invalidateBookNamesCache()
            invalidateCtxCache()
            // activate 默认 false：新建表不抢当前视图，避免用户正在看的表被切走。
            // 但这件事必须明说 —— 早期不回报，模型以为建完就在新表上，接着写数据全写错地方。
            let activated = false
            if (opt.activate) {
                try { wb.Sheets.Item(out.name).Activate(); activated = true } catch { /* 忽略 */ }
            }
            const fresh = sheetNames(wb)
            return {
                ...out, action: 'add',
                book: bookLabel(wb),
                sheets: splitBackups(fresh).normal,
                allSheets: fresh,
                activated,
                activeSheet: activeSheetName(wb),
                note: activated ? '已切换到新表' : '新表已创建但未切换；后续写数据请带表名前缀（如 表名!A1）'
            }
        } catch (err) {
            throw translateSheetError(err, `新建工作表「${n || '(自动命名)'}」`)
        }
    }

    if (act === 'delete') {
        if (!name) throw codedError('EARGS', 'delete 需要 name', { hint: '先用 list_sheets 确认表名。' })
        if (!names.includes(name)) {
            throw codedError('ENOENT', `工作表不存在：「${name}」。`, { hint: `现有表：${sheetListText(names)}` })
        }
        if (names.length <= 1) {
            throw codedError('EREF', '不能删除最后一张工作表。', { hint: '至少需要保留一张。' })
        }

        /*
         * 删表前的体检 + 二次确认。
         *
         * 以前 delete 直接执行，既不报「有多少行数据」，也不报「被几个公式引用」——
         * 删完才发现汇总表全是 #REF!，而且不可撤销。
         * 现在：先算出数据规模与引用数，没传 confirm:true 就不删。
         * 这是唯一一个「不可逆且影响跨表」的操作，值得多要一次确认。
         */
        const targetWs = wb.Sheets.Item(name)
        assertWritable(wb, targetWs)
        const stats = sheetDataStats(targetWs)
        let refs = null
        try { refs = scanSheetRefs(wb, name) } catch { refs = null }

        const affected = {
            dataRows: stats.rows,
            dataCells: stats.nonBlank,
            usedRange: stats.used,
            ...(refs ? {
                formulaRefs: refs.total,
                referencingSheets: refs.sheets.map((s) => s.sheet),
                ...(refs.sheets.length ? { refSamples: refs.sheets[0].samples } : {}),
                ...(refs.truncated ? { refsTruncated: true } : {})
            } : {})
        }

        if (opt.confirm !== true) {
            const warnings = []
            if (stats.nonBlank) warnings.push(`「${name}」有 ${stats.nonBlank} 个非空格（${stats.used}）`)
            if (refs && refs.total) {
                warnings.push(`${refs.total} 个公式引用了它（在 ${refs.sheets.map((s) => s.sheet).join('、')}），删掉后会变成 #REF!`)
            }
            return {
                action: 'delete',
                deleted: false,
                needsConfirm: true,
                sheet: name,
                ...affected,
                ...(warnings.length ? { warning: `尚未删除。${warnings.join('；')}。` } : {
                    warning: `尚未删除。「${name}」是空表，确认无影响后传 confirm:true 即可删除。`
                }),
                hint: '确认要删就再调一次，带 confirm:true；想保留数据先复制到新表。'
            }
        }

        // 删表是最彻底的一种破坏：先把整张已用区域留一份快照。
        // 但删「备份表」本身不再备份 —— 否则会造出 _备份__备份_… 的套娃。
        let backupFields = {}
        const isBackupSheet = String(name).startsWith(BACKUP_PREFIX)
        if (opt.backup === false || isBackupSheet) {
            if (isBackupSheet && opt.backup !== false) {
                backupFields = { backupNote: '这是备份表，删除时不再生成新的备份。' }
            } else {
                backupFields = {
                    backupSkipped: true,
                    backupNote: '已按 backup:false 跳过备份 —— 删表不可撤销。'
                }
            }
        } else {
            try {
                const used = usedBounds(targetWs)
                if (boxHasContent(targetWs, used)) {
                    const info = snapshotRange(targetWs, used)
                    backupFields = {
                        backup: info,
                        backupNote: `删除前已把「${name}」的 ${info.address} 备份到「${info.sheet}」；` +
                            `需要恢复原表时可直接调用 restore_backup({sheet:"${name}"}) 一键重建并还原。`
                    }
                } else {
                    backupFields = { backupNote: '该表没有内容，未生成备份。' }
                }
            } catch (err) {
                // 备份失败就不能删：宁可报错，也不要「删了才发现没备份」
                if (err && err.code === 'EBACKUP') throw err
                throw codedError('EBACKUP', `删除前备份失败：${String(err?.message || err)}`, {
                    hint: '确认数据另有备份后可传 backup:false 跳过（不建议）。'
                })
            }
        }

        try {
            const out = deleteSheet(name, wb)
            invalidateBookNamesCache()
            invalidateCtxCache()
            /*
             * 表没了，它的块记录也必须消失。
             * 否则 `list_blocks` 一直报「思政!J1 写过」，下一轮按它去读/追加，
             * 只会得到「工作表不存在」—— 而这条记录看起来还像是有效线索。
             */
            if (!out.deferred) {
                try { forgetBlocks({ book: bookLabel(wb), sheet: name, box: 'A1:ZZ1048576' }) } catch { /* 登记簿失败不影响删表 */ }
            }
            const active = activeSheetName(wb)
            const fresh = out.deferred ? names : sheetNames(wb)
            return {
                ...out, action: 'delete',
                book: bookLabel(wb),
                sheets: splitBackups(fresh).normal,
                allSheets: fresh,
                activeSheet: active,
                ...backupFields,
                note: `已删除「${name}」；当前活动表是「${active}」` +
                    (active === name ? '（删除未生效，该表仍在）' : '')
            }
        } catch (err) {
            throw translateSheetError(err, `删除工作表「${name}」`)
        }
    }

    if (act === 'rename') {
        if (!name || !newName) {
            throw codedError('EARGS', 'rename 需要 name 与 newName', { hint: '如 {"action":"rename","name":"Sheet1","newName":"汇总"}' })
        }
        if (!names.includes(name)) {
            throw codedError('ENOENT', `工作表不存在：「${name}」。`, { hint: `现有表：${sheetListText(names)}` })
        }
        const nn = checkSheetName(newName)
        if (nn !== name && names.includes(nn)) {
            throw codedError('EEXIST', `已有名为「${nn}」的工作表。`, { hint: '换一个名字。' })
        }
        try {
            const wasActive = activeSheetName(wb) === name
            assertWritable(wb, wb.Sheets.Item(name))
            renameSheet(name, nn, wb)
            invalidateBookNamesCache()
            invalidateCtxCache()
            /* 块记录跟着改表名，不然「改名后原来写过的块」就再也查不到 */
            try { renameSheetBlocks({ book: bookLabel(wb), from: name, to: nn }) } catch { /* 登记簿失败不影响改名 */ }
            const fresh = sheetNames(wb)
            return {
                action: 'rename', from: name, to: nn,
                book: bookLabel(wb),
                sheets: splitBackups(fresh).normal,
                allSheets: fresh,
                activeSheet: activeSheetName(wb),
                ...(wasActive ? { note: `原活动表已改名为「${nn}」，活动表随之更新` } : {})
            }
        } catch (err) {
            throw translateSheetError(err, `重命名「${name}」→「${nn}」`)
        }
    }

    throw codedError('EARGS', `未知的工作表操作：${action}`, {
        hint: '可用 add / delete / rename / list。'
    })
}


/** 新增工作表（关闭自动重算与刷新，防止公式大工作簿建表触发全簿重算卡死）。 */
export function addSheet(name, wbOverride) {
    const wb = wbOverride || workbook()
    if (!wb) throw new Error('当前没有打开的表格文档')
    return withCalcOff(() => {
        const prev = sheetName(wb.ActiveSheet)

        const ws = wb.Sheets.Add()
        if (name) {
            try {
                ws.Name = name
            } catch (err) {
                // 名字冲突时不留垃圾表：先删掉再抛，否则每次重试都多一张 SheetN
                try { ws.Delete() } catch { /* ignore */ }
                throw err
            }
        }
        const created = sheetName(ws)

        // 新建后把活动表切回原来那张。
        //
        // Sheets.Add() 会把新表设为活动表，于是后面不带表名的操作（freeze_panes、
        // 无地址的 read_range）全都落到这张空表上 —— 真机出现过「冻结窗格冻到
        // 了刚建的空表」这种诡异现象。要把数据写进新表，用「表名!地址」即可。
        let active = prev
        try {
            if (prev && wb.Sheets.Item(prev)) {
                wb.Sheets.Item(prev).Activate()
                active = sheetName(wb.ActiveSheet)
            }
        } catch { /* 激活失败不影响建表结果 */ }

        return { name: created, activeSheet: active, activated: active === created }
    }, { recalc: false })
}


/** 删除工作表（至少保留一个；关闭自动重算避免公式大工作簿删表卡死）。 */
export function deleteSheet(name, wbOverride) {
    const wb = wbOverride || workbook()
    if (!wb) throw new Error('当前没有打开的表格文档')
    if (wb.Sheets.Count <= 1) throw new Error('至少需要保留一个工作表')
    const ws = wb.Sheets.Item(name)
    if (!ws) throw new Error(`工作表不存在：${name}`)

    // 删除工作表时 WPS 会弹「确定要删除吗？」模态框，它会**阻塞加载项的 JS 线程**：
    // 请求一直等到用户点掉对话框才返回，10 秒后就是一个莫名其妙的超时错误。
    // 真机上 WPS 的 Application 没有 DisplayAlerts 可写，所以分两步：
    //   ① 能关提示就先关（Excel 兼容层有，WPS 多数版本没有，取不到就跳过）；
    //   ② 关不掉就先把结果返回，再异步删 —— 至少不会把整条请求卡死。
    const A = app()
    let alertsOff = false
    let prevAlerts
    try {
        prevAlerts = A.DisplayAlerts
        A.DisplayAlerts = false
        alertsOff = A.DisplayAlerts === false
    } catch {
        alertsOff = false
    }

    if (!alertsOff) {
        if (typeof setTimeout === 'function') {
            setTimeout(() => {
                try { withCalcOff(() => ws.Delete(), { recalc: false }) } catch { /* 用户点了取消就算了 */ }
            }, 50)
            return {
                deleted: name,
                deferred: true,
                note: 'WPS 会弹「确认删除」对话框阻塞界面，已先返回结果；请在弹出的框上点确定完成删除。'
            }
        }
        withCalcOff(() => ws.Delete(), { recalc: false })
        return { deleted: name, deferred: false }
    }

    try {
        withCalcOff(() => ws.Delete(), { recalc: false })
    } finally {
        if (prevAlerts !== undefined) {
            try { A.DisplayAlerts = prevAlerts } catch { /* ignore */ }
        } else {
            try { A.DisplayAlerts = true } catch { /* ignore */ }
        }
    }

    // 校验：有的版本 Delete 静默失败（例如被保护的工作表）
    let stillExists = false
    try { stillExists = !!wb.Sheets.Item(name) } catch { stillExists = false }
    if (stillExists) {
        throw new Error(`删除「${name}」没有生效：该表可能受保护，或被其它数据透视表引用。`)
    }
    return { deleted: name, deferred: false }
}


/** 重命名工作表。 */
export function renameSheet(oldName, newName, wbOverride) {
    const ws = wbOverride ? sheetIn(wbOverride, oldName) : sheet(oldName)
    ws.Name = newName
    return { name: newName, ...(wbOverride ? { book: bookLabel(wbOverride) } : {}) }
}


/** WPS 常量：排序方向、删除/插入位移、粘贴类型。 */
const XL = {
    ascending: 1,
    descending: 2,
    headerYes: 1,
    headerNo: 2,
    shiftDown: -4121,
    shiftRight: -4161,
    shiftUp: -4162,
    shiftLeft: -4159,
    pasteValues: -4163
}


/**
 * 把排序键规范化为工作表绝对列号。
 *
 * 接受三种写法，模型不用记约定：
 *   - 数字 1..N：区域内相对列序号（1 = 区域第一列）
 *   - 字母 "B"：工作表绝对列
 *   - 字符串 "2"：同数字
 */
function resolveSortColumn(b, spec, ws, header) {
    if (spec === undefined || spec === null || spec === '') return b.col1
    if (typeof spec === 'number' && Number.isFinite(spec)) return b.col1 + Math.max(0, spec - 1)

    const s = String(spec).trim()
    // 优先匹配表头名，防止 GPA / ID / NO 等短字母表头被误解析为列字母
    if (header && ws) {
        try {
            const hb = { row1: b.row1, col1: b.col1, row2: b.row1, col2: b.col2, rows: 1, cols: b.cols }
            const hr = (readMatrix(ws, ws.Range(`${cellRef(b.row1, b.col1)}:${cellRef(b.row1, b.col2)}`), hb, 'value', 1)[0] || [])
            const idx = hr.findIndex((h) => String(h === null || h === undefined ? '' : h).trim() === s)
            if (idx >= 0) return b.col1 + idx
        } catch { /* 读不到表头就继续按列字母/序号解析 */ }
    }
    if (/^[A-Za-z]+$/.test(s)) return colToNum(s.toUpperCase())
    if (/^\d+$/.test(s)) return b.col1 + Number(s) - 1
    throw codedError('EARGS', `无法识别的排序列：${spec}`, { hint: '可用表头名（如「人数」）、区域内列序号（1、2）或列字母（如 B）。' })
}


/**
 * 对区域排序。
 *
 * 不用 WPS 原生 Range.Sort：它不稳定（并列行序无保证）、不告诉我们并列了几行、
 * 真机上还会对含公式的整行重算引用，看起来「排了但没排对」。
 * 改成「读值 → JS 稳定排序（ES2019 起保证稳定）→ 整块写回 → 回读校验」。
 * 代价是区域内公式被固化成值，如实回报在 formulasFrozen 里。
 *
 * @param {Array} [opt.keys] 多键：[{ column: 2, order: 'desc' }]，最多 3 个
 * @param {number|string} [opt.column] 单键简写
 */
export function sortRange(target, opt = {}) {
    const { ws, r: rawRange, addr: reqAddr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const rawBounds = rangeBounds(rawRange)

    /*
     * 区域完整性守卫。
     *
     * 用户说「按 B 列排」，给的常是 B8:B11；只排这一列会把相邻的 A/C/D 留在原地，
     * 排完「组」和「值」就错位了 —— 而且原来还回报 verified:true。
     * 这里把区域扩到所在连续数据块，并按整行排序，同时回报扩了什么。
     */
    const block = contiguousBlock(ws, rawBounds)
    const b = (block.rows > rawBounds.rows || block.cols > rawBounds.cols) ? block : rawBounds
    const expanded = !sameBox(b, rawBounds)
    const r = expanded ? ws.Range(boxAddr(b)) : rawRange
    const addr = expanded ? boxAddr(b) : reqAddr
    const header = opt.header === undefined ? true : !!opt.header

    let specs = Array.isArray(opt.keys) ? opt.keys.filter(Boolean).slice(0, 3) : []
    if (!specs.length) {
        const col = opt.column ?? opt.by ?? opt.col
        if (col === undefined) {
            throw codedError('EARGS', '排序需要指定列表头：column="C" 或 keys=[{column:3,order:"desc"}]', { hint: '支持列字母（"C"）、表头名或 1-based 列序号。' })
        }
        specs = [{ column: col, order: opt.order, tieBreak: opt.tieBreak }]
    }

    const keys = specs.map((k) => ({
        col: resolveSortColumn(b, k.column ?? k.by ?? k.col, ws, header),
        _raw: k.column ?? k.by ?? k.col,
        // 默认升序：和 Excel/WPS 的排序直觉一致。
        // 以前默认降序，传了 column 却没给 order 时会得到完全相反的结果，
        // 用户只会觉得「排错了」，而回报里看不出方向被谁改过。
        desc: String(k.order ?? 'asc').toLowerCase().startsWith('desc')
    }))
    /*
     * 列必须在区域内。
     * `column:"CZ"` 这种绝对列会被 colToNum 认下来，但落在区域外 ——
     * 逐行取值全是 undefined，比较器认为全部并列，于是「原序返回 + ok:true」，
     * 模型以为排好了，其实一格没动。这种事不能靠 tiedRows 让人自己看出来。
     */
    for (const k of keys) {
        if (k.col < b.col1 || k.col > b.col2) {
            throw codedError('EARGS',
                `排序列「${k._raw}」不在排序区域 ${addr} 内（本区是 ${numToCol(b.col1)}:${numToCol(b.col2)}）`, {
                hint: 'column 可以传表头名、区域内序号 1..N，或区域内的列字母。'
            })
        }
    }
    for (const k of keys) delete k._raw

    // 排序键必须落在数据行内：有表头则从第二行开始，否则首行也算数据
    const firstDataRow = header ? b.row1 + 1 : b.row1
    if (firstDataRow > b.row2) {
        throw codedError('ERANGE', `区域 ${addr} 只有表头一行，没有可排序的数据。`, {
            hint: '若首行本身就是数据，请传 header=false。'
        })
    }

    // 排序会重排数据、并把区域内公式固化成值 —— 动手前先留快照
    const bk = maybeBackup(ws, b, opt, '排序')

    if (opt.native) {
        const at = (col) => ws.Range(cellRef(firstDataRow, col))
        const argOf = (k) => (k.desc ? XL.descending : XL.ascending)
        const args = [at(keys[0].col), argOf(keys[0])]
        if (keys[1]) args.push(at(keys[1].col), undefined, argOf(keys[1]))
        if (keys[2]) args.push(at(keys[2].col), argOf(keys[2]))
        while (args.length < 7) args.push(undefined)
        args.push(header ? XL.headerYes : XL.headerNo)
        r.Sort(...args)
        return {
            sheet: sn, ...(book ? { book } : {}), address: addr, keys, header, mode: 'native',
            ...bk.fields,
            warning: '原生排序不稳定，并列行顺序不保证'
        }
    }

    // 一次性读出整块的值与公式。两块都不大（排序区通常几千格），
    // 但公式块只用来统计副作用，不再参与排序。
    const values = readMatrix(ws, r, b, 'value', b.rows)
    const formulas = readMatrix(ws, r, b, 'formula', b.rows)

    const dataStart = header ? 1 : 0
    const data = values.slice(dataStart)
    if (!data.length) throw codedError('ERANGE', '没有可排序的数据行')

    /** 数值化：纯数字（含数字字符串）按数值比，其余按文本比。 */
    const asNum = (v) => {
        if (typeof v === 'number') return Number.isFinite(v) ? v : null
        if (typeof v === 'string') {
            const t = v.trim()
            if (!t) return null
            const n = Number(t)
            return Number.isFinite(n) ? n : null
        }
        return null
    }

    // 比较器：多键 → 结束按原始行序兜底（这正是「稳定」的来源）
    const idx = data.map((_, i) => i)
    idx.sort((ia, ib) => {
        const ra = data[ia]
        const rb = data[ib]
        for (const k of keys) {
            const ci = k.col - b.col1
            const va = ra[ci]
            const vb = rb[ci]
            // 空值永远排在最后（升序降序都一样），否则空串会把整列顶到最前
            const ea = isBlankValue(va)
            const eb = isBlankValue(vb)
            if (ea || eb) {
                if (ea && eb) continue
                return ea ? 1 : -1
            }
            const na = asNum(va)
            const nb = asNum(vb)
            const numA = na !== null
            const numB = nb !== null
            // 数值与非数值严格分区：无论升序降序，数值始终排在前面，非数值文本排在后面（严格弱序）
            if (numA !== numB) return numA ? -1 : 1
            const d = (numA && numB) ? na - nb : String(va).localeCompare(String(vb), 'zh-Hans-CN')
            if (d) return k.desc ? -d : d
        }
        return ia - ib
    })

    const sorted = idx.map((i) => data[i])

    // 副作用统计：有多少格公式会被值覆盖
    let formulaCells = 0
    for (let i = dataStart; i < formulas.length; i++) {
        for (const f of formulas[i] || []) {
            if (typeof f === 'string' && f.startsWith('=')) formulaCells++
        }
    }

    // 整块写回（表头行不动）
    const dataRows = b.row2 - firstDataRow + 1
    const dataRange = (dataRows === 1 && b.cols === 1)
        ? ws.Range(cellRef(firstDataRow, b.col1))
        : ws.Range(`${cellRef(firstDataRow, b.col1)}:${cellRef(b.row2, b.col2)}`)
    withCalcOff(() => {
        dataRange.Value2 = (dataRows === 1 && b.cols === 1) ? sorted[0][0] : sorted
    })

    /*
     * 回读校验：真机上出现过「写进去了但顺序还是旧的」，只有回读能发现。
     *
     * 早期只校验第一个键 —— 多键排序时第二、三键是否真的生效完全看不出来，
     * 模型只能「信任」结果。现在按全部键做一次「字典序非递减」检查：
     * 前一个键相等时必须继续比下一个键，这正是排错时最难人工发现的部分。
     */
    const readCol = (colNum) => {
        try {
            const raw = ws.Range(`${cellRef(firstDataRow, colNum)}:${cellRef(b.row2, colNum)}`).Value2
            return Array.isArray(raw) ? raw.map((row) => (Array.isArray(row) ? row[0] : row)) : [raw]
        } catch { return [] }
    }

    const keyCol = keys[0].col
    const checkCols = keys.map((k) => readCol(k.col))
    const canVerify = checkCols.every((arr) => arr.length === data.length)

    let ordered = null
    let firstBreak = null
    if (canVerify && data.length > 1) {
        ordered = true
        for (let i = 1; i < data.length && ordered; i++) {
            for (let ki = 0; ki < keys.length; ki++) {
                const prev = checkCols[ki][i - 1]
                const cur = checkCols[ki][i]
                const pe = isBlankValue(prev)
                const ce = isBlankValue(cur)
                if (pe || ce) {
                    // 空值约定排最后：前一格空、当前非空 → 顺序错了
                    if (pe && !ce) { ordered = false; firstBreak = { row: firstDataRow + i, key: keys[ki] } }
                    break
                }
                const np = asNum(prev)
                const nc = asNum(cur)
                const d = (np !== null && nc !== null)
                    ? np - nc
                    : String(prev).localeCompare(String(cur), 'zh-Hans-CN')
                if (d === 0) continue            // 该键并列 → 交给下一个键判断
                if (keys[ki].desc ? d < 0 : d > 0) {
                    ordered = false
                    firstBreak = { row: firstDataRow + i, key: keys[ki] }
                }
                break
            }
        }
    }

    /*
     * 行完整性校验。
     *
     * 只检查「按键有序」是不够的：只排一列也能排成有序，但整行的对应关系
     * 已经错了 —— 这正是用户遇到的情况（组和值互相错位），而当时还回报
     * verified:true。这里比对排序前后「每一行的值组合」多重集，一致才算过。
     */
    let rowSetOk = null
    try {
        const afterBounds = {
            row1: firstDataRow, col1: b.col1, row2: b.row2, col2: b.col2,
            rows: data.length, cols: b.cols
        }
        const after = readMatrix(
            ws,
            ws.Range(`${cellRef(firstDataRow, b.col1)}:${cellRef(b.row2, b.col2)}`),
            afterBounds, 'value', data.length
        )
        const sig = (row) => (row || []).map((v) => {
            if (isBlankValue(v)) return '~'
            if (typeof v === 'number') return 'n' + roundSignificant(v)
            return 's' + String(v).trim()
        }).join('\u0001')
        const before = data.map(sig).sort()
        const got = after.map(sig).sort()
        rowSetOk = before.length === got.length && before.every((s, i) => s === got[i])
    } catch { rowSetOk = null }

    const valuesOfKey = data.map((row) => row[keyCol - b.col1])
    const keyCounts = new Map()
    for (const v of valuesOfKey) {
        const k = isBlankValue(v) ? '\u0000' : String(v)
        keyCounts.set(k, (keyCounts.get(k) || 0) + 1)
    }
    // 并列行数 = 所有「该键值出现不止一次」的行数。
    // 旧版只叫 tiedRows，用户看到 4965 以为「只排了 4965 行」，这里补上 distinctKeys 与解释。
    let dupCount = 0
    for (const [, n] of keyCounts) if (n > 1) dupCount += n
    const distinctKeys = keyCounts.size

    /*
     * 样本：给出前 5 行在「所有排序键」上的取值 —— 也就是一行一个组合。
     *
     * 只给首末值时，多键排序的中间段是否正确完全不可验证；
     * 按行给出键组合，模型能直接看出「主键降序、次键升序」有没有真的生效。
     */
    const headN = Math.min(5, sorted.length)
    const sampleHead = []
    for (let i = 0; i < headN; i++) {
        const row = {}
        keys.forEach((k, ki) => { row[numToCol(k.col)] = sorted[i] ? sorted[i][k.col - b.col1] : null })
        sampleHead.push(row)
    }
    const tailRow = sorted.length
        ? (() => {
            const row = {}
            keys.forEach((k) => { row[numToCol(k.col)] = sorted[sorted.length - 1][k.col - b.col1] })
            return row
        })()
        : null

    // 表头推断：header 默认 true，但首行若明显是数据，要提示而不是静默吞掉
    const headerCheck = header ? headerLikely(values) : { likely: true, reason: '' }

    const warnParts = []
    if (headerCheck.likely === false) {
        warnParts.push(`首行可能不是表头（${headerCheck.reason}），但 header 默认 true 已把它排除在排序之外。` +
            '若首行本身是数据，请传 header=false 重排。')
    }
    if (rowSetOk === false) {
        warnParts.push('排序后回读发现「行与值的对应关系」发生了变化 —— 数据很可能已错位，请撤销后重试。')
    } else if (ordered === false) {
        warnParts.push(`排序后回读发现第 ${firstBreak ? firstBreak.row : '?'} 行起顺序与预期不符` +
            (firstBreak ? `（键 ${numToCol(firstBreak.key.col)}）` : '') +
            '，请检查是否有多处合并单元格或受保护区域。')
    }

    return {
        sheet: sn,
        address: addr,
        // 用户给的区域与实际排序的区域不一致时，必须说清楚扩了什么
        ...(expanded ? {
            requested: reqAddr,
            expandedTo: addr,
            expandNote: `区域已从 ${reqAddr} 扩到 ${addr}（连续数据块），按整行排序，避免只排一列导致整行错位。`
        } : {}),
        ...(book ? { book } : {}),
        rows: data.length,
        cols: b.cols,
        header,
        ...(headerCheck.likely === false ? { headerSuspect: true } : {}),
        mode: 'stable',
        // sorted 是旧字段名，容易被读成「排了几行」；rowsSorted 才是行数
        sorted: keys.length,
        sortKeys: keys.length,
        rowsSorted: data.length,
        cellsMoved: data.length * b.cols,
        keys: keys.map((k) => ({ column: numToCol(k.col), order: k.desc ? 'desc' : 'asc' })),
        distinctKeys,
        // 并列行数：让模型知道「有 N 行的键值相同」，这是稳定排序的价值所在
        ...(dupCount ? {
            tiedRows: dupCount,
            tieBreak: '并列按原行序（稳定）',
            tiedNote: `${distinctKeys} 个不同的主键值中有并列，涉及 ${dupCount} 行；` +
                '它们保持操作前的先后顺序。tiedRows 不是「排序行数」。'
        } : {}),
        ...bk.fields,
        ...(formulaCells ? {
            formulasFrozen: formulaCells,
            note: `排序把 ${formulaCells} 个公式固化成了值。若要保留公式，请先复制一份再排序。`
        } : {}),
        // verified 必须同时满足「按键有序」和「行值集合未变」，否则宁可不给
        ...(ordered === null || rowSetOk === null ? {} : { verified: ordered && rowSetOk }),
        ...(warnParts.length ? { warning: warnParts.join(' ') } : {}),
        sample: {
            head: sampleHead,
            tail: tailRow,
            first: sorted[0] ? sorted[0][keyCol - b.col1] : null,
            last: sorted.length ? sorted[sorted.length - 1][keyCol - b.col1] : null
        }
    }
}


/**
 * 插入或删除整行 / 整列。
 *
 * @param {string} target 定位基准区域
 * @param {object} opt
 * @param {'insert'|'delete'} [opt.action] 默认 insert
 * @param {'row'|'col'} [opt.axis] 默认 row
 * @param {number} [opt.count] 数量，默认 1
 */
export function shiftRows(target, opt = {}) {
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const b = rangeBounds(r)
    const action = String(opt.action || 'insert').toLowerCase()
    const axisRaw = String(opt.axis || opt.direction || 'row').toLowerCase()
    const isCol = axisRaw.startsWith('col') || axisRaw === '列'
    const count = Math.max(1, Math.floor(Number(opt.count) || 1))

    // Insert/Delete 的作用次数由区域尺寸决定，所以把起点扩成 count 份
    // count=1 时写成单格（A5），不要生成 A5:A5 这种冗余区域
    const span = (r1, c1, r2, c2) => (r1 === r2 && c1 === c2)
        ? cellRef(r1, c1)
        : `${cellRef(r1, c1)}:${cellRef(r2, c2)}`

    let block
    if (isCol) {
        block = ws.Range(span(1, b.col1, 1, b.col1 + count - 1)).EntireColumn
    } else {
        block = ws.Range(span(b.row1, 1, b.row1 + count - 1, 1)).EntireRow
    }

    const deleting = action.startsWith('del')
    /*
     * 边界防护：删/插的行列数必须落在工作表内，且要让人知道「删过头了」。
     *
     * 真机上 count:9999 打到一张 5 行的表，不会报错 —— 它会老老实实删掉
     * 9999 行，把下方所有内容一起移走，回报里只有一句 count=9999。
     * 备份能救，但没人会想到要救，因为回报看起来完全正常。
     */
    const used = usedBounds(ws)
    const hasData = boxHasContent(ws, used)
    const limit = isCol ? 16384 : 1048576
    const start = isCol ? b.col1 : b.row1
    if (count > limit - start + 1) {
        throw codedError(
            'ERANGE',
            `要${deleting ? '删除' : '插入'} ${count} ${isCol ? '列' : '行'}，但从第 ${start} ${isCol ? '列' : '行'}起只剩 ${limit - start + 1} ${isCol ? '列' : '行'}，超出工作表边界。`,
            { hint: `工作表最多 ${limit} ${isCol ? '列' : '行'}；请减小 count 或换一个起始位置。` }
        )
    }
    /** 起始位置之后真正有数据的行列数（删除时的「有效范围」） */
    const dataCount = Math.max(0, (isCol ? used.col2 : used.row2) - start + 1)
    const overrun = hasData && count > dataCount

    let backupFields = {}
    if (deleting) {
        /*
         * 删行/删列会把下方数据整体上移，只备份目标那几行没有意义 ——
         * 要留就得留整张已用区域，否则「还原」还原不出原来的行序。
         */
        if (opt.backup === false) {
            backupFields = {
                backupSkipped: true,
                backupNote: '已按 backup:false 跳过备份 —— 删除行列不可撤销。'
            }
        } else {
            if (hasData) {
                const info = snapshotRange(ws, used)
                backupFields = {
                    backup: info,
                    backupNote: `删除前已把整张「${sn}」的 ${info.address} 备份到「${info.sheet}」。`
                }
            }
        }
        block.Delete(isCol ? XL.shiftLeft : XL.shiftUp)
    } else {
        block.Insert(isCol ? XL.shiftRight : XL.shiftDown)
    }
    return {
        sheet: sn, ...(book ? { book } : {}), address: addr, action: deleting ? 'delete' : 'insert',
        axis: isCol ? 'col' : 'row', count,
        ...(overrun
            ? {
                overrun: true,
                countNote: deleting
                    ? `要删除 ${count} ${isCol ? '列' : '行'}，但第 ${start} ${isCol ? '列' : '行'}之后只有 ${dataCount} ${isCol ? '列' : '行'}有数据 —— 多删的 ${count - dataCount} ${isCol ? '列' : '行'}是空行，不会丢内容，但会让有效区域变小`
                    : `要插入 ${count} ${isCol ? '列' : '行'}，超过数据区范围（${dataCount} ${isCol ? '列' : '行'}），新${isCol ? '列' : '行'}会落在数据下方`
            }
            : {}),
        ...backupFields
    }
}


/**
 * 复制区域到另一处（可跨表）。
 * 默认连格式一起复制；onlyValues=true 只搬数值/公式结果，不把配色带过去。
 */
export function copyRange(from, to, opt = {}) {
    const src = range(from)
    const dst = parseTarget(to, src.sheetName)
    // 目标只给了表名（"汇总!"）时从 A1 开始，别把空串丢给 Range()
    const dstAddr = String(dst.addr || '').trim() || 'A1'
    const dest = destSheetOf(dst, src.sheetName, !!opt.createSheet)
    const ds = dest.ws
    assertWritable(dest.wb || (dest.book ? bookByName(dest.book) : workbook()), ds)
    const dr = ds.Range(dstAddr)
    if (!dr) throw new Error(`无法定位目标区域：${to}`)

    let size = null
    if (opt.onlyValues) {
        const b = rangeBounds(src.r)
        const matrix = readMatrix(src.ws, src.r, b, 'value', b.rows)
        // 目标必须按源尺寸展开再写。
        // 早期直接 dr.Value2 = matrix，而 dr 只是「左上角那一格」——
        // 4978 行 × 8 列只写进 A1 一格，调用方还以为复制成功了。
        const isSingle = b.rows === 1 && b.cols === 1
        const target = isSingle
            ? dr
            : ds.Range(`${cellRef(dr.Row, dr.Column)}:${cellRef(dr.Row + b.rows - 1, dr.Column + b.cols - 1)}`)
        target.Value2 = isSingle ? (matrix[0] ? matrix[0][0] : null) : matrix
        size = { rows: b.rows, cols: b.cols }
    } else {
        src.r.Copy(dr)
    }

    /*
     * 落点必须能核对。
     *
     * `to:"汇总!A12"` 不带簿前缀时，destSheetOf 会落到活动簿；而多簿场景下
     * 「汇总」可能在两本簿里都有 —— 以前返回 `to:"汇总!A12"` 原样回显，
     * 用户/模型完全看不出数据进了哪本文件，只能靠肉眼比对两本簿才发现复制错。
     * 现在 to 一律带 [簿名]，并把「同名表也在别处」的歧义一并报出来。
     */
    const dstBook = dest.book
    const guards = bookGuards(dstBook, sheetName(ds), !!dst.book)
    /*
     * 从备份表整块搬回去是最容易踩的坑：备份**保留原坐标**，
     * 原区域在 B2:F30 时备份表 A1 是空的，从 A1 复制就会整体下移/右移，
     * 表头被空行顶掉，而 copy_range 回执照旧「成功」。
     * 这里不拦（搬到别处也许是故意的），但必须说清正确姿势是 restore_backup。
     */
    const fromBackup = String(src.sheetName || '').startsWith(BACKUP_PREFIX)
    return {
        from: `[${src.book}]${src.sheetName}!${src.addr}`,
        to: `[${dstBook}]${sheetName(ds)}!${dstAddr}`,
        onlyValues: !!opt.onlyValues,
        ...(src.book ? { sourceBook: src.book } : {}),
        ...(dstBook ? { targetBook: dstBook } : {}),
        ...guards,
        ...(size ? size : {}),
        ...(fromBackup ? {
            fromBackup: true,
            fromBackupNote: `源是备份表「${src.sheetName}」。备份按**原坐标**存放（原区域不在 A1 时，备份表 A1 是空的），` +
                '整块复制到别的起点会整体位移。要还原原表请用 restore_backup({backup:"' + src.sheetName + '"})；' +
                '确实要挪位置时，先把 to 的起点对齐到备份里的实际地址。'
        } : {})
    }
}


/**
 * 查找替换。
 * 不用 Range.Replace：它只回 boolean（说不清替换了几处），还会把公式里的
 * 文本一起改掉。这里逐格只改「值」、跳过公式格，并给出精确的替换处数。
 * @param {string} what 字面文本（不是正则）；to 传空串即删除
 */
export function replace(target, what, to, opt = {}) {
    const needle = String(what ?? '')
    if (!needle) throw codedError('EARGS', '要找的内容不能为空', { hint: '请提供非空字面文本 what（删除匹配内容可将 to 设为空串）。' })
    const { ws, r, addr, sheetName: sn, book } = range(target)
    assertWritable(book ? bookByName(book) : workbook(), ws)
    const c = clipToUsed(ws, r, rangeBounds(r))
    const b = c.b
    const target0 = c.r

    const matchCase = !!opt.matchCase
    const whole = !!opt.wholeCell
    const flags = matchCase ? 'g' : 'gi'
    const pattern = new RegExp(whole ? `^${escapeRe(needle)}$` : escapeRe(needle), flags)
    const value = String(to ?? '')

    const matrix = readMatrix(ws, target0, b, 'value', b.rows)
    let count = 0
    let skippedFormula = 0

    for (let i = 0; i < matrix.length; i++) {
        for (let j = 0; j < matrix[i].length; j++) {
            const v = matrix[i][j]
            if (isBlankValue(v)) continue
            const text = typeof v === 'string' ? v : String(v)
            pattern.lastIndex = 0
            if (!pattern.test(text)) continue

            const row = b.row1 + i
            const col = b.col1 + j
            const cell = cellAt(ws, row, col)
            // 公式格不动：改它的文本会让公式失效，属于"看起来替换成功了，实际毁了表"
            const f = String(cell.Formula ?? '')
            if (f.startsWith('=')) { skippedFormula++; continue }

            pattern.lastIndex = 0
            const next = whole ? value : text.replace(pattern, value)
            cell.Value2 = next
            count++
        }
    }

    return {
        sheet: sn,
        ...(book ? { book } : {}),
        address: addr,
        replaced: count,
        ...(skippedFormula ? { skippedFormula, note: `${skippedFormula} 个公式格未改动` } : {}),
        ...(c.clipped ? { clippedTo: c.clipped } : {})
    }
}
