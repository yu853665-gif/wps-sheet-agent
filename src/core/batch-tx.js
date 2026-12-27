/**
 * batch-tx.js —— batch 批量执行与两级事务回滚引擎（cells 单元格快照 / full 全工作簿检查点）
 *
 * 从 tools.js 拆出（无环 DAG：依赖 tool-schemas.js，通过 createBatchRunner 注入单步执行器）。
 */
import { READ_ONLY_TOOLS } from './tool-schemas.js'
import { normalizeToolArgs } from './tool-normalize.js'
import { createRecoveryCatchTracker } from './common.js'

/** 各写类工具的「目标区域」参数名（事务抓快照要用）。 */
const TX_TARGET_KEY = new Map([
    ['write_range', 'address'],
    ['set_formula', 'address'],
    ['fill_formula', 'address'],
    ['fill_series', 'address'],
    ['clear_range', 'address'],
    ['replace_cells', 'address'],
    ['coerce_numbers', 'address'],
    ['paste_values', 'to'],
    ['copy_range', 'to']
])

const TX_ROLLBACKABLE = new Set(TX_TARGET_KEY.keys())

/**
 * 无法用单元格快照回滚的操作。
 *
 * 插入/删除行、排序、去重、建删表都会改变「行号 → 数据」的对应关系，
 * 把值写回原地址只会得到一张错位的表 —— 这比不回滚更危险。
 * 它们本来就有 `_备份_*`，让调用方显式拆开处理。
 *
 * manage_sheet 单独处理：add 可以回滚（删掉新建的表），
 * delete/rename 不可逆，仍然拒绝。
 */
const TX_STRUCTURAL = new Set([
    'sort_range', 'remove_duplicates', 'insert_delete',
    'filter_to_sheet', 'merge_cells', 'restore_backup'
])

/**
 * 事务无法撤销的工作表操作。
 *
 * add 是「从无到有」，回滚就是把新表删掉，完全可逆；
 * delete 删的是已有数据、rename 改的是引用关系，两者都无法用快照还原。
 */
const TX_SHEET_ACTIONS_BLOCKED = new Set(['delete', 'rename'])

/**
 * 事务里「不产生单元格快照」的操作。
 *
 * transaction 只对写值类工具抓快照；格式、筛选、冻结窗格、重算
 * 这些改了却不在回滚范围内。以前回报里只有 rolledBack:true，
 * 模型会以为「整批都能还原」，结果回滚后格式还留在表上。
 * 现在逐个点名（见 uncoveredSteps）。
 */
const TX_UNCOVERED = new Map([
    ['format_range', '格式（字体/颜色/列宽/边框）不在快照范围'],
    ['auto_fit', '列宽行高不在快照范围'],
    ['freeze_panes', '冻结窗格不在快照范围'],
    ['set_filter', '筛选状态不在快照范围'],
    ['recalculate', '重算本身不改数据，但会让易失函数刷新为新值'],
    ['analyze_sheet', '内部按表写多块，超出单区域快照的范围；要回滚请分表用 write_range'],
    ['manage_sheet', '工作表结构（新建的表会在回滚时删除，已有表不受影响）'],
    ['manage_chart', '图表对象不在单元格快照范围内'],
    ['manage_image', '图片对象不在单元格快照范围内'],
    ['create_pivot', '数据透视表写入（新建工作表会在回滚时删除，已有区域请分步操作）'],
    ['link_formulas', '语义化联动公式写入（含自动列宽适配）'],
    ['word_bridge', 'Word/文字文档改动不在表格单元格快照范围内']
])


/**
 * 双宿主共享的 batch 参数拆解器（供 Sheet `batch-tx.js` 与 Word `word-tools.js` 复用）。
 * 兼容 operations/steps/ops/calls、压缩省略标记拦截、JSON 字符串、单对象、根级 tool/args 及 arguments/params 别名。
 */
export function extractBatchRawOps(raw) {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
        return { operations: null, autoWrapped: null, omissionStub: false }
    }
    let operations = raw.operations !== undefined
        ? raw.operations
        : (raw.steps !== undefined ? raw.steps : (raw.ops !== undefined ? raw.ops : raw.calls))
    let autoWrapped = null
    if (typeof operations === 'string') {
        if (/此参数为省略标记|该次调用已执行完毕/.test(operations)) {
            return { operations: null, autoWrapped: null, omissionStub: true }
        }
        const t = operations.trim()
        if (!t.startsWith('[') && !t.startsWith('{')) {
            return { operations: null, autoWrapped: null, omissionStub: false }
        }
        try { operations = JSON.parse(t) } catch { return { operations: null, autoWrapped: null, omissionStub: false } }
    }
    if (operations && !Array.isArray(operations) && typeof operations === 'object' && (operations.tool || operations.name)) {
        operations = [operations]
        autoWrapped = 'operations 收到的是单个对象（漏了外层数组），已按 1 步执行'
    } else if (operations === undefined && (raw.tool || raw.name)) {
        operations = [{
            tool: raw.tool || raw.name,
            args: raw.args !== undefined ? raw.args : (raw.arguments !== undefined ? raw.arguments : raw.params)
        }]
        autoWrapped = '检测到根级 tool/args（没写 operations 数组），已按 1 步执行'
    }
    if (!Array.isArray(operations)) return { operations: null, autoWrapped, omissionStub: false }
    const norm = operations.map((item) => {
        if (!item || typeof item !== 'object') return item
        const tn = item.tool || item.name
        let ia = item.args !== undefined ? item.args : (item.arguments !== undefined ? item.arguments : item.params)
        if (typeof ia === 'string' && ia.trim().startsWith('{')) {
            try { ia = JSON.parse(ia) } catch { /* 留给后续报错 */ }
        }
        return { ...item, tool: tn, args: (ia && typeof ia === 'object' && !Array.isArray(ia)) ? ia : {} }
    })
    return { operations: norm, autoWrapped, omissionStub: false }
}

/** 规范化 Sheet batch 的单项工具参数（在通用拆解后应用 normalizeToolArgs）。 */
function normalizeSingleBatchItem(item) {
    if (!item || typeof item !== 'object') return item
    const toolName = item.tool || item.name
    const rawArgs = item.args !== undefined ? item.args : (item.arguments !== undefined ? item.arguments : item.params)
    let parsedArgs = rawArgs
    if (typeof rawArgs === 'string' && rawArgs.trim().startsWith('{')) {
        try { parsedArgs = JSON.parse(rawArgs) } catch { /* 留给后续报错 */ }
    }
    if (!parsedArgs || typeof parsedArgs !== 'object' || Array.isArray(parsedArgs)) {
        parsedArgs = parsedArgs === undefined ? {} : parsedArgs
    } else if (toolName) {
        parsedArgs = normalizeToolArgs(toolName, parsedArgs) || parsedArgs
    }
    return { tool: toolName, args: parsedArgs }
}

export function parseBatchOps(payload) {
    const { operations } = extractBatchRawOps(payload)
    if (!Array.isArray(operations)) return null
    return operations.map(normalizeSingleBatchItem)
}


/** 单步事务快照的格子上限：超过就不做内存快照，避免把加载项拖死。 */
const TX_MAX_CELLS = 50000

/* ------------------------------------------------------------------ *
 * batch 参数描述
 * ------------------------------------------------------------------ */

/**
 * 把「实际收到的 operations」原样说出来。
 *
 * 日志里这条错出现 5 次，每次都只给正确示例、不说收到了什么 ——
 * 模型无从判断是漏传、空数组还是少包一层 []，只能原样再试，白烧一轮。
 */
export function describeReceived(v) {
    if (v === undefined) return 'undefined（没有 operations 字段）'
    if (v === null) return 'null'
    if (Array.isArray(v)) return v.length ? `Array(${v.length})` : '[]（空数组）'
    if (typeof v === 'object') {
        const t = v.tool || v.name
        if (t) return `{"tool":${JSON.stringify(String(t))},…} 单个对象（漏了外层 []）`
        const keys = Object.keys(v)
        return `对象 {${keys.slice(0, 6).join(',')}}（不是数组）`
    }
    if (typeof v === 'string') return `字符串 ${JSON.stringify(v.slice(0, 60))}`
    return `${typeof v} ${String(v).slice(0, 40)}`
}

/**
 * 失败步骤的回放包。
 *
 * 「失败项连参数一起回」：模型下一轮只要改一个字段重发，不用从零拼。
 * 参数过大（write_range 的 value 常上万字符）时不回显全文 ——
 * 那会把工具结果直接撑爆，反而挤掉真正的错误信息。
 */
function replayOf(step, tool, args) {
    let text = ''
    try { text = JSON.stringify(args ?? {}) } catch { text = '' }
    if (text && text.length <= 1200) {
        return { step, tool, args, hint: '改这里出错的那个字段后重发本步即可' }
    }
    return {
        step, tool,
        argsSummary: { keys: Object.keys(args || {}), chars: text.length },
        hint: '参数过长未回显：沿用上一轮调用里的参数，只改出错字段后重发本步'
    }
}

/**
 * 从地址里取出表名（"汇总!A1" → "汇总"；"A1" → null）。
 *
 * 只用于事务预检判断「这张表本来存不存在」，
 * 不做完整解析 —— 真正的解析在 sheet.range() 里。
 *
 * @param {string} addr
 * @returns {string|null}
 */
function sheetOfAddress(addr) {
    const s = String(addr ?? '')
    const i = s.lastIndexOf('!')
    if (i <= 0) return null
    let name = s.slice(0, i).trim()
    if (name.startsWith("'") && name.endsWith("'")) name = name.slice(1, -1)
    return name || null
}


/** 这些键是「索引/清单」，压成 6 项就等于把答案删了。 */
const STRUCT_LIKE = new Set(['sheets', 'allSheets', 'books', 'columns', 'sheetMeta', 'names'])

/**
 * 一步结果的摘要。
 *
 * batch 六步一起发、里面有一步 175 行 read_range 时，以前整块结果会被
 * 传输层压成 `{ok:5, detailOmitted:true}` —— 六步一个都看不到，只能拆成
 * 四次单步重跑。这里按步压缩：结论字段全留，数据行留前几行并标明省略数。
 */
function summarizeStepResult(r, keepRows = 3, slim = false) {
    if (!r || typeof r !== 'object') return r
    const out = { step: r.step, tool: r.tool, ok: r.ok }
    if (r.error) out.error = String(r.error).slice(0, 240)
    if (r.replay) out.replay = r.replay
    const res = r.result
    if (res === undefined) return out
    if (!res || typeof res !== 'object') { out.result = res; return out }

    const body = {}
    const strCap = slim ? 160 : 300
    for (const [k, v] of Object.entries(res)) {
        if (k === 'values' || k === 'table') continue
        if (k === 'preview' || k === 'previewRows') { body[k] = v; continue }
        if (Array.isArray(v)) {
            /*
             * 结构字段（表名/列名）不压：它们就是答案本身。
             * 其它数组留 6 项（瘦身模式下 4 项）并标总数。
             */
            if (STRUCT_LIKE.has(k)) { body[k] = v.slice(0, slim ? 24 : 60); continue }
            const cap = slim ? 4 : 6
            body[k] = v.length <= cap ? v : [...v.slice(0, cap), `…共 ${v.length} 项`]
            if (v.length > cap) body[k + 'Count'] = v.length
            continue
        }
        if (v && typeof v === 'object') {
            const t = JSON.stringify(v)
            body[k] = t.length <= (slim ? 200 : 400) ? v : { omitted: true, chars: t.length }
            continue
        }
        if (typeof v === 'string' && v.length > strCap) { body[k] = `${v.slice(0, strCap)}…`; continue }
        body[k] = v
    }
    for (const key of ['values', 'table']) {
        const v = res[key]
        if (!Array.isArray(v)) continue
        const kept = Math.max(0, Math.min(keepRows, v.length))
        /*
         * 只给「真的拿到的行」。
         *
         * `keepRows:0` 时不回 `values: []` —— 空数组看起来像「这张表就是空的」，
         * 而实际是「这一步的数据被摘要掉了」。省略键 + 明确 valuesOmitted 才不含糊。
         */
        if (kept > 0) body[key] = v.slice(0, kept)
        body[`${key}Total`] = v.length
        body[`${key}Omitted`] = v.length - kept
        if (kept > 0 && v.length > kept) {
            body[`${key}Note`] = `这里是前 ${kept} 行（共 ${v.length} 行，省略 ${v.length - kept} 行）；` +
                '要完整数据请单独调一次该工具，别把它放进 batch。'
        }
    }
    out.result = body
    return out
}

/**
 * 把一批步骤结果压到指定体积。
 *
 * 逐级牺牲「非关键字段」和「数据行数」，但**读取类步骤至少保留 5 行**：
 * 只回 `{tool, ok}` 等于让人把整个 batch 重跑一遍。
 * 顺序：8 行 → 6 行 → 5 行（顺带瘦身）→ 非读取步压成摘要、读取步保 5 行
 * → 最后才退回「只剩结论字段」。
 */
function packBatchResults(results, limit = 9000) {
    const size = (x) => {
        try { return JSON.stringify(x).length } catch { return Number.MAX_SAFE_INTEGER }
    }
    if (size(results) <= limit) {
        // 没超也补齐 valuesOmitted：调用方不必猜「到底砍没砍」
        return results.map((r) => (r && r.result && Array.isArray(r.result.values)
            ? summarizeStepResult(r, r.result.values.length)
            : r))
    }
    for (const keep of [8, 6]) {
        const packed = results.map((r) => summarizeStepResult(r, keep))
        if (size(packed) <= limit) return packed
    }
    const tight = results.map((r) => summarizeStepResult(r, 5, true))
    if (size(tight) <= limit) return tight

    /*
     * 还是超：读取类保 5 行（那是下一步要用的数据），其余压成摘要。
     * 这样「六步里那一步 175 行读取」永远不会变成空数组。
     */
    const mixed = results.map((r) => {
        const hasValues = r && r.result && (Array.isArray(r.result.values) || Array.isArray(r.result.table))
        return summarizeStepResult(r, hasValues ? 5 : 0, true)
    })
    if (size(mixed) <= limit) return mixed

    const keys = ['sheet', 'address', 'rows', 'cols', 'written', 'affected', 'note', 'warning',
        'empty', 'truncated', 'nextOffset', 'headerRow', 'ok', 'createdSheet', 'settled',
        'valuesTotal', 'valuesOmitted']
    return results.map((r) => {
        const base = { step: r.step, tool: r.tool, ok: r.ok }
        if (r.error) base.error = String(r.error).slice(0, 200)
        const res = r.result
        if (res && typeof res === 'object') {
            const sum = {}
            for (const k of keys) if (res[k] !== undefined) sum[k] = res[k]
            if (Object.keys(sum).length) base.summary = sum
        }
        return base
    })
}


/**
 * 构造 batch 批量与事务执行器。
 * @param {{ sheetApi: any, runOne: Function, isReadOnlyTool: Function, withBook: Function }} deps
 */
export function createBatchRunner({ sheetApi, runOne, isReadOnlyTool, withBook }) {
    /**
     * 批量执行实现（depth 用于识别嵌套）。
     *
     * @param {object} payload 原始参数对象（可能缺 operations，见下方自动包裹）
     * @param {number} depth 嵌套深度
     * @param {object} [runOpt] 运行选项（如 readOnly）
     */
    const runBatch = async (payload, depth = 0, runOpt = {}) => {
        if (depth > 0) {
            throw new Error('batch 内不能再嵌套 batch，请把步骤平铺在 operations 里')
        }
        const raw = (payload && typeof payload === 'object' && !Array.isArray(payload)) ? payload : {}
        const { stopOnError, transaction, detail } = raw
        const rawUnwrapped = extractBatchRawOps(raw)
        if (rawUnwrapped.omissionStub) {
            const err = new Error(
                '[EARGS] batch 的 operations 收到了历史压缩生成的「省略标记」占位文本，而非真实的步骤数组。\n' +
                '→ 省略标记仅用于上下文展示，请重新构造对象数组：{"operations":[{"tool":"read_range","args":{"address":"A1:B5"}}]}，或拆分为单步调用。'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        const autoWrapped = rawUnwrapped.autoWrapped
        const parsedOps = parseBatchOps(raw)
        const operations = Array.isArray(parsedOps) ? parsedOps : []

        if (!Array.isArray(operations) || !operations.length) {
            const err = new Error(
                `[EARGS] batch 的 operations 必须是非空数组，实际收到：${describeReceived(raw.operations)}。\n` +
                '→ 正确形状：{"operations":[{"tool":"read_range","args":{"address":"汇总!A1:C10"}}]}\n' +
                '→ 只有一步时可以直接写 {"operations":{"tool":"…","args":{…}}} 或 {"tool":"…","args":{…}}，会自动包成数组。'
            )
            err.code = 'EARGS'
            err.received = describeReceived(raw.operations)
            throw err
        }

        // 执行前预检嵌套 batch，确保前序 0 步已执行
        for (let i = 0; i < operations.length; i++) {
            const tn = (operations[i] && (operations[i].tool || operations[i].name)) || ''
            if (tn === 'batch') {
                const err = new Error(`[EARGS] batch 内不能再嵌套 batch（第 ${i + 1} 步），请把步骤平铺在 operations 里`)
                err.code = 'EARGS'
                err.retryable = false
                throw err
            }
        }
        const hasMutatingOp = operations.some((o) => {
            const tn = (o && (o.tool || o.name)) || ''
            return tn && !isReadOnlyTool(tn, o?.args)
        })
        const noTxMeta = {
            enabled: false,
            rolledBack: false,
            note: '未开启事务（transaction 未传或为 false）：已执行的写步骤不会自动回滚；如需原子回滚请传 transaction:true。'
        }

        /** 自动包裹的说明要带回结果，避免模型把「被兜底」当成「本来就是对的」。 */
        const fixes = autoWrapped ? {
            autoWrapped: true,
            autoWrapNote: autoWrapped + '。多步调用请仍然用 {"operations":[…]}。'
        } : {}

        if (runOpt.readOnly) {
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                const tn = o.tool || o.name || ''
                if (!tn || !isReadOnlyTool(tn, o.args)) {
                    const err = new Error(
                        `[EREADONLY] 当前处于「Chat 只读模式」，已拦截批量操作中的第 ${i + 1} 步修改调用（${tn || '未知工具'}），未执行任何步骤。` +
                        '请只保留读取与分析步骤，或提示用户切换到「Agent 编辑模式」。'
                    )
                    err.code = 'EREADONLY'
                    err.retryable = false
                    throw err
                }
            }
        }

/** 需要升级到全工作簿+格式+结构事务（mode:"full"）的格式/视图类工具。 */
const TX_FORMAT_TOOLS = new Set([
    'format_range', 'auto_fit', 'merge_cells'
])

const TX_VIEW_TOOLS = new Set([
    'freeze_panes', 'set_filter'
])

/** 即使在全量工作簿事务（mode:"full"）中也无法完美还原的操作（点名进 uncoveredSteps）。 */
const TX_FULL_UNCOVERED = new Map([
    ['recalculate', '重算本身不改数据，但会让易失函数刷新为新值'],
    ['cleanup_backups', '永久删除历史 _备份_* 工作表后无法自动还原']
])

/** 从地址里提取工作簿名（"[簿A.xlsx]Sheet1!A1" → "簿A.xlsx"；裸地址 → ''）。 */
function bookOfAddress(addr) {
    const m = /^'?\[([^\]]+)\]/.exec(String(addr ?? '').trim())
    return m ? m[1] : ''
}

/** 从一步 batch 操作里粗略收集涉及的目标工作簿与工作表，用于全量事务预抓快照。 */
function collectOpTargets(operations) {
    const books = new Set()
    const focusSheets = new Set()
    let hasDefaultBook = false
    const recordAddr = (addr, book) => {
        if (book) books.add(String(book))
        const ab = bookOfAddress(addr)
        if (ab) books.add(ab)
        else if (!book) hasDefaultBook = true
        const sn = sheetOfAddress(addr)
        if (sn) focusSheets.add(sn)
    }
    for (const o of operations || []) {
        if (!o || typeof o !== 'object') continue
        const tn = o.tool || o.name || ''
        const a = o.args || {}
        if (READ_ONLY_TOOLS.has(tn)) continue
        if (a.book) books.add(String(a.book))
        if (a.targetBook) books.add(String(a.targetBook))
        if (a.address) recordAddr(a.address, a.book)
        if (a.range) recordAddr(a.range, a.book)
        if (a.to) recordAddr(a.to, a.book)
        if (a.from) recordAddr(a.from, a.book)
        if (a.source) recordAddr(a.source, a.book)
        if (a.out) recordAddr(a.out, a.book)
        if (Array.isArray(a.addresses)) {
            for (const ad of a.addresses) recordAddr(ad, a.book)
        }
        if (Array.isArray(a.sources)) {
            for (const sr of a.sources) recordAddr(sr, a.book)
        }
        if (Array.isArray(a.sourceSheets)) {
            for (const ss of a.sourceSheets) {
                const sb = bookOfAddress(ss)
                if (sb) books.add(sb)
                focusSheets.add(String(ss).replace(/^'?\[[^\]]+\]/, '').replace(/^'|'$/g, ''))
            }
        }
        if (a.target && tn !== 'freeze_panes') {
            if (String(a.target).includes('!')) recordAddr(a.target, a.targetBook || a.book)
            else focusSheets.add(String(a.target))
        }
        if (a.sheet) focusSheets.add(String(a.sheet))
        if (a.targetSheet) focusSheets.add(String(a.targetSheet))
        if (tn === 'manage_sheet' && a.name) focusSheets.add(String(a.name))
        if (Array.isArray(a.sheets)) {
            for (const s of a.sheets) {
                const sb = bookOfAddress(s)
                if (sb) books.add(sb)
                focusSheets.add(String(s).replace(/^'?\[[^\]]+\]/, '').replace(/^'|'$/g, ''))
            }
        }
        if (!a.book && !bookOfAddress(a.address) && !bookOfAddress(a.to) && !bookOfAddress(a.out)) {
            hasDefaultBook = true
        }
    }
    if (hasDefaultBook || !books.size) books.add('')
    return { books: [...books], focusSheets: [...focusSheets] }
}

/** 事务模式解析：支持 false / true(auto) / "full" / "cells"。 */
function resolveTxMode(transaction, operations) {
    if (transaction === false || transaction === undefined || transaction === null) return null
    const raw = typeof transaction === 'string' ? transaction.trim().toLowerCase() : ''
    if (raw === 'cells' || raw === 'cell') return 'cells'
    if (raw === 'full' || raw === 'workbook') return 'full'
    if (transaction !== true && raw !== 'auto') return null

    // transaction:true（自动模式）：只要混入了结构/格式/视图/多表分析/透视/建图/清格式/广播写/copy_range/跨簿写/spec 写，自动升级为 full 全量事务
    for (const o of operations || []) {
        if (!o || typeof o !== 'object') continue
        const tn = o.tool || o.name || ''
        const a = o.args || {}
        if (TX_STRUCTURAL.has(tn) || TX_FORMAT_TOOLS.has(tn) || TX_VIEW_TOOLS.has(tn)) return 'full'
        if (tn === 'analyze_sheet' || tn === 'create_pivot' || tn === 'copy_range' || tn === 'link_formulas') return 'full'
        if (tn === 'write_range' && (Array.isArray(a.sheets) || a.spec)) return 'full'
        if (!READ_ONLY_TOOLS.has(tn) && (a.book || a.targetBook || bookOfAddress(a.address) || bookOfAddress(a.to))) return 'full'
        if (tn === 'clear_range' && a.formats === true) return 'full'
        if (tn === 'manage_chart') {
            const act = String(a.action || 'create').toLowerCase()
            if (act === 'create' || act === 'update' || act === 'delete') return 'full'
        }
        if (tn === 'manage_image') {
            const hasPath = Boolean(a.path || a.imagePath || a.filePath || a.url)
            const act = String(a.action || (hasPath ? 'insert' : 'list')).toLowerCase()
            if (act === 'insert' || act === 'update' || act === 'delete') return 'full'
        }
        if (tn === 'manage_sheet') {
            const act = String(a.action || '').toLowerCase()
            if (TX_SHEET_ACTIONS_BLOCKED.has(act)) return 'full'
        }
    }
    return 'cells'
}

        /*
         * 事务模式：
         *   - mode:"cells"：纯写值批量，每步抓单元格值/公式快照（极快）；
         *   - mode:"full" ：含格式/筛选/冻结/排序/插删行列/合并/删改表时自动升级为全工作簿检查点 + 逐步格式/视图/图表回滚。
         */
        const txMode = resolveTxMode(transaction, operations)
        const tx = txMode !== null
        const txFull = txMode === 'full'
        /** 事务开始前就存在的表：回滚时据此判断「哪些表是本事务新建的」 */
        let preSheets = new Set()
        /** 不产生单元格快照的步骤：失败回滚时它们不会被还原，必须点名 */
        const uncoveredSteps = []
        /** 全量事务预抓的工作簿检查点（按目标簿分桶）：[{ book, cp, preBackups:Set }] */
        const fullCheckpoints = []
        /** 全量事务中逐步抓取的精确格式快照 / 视图快照 / 新建图表 */
        const formatSnapshots = []
        const viewSnapshots = []
        const createdCharts = []
        const createdImages = []

        if (tx && !txFull) {
            const bad = operations
                .map((o) => (o && (o.tool || o.name)) || '')
                .filter((n) => TX_STRUCTURAL.has(n))
            if (bad.length) {
                const first = operations.find((o) => TX_STRUCTURAL.has((o && (o.tool || o.name)) || ''))
                const name = (first && (first.tool || first.name)) || ''
                const call = `${name}(${JSON.stringify((first && first.args) || {})})`
                throw new Error(
                    `${[...new Set(bad)].join('、')} 不能放进 transaction:"cells" —— ` +
                    '合并/排序/插删行/去重/筛选导出都会改结构，单元格快照无法还原。\n' +
                    `可改传 transaction:true（自动升级全量回滚）或 transaction:"full"，或把它拿出来单独调一次：${call}\n` +
                    '其余步骤可以继续留在 batch 里，去掉 transaction 即可（那些写入本身可重入）。'
                )
            }
            // cells 模式下 manage_sheet 只有 add 可回滚（删掉新建的表），delete/rename 不可逆
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                if ((o.tool || o.name) !== 'manage_sheet') continue
                const act = String((o.args && o.args.action) || '').toLowerCase()
                if (TX_SHEET_ACTIONS_BLOCKED.has(act)) {
                    throw new Error(
                        `transaction:"cells" 里不能执行 manage_sheet ${act}（第 ${i + 1} 步）：` +
                        `${act === 'delete' ? '整表删除' : '改名'}会让已有数据的地址与公式引用失效，无法用单元格快照还原。` +
                        '请改传 transaction:true / "full"（全工作簿回滚），或把它拆到事务外单独调用；manage_sheet add 可以在单元格事务内。'
                    )
                }
            }
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                const tn = o.tool || o.name || ''
                if (!tn || READ_ONLY_TOOLS.has(tn) || TX_ROLLBACKABLE.has(tn) || TX_STRUCTURAL.has(tn)) continue
                const why = TX_UNCOVERED.get(tn)
                if (why) uncoveredSteps.push({ step: i + 1, tool: tn, why })
            }
            try {
                const info = sheetApi.workbookInfo()
                const all = Array.isArray(info?.allSheets) ? info.allSheets : info?.sheets
                preSheets = new Set(Array.isArray(all) ? all : [])
            } catch {
                preSheets = null
            }
        } else if (txFull) {
            if (typeof sheetApi.captureWorkbookCheckpoint !== 'function' || typeof sheetApi.restoreWorkbookCheckpoint !== 'function') {
                throw new Error(
                    '[EUNSUPPORTED] 当前运行环境不支持全量事务检查点（captureWorkbookCheckpoint 缺失）。' +
                    '请拆出结构/格式步骤后改用 transaction:"cells"，或去掉 transaction 重试。'
                )
            }
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                const tn = o.tool || o.name || ''
                const a = o.args || {}
                if (tn === 'manage_chart' && String(a.action || '').toLowerCase() === 'delete') {
                    uncoveredSteps.push({ step: i + 1, tool: tn, why: '删除已有图表后无法自动重建原图表样式' })
                    continue
                }
                if (tn === 'manage_chart' && String(a.action || '').toLowerCase() === 'update') {
                    uncoveredSteps.push({ step: i + 1, tool: tn, why: '修改已有图表样式/数据源后无法自动还原原状态' })
                    continue
                }
                if (tn === 'manage_image') {
                    const iAct = String(a.action || '').toLowerCase()
                    if (iAct === 'delete') {
                        uncoveredSteps.push({ step: i + 1, tool: tn, why: '删除已有图片后无法自动重建原图片' })
                        continue
                    }
                    if (iAct === 'update') {
                        uncoveredSteps.push({ step: i + 1, tool: tn, why: '修改已有图片属性后无法自动还原原状态' })
                        continue
                    }
                }
                if (tn === 'cleanup_backups' && a.dryRun === false) {
                    uncoveredSteps.push({ step: i + 1, tool: tn, why: TX_FULL_UNCOVERED.get(tn) })
                    continue
                }
                if (tn === 'recalculate') {
                    uncoveredSteps.push({ step: i + 1, tool: tn, why: TX_FULL_UNCOVERED.get(tn) })
                }
            }
            const targets = collectOpTargets(operations)
            const focusSet = new Set(targets.focusSheets)
            for (const bk of targets.books) {
                let preBackups = new Set()
                try {
                    const info = bk
                        ? sheetApi.manageSheet('list', null, null, { book: bk })
                        : sheetApi.workbookInfo()
                    const all = Array.isArray(info?.allSheets) ? info.allSheets : (Array.isArray(info?.sheets) ? info.sheets : [])
                    preBackups = new Set(all.filter((n) => String(n).startsWith('_备份_')))
                } catch { /* ignore */ }
                const cp = sheetApi.captureWorkbookCheckpoint({
                    ...(bk ? { book: bk } : {}),
                    source: 'auto',
                    label: 'batch 全量事务保护点',
                    focusSheets: targets.focusSheets,
                    includeRichFormat: true,
                    includeViewState: true
                })
                if (cp.partial && Array.isArray(cp.skippedSheets) && cp.skippedSheets.length) {
                    const skippedMutated = cp.skippedSheets.filter((s) => !focusSet.size || focusSet.has(s.name))
                    if (skippedMutated.length) {
                        const err = new Error(
                            `[ETX_TOO_LARGE] 全量事务预抓快照失败：目标工作表 ${skippedMutated.map((s) => `「${s.name}」(${s.cells} 格)`).join('、')} 超过全量检查点上限（单表 50000 格 / 全簿 100000 格），无法保证结构/格式可回滚。` +
                            '请先拆分区域或对大表单独执行（结构工具自带 _备份_* 表内备份）。'
                        )
                        err.code = 'ETX_TOO_LARGE'
                        err.retryable = false
                        throw err
                    }
                }
                fullCheckpoints.push({ book: bk, cp, preBackups })
            }
        }

        /** 已抓的快照：[{step, tool, cap}] */
        const snapshots = []
        const uncovered = new Set()
        /** 事务中途新建的表：回滚时删掉（新表的逆操作就是删除） */
        const newSheets = new Set()

        /**
         * 汇总「事务罩不住的步骤」。
         *
         * 结构操作在准备阶段就被拒了，这里剩下的是格式/筛选/冻结这类
         * 改了但抓不到快照的操作 —— 必须逐个点名，否则 rolledBack:true
         * 会让模型以为整批还原，实际格式还留在表上。
         */
        const uncoveredInfo = () => ({
            ...(uncoveredSteps.length ? { uncoveredSteps } : {}),
            ...(uncovered.size ? { uncovered: [...uncovered] } : {}),
            ...(uncoveredSteps.length ? {
                uncoveredNote: `这些步骤不在回滚范围：${uncoveredSteps.map((s) => `第 ${s.step} 步 ${s.tool} —— ${s.why}`).join('；')}。` +
                    '事务失败时它们不会还原（写值类格子仍会还原）。'
            } : {})
        })

        /** 按相反顺序把快照写回去（cells 模式还原单元格与新建表；full 模式还原整簿检查点 + 富格式 + 视图 + 新建图表 + 清理中途备份表）。 */
        const rollbackAll = () => {
            if (txFull) {
                const restoredSheets = []
                const recreatedSheets = []
                const deletedSheets = []
                const cleanedBackups = []
                const deletedCharts = []
                const deletedImages = []
                const failedRestores = []
                const catchTracker = createRecoveryCatchTracker()
                let restoredFormats = 0
                let restoredViews = 0

                // 1) 删除本事务中途新建的图表与图片
                for (let k = createdImages.length - 1; k >= 0; k--) {
                    const im = createdImages[k]
                    try {
                        if (typeof sheetApi.deleteImage === 'function') {
                            sheetApi.deleteImage({ name: im.imageName, sheet: im.sheet, ...(im.book ? { book: im.book } : {}) })
                            deletedImages.push(im.imageName)
                        }
                    } catch (eImg) {
                        failedRestores.push({ step: im.step, tool: 'manage_image', error: String(eImg?.message || eImg) })
                    }
                }
                for (let k = createdCharts.length - 1; k >= 0; k--) {
                    const ch = createdCharts[k]
                    try {
                        if (typeof sheetApi.deleteChart === 'function') {
                            sheetApi.deleteChart({ name: ch.chartName, sheet: ch.sheet, ...(ch.book ? { book: ch.book } : {}) })
                            deletedCharts.push(ch.chartName)
                        }
                    } catch (eChart) {
                        failedRestores.push({ step: ch.step, tool: 'manage_chart', error: String(eChart?.message || eChart) })
                    }
                }

                // 2) 还原每本目标工作簿的全量检查点（含重建被删/改名表、删除新建表、恢复结构与值公式、清理中途生成的 _备份_*）
                for (let k = fullCheckpoints.length - 1; k >= 0; k--) {
                    const entry = fullCheckpoints[k]
                    try {
                        let newBackups = []
                        try {
                            const info = entry.book
                                ? sheetApi.manageSheet('list', null, null, { book: entry.book })
                                : sheetApi.workbookInfo()
                            const all = Array.isArray(info?.allSheets) ? info.allSheets : (Array.isArray(info?.sheets) ? info.sheets : [])
                            newBackups = all.filter((n) => String(n).startsWith('_备份_') && !entry.preBackups.has(n))
                        } catch { /* ignore */ }
                        const out = sheetApi.restoreWorkbookCheckpoint(entry.cp, {
                            ...(entry.book ? { book: entry.book } : {}),
                            dropAddedSheets: true,
                            cleanupBackupSheets: newBackups
                        })
                        if (Array.isArray(out.restoredSheets)) restoredSheets.push(...out.restoredSheets)
                        if (Array.isArray(out.recreatedSheets)) recreatedSheets.push(...out.recreatedSheets)
                        if (Array.isArray(out.deletedSheets)) deletedSheets.push(...out.deletedSheets)
                        if (Array.isArray(out.cleanedBackups)) cleanedBackups.push(...out.cleanedBackups)
                    } catch (eCp) {
                        failedRestores.push({ book: entry.book || 'active', error: String(eCp?.message || eCp) })
                    }
                }

                // 3) 倒序补还每步抓取的区域富格式（覆盖边框/条件格式/大表精确区）与视图状态（冻结/筛选）
                if (typeof sheetApi.restoreRangeFormat === 'function') {
                    for (let k = formatSnapshots.length - 1; k >= 0; k--) {
                        const fs = formatSnapshots[k]
                        try {
                            const rFmt = sheetApi.restoreRangeFormat(fs.snap)
                            if (rFmt && rFmt.ok) restoredFormats++
                        } catch (eFmt) {
                            catchTracker.record(`restoreRangeFormat#${fs.step}`, eFmt)
                        }
                    }
                }
                if (typeof sheetApi.restoreViewState === 'function') {
                    for (let k = viewSnapshots.length - 1; k >= 0; k--) {
                        const vs = viewSnapshots[k]
                        try {
                            const rView = sheetApi.restoreViewState(vs.snap)
                            if (rView && rView.ok) restoredViews++
                        } catch (eView) {
                            catchTracker.record(`restoreViewState#${vs.step}`, eView)
                        }
                    }
                }

                return {
                    mode: 'full',
                    rolledBack: !failedRestores.length,
                    restoredSteps: restoredSheets.length + restoredFormats + restoredViews + deletedCharts.length + deletedImages.length,
                    restoredSheets,
                    ...(recreatedSheets.length ? { recreatedSheets } : {}),
                    ...(deletedSheets.length ? { deletedSheets, droppedSheets: deletedSheets } : {}),
                    ...(cleanedBackups.length ? { cleanedBackups } : {}),
                    ...(deletedCharts.length ? { deletedCharts } : {}),
                    ...(deletedImages.length ? { deletedImages } : {}),
                    ...(restoredFormats ? { restoredFormats } : {}),
                    ...(restoredViews ? { restoredViews } : {}),
                    ...(failedRestores.length ? { failedRestores } : {}),
                    ...catchTracker.summary()
                }
            }

            const done = []
            for (let k = snapshots.length - 1; k >= 0; k--) {
                const s = snapshots[k]
                try {
                    const out = sheetApi.restoreCells(s.cap)
                    done.push({ step: s.step, tool: s.tool, address: s.cap.address, ...out })
                } catch (e2) {
                    done.push({ step: s.step, tool: s.tool, address: s.cap.address, error: String(e2?.message || e2) })
                }
            }
            const droppedSheets = []
            if (preSheets) {
                for (const name of newSheets) {
                    if (preSheets.has(name)) continue
                    try {
                        const r = sheetApi.manageSheet('delete', name, null, { backup: false, confirm: true })
                        if (r && r.needsConfirm) {
                            droppedSheets.push({ name, error: '删除请求被二次确认拦下，表仍在' })
                        } else {
                            droppedSheets.push(name)
                        }
                    } catch (e3) {
                        droppedSheets.push({ name, error: String(e3?.message || e3) })
                    }
                }
            }
            const bad = done.filter((r) => r.error)
            const badDrop = droppedSheets.filter((d) => d && typeof d === 'object' && d.error)
            return {
                mode: 'cells',
                rolledBack: !bad.length && !badDrop.length,
                restoredSteps: done.length,
                restored: done,
                ...(droppedSheets.length ? { droppedSheets } : {}),
                ...(bad.length ? { failedRestores: bad } : {}),
                ...(badDrop.length ? { failedDrops: badDrop } : {}),
                ...(uncovered.size ? { uncovered: [...uncovered] } : {})
            }
        }

        const results = []
        let okCount = 0
        /**
         * 出口统一打包：compact 只留摘要，默认按体积逐级压缩。
         */
        const emitResults = (arr) => (String(detail || '').toLowerCase() === 'compact'
            ? arr.map((r) => summarizeStepResult(r, 0))
            : packBatchResults(arr, 9000))
        for (let i = 0; i < operations.length; i++) {
            const item = operations[i] || {}
            const name = item.tool || item.name
            let args = item.args !== undefined ? item.args : (item.arguments || {})
            if (typeof args === 'string' && args.trim().startsWith('{')) {
                try { args = JSON.parse(args) } catch { /* 留给后续报错 */ }
            }
            if (!args || typeof args !== 'object') args = {}
            args = normalizeToolArgs(name, args) || args

            if (txFull) {
                // 全量事务中额外对每步格式/视图操作抓精准快照（保证 Borders/FormatConditions/列宽/冻结/筛选精确回滚）
                if ((TX_FORMAT_TOOLS.has(name) || (name === 'clear_range' && args.formats === true)) &&
                    args.address && typeof sheetApi.captureRangeFormat === 'function') {
                    try {
                        const targetAddr = withBook(args.address, args.book)
                        const fSnap = sheetApi.captureRangeFormat(targetAddr)
                        if (fSnap) formatSnapshots.push({ step: i + 1, tool: name, snap: fSnap })
                    } catch { /* 目标表可能尚不存在或由本步校验报错，交由后续执行触发回滚 */ }
                } else if (TX_VIEW_TOOLS.has(name) && typeof sheetApi.captureViewState === 'function') {
                    try {
                        const sn = args.sheet || sheetOfAddress(args.address) || ''
                        const vSnap = sheetApi.captureViewState(sn, { ...(args.book ? { book: args.book } : {}) })
                        if (vSnap) viewSnapshots.push({ step: i + 1, tool: name, snap: vSnap })
                    } catch { /* ignore */ }
                }
            } else if (tx) {
                const targetKey = TX_TARGET_KEY.get(name)
                const rawTargetAddr = name === 'paste_values'
                    ? (args.to || args.address || null)
                    : (targetKey ? args[targetKey] : null)
                const addr = rawTargetAddr ? withBook(rawTargetAddr, args.book) : null

                /*
                 * manage_sheet add：表还不存在，没有快照可抓；
                 * 记下来，回滚时删掉即可。
                 */
                if (name === 'manage_sheet' && String(args.action || '').toLowerCase() === 'add') {
                    const n = String(args.name || '').trim()
                    if (n) newSheets.add(n)
                }

                /*
                 * createSheet:true 且目标表本来不存在 —— 这是**新表 + 事务**的关键。
                 *
                 * 以前这里一律去抓快照，range() 找不到表就抛「表不存在」，
                 * 整批回滚，于是「建表 + 写数据」永远没法放进一个事务。
                 * 现在：新表没有旧数据要还原，跳过快照，只登记名字，回滚时删表。
                 */
                let brandNew = false
                if (addr && args.createSheet === true && preSheets) {
                    const sn = sheetOfAddress(addr)
                    if (sn && !preSheets.has(sn)) {
                        brandNew = true
                        newSheets.add(sn)
                    }
                }

                if (TX_ROLLBACKABLE.has(name) && !addr) uncovered.add(name)
                if (addr && !brandNew) {
                    /*
                     * 运行环境没有快照能力时，别让它以「captureCells is not a function」
                     * 这种程序员错误的形式冒出来 —— 模型只会把整批重跑一遍。
                     */
                    if (typeof sheetApi.captureCells !== 'function') {
                        throw new Error(
                            '[EUNSUPPORTED] 当前运行环境不支持事务快照（captureCells 缺失）。' +
                            '请去掉 transaction 重试，或改用自动备份（backup 默认开启）。'
                        )
                    }
                    try {
                        // write_range 的单格地址 + 二维数组会扩区，快照要按真实尺寸抓
                        let size = {}
                        if (name === 'write_range' && Array.isArray(args.value)) {
                            const rows = args.value.length
                            const cols = args.value.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 1), 1)
                            if (rows > 1 || cols > 1) size = { rows, cols }
                        }
                        const cap = sheetApi.captureCells(addr, size)
                        const cells = (cap.box?.rows || 0) * (cap.box?.cols || 0)
                        if (cells > TX_MAX_CELLS) {
                            throw new Error(
                                `第 ${i + 1} 步要回滚的区域 ${addr} 有 ${cells} 格，超过事务上限 ${TX_MAX_CELLS}。` +
                                '请拆成小块，或改用自动备份（backup 默认开启）。'
                            )
                        }
                        snapshots.push({ step: i + 1, tool: name, cap })
                    } catch (err) {
                        /*
                         * 抓不到快照就不能假装有事务。但此时前面的步骤**已经写进表了**，
                         * 必须先把它们还原再退出 —— 早期这里直接 return，
                         * 结果是「事务准备失败」却留下半张改过的表，比没有事务更糟。
                         */
                        const txInfo = rollbackAll()
                        return {
                            executed: results.length, total: operations.length, stopped: true,
                            ok: okCount, failed: 1,
                            transaction: { enabled: true, ...txInfo, ...uncoveredInfo() },
                            error: `事务准备失败（第 ${i + 1} 步 ${name}）：${String(err?.message || err)}`,
                            note: txInfo.restoredSteps
                                ? `已还原前 ${txInfo.restoredSteps} 步的写入`
                                : '此前没有写入，表格未被修改',
                            results: emitResults(results),
                            ...fixes
                        }
                    }
                }
            }

            try {
                const stepOut = await runOne(name, args, runOpt)
                if (txFull && name === 'manage_chart' && String(args.action || 'create').toLowerCase() === 'create' && stepOut && stepOut.chartName) {
                    createdCharts.push({
                        step: i + 1,
                        chartName: stepOut.chartName,
                        sheet: stepOut.sheet || args.targetSheet || sheetOfAddress(args.address) || '',
                        book: args.book || bookOfAddress(args.address) || ''
                    })
                }
                if (txFull && name === 'manage_image') {
                    const hasPath = Boolean(args.path || args.imagePath || args.filePath || args.url)
                    const iAct = String(args.action || (hasPath ? 'insert' : 'list')).toLowerCase()
                    if (iAct === 'insert' && stepOut && stepOut.imageName) {
                        createdImages.push({
                            step: i + 1,
                            imageName: stepOut.imageName,
                            sheet: stepOut.sheet || args.targetSheet || args.sheet || sheetOfAddress(args.anchor || args.address) || '',
                            book: args.book || bookOfAddress(args.anchor || args.address) || ''
                        })
                    }
                }
                results.push({ step: i + 1, tool: name, ok: true, result: stepOut })
                okCount++
            } catch (err) {
                const error = String(err?.message || err)
                results.push({
                    step: i + 1, tool: name, ok: false, error,
                    /* 带 code 才能分支：EARGS 是自己写错了参数，ENOSHEET 是地址写错了表 */
                    ...(err && err.code ? { code: err.code } : {}),
                    // 失败项连参数一起回：下一轮只要改出错字段重发，不用从零拼
                    ...(name ? { replay: replayOf(i + 1, name, args) } : {})
                })

                if (tx) {
                    const txInfo = rollbackAll()
                    const rbNote = txInfo.failedRestores
                        ? `第 ${i + 1} 步失败，已尝试回滚；有 ${txInfo.failedRestores.length} 处回滚异常，请检查对应区域`
                        : (txFull
                            ? `第 ${i + 1} 步失败，已通过全量事务检查点完整还原（含数值/公式/格式/视图/工作表结构，共还原 ${('restoredSheets' in txInfo && Array.isArray(txInfo.restoredSheets)) ? txInfo.restoredSheets.length : 0} 张表）`
                            : `第 ${i + 1} 步失败，前 ${txInfo.restoredSteps} 步写入已全部还原`)
                    return {
                        executed: results.length, total: operations.length, stopped: true,
                        ok: okCount, failed: results.length - okCount,
                        transaction: { enabled: true, ...txInfo, ...uncoveredInfo() },
                        note: rbNote,
                        results: emitResults(results),
                        ...fixes
                    }
                }

                // 默认「继续」：批量里某一步读失败不该把后面的写全部阻断。
                // 要严格模式显式传 stopOnError:true。
                if (stopOnError === true) {
                    return {
                        executed: results.length, total: operations.length, stopped: true,
                        ok: okCount, failed: results.length - okCount,
                        ...(!tx && hasMutatingOp ? { transaction: noTxMeta } : {}),
                        results: emitResults(results), ...fixes
                    }
                }
            }
        }
        /*
         * 公式体检汇总。
         *
         * 每一步的 result 里 already 有 settled，但散在 N 个对象里，
         * 模型经常整段略过 —— 于是「公式到底算出来没有」又要再读一遍验证。
         * 这里把写类步骤的公式结果聚成一个数字，batch 完就能看见。
         */
        const formulaCheck = { cells: 0, errors: 0, textStored: 0 }
        const headerWarnings = []
        for (const r of results) {
            if (r && r.ok && r.result && r.result.headerWarning) {
                headerWarnings.push(`第 ${r.step} 步 ${r.tool}：${r.result.headerWarning}`)
            }
            const st = r && r.ok && r.result && r.result.settled
            if (!st) continue
            formulaCheck.cells += Number(st.formulaCells) || 0
            formulaCheck.errors += Number(st.errorCount) || 0
            formulaCheck.textStored += Number(st.storedAsText) || 0
        }
        const failedCount = results.length - okCount
        const out = {
            executed: results.length, total: operations.length, stopped: false,
            ok: okCount, failed: failedCount,
            ...(headerWarnings.length ? { headerWarnings } : {}),
            /*
             * 有步骤失败却没停：必须显眼。
             * 默认 stopOnError=false 是为了「一步坏不影响其余」，但真实后果是
             * 表被改了一半 —— 返回里只有 failed:1 很容易被读成「只错了一步」。
             */
            ...(failedCount ? {
                partial: true,
                partialNote: `有 ${failedCount} 步失败，但后面的步骤继续执行了，表格已被改动一部分。` +
                    '要「全成或全不成」传 transaction:true；要让首个失败即停传 stopOnError:true。'
            } : {}),
            ...(formulaCheck.cells ? {
                formulaCheck,
                formulaCheckNote: formulaCheck.errors
                    ? `${formulaCheck.errors} 个公式算出错误值，看 results 里的 warning，不要当成结果用。`
                    : `${formulaCheck.cells} 个公式已重算，无错误值 —— 不必再读一遍验证，也不要另找空列做公式试验。`
            } : {}),
            ...(tx ? {
                transaction: {
                    enabled: true,
                    mode: txMode,
                    rolledBack: false,
                    ...(txFull ? {
                        checkpointSheets: fullCheckpoints.reduce((sum, e) => sum + (e.cp?.sheetCount || 0), 0),
                        coveredStructuralAndFormat: true
                    } : {
                        capturedSteps: snapshots.length
                    }),
                    ...uncoveredInfo()
                }
            } : (hasMutatingOp ? { transaction: noTxMeta } : {})),
            results: emitResults(results),
            ...(String(detail || '').toLowerCase() === 'compact' ? { detail: 'compact' } : {}),
            ...fixes
        }
        /*
         * 声明本次结果需要多大空间。
         * 不声明就会被传输层的 3000/4500 字符统一压掉 —— 那样又会回到
         * 「6 步全丢、只剩 ok:5」的老问题。摘要已经压过，这里给足余量。
         */
        Object.defineProperty(out, '_maxChars', {
            value: String(detail || '').toLowerCase() === 'compact' ? 10000 : 12000,
            enumerable: false
        })
        return out
    }

    return runBatch
}
