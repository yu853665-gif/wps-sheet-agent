/**
 * tools.js —— Agent 工具定义
 *
 * 每个工具对应 sheet.js 中的一个或多个操作。
 * 描述刻意保持精炼（一行说清用途 + 关键参数），因为 schema 常驻上下文。
 * 详细的写法与公式知识放在 skills.js 里按需加载，不占初始预算。
 */

import { evaluate } from './calc.js'

/* ------------------------------------------------------------------ *
 * 参数校验
 * ------------------------------------------------------------------ */

/**
 * 少数工具支持但没写进 schema 的别名/内部参数。
 * 校验时放行，避免把合法的旧用法误杀。
 */
const EXTRA_ARGS = {
    sort_range: ['by', 'col', 'tieBreak'],
    fill_formula: ['baseRow', 'baseCol', 'anchor'],
    copy_range: ['sheet'],
    write_range: ['clear']
}

/* ------------------------------------------------------------------ *
 * batch 事务
 * ------------------------------------------------------------------ */

/** 各写类工具的「目标区域」参数名（事务抓快照要用）。 */
const TX_TARGET_KEY = new Map([
    ['write_range', 'address'],
    ['set_formula', 'address'],
    ['fill_formula', 'address'],
    ['fill_series', 'address'],
    ['clear_range', 'address'],
    ['replace_cells', 'address'],
    ['coerce_numbers', 'address'],
    ['paste_values', 'address'],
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
    'filter_to_sheet', 'merge_cells'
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
    ['manage_sheet', '工作表结构（新建的表会在回滚时删除，已有表不受影响）']
])

/** 只读工具：事务里与 Chat 只读模式下允许安全执行。 */
export const READ_ONLY_TOOLS = new Set([
    'read_range', 'profile_range', 'inspect_sheet', 'list_sheets',
    'find_cells', 'locate_extent', 'last_row', 'last_column', 'calculate',
    'audit_range',
    'trace_formula', 'lint_range', 'read_format', 'verify_text_claims',
    'reconcile', 'recheck', 'list_blocks'
])

/** 规范化 batch 的 operations 参数（兼容字符串与单步简写）。 */
function parseBatchOps(payload) {
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) return null
    let ops = payload.operations
    if (typeof ops === 'string') {
        const t = ops.trim()
        if (t.startsWith('[') || t.startsWith('{')) {
            try { ops = JSON.parse(t) } catch { /* 留给 runBatch 报 EARGS */ }
        }
    }
    if (!Array.isArray(ops)) {
        if (ops && typeof ops === 'object' && (ops.tool || ops.name)) return [ops]
        if (ops === undefined && (payload.tool || payload.name)) {
            return [{ tool: payload.tool || payload.name, args: payload.args || {} }]
        }
        return null
    }
    return ops
}

/**
 * 判断一次工具调用是否为纯只读操作。
 *
 * `spec` 仅 list/get 只读；`batch` 需全部步骤均为只读才放行。
 */
export function isReadOnlyTool(name, args) {
    if (READ_ONLY_TOOLS.has(name)) return true
    if (name === 'spec') {
        const act = String(args?.action || 'list').toLowerCase()
        return act === '' || act === 'list' || act === 'ls' || act === 'get' || act === 'show'
    }
    if (name === 'batch') {
        if (args === undefined || args === null) return true
        const ops = parseBatchOps(args)
        if (!ops) return false
        return ops.every((op) => {
            const tn = op && (op.tool || op.name)
            return !!tn && tn !== 'batch' && isReadOnlyTool(tn, op.args)
        })
    }
    return false
}

/** 判断一次工具调用是否会修改工作簿（用于触发自动存档与计数）。 */
export function isMutatingCall(name, args) {
    return !isReadOnlyTool(name, args)
}

/**
 * 判断一次工具调用是否属于高危破坏性操作（用于可选的「执行前二次确认」开关）。
 *
 * @param {string} name 工具名
 * @param {object} [args] 调用参数
 * @returns {{ destructive: boolean, reason: string }}
 */
export function isDestructiveCall(name, args = {}) {
    const a = args && typeof args === 'object' ? args : {}
    if (name === 'manage_sheet') {
        const act = String(a.action || '').toLowerCase()
        if (act === 'delete') return { destructive: true, reason: `删除工作表「${a.name || ''}」` }
        if (act === 'rename') return { destructive: true, reason: `重命名工作表「${a.name || ''}」` }
        return { destructive: false, reason: '' }
    }
    if (name === 'clear_range') return { destructive: true, reason: `清空区域「${a.address || '目标区'}」内容` }
    if (name === 'remove_duplicates') return { destructive: true, reason: `按列去重删除行（${a.address || '目标区'}）` }
    if (name === 'insert_delete') {
        const act = String(a.action || '').toLowerCase()
        if (act === 'delete') {
            return { destructive: true, reason: `删除整${a.axis === 'col' ? '列' : '行'}（${a.address || ''}）` }
        }
        return { destructive: false, reason: '' }
    }
    if (name === 'sort_range') return { destructive: true, reason: `对区域「${a.address || ''}」重排序（会固化公式）` }
    if (name === 'paste_values') return { destructive: true, reason: `将「${a.address || ''}」公式固化为静态值` }
    if (name === 'restore_backup') return { destructive: true, reason: `从表内备份覆盖还原（${a.backup || a.sheet || ''}）` }
    if (name === 'cleanup_backups' && a.dryRun === false) {
        return { destructive: true, reason: '删除工作簿内的历史备份表' }
    }
    if (name === 'batch') {
        const ops = parseBatchOps(a) || []
        const reasons = []
        for (const op of ops) {
            const tn = op && (op.tool || op.name)
            if (!tn || tn === 'batch') continue
            const r = isDestructiveCall(tn, op.args)
            if (r.destructive) reasons.push(r.reason)
        }
        if (reasons.length) {
            return {
                destructive: true,
                reason: reasons.length === 1 ? reasons[0] : `${reasons[0]} 等 ${reasons.length} 项高危步骤`
            }
        }
    }
    return { destructive: false, reason: '' }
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
function describeReceived(v) {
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

/**
 * 未知参数直接报错。
 *
 * 以前传了 schema 里没有的参数（例如 profile_range 的 header:false）
 * 会被静默忽略：用户以为改了口径，实际输出一模一样，查半天查不出原因。
 * 宁可报错并列出可用参数，也不要假装成功。
 */
function assertKnownArgs(name, args) {
    if (!args || typeof args !== 'object' || Array.isArray(args)) return
    const schema = TOOL_SCHEMAS.find((t) => t.function.name === name)
    const allowed = new Set(Object.keys(schema?.function?.parameters?.properties || {}))
    for (const k of EXTRA_ARGS[name] || []) allowed.add(k)
    if (!allowed.size) return
    const unknown = Object.keys(args).filter((k) => !allowed.has(k))
    if (!unknown.length) return
    /*
     * 文案早就写死了 [EARGS]，e.code 却是 undefined ——
     * 上层要区分「参数名写错」和「数据有问题」，只能去正则匹配中文。
     */
    const err = new Error(
        `[EARGS] ${name} 不认识参数：${unknown.join('、')}。` +
        `可用参数：${[...allowed].join('、')}`
    )
    err.code = 'EARGS'
    err.retryable = false
    throw err
}

/* ------------------------------------------------------------------ *
 * 执行器
 * ------------------------------------------------------------------ */

/**
 * 构造工具执行器。
 *
 * 单步工具与 batch 共用同一张操作表：batch 内部通过 runOne 执行，
 * 既避免递归调用自身，也保证两条路径行为完全一致。
 *
 * @param {object} sheetApi 表格操作层
 */
/* ------------------------------------------------------------------ *
 * batch 结果打包
 * ------------------------------------------------------------------ */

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

export function createToolRunner(sheetApi) {
    /**
     * `book` 是结构化参数：模型写 `[学院A.xlsx]行管!A1` 时最容易漏方括号或写错扩展名，
     * 一旦漏了就会静默落到当前活动簿上 —— 写完才发现写错文件。
     * 给它一个独立槽位，拼前缀这件事由工具负责。
     */
    /*
     * 把 book 参数拼进地址。
     *
     * 冲突必须报出来，不能「地址里的 [簿] 优先、book 悄悄作废」：
     * 上层同时给 `address:"[学院B.xlsx]思政!A1"` 与 `book:"学院A"`，多半是
     * 参数从上一轮复用、只改了一半 —— 静默按 B 执行会让它以为写的是 A，
     * 之后所有核对都对着错的文件做。
     */
    const withBook = (addr, book) => {
        if (!book) return addr
        const raw = String(addr ?? '').trim()
        const m = /^'?\[([^\]]+)\]/.exec(raw)
        if (m && !sheetApi.sameBookName(m[1], book)) {
            const err = new Error(
                `[EARGS] 目标簿自相矛盾：address 里写的是「${m[1]}」，book 参数是「${book}」。` +
                '两者只能留一个：要么把地址里的 [簿名] 去掉，要么把 book 去掉。'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        return sheetApi.attachBook(addr, book)
    }
    const withBooks = (list, book) => (Array.isArray(list)
        ? list.map((x) => withBook(x, book))
        : list)

    /**
     * 没传 address 的只读工具：把「其实读的是哪块」写进回执。
     *
     * 留空=整表 是设计好的便利，但它默认落到**活动表**上，而活动表是
     * 界面上的隐藏状态（可能还停在 _备份_ 表上）。回执里不给实际地址，
     * 模型就会把「活动表」的结论当成「用户问的那张表」的结论照答。
     */
    const assumed = (out, address, extra = {}) => {
        const explicitly = (address !== undefined && address !== null && String(address).trim() !== '')
            || (Array.isArray(extra.addresses) && extra.addresses.length)
        if (explicitly || !out || typeof out !== 'object' || Array.isArray(out)) return out
        try {
            const where = out.sheet ? `${out.sheet}!${out.address || ''}` : '（未知区域）'
            out.assumedAddress = where
            out.assumedNote = `没传 address，读的是活动表的已用区 ${where}。` +
                '多表/多簿时这未必是你要的那张；要确定就显式写 address:"表名!A1:C10"。'
        } catch { /* 冻结对象不改 */ }
        return out
    }

    /** 单步操作表。 */
    const ops = {
        read_range({ address, book, formula, maxRows, verify, offset, visibleOnly, maxCells, maxChars }) {
            const out = sheetApi.read(withBook(address, book), {
                formula: !!formula, maxRows, verify: !!verify,
                offset, visibleOnly, maxCells, maxChars
            })
            /*
             * 告诉结果裁剪层「这次要多大」。
             * 不声明的话，读了 52 行回来会被统一压成 3 行 —— 工具里的预算白算了。
             */
            if (out && typeof out === 'object') {
                let size = 0
                try { size = JSON.stringify(out.values || []).length } catch { size = 0 }
                Object.defineProperty(out, '_maxChars', {
                    value: Math.min(60000, Math.max(8000, size + 3000)),
                    enumerable: false
                })
            }
            return assumed(out, address)
        },
        write_range({ address, book, value, formula, asText, createSheet, sheets, verify, values, spec, backup }) {
            /*
             * sheets 必须是数组。
             * 传 "行管" 或 123 时，以前会被当成「没给 sheets」——于是只写了一张表，
             * 回执里 affected:1 看着完全正常，另外 20 张表一张没动。
             * 广播写入是「多表一次做对」的核心，静默降级成单表是最坏的失败方式。
             */
            if (sheets !== undefined && sheets !== null && !Array.isArray(sheets)) {
                const err = new Error(
                    `[EARGS] write_range 的 sheets 要是表名数组：["行管","环工"]，收到的是 ${typeof sheets}。` +
                    '只写一张表请不要传 sheets，直接写在 address 里（如 "行管!J1"）。'
                )
                err.code = 'EARGS'
                err.retryable = false
                throw err
            }
            /*
             * value 缺失必须报错，不能静默写空。
             *
             * `value: null` 以前会被当成「写一个空值」并返回 affected:1 ——
             * 模型以为自己写了数据，实际把目标格清空了，而且回报里看不出区别。
             * 要清空请显式用 clear_range，那里会把 cleared 数报清楚。
             */
            const hasValues = values && typeof values === 'object' && !Array.isArray(values)
            /*
             * spec：直接写「口径里定义好的块模板」。
             *
             * 21 张表的块结构（列名、公式、占比行）必须一模一样，
             * 每次手写一遍就是漂移的入口。引用口径后块只在一处定义、只替换 {sheet}。
             */
            let payload = value
            let specMeta = null
            if (spec) {
                const sp = sheetApi.getSpec(spec)
                if ((value !== undefined && value !== null) || hasValues) {
                    const err = new Error(
                        `[EARGS] 同时传了 spec「${sp.name}」和 value/values。` +
                        '用口径的块模板就把 value 去掉；要手写数据就不要传 spec。'
                    )
                    err.code = 'EARGS'
                    err.retryable = false
                    throw err
                }
                if (!Array.isArray(sp.block) || !sp.block.length) {
                    const err = new Error(
                        `[EARGS] 口径「${sp.name}」没有块模板（block），不能直接写。` +
                        '要么用 analyze_sheet({spec:"…"}) 让它按分组结果生成表，' +
                        '要么先 spec({action:"define"}) 补上 block。'
                    )
                    err.code = 'EARGS'
                    err.retryable = false
                    throw err
                }
                payload = sp.block
                specMeta = { name: sp.name, version: sp.version, columns: sp.columns || [] }
            }
            if ((payload === undefined || payload === null) && !hasValues) {
                const err = new Error(
                    '[EARGS] write_range 缺少 value。要写数据请传字符串/数字/二维数组；' +
                    '每张表数据不同时传 values:{"表名":二维数组}；' +
                    '要清空区域请改用 clear_range（它会回报清了多少格）。'
                )
                err.code = 'EARGS'
                err.retryable = false
                throw err
            }
            /*
             * 广播时 address 只是「表内地址」，不能拼簿前缀 ——
             * 拼了会变成 [簿]J1，被当成「表名=J1」，四张表全失败。
             * 簿前缀由 sheets 循环里逐表加（sheetApi 内部处理）。
             */
            const broadcasting = Array.isArray(sheets) && sheets.length > 0
            const out = sheetApi.write(broadcasting ? address : withBook(address, book), payload, {
                formula: !!formula,
                asText: !!asText,
                createSheet: !!createSheet,
                /*
                 * sheets：一次写多张同构表。
                 * values：每张表给不同数据（同一份时用 value）。
                 * verify：写完自读首行末行并比对，省掉「写 20 块只抽查 4 块」的漏检。
                 * book：跨簿广播时每张表都落到这本簿（sheets 里自带 [簿] 的以自带为准）。
                 */
                book: book || undefined,
                sheets: Array.isArray(sheets) && sheets.length ? sheets : undefined,
                values: hasValues ? values : undefined,
                /* 单表用 spec 写块：{sheet} 按实际落点替换（广播路径自己会传） */
                ...(specMeta && !broadcasting ? { sheetTokenFromTarget: true } : {}),
                /* 口径输出列：write 内部据此核对目标表首行，避免把块写进列义不同的表 */
                ...(specMeta ? { specColumns: specMeta.columns } : {}),
                /* 显式要求时，写前把目标区备到 _备份_*，覆盖才有退路 */
                ...(backup === true ? { backup: true } : {}),
                verify: !!verify
            })
            return specMeta ? { ...out, specApplied: specMeta } : out
        },
        set_formula({ address, formula }) {
            return sheetApi.write(address, formula, { formula: true })
        },
        fill_formula({ address, template, anchor }) {
            return sheetApi.fillFormula(address, template, { anchor: !!anchor })
        },
        fill_series({ address, start, step, direction }) {
            return sheetApi.fillSeries(address, { start, step, direction })
        },
        paste_values({ address, book, to, createSheet, backup }) {
            return sheetApi.pasteValues(withBook(address, book), {
                to, createSheet: !!createSheet, backup: backup === false ? false : undefined
            })
        },
        clear_range({ address, book, formats }) {
            return sheetApi.clear(withBook(address, book), { formats: !!formats })
        },
        replace_cells({ address, book, what, to, matchCase, wholeCell }) {
            return sheetApi.replace(withBook(address, book), what, to, {
                matchCase: !!matchCase, wholeCell: !!wholeCell
            })
        },
        remove_duplicates({ address, book, columns, header, backup }) {
            return sheetApi.removeDuplicates(withBook(address, book), {
                columns, header, backup: backup === false ? false : undefined
            })
        },
        filter_to_sheet({ source, filter, target, columns, header, createSheet, backup, address }) {
            return sheetApi.filterToSheet(source || address, {
                filter, target, columns, header,
                createSheet: createSheet !== false,
                backup: backup === false ? false : undefined
            })
        },
        set_filter({ address, book, on, field, criteria }) {
            return sheetApi.setFilter(withBook(address, book), on !== false, { field, criteria })
        },
        format_range({ address, book, format }) {
            return sheetApi.format(withBook(address, book), format || {})
        },
        merge_cells({ address, book, on }) {
            return sheetApi.merge(withBook(address, book), on !== false)
        },
        list_sheets({ blocks, book, sheet, limit, minutes, compact } = {}) {
            if (blocks) {
                const info = sheetApi.workbookInfo()
                /*
                 * 用文件名当键，不用 fullName：写入时登记的是 bookLabel（文件名），
                 * 两处键必须一致，否则 list_blocks 永远查不到东西 —— 明明写过。
                 */
                /*
                 * 用 durable 版本：本地登记 + 服务端落盘取并集。
                 * localStorage 在 WPS 的 CEF 里可能一次 reload 就空 ——
                 * 那时「21 个块只剩 2 条」并不是没记，是只记在了内存里。
                 */
                return sheetApi.listBlocksDurable({
                    book: book || info.name || info.fullName || '（当前工作簿）',
                    sheet, limit, minutes
                })
            }
            const info = sheetApi.workbookInfo()
            /*
             * compact：只要「有哪些表」。
             *
             * 21 张同构表要一次聚合时，模型需要的就是一个完整名字清单；
             * 每张表再带 used/head/freeFrom 反而是几千字的噪音。
             * 默认输出里 sheets 也保证完整（_备份_* 单独归类）。
             */
            if (compact) {
                return {
                    ...(info.open === false ? { open: false, bookCount: 0 } : {}),
                    book: info.name || '',
                    count: Array.isArray(info.sheets) ? info.sheets.length : 0,
                    sheets: info.sheets || [],
                    /*
                     * 带上各表规模：摸底时「几张表 + 各多大」是一件事，
                     * 只给名字会逼出第二次 list_sheets({}) —— 多一轮，且很常见。
                     * compact 仍然便宜：只回 used/rows/cols，不带表头与空列。
                     */
                    ...(Array.isArray(info.sheetMeta) && info.sheetMeta.length ? {
                        sizes: info.sheetMeta.map((m) => ({
                            name: m.name,
                            ...(m.used ? { used: m.used, rows: m.rows, cols: m.cols } : {})
                        })),
                        ...(info.sheetMetaOmitted ? { sizesOmitted: info.sheetMetaOmitted } : {})
                    } : {}),
                    ...(info.backupCount ? { backupCount: info.backupCount } : {}),
                    ...(info.books ? { books: info.books.map((b) => ({ name: b.name, sheets: b.sheets })) } : {})
                }
            }
            return info
        },
        manage_sheet({ action, book, name, newName, activate, backup, confirm }) {
            const act = action === 'list' || action === undefined ? 'list' : action
            return sheetApi.manageSheet(act, name, newName, {
                book,
                activate: !!activate,
                backup: backup === false ? false : undefined,
                confirm: confirm === true
            })
        },
        recalculate({ full }) {
            return sheetApi.recalculate(!!full)
        },
        inspect_sheet({ address, maxRows, header }) {
            return sheetApi.sheetSnapshot(address, { maxRows, header })
        },
        profile_range({ address, book, addresses, topN, header, exclude, groupBy, aggs, sortBy, sortDir, asTable, pivot }) {
            /*
             * 一个入口两种模式：
             *   不带 groupBy → 单列画像（频次/区间）
             *   带 groupBy   → 分组聚合（每组一行，可直出二维表）
             * 不新增工具名，避免模型在「画像」和「聚合」之间犹豫。
             */
            /*
             * 多表合并走单独的参数。
             *
             * 原来把 address 声明成 type:["string","array"]，真机上模型一次都没传过数组 ——
             * 联合类型不在函数调用的常见 schema 里，模型不知道这个槽能放数组。
             * 换成一个独立的 addresses（type:"array"），语义与形状都明确。
             */
            const targets = Array.isArray(addresses) && addresses.length
                ? addresses
                : (Array.isArray(address) ? address : null)
            if (groupBy) {
                return sheetApi.groupSummary(withBooks(targets, book) || withBook(address, book), {
                    groupBy, aggs, sortBy, sortDir, topN, header, exclude,
                    asTable: asTable !== false,
                    pivot: pivot === true ? true : (pivot === false ? false : undefined)
                })
            }
            if (targets) {
                /*
                 * 多区域只在分组聚合下有意义。
                 * 与其让 range() 把数组 String() 成「a,b,c」再报一个看不懂的地址错误，
                 * 不如直接说清该怎么改 —— 这句提示能省模型一整轮试错。
                 */
                throw new Error(
                    '多区域画像要带 groupBy：profile_range({addresses:["一月!A1:F200","二月!A1:F200"], groupBy:"去向"})。' +
                    '不给 groupBy 时 addresses 没有意义，按单区域画像用 address 即可。'
                )
            }
            return assumed(
                sheetApi.profile(withBook(address, book), { topN, header, exclude }),
                address)
        },
        analyze_sheet({ sheets, book, address, header, groupBy, aggs, sortBy, sortDir, topN, out, outSheet, exclude, verify, spec }) {
            /*
             * 一站式：画像 → 落块 → 回读校验 → 一行摘要。
             *
             * 拆成 profile + write + read 三步时，21 张表就是 63 次调用，
             * 而轮次上限 50 —— 任务必然腰斩。这里合成一次，模型只花 1 轮。
             */
            const targets = Array.isArray(sheets) && sheets.length ? sheets : address
            /*
             * 单表写法也接受完整地址（"汇总!A1:N126"）：
             * 模型经常把表名和地址一起放进 address，这里拆开比让它再调一次便宜。
             */
            let oneAddr = address
            let list = targets
            if (!(Array.isArray(sheets) && sheets.length) && typeof address === 'string' && address.includes('!')) {
                const i = address.lastIndexOf('!')
                list = [address.slice(0, i).replace(/^'|'$/g, '').trim()]
                oneAddr = address.slice(i + 1).trim()
            } else if (!(Array.isArray(sheets) && sheets.length) && typeof address === 'string' && address && !address.includes('!')) {
                const info = sheetApi.workbookInfo()
                list = [info.activeSheet]
            }
            return sheetApi.analyzeSheets(withBooks(list, book), {
                address: oneAddr, header, groupBy, aggs, sortBy, sortDir, topN,
                out, outSheet, exclude, verify, spec, book
            })
        },
        spec({ action, name, spec, book }) {
            const act = String(action || 'list').toLowerCase()
            /*
             * book 对 get/define 同样有效，不能只认名字里的 `[簿]`。
             * 上层常把目标簿放参数里（和 read_range 一样），若这里忽略它，
             * `spec({action:"get", name:"口径X", book:"学院A"})` 会静默返回
             * 当前簿的同名定义 —— 列映射整体不同，结果还「看起来正常」。
             */
            const withSpecBook = (n) => (book && n ? withBook(n, book) : n)
            if (act === 'list' || act === 'ls') return sheetApi.listSpecs({ book })
            if (act === 'get' || act === 'show') return sheetApi.getSpec(withSpecBook(name))
            if (act === 'define' || act === 'update' || act === 'save' || act === 'set') {
                return sheetApi.defineSpec(withSpecBook(name), spec || {})
            }
            const err = new Error(`[EARGS] spec 的 action 只能是 list / get / define，收到「${action}」`)
            err.code = 'EARGS'
            err.retryable = false
            throw err
        },
        async list_blocks({ book, sheet, limit, minutes } = {}) {
            const info = sheetApi.workbookInfo()
            /* 与写入登记用同一个键（文件名），否则查不到自己刚写的块；book:"*" 看所有簿 */
            const opts = { sheet, limit, minutes }
            if (book) return sheetApi.listBlocksDurable({ ...opts, book })
            const active = info.name || info.fullName || '（当前工作簿）'
            const mine = await sheetApi.listBlocksDurable({ ...opts, book: active })
            if (mine.total) {
                /*
                 * 当前簿有块，但别的簿可能还有更多。
                 * 只回当前簿会被读成「我只写过这些」，然后只补写/重写当前簿的块。
                 * 多查一次（纯本地，几乎零成本）换一句「另有 N 条在别的簿」。
                 */
                const all = await sheetApi.listBlocksDurable({ ...opts, book: '*', limit: 1 })
                if (all.total > mine.total) {
                    return {
                        ...mine,
                        otherBooksCount: all.total - mine.total,
                        otherBooksNote: `当前簿「${active}」有 ${mine.total} 条；所有工作簿合计 ${all.total} 条，` +
                            `另有 ${all.total - mine.total} 条在别的簿里（传 book:"*" 看全部）。`
                    }
                }
                return mine
            }
            /*
             * 活动簿里没有 → 再看别的簿。
             *
             * 「这块我上一轮写过吗」最危险的错误答案是「没写过」：模型据此重写，
             * 把别的文件里的结果覆盖掉。而多簿场景下，上一轮很可能就写在了别的簿
             * （write_range 每次都会回报 notActiveBook，但那条信息早被压缩掉了）。
             * 这里只在活动簿确实为空时才跨簿，单簿用户的返回形状完全不变。
             */
            const all = await sheetApi.listBlocksDurable({ ...opts, book: '*' })
            if (all.total) {
                return {
                    ...all,
                    notActiveBook: true,
                    note: `当前簿「${active}」里没有写过块，但其它工作簿有 ${all.total} 条（看 books）。` +
                        '上一轮可能写在别的簿里，先确认再重写。'
                }
            }
            return mine
        },
        coerce_numbers({ address, backup }) {
            return sheetApi.coerceNumbers(address, { backup: backup === false ? false : undefined })
        },
        audit_range({ address, book, addresses, key, header, required }) {
            /*
             * 一次体检多张表。
             * 21 张表逐张调 = 21 轮；地址传数组后一轮出结论。
             * address 也接受数组（旧写法/序列化后回来的），两条路都认。
             * book：整批落在同一本簿时只写一次，不必给每个地址手拼 [簿] 前缀。
             */
            const targets = Array.isArray(addresses) && addresses.length
                ? addresses
                : (Array.isArray(address) ? address : null)
            return assumed(
                sheetApi.auditRange(withBooks(targets, book) || withBook(address, book), { key, header, required }),
                address, { addresses })
        },
        cleanup_backups({ keep, dryRun, sheet }) {
            return sheetApi.cleanupBackups({ keep, dryRun, sheet })
        },
        restore_backup({ backup, sheet, to, book }) {
            return sheetApi.restoreBackup({
                backup, sheet, to,
                book: book ? String(book) : undefined
            })
        },
        trace_formula({ address, book, mode, scope, sheets, maxScan }) {
            return sheetApi.traceFormula(address, { book, mode, scope, sheets, maxScan })
        },
        lint_range({ address, book, recalculate }) {
            return assumed(sheetApi.lintRange(address, { book, recalculate }), address)
        },
        read_format({ address, book }) {
            return assumed(sheetApi.readFormat(address, { book }), address)
        },
        verify_text_claims({ address, book, checks, tolerance }) {
            return sheetApi.verifyTextClaims(address, { book, checks, tolerance })
        },
        recheck({ ranges, claims, reconcile, book }) {
            return sheetApi.recheck({
                ranges, claims, reconcile,
                book: book ? String(book) : undefined
            })
        },
        reconcile({ total, parts, partsAt, sheets, sheetNamesFrom, op, tolerance, labels, book }) {
            return sheetApi.reconcile({
                total, parts, partsAt, sheets, sheetNamesFrom, op, tolerance, labels, book
            })
        },
        find_cells({ address, what, max }) {
            return sheetApi.find(address, what, { max })
        },
        locate_extent({ address }) {
            return {
                lastRow: sheetApi.lastRow(address).row,
                lastColumn: sheetApi.lastColumn(address).column
            }
        },
        sort_range({ address, book, column, keys, order, header, by, native, backup }) {
            return sheetApi.sortRange(withBook(address, book), {
                column: column ?? by, keys, order, header, native: !!native,
                backup: backup === false ? false : undefined
            })
        },
        insert_delete({ address, book, action, axis, count, backup }) {
            return sheetApi.shiftRows(withBook(address, book), {
                action, axis, count, backup: backup === false ? false : undefined
            })
        },
        copy_range({ from, book, to, onlyValues, createSheet, address }) {
            /* book 指来源簿；目标簿写在 to 的 [簿] 前缀里 */
            return sheetApi.copyRange(withBook(from || address, book), to, {
                onlyValues: !!onlyValues,
                createSheet: !!createSheet
            })
        },
        auto_fit({ address, book, axis }) {
            return sheetApi.autoFit(withBook(address, book), { axis })
        },
        freeze_panes({ target, sheet, book }) {
            return sheetApi.freezePanes(target || 'row', sheet, { book })
        },
        /**
         * 计算器：只算数，不碰表格。
         *
         * 模型手算一长串小数时经常算错（实测把 8 个 GPA 手动连加，结果差了 0.01），
         * 而「为了算一个数往表里写公式」又会留下需要固化的公式格。
         * 这里给一个纯算术出口：入参是算式字符串，出参是数。
         *
         * 放在 ops 里而不是只挂在返回值上 —— runOne 查的是 ops，
         * 挂错地方的表现是「未知工具：calculate」，而 schema 里又明明有这个工具。
         */
        calculate({ expression }) {
            return evaluate(expression)
        }
    }

    /**
     * 执行单个工具（不含 batch）。
     *
     * 刻意写成 async：表格操作层目前是同步的（WPS JSAPI 在加载项内同步执行），
     * 但一旦某个实现变成异步（例如经 REST 代理、或改成 Promise 化 API），
     * 同步返回会把 Promise 直接交给 JSON.stringify —— 结果恒为 `{}`，
     * 模型看到的就是「表是空的」，报错还一点都不像。这里统一 await 掉这个风险。
     */
    const runOne = async (name, args, runOpt = {}) => {
        if (name === 'batch') {
            throw new Error('batch 内不能再嵌套 batch，请把步骤平铺在 operations 里')
        }
        const fn = ops[name]
        if (!fn) {
            throw new Error(`未知工具：${name}。可用工具：${Object.keys(ops).join('、')}`)
        }
        if (runOpt.readOnly && !isReadOnlyTool(name, args)) {
            const err = new Error(
                `[EREADONLY] 当前处于「Chat 只读模式」，已拦截修改操作（${name}）。` +
                '请直接提供分析/公式建议，或提示用户切换到「Agent 编辑模式」。'
            )
            err.code = 'EREADONLY'
            err.retryable = false
            throw err
        }
        assertKnownArgs(name, args)
        const out = fn(args || {})
        return (out && typeof out.then === 'function') ? out : out
    }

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
        let { operations, stopOnError, transaction, detail } = raw

        /*
         * 单步写法自动包成数组。
         *
         * 单步调用是 {"tool":"…","args":{…}}，多步 batch 要 {"operations":[{…}]}，
         * 两套写法很像，模型在多步时经常少包一层：
         *   · {"operations":{"tool":"write_range","args":{…}}}
         *   · {"tool":"write_range","args":{…}}（连 operations 都没写）
         * 这两种都只有一个动作，语义完全确定 —— 直接执行比报错省一整轮。
         */
        let autoWrapped = null
        /*
         * 偶尔会把 operations 序列化成字符串再传。
         * 和 write_range 的二维数组一样：能解析就用真数组，解析不了再报错。
         */
        if (typeof operations === 'string') {
            const t = operations.trim()
            if (t.startsWith('[') || t.startsWith('{')) {
                try { operations = JSON.parse(t) } catch { /* 留给下面的报错回显原文 */ }
            }
        }
        if (!Array.isArray(operations)) {
            if (operations && typeof operations === 'object' && (operations.tool || operations.name)) {
                operations = [operations]
                autoWrapped = 'operations 收到的是单个对象（漏了外层数组），已按 1 步执行'
            } else if (operations === undefined && (raw.tool || raw.name)) {
                operations = [{ tool: raw.tool || raw.name, args: raw.args || {} }]
                autoWrapped = '检测到根级 tool/args（没写 operations 数组），已按 1 步执行'
            }
        }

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

        /*
         * 事务模式：每步动手前抓一份「值 + 公式」快照，任一步失败就按相反顺序写回。
         *
         * 背景：batch 以前只是「依次调用」，第 3 步失败时前两步的写入留在表上，
         * 用户看到的是半成品，而且回报里只有一句 error。
         * 现在显式传 transaction:true 就能回滚 —— 默认不开，因为它对每个写步骤
         * 都要多读一遍区域，几十步的批量会明显变慢；而多数批量本身就是可重入的。
         */
        const tx = transaction === true
        /** 事务开始前就存在的表：回滚时据此判断「哪些表是本事务新建的」 */
        let preSheets = new Set()
        /** 不产生单元格快照的步骤：失败回滚时它们不会被还原，必须点名 */
        const uncoveredSteps = []
        if (tx) {
            const bad = operations
                .map((o) => (o && (o.tool || o.name)) || '')
                .filter((n) => TX_STRUCTURAL.has(n))
            if (bad.length) {
                /*
                 * 报错必须给出「下一步照抄什么」。
                 *
                 * 真机上模型把 merge_cells 放进 transaction，收到这句之后
                 * 转述成「工具不支持合并」，让用户自己在 WPS 里手动合并 ——
                 * 功能明明是有的，只是它不知道该怎么继续。
                 * 所以这里把那一step 的 tool+args 原样拼出来。
                 */
                const first = operations.find((o) => TX_STRUCTURAL.has((o && (o.tool || o.name)) || ''))
                const name = (first && (first.tool || first.name)) || ''
                const call = `${name}(${JSON.stringify((first && first.args) || {})})`
                throw new Error(
                    `${[...new Set(bad)].join('、')} 不能放进 transaction —— ` +
                    '合并/排序/插删行/去重/筛选导出都会改结构，没有单元格快照可还原。\n' +
                    `把它拿出来单独调一次：${call}\n` +
                    '其余步骤可以继续留在 batch 里，去掉 transaction 即可（那些写入本身可重入）。'
                )
            }
            // manage_sheet 只有 add 可回滚（删掉新建的表），delete/rename 不可逆
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                if ((o.tool || o.name) !== 'manage_sheet') continue
                const act = String((o.args && o.args.action) || '').toLowerCase()
                if (TX_SHEET_ACTIONS_BLOCKED.has(act)) {
                    throw new Error(
                        `transaction 里不能执行 manage_sheet ${act}（第 ${i + 1} 步）：` +
                        `${act === 'delete' ? '整表删除' : '改名'}会让已有数据的地址与公式引用失效，无法用单元格快照还原。` +
                        '请把它拆到事务外单独调用；manage_sheet add 可以在事务内。'
                    )
                }
            }
            /*
             * 盘点「这次事务其实罩不住哪些步骤」。
             * 模型看到 rolledBack:true 就以为整批还原了，格式却还留在表上 ——
             * 这是最像成功的失败。逐个列出来，它才有机会拆到事务外。
             */
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                const tn = o.tool || o.name || ''
                if (!tn || READ_ONLY_TOOLS.has(tn) || TX_ROLLBACKABLE.has(tn) || TX_STRUCTURAL.has(tn)) continue
                const why = TX_UNCOVERED.get(tn)
                if (why) uncoveredSteps.push({ step: i + 1, tool: tn, why })
            }
            try {
                const info = sheetApi.workbookInfo()
                // 备份表已从 sheets 折叠出去，判断「新表」必须用全量清单
                const all = Array.isArray(info?.allSheets) ? info.allSheets : info?.sheets
                preSheets = new Set(Array.isArray(all) ? all : [])
            } catch {
                // 拿不到表清单就不做「新建表」判断，退化成原来的行为（会报表不存在）
                preSheets = null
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

        /** 按相反顺序把快照写回去。抓快照失败时也要用 —— 之前抓过的那几步已经落盘了。 */
        const rollbackAll = () => {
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
            /*
             * 删掉本事务新建的表。
             *
             * createSheet:true 的表在事务前不存在，没有快照可还原；
             * 它的「逆操作」是删除。不删就会出现「事务回滚了，但多了一张半成品表」。
             * 只删事务开始前不存在的表 —— 已有的表哪怕这次写过，也不能删。
             */
            const droppedSheets = []
            if (preSheets) {
                for (const name of newSheets) {
                    if (preSheets.has(name)) continue
                    try {
                        /*
                         * 必须带 confirm:true —— 删表现在有二次确认，
                         * 不带的话 manageSheet 会返回 needsConfirm 而不是删除，
                         * 回滚就变成「报告说删了、表还在」的假成功。
                         */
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
            // 新表没删掉也算回滚不完整：留着半成品表比报错更难排查
            const badDrop = droppedSheets.filter((d) => d && typeof d === 'object' && d.error)
            return {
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
            const args = item.args || {}

            if (tx) {
                const targetKey = TX_TARGET_KEY.get(name)
                const addr = targetKey ? args[targetKey] : null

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
                results.push({ step: i + 1, tool: name, ok: true, result: await runOne(name, args, runOpt) })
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
                    return {
                        executed: results.length, total: operations.length, stopped: true,
                        ok: okCount, failed: results.length - okCount,
                        transaction: { enabled: true, ...txInfo, ...uncoveredInfo() },
                        note: txInfo.failedRestores
                            ? `第 ${i + 1} 步失败，已尝试回滚；有 ${txInfo.failedRestores.length} 步回滚失败，请检查这些区域`
                            : `第 ${i + 1} 步失败，前 ${txInfo.restoredSteps} 步写入已全部还原`,
                        results: emitResults(results),
                        ...fixes
                    }
                }

                // 默认「继续」：批量里某一步读失败不该把后面的写全部阻断。
                // 要严格模式显式传 stopOnError:true。
                if (stopOnError === true) {
                    return {
                        executed: results.length, total: operations.length, stopped: true,
                        ok: okCount, failed: results.length - okCount, results: emitResults(results), ...fixes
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
        for (const r of results) {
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
                    rolledBack: false,
                    capturedSteps: snapshots.length,
                    ...uncoveredInfo()
                }
            } : {}),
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

    return {
        ...ops,

        /**
         * 批量执行：一次调用完成多步操作。
         *
         * 目的不只是省时间 —— 每多一轮工具往返，整段对话历史就要多传一次，
         * 批量执行能显著压低 token 消耗。
         */
        batch(args, runOpt) {
            return runBatch(args || {}, 0, runOpt)
        },

        /**
         * Agent 的统一入口：未知工具时给出可用清单。
         *
         * ⚠ 这里必须允许 batch。早期 __run 直接指向 runOne，而 runOne 一律拒绝
         * batch（为了保护嵌套），于是 Agent 调 batch 必然报「不能再嵌套 batch」——
         * 模型想批量办事每次都被拒，只能一步步单独调，轮次和 token 全耗在路上。
         */
        __run: (name, args, runOpt) => (name === 'batch' ? runBatch(args || {}, 0, runOpt) : runOne(name, args, runOpt))
    }
}

/* ------------------------------------------------------------------ *
 * 工具 schema
 * ------------------------------------------------------------------ */

export const TOOL_SCHEMAS = [
    {
        type: 'function',
        function: {
            name: 'read_range',
            description: '读值或公式，支持分页与可见行过滤。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: 'A1 / A1:D20 / 汇总!A1；留空=整表' },
                    book: { type: 'string', description: '工作簿名' },
                    formula: { type: 'boolean', description: 'true 返回公式文本' },
                    maxRows: { type: 'number', description: '默认 200' },
                    maxCells: { type: 'number', description: '按格数给预算' },
                    maxChars: { type: 'number', description: '按字符给预算，上限 4 万' },
                    offset: { type: 'number', description: '跳过前 N 行（分页）' },
                    visibleOnly: { type: 'boolean', description: '只读可见行' },
                    verify: { type: 'boolean', description: '查「有公式但值空」' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'write_range',
            description: '写值/公式；sheets 广播；verify 回读',
            parameters: {
                type: 'object',
                properties: {
                    backup: { type: 'boolean', description: '写前备份目标区' },
                    address: { type: 'string', description: 'A1 或 汇总!A1' },
                    book: { type: 'string', description: '工作簿名（可选）' },
                    value: {
                        type: ['array', 'string', 'number'],
                        description: '值/公式/二维数组'
                    },
                    formula: { type: 'boolean', description: '强制按公式写' },
                    asText: { type: 'boolean', description: '以 = 开头的也当文本' },
                    createSheet: { type: 'boolean', description: '表不存在时新建' },
                    sheets: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '广播多表，address 不带表名'
                    },
                    values: {
                        type: 'object',
                        description: '{"行管":[[…]]}，"*" 兜底'
                    },
                    verify: { type: 'boolean', description: '写后读回首末行比对' },
                    spec: { type: 'string', description: '口径名：用其 block 作数据，不必传 value' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'set_formula',
            description: '给单元格设公式，如 =SUM(A1:A10)。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '单元格地址，如 D2、汇总!B2' },
                    formula: { type: 'string', description: '以 = 开头的公式，如 =SUM(B2:C2)' }
                },
                required: ['address', 'formula']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'fill_formula',
            description: '区域批量填公式，自动递增。占位符 {row} 行号、{colLetter} 列字母（无行号）、{cell} 完整地址；也可给 =A2*B2。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '如 C2:C100、B2:H381' },
                    template: { type: 'string', description: '如 =A2*B2，或 =Sheet1!{colLetter}$2:{colLetter}$400' },
                    anchor: { type: 'boolean', description: 'true=引用转绝对，避免区域下移' }
                },
                required: ['address', 'template']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'paste_values',
            description: '公式固化为静态值（排序公式表前必做）。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '如 A2:H381' },
                    to: { type: 'string', description: '写到别处（只给左上角）；留空=原地' },
                    createSheet: { type: 'boolean', description: '目标表不存在时新建' },
                    backup: { type: 'boolean', description: 'false 不备份' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'fill_series',
            description: '填数字序列（1、2、3…）。名次/编号列用它，比 =ROW()-1 稳。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '如 H2:H381' },
                    start: { type: 'number', description: '起始值，默认 1' },
                    step: { type: 'number', description: '步长，默认 1' },
                    direction: { type: 'string', enum: ['down', 'right'], description: '默认 down' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'clear_range',
            description: '清空区域内容或格式。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '要清空的区域，如 D2:D100' },
                    book: { type: 'string', description: '工作簿名（可选）' },
                    formats: { type: 'boolean', description: 'true 清格式，false 只清内容' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'replace_cells',
            description: '查找替换（只改值不动公式），返回命中处数。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '如 Sheet1!A2:F5000' },
                    what: { type: 'string', description: '要找的文本' },
                    to: { type: 'string', description: '替换为；留空=删除' },
                    matchCase: { type: 'boolean', description: '区分大小写' },
                    wholeCell: { type: 'boolean', description: '整格匹配' }
                },
                required: ['address', 'what']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'remove_duplicates',
            description: '按列去重，保留首次出现。判重列可写表头名。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '数据区含表头，如 A1:F5000' },
                    columns: { type: 'array', description: '判重列 ["学号"] 或 ["A","B"] 或 [1,3]，默认全部列' },
                    header: { type: 'boolean', description: '首行是表头' },
                    backup: { type: 'boolean', description: 'false 不备份' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'filter_to_sheet',
            description: '按条件筛选导出到新表（静态值，不动源表）。',
            parameters: {
                type: 'object',
                properties: {
                    source: { type: 'string', description: '如 Sheet1!A1:H4987' },
                    filter: { type: 'string', description: 'C2>=60、学院="计算机"；&& 且、|| 或' },
                    target: { type: 'string', description: '目标表名，不存在则新建' },
                    columns: { type: 'array', description: '导出的列，默认全部' },
                    header: { type: 'boolean', description: '默认 true' },
                    createSheet: { type: 'boolean', description: '目标表不存在时自动新建，默认 true；传 false 则报错' },
                    backup: { type: 'boolean', description: '默认备份' }
                },
                required: ['source', 'filter', 'target']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'set_filter',
            description: '自动筛选：不给 criteria 只加下拉按钮；给了则按条件隐藏不匹配行。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '数据区，如 A1:F5000' },
                    on: { type: 'boolean', description: 'true 开，false 关' },
                    field: { type: 'number', description: '第几列（1 起）' },
                    criteria: { description: '条件值；省略只加按钮' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'format_range',
            description: '设格式：数字/字体/颜色/对齐/列宽/边框/条件格式。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '如 A1:F1' },
                    format: {
                        type: 'object',
                        description: '可用键：numberFormat("0.00"、"0.00%")、bold、italic、size、fontName、' +
                            'color/bgColor(6 位十六进制)、align(left/center/right)、wrapText、columnWidth、' +
                            'rowHeight、border(true 或 {style,color})、' +
                            'conditional(比较型或 {type:"formula",formula,bgColor}；"clear" 清除)'
                    }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'merge_cells',
            description: '合并或取消合并。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '要合并的区域，如 A1:C1' },
                    on: { type: 'boolean', description: 'true 合并，false 取消合并' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'list_sheets',
            description: '列出工作表与数据区；blocks:true 列本工具写过的块。',
            parameters: {
                type: 'object',
                properties: {
                    blocks: { type: 'boolean', description: 'true=列已写块' },
                    compact: { type: 'boolean', description: 'true=只回表名清单，不带规模' },
                    book: { type: 'string', description: 'blocks 时可传；"*"=所有簿' },
                    sheet: { type: 'string', description: 'blocks 时只看这张表' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_sheet',
            description: '新建/删除/重命名/列出工作表；delete 必须带 confirm:true，否则只回报影响。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['add', 'delete', 'rename', 'list'] },
                    book: { type: 'string', description: '工作簿名（可选）' },
                    name: { type: 'string', description: '目标表名' },
                    newName: { type: 'string', description: 'rename 的新名' },
                    activate: { type: 'boolean', description: 'add 时切换过去' },
                    backup: { type: 'boolean', description: 'false 不备份' },
                    confirm: { type: 'boolean', description: '二次确认' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'trace_formula',
            description: '血缘：precedents 依赖谁；dependents 谁引用它（报逐行硬对齐）。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '如 N6、A4:A24、各专业分析!A4' },
                    book: { type: 'string', description: '工作簿名' },
                    mode: { type: 'string', enum: ['precedents', 'dependents'], description: '默认 precedents' },
                    scope: { type: 'string', enum: ['book', 'sheet', 'all'], description: 'all=所有打开的簿' },
                    sheets: { type: 'array', items: { type: 'string' }, description: '只扫这几张表' },
                    maxScan: { type: 'number', description: '默认 120000 格' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'lint_range',
            description: '公式体检：写死阈值、未锁区间、IFERROR 吞错、死分支。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域，如 A4:N24' },
                    book: { type: 'string', description: '工作簿名' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'read_format',
            description: '读版式：合并区、数字格式、列宽、条件格式、冻结。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域，如 A1:T3' },
                    book: { type: 'string', description: '工作簿名' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'verify_text_claims',
            description: '核对文字结论：按 label 抽数字，比对数据区；支持 where 子集。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '文字区，如 A75:N126' },
                    book: { type: 'string', description: '工作簿名' },
                    checks: {
                        type: 'array',
                        description: '[{label,range,stat?,where?}]；stat=range/min/max/avg/sum',
                        items: { type: 'object' }
                    },
                    tolerance: { type: 'number', description: '默认 0.001' }
                },
                required: ['address', 'checks']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'reconcile',
            description: '对账：汇总数 vs 分项之和，逐项报差额（查「汇总和分表对不上」）。',
            parameters: {
                type: 'object',
                properties: {
                    total: { type: 'string', description: '汇总区，一行或一列：汇总!B3:B10' },
                    parts: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '分项区：["行管!B3:B10","环工!B3:B10"]'
                    },
                    partsAt: { type: 'string', description: '简写：每张表都取这个地址，如 B3:B10' },
                    sheets: { type: 'array', items: { type: 'string' }, description: '配合 partsAt 的表名列表' },
                    sheetNamesFrom: { type: 'string', description: '配合 partsAt：表名写在哪个区域（如 汇总!A3:A23）' },
                    op: { type: 'string', description: 'sum(默认)/count/max/min' },
                    tolerance: { type: 'number', description: '绝对容差，默认 1e-6' },
                    labels: { type: 'string', description: '标签区；默认取汇总区左一列/上一行' },
                    book: { type: 'string', description: '工作簿名（可选）' }
                },
                required: ['total']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'recheck',
            description: '复检：体检+脏数据+结论+对账一次跑完，只回问题摘要。',
            parameters: {
                type: 'object',
                properties: {
                    ranges: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '要体检的区域：["行管!A1:G244","环工!A1:G244"]'
                    },
                    claims: { type: 'object', description: '{address,checks:[{label,range}],tolerance}' },
                    reconcile: { type: 'object', description: '{total,partsAt,sheets|sheetNamesFrom|parts}' },
                    book: { type: 'string', description: '工作簿名（可选）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'cleanup_backups',
            description: '列出/清理 _备份_* 表；默认只预览。',
            parameters: {
                type: 'object',
                properties: {
                    keep: { type: 'number', description: '每表保留几份，默认 1' },
                    dryRun: { type: 'boolean', description: '默认 true 只列；false 才删' },
                    sheet: { type: 'string', description: '只处理该源表的备份' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'restore_backup',
            description: '把 _备份_* 原样写回原区域（改错了的退路）。',
            parameters: {
                type: 'object',
                properties: {
                    backup: { type: 'string', description: '备份表名；省略则按 sheet 取最新' },
                    sheet: { type: 'string', description: '源表名（取该表最新备份）' },
                    to: { type: 'string', description: '还原到哪；省略=登记的原地址' },
                    book: { type: 'string', description: '工作簿名（可选）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'audit_range',
            description: '脏数据体检（只读）：重复/文本数字/空格/同值异型；多表传 addresses。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域，留空=整表' },
                    book: { type: 'string', description: '工作簿名（可选）' },
                    addresses: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '多表：["行管!A1:G244","环工!A1:G244"]'
                    },
                    key: {
                        type: ['string', 'array'],
                        description: '判重列；不传=整行相同才算重复'
                    },
                    header: { type: ['boolean', 'number', 'string'], description: '表头行 1/2/"auto"' },
                    required: {
                        type: ['string', 'array'],
                        description: '必须非空的列，如 "状态"；空值返回行号'
                    }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'coerce_numbers',
            description: '文本型数字转真数值（格式设 General）。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '如 G2:G500' },
                    backup: { type: 'boolean', description: '默认先备份；false 跳过' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'recalculate',
            description: '触发重算。full=true 完全重算。',
            parameters: {
                type: 'object',
                properties: { full: { type: 'boolean', description: 'true 完全重算，false 只算改动部分' } }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'inspect_sheet',
            description: '整表概览（按列统计，只扫前 maxRows 行样本；回报里有 sampled/dataRows）。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域；留空=整表' },
                    maxRows: { type: 'number', description: '默认 500' },
                    header: { type: 'boolean', description: '默认 true=首行当表头' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'profile_range',
            description: '画像/分组聚合：groupBy 出 count/sum/avg/min/max；多表用 addresses。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域，留空=整表' },
                    book: { type: 'string', description: '工作簿名（可选）' },
                    addresses: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '多表一次算完：["行管!A1:G38","环工!A1:G42"]，与 address 二选一'
                    },
                    groupBy: {
                        type: ['string', 'array'],
                        description: '分组列；多列传数组'
                    },
                    aggs: {
                        type: 'array',
                        description: '[{column:"GPA",fn:"avg",digits:2,as:"平均GPA"}]',
                        items: { type: 'object' }
                    },
                    sortBy: { type: 'string', description: '排序字段' },
                    sortDir: { type: 'string', description: 'asc|desc' },
                    topN: { type: 'number', description: '按频次取前 N' },
                    header: { type: ['boolean', 'number', 'string'], description: '表头行：1 默认、2=合并标题、"auto"' },
                    exclude: { type: 'string', description: '排除区域 J1:Q3' },
                    pivot: { type: 'boolean', description: '合并表要方阵时传；键异型会拒绝' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'analyze_sheet',
            description: '多表一站式：逐表聚合→写→回读，每表一行；21 张表别逐表跑。',
            parameters: {
                type: 'object',
                properties: {
                    sheets: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '["行管","环工"]'
                    },
                    address: { type: 'string', description: '每表区域 A1:G244；留空=整表' },
                    book: { type: 'string', description: '工作簿名（可选）' },
                    groupBy: {
                        type: ['string', 'array'],
                        description: '分组列（表头名），多列用数组'
                    },
                    aggs: {
                        type: 'array',
                        items: { type: 'object' },
                        description: '[{column:"人数",fn:"sum",as:"合计"}]；不给=每组行数'
                    },
                    header: { type: ['boolean', 'number', 'string'], description: '表头行：1 默认、2=有合并标题、"auto"' },
                    out: { type: 'string', description: 'J1 每表各写；汇总!A1 堆一张表（首列带表名）' },
                    sortBy: { type: 'string', description: '排序字段' },
                    topN: { type: 'number', description: '每表取前 N 组' },
                    spec: { type: 'string', description: '口径名；漂移回报 specDrift' }
                },
                required: []
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'spec',
            description: '口径模板：list/define/get；用 spec:"名" 引用',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', description: 'list（默认）| define | get' },
                    name: { type: 'string', description: '口径名；可写 [簿.xlsx]口径名 指定别的簿' },
                    book: { type: 'string', description: 'list 时可传；"*"=所有簿' },
                    spec: {
                        type: 'object',
                        description: '{groupBy,aggs,columns,block,address,header,out,unit}；block 首行同 columns。公式用 {sheet}/{col:n}/{row:n}，按落点展开'
                    }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'list_blocks',
            description: '列出写过的块（簿/表/区域/时间）。会话压缩后靠它找回位置；book:"*" 看所有簿。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '"*"=所有簿' },
                    sheet: { type: 'string', description: '只看这张表' },
                    limit: { type: 'number', description: '默认40，上限200' },
                    minutes: { type: 'number', description: '最近N分钟' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'calculate',
            description: '算数：+ - * / ^ % 括号，sum/avg/round/min/max。心算易错，用它核对。',
            parameters: {
                type: 'object',
                properties: {
                    expression: { type: 'string', description: '如 (1+2)*3、sum(88,92,76)、round(2.345,2)' }
                },
                required: ['expression']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'find_cells',
            description: '查找文本，返回匹配地址。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '搜索范围，如 A1:F100' },
                    what: { type: 'string', description: '要找的文本' },
                    max: { type: 'number', description: '最多返回几个匹配，默认 50' }
                },
                required: ['address', 'what']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'locate_extent',
            description: '取数据最后一行、最后一列。',
            parameters: {
                type: 'object',
                properties: { address: { type: 'string', description: '起始单元格，默认 A1' } }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'sort_range',
            description: '按列稳定排序；区域自动扩到连续数据块并回报实际区域。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '数据区，如 A1:F100' },
                    column: { type: 'string', description: '列字母 C 或序号 3' },
                    order: { type: 'string', enum: ['asc', 'desc'], description: '默认 asc' },
                    keys: { type: 'array', description: '多键' },
                    header: { type: 'boolean', description: 'false=无表头' },
                    native: { type: 'boolean', description: '原生排序' },
                    backup: { type: 'boolean', description: 'false 不备份' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'insert_delete',
            description: '插入或删除整行/整列。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '定位基准，如 A5（在第 5 行处操作）' },
                    action: { type: 'string', enum: ['insert', 'delete'] },
                    axis: { type: 'string', enum: ['row', 'col'] },
                    count: { type: 'number', description: '默认 1' },
                    backup: { type: 'boolean', description: '删除时默认备份；false 跳过' }
                },
                required: ['address', 'action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'copy_range',
            description: '复制区域到别处（可跨表）。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    from: { type: 'string', description: '源区域，如 Sheet1!A1:F20' },
                    to: { type: 'string', description: '目标左上角，如 汇总!A1' },
                    onlyValues: { type: 'boolean', description: 'true 只搬值不带格式' },
                    createSheet: { type: 'boolean', description: '目标表不存在时新建' }
                },
                required: ['from', 'to']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'auto_fit',
            description: '自适应列宽或行高。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '要自适应的区域，如 A1:F20' },
                    axis: { type: 'string', enum: ['col', 'row', 'both'], description: '默认 col 自适应列宽' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'freeze_panes',
            description: '冻结窗格。target: row=首行、col=首列、both=两者、none=取消，或单元格如 B2。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿名；省略=当前簿' },
                    target: { type: 'string', description: 'row / col / both / none / B2' },
                    sheet: { type: 'string', description: '作用在哪张表；不填=当前活动表' }
                },
                required: ['target']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'batch',
            description: '多步 {tool,args}；transaction 失败回滚。单步可直传 {tool,args}。',
            parameters: {
                type: 'object',
                properties: {
                    operations: {
                        type: 'array',
                        minItems: 1,
                        description: '[{"tool","args"}]',
                        items: {
                            type: 'object',
                            properties: {
                                tool: { type: 'string', description: '工具名' },
                                args: { type: 'object', description: '工具参数' }
                            },
                            required: ['tool', 'args']
                        }
                    },
                    stopOnError: { type: 'boolean', description: '默认继续，true 即停' },
                    transaction: { type: 'boolean', description: '失败回滚已写格' },
                    detail: { type: 'string', enum: ['compact'], description: 'compact=每步只回摘要（数据行不回）' }
                },
                required: ['operations']
            }
        }
    }
]

/** 工具名列表。 */
export const TOOL_NAMES = TOOL_SCHEMAS.map((t) => t.function.name)

/**
 * 始终可用的基础工具。
 *
 * 高频能力一旦被关键词裁掉，模型就会「想用但拿不到」。
 * ⚠ recalculate 必须常驻：用户从不提这个词，是模型读到 null 后**自己**要调它
 * 验证公式算没算 —— 靠关键词加载的话，等它需要时工具早已不在了。
 */
const ALWAYS_ON = [
    'read_range',
    'profile_range',
    'write_range',
    'set_formula',
    'clear_range',
    'fill_formula',
    'list_sheets',
    'recalculate',
    'audit_range',
    /*
     * 多表任务的主力：没有它，21 张表就是 60+ 次调用，轮次必然不够。
     * 它的 schema 比「profile + write + read」三个工具的调用开销便宜得多。
     */
    'analyze_sheet',
    /* 口径是「多表一次做对」的前提，提示词里点名了，就必须随叫随到 */
    'spec',
    'batch',
    /*
     * 观察类工具必须常驻。
     *
     * 它们的触发词（血缘/阈值/版式/结论）用户几乎不会说 —— 真实原话是
     * 「改这张表会不会把别处弄错」「他这结论写得对不对」。靠关键词路由时，
     * 模型看得到问题却拿不到工具，只能包在 batch 里试，或者干脆跳过。
     * 「先看清再动手」是这套工具的核心价值，这四件不能按需。
     */
    'trace_formula',
    'lint_range',
    'read_format',
    'verify_text_claims',
    /* 备份清理：会话结束时提醒里点名了它，就必须可调 */
    'cleanup_backups'
]

/**
 * 意图 -> 追加工具。
 *
 * 7K 预算下的取舍：新增 analyze_sheet（多表一站式）后，常驻总量必须重新分配。
 * 留在常驻的是「几乎每个任务都会先用到」的读写与统计；
 * 结构类/版式类（插删行列、合并、冻结、筛选、固化、去重、替换）回到按需 ——
 * 它们的意图词在用户话里几乎必然出现，命中率有保障，而常驻要占 800+ token。
 *
 * 仍然按需的几种，理由是「有更常用的工具覆盖」或「意图词几乎必然出现」：
 *   inspect_sheet（profile_range + list_sheets 的 sheetMeta 已覆盖结构概览）、
 *   auto_fit / merge_cells（属美化，带格式词时命中）、
 *   find_cells / locate_extent / coerce_numbers / cleanup_backups（低频，各有规则）。
 * 不塞满的另一层原因：工具越多，模型挑错工具的概率越高。
 */
const INTENT_RULES = [
    { re: /口径|模板|台本|规范|统一定义|spec/i, names: ['spec'] },
    { re: /格式|样式|加粗|颜色|对齐|列宽|行高|边框|数字格式|美化|排版|合并|居中|跨列/, names: ['format_range', 'merge_cells', 'auto_fit', 'read_format'] },
    /*
     * 公式血缘与体检。
     *
     * 「我改这张表会不会把别的格子弄错」是排序/插行前唯一该问的问题，
     * 但用户不会说「血缘」。命中这几个词时把 trace_formula 带出来，
     * 顺带 lint_range —— 固定阈值、未锁区间正是同一类隐患。
     */
    { re: /依赖|引用|波及|影响(到|哪些)|血缘|错位|排序.*(会不会|影响)|插行|删行|会变吗/, names: ['trace_formula', 'lint_range'] },
    /*
     * 对账：用户不会说「勾稽」，原话通常是
     * 「汇总的人数跟各专业加起来对不上」「合计是不是少了一张表」。
     */
    { re: /对账|勾稽|对不上|加起来.*(对|一致|不等)|总数.*(对|一致)|汇总.*(对不上|不一致|差了|少)|差(额|了几个|多少)/, names: ['reconcile'] },
    /* 「改完了，再确认一遍」——四个检查一次跑完，省掉三轮往返 */
    { re: /复检|再检查|重新检查|改完.*(确认|检查)|最后.*(确认|核对)|过一遍|终检/, names: ['recheck'] },
    { re: /阈值|写死|硬编码|公式.*(问题|隐患|体检)|lint/i, names: ['lint_range', 'trace_formula'] },
    { re: /结论|文字|描述|声称|写的对不对|核对.*(数字|结论)/, names: ['verify_text_claims'] },
    { re: /填充|批量|序列|下拉|递增|编号|名次|rank|连续|一列序号/i, names: ['fill_formula', 'fill_series'] },
    { re: /固化|静态值|转成值|变成值|选择性粘贴|paste.?value/i, names: ['paste_values'] },
    { re: /查找|搜索|找到|在哪|定位/, names: ['find_cells', 'locate_extent'] },
    { re: /工作表|标签页|新建|建一张|加一张|重命名|改名|删表|sheet/i, names: ['list_sheets', 'manage_sheet'] },
    { re: /清空|擦除|删掉内容|覆盖|替换|重新写/, names: ['clear_range'] },
    { re: /重算|刷新|重新计算/, names: ['recalculate'] },
    { re: /公式|=sum|=if|=count|设公式|写公式|填公式/i, names: ['set_formula', 'fill_formula'] },
    { re: /排序|升序|降序|按.+排|arrange|sort/i, names: ['sort_range', 'paste_values', 'fill_series'] },
    { re: /写到哪|写到过|块清单|blocks|上次写/i, names: ['list_blocks', 'list_sheets'] },
    { re: /插(入|一|个)|删(除|掉|去)?(.*(行|列))|加一行|加一列|删一行|删一列|空一行|整行|整列/, names: ['insert_delete'] },
    { re: /复制|拷贝|搬到|移到|copy|搬移/, names: ['copy_range'] },
    { re: /冻结|锁定首行|固定表头|freeze/i, names: ['freeze_panes'] },
    { re: /概览|整体|全表|结构|长什么样|哪些列|有什么列|多少列|各列/, names: ['inspect_sheet', 'locate_extent'] },
    /*
     * 脏数据体检。
     *
     * 必须常驻：用户描述脏数据时未必带「重复/空格」这些词 ——
     * 实测原话是「表里可能有问题：学号重复的、GPA 存成文本的、姓名前后带空格的」，
     * 但更常见的说法是「帮我清洗一下」「这表有点脏」，一个关键词都不命中。
     * 常驻多花约 150 token，换掉的是「读 6 遍全表 + 4 次分组聚合」那 195 秒。
     */
    { re: /清洗|脏|脏数据|去重|重复|空格|文本型|异常|不一致|规范|整理|核对/, names: ['audit_range', 'coerce_numbers', 'replace_cells', 'remove_duplicates'] },
    { re: /统计|汇总|去重|多少|人数|个数|分布|平均|占比|count|distinct/i, names: ['profile_range', 'find_cells', 'remove_duplicates'] },
    /*
     * 计算器按需给，不进常驻。
     *
     * 它只在「要算一个数」时有用，而这场景几乎必然带着这些词；
     * 常驻则要多花一份 schema，而常驻预算本来就贴着上限。
     */
    { re: /算|计算|求和|总和|合计|加起来|平均|占比|百分比|多少|四舍五入|round|ratio|percent/i, names: ['calculate'] },
    { re: /排名|排位|排行|名次|榜单|top\s*\d|rank/i, names: ['sort_range', 'paste_values', 'fill_series', 'profile_range'] },
    { re: /替换|改成|改为|统一|查找|清除文本|replace/i, names: ['replace_cells', 'find_cells'] },
    { re: /筛选|过滤|filter|挑出|提取|另存|导出|单独.*表|只看|只显示|隐藏/i, names: ['set_filter', 'filter_to_sheet'] },
    { re: /文本型|转成数|数值化|字符串数字|类型不对/, names: ['coerce_numbers'] },
    /*
     * 备份相关：清理和还原经常一起被提到（「改错了」「退回去」「恢复原样」），
     * 所以同一条规则里都给 —— 只给 cleanup 的话，用户说「还原」拿到的是清理工具，
     * 模型只能看着 _备份_ 表却动不了它。
     */
    { re: /备份|清理|删除临时|_备份_|积压|还原|恢复|回退|撤回|撤销|undo|rollback/i, names: ['cleanup_backups', 'restore_backup'] }
]

/**
 * 按需裁剪工具定义：只保留与当前任务相关的工具，降低 token 占用。
 *
 * @param {string} hint 用户输入
 * @param {object} [opt]
 * @param {boolean} [opt.keepAll] 强制保留全部
 * @param {boolean} [opt.readOnly] Chat 只读模式：仅保留读取、统计、审计与查询类工具
 * @returns {Array} 工具 schema 数组
 */
export function selectTools(hint, opt = {}) {
    const readOnly = !!opt.readOnly
    const isChatSchema = (name) => READ_ONLY_TOOLS.has(name) || name === 'spec' || name === 'batch'

    if (opt.keepAll) {
        return readOnly ? TOOL_SCHEMAS.filter((t) => isChatSchema(t.function.name)) : TOOL_SCHEMAS
    }
    const h = String(hint || '').toLowerCase()
    if (!h) {
        return readOnly ? TOOL_SCHEMAS.filter((t) => isChatSchema(t.function.name)) : TOOL_SCHEMAS
    }

    const picked = new Set(ALWAYS_ON)
    if (readOnly) picked.add('calculate')
    for (const rule of INTENT_RULES) {
        if (rule.re.test(h)) rule.names.forEach((n) => picked.add(n))
    }

    return TOOL_SCHEMAS.filter((t) => {
        const name = t.function.name
        if (!picked.has(name)) return false
        return !readOnly || isChatSchema(name)
    })
}
