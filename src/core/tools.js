/**
 * tools.js —— Agent 工具定义
 *
 * 每个工具对应 sheet.js 中的一个或多个操作。
 * 描述刻意保持精炼（一行说清用途 + 关键参数），因为 schema 常驻上下文。
 * 详细的写法与公式知识放在 skills.js 里按需加载，不占初始预算。
 */

import { evaluate } from './calc.js'
import { EXTRA_ARGS, normalizeExcelFormula, normalizeToolArgs } from './tool-normalize.js'
import {
    READ_ONLY_TOOLS, TOOL_SCHEMAS, TOOL_NAMES, selectTools
} from './tool-schemas.js'
import {
    parseBatchOps, createBatchRunner
} from './batch-tx.js'

export { READ_ONLY_TOOLS, TOOL_SCHEMAS, TOOL_NAMES, selectTools }


export { EXTRA_ARGS, normalizeExcelFormula, normalizeToolArgs }

/* ------------------------------------------------------------------ *
 * batch 事务
 * ------------------------------------------------------------------ */

/**
 * 判断一次工具调用是否为纯只读操作。
 *
 * `spec` 仅 list/get 只读；`batch` 需全部步骤均为只读才放行。
 */
export function isReadOnlyTool(name, args) {
    if (READ_ONLY_TOOLS.has(name)) return true
    if (name === 'manage_chart') {
        const act = String(args?.action || 'create').toLowerCase()
        return act === 'list' || act === 'inspect' || act === 'export'
    }
    if (name === 'manage_image') {
        const hasPath = Boolean(args?.path || args?.imagePath || args?.filePath || args?.url)
        const act = String(args?.action || (hasPath ? 'insert' : 'list')).toLowerCase()
        return act === 'list' || act === 'export_range'
    }
    if (name === 'word_bridge') {
        const act = String(args?.action || 'status').toLowerCase()
        return act === 'status' || act === 'context' || act === 'read' || act === 'search'
    }
    if (name === 'link_formulas') {
        return args?.dryRun === true
    }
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
    if (name === 'manage_chart' && String(a.action || '').toLowerCase() === 'delete') {
        return { destructive: true, reason: `删除图表「${a.name || a.index || '目标图表'}」` }
    }
    if (name === 'manage_image' && String(a.action || '').toLowerCase() === 'delete') {
        return {
            destructive: true,
            reason: a.all ? '清空工作表全部图片' : `删除图片「${a.name || a.index || '目标图片'}」`
        }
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

export function createToolRunner(sheetApi, opt = {}) {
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
        read_range({ address, book, formula, maxRows, verify, offset, visibleOnly, maxCells, maxChars, where }) {
            const out = sheetApi.read(withBook(address, book), {
                formula: !!formula, maxRows, verify: !!verify,
                offset, visibleOnly, maxCells, maxChars, where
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
        set_formula({ address, book, formula }) {
            return sheetApi.write(withBook(address, book), formula, { formula: true })
        },
        fill_formula({ address, book, template, anchor }) {
            return sheetApi.fillFormula(withBook(address, book), template, { anchor: !!anchor })
        },
        fill_series({ address, book, start, step, direction }) {
            return sheetApi.fillSeries(withBook(address, book), { start, step, direction })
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
        filter_to_sheet({
            source, sources, sourceSheets, addresses, book, filter, where, target, targetBook,
            splitBy, dedupeBy, sourceColumn, columns, header, createSheet, backup,
            autoStyle, sortGroups, maxSheets, blankLabel, address,
            linkMode, headroomRows, fallbackStatic
        }) {
            const rawList = Array.isArray(sources) && sources.length
                ? sources
                : (Array.isArray(sourceSheets) && sourceSheets.length
                    ? sourceSheets
                    : (Array.isArray(addresses) && addresses.length ? addresses : null))
            const normSources = rawList ? rawList.map((s) => withBook(s, book)) : undefined
            const normSingle = !normSources ? withBook(source || address, book) : undefined
            return sheetApi.filterToSheet(normSingle, {
                sources: normSources,
                filter: filter ?? where,
                target,
                targetBook,
                splitBy,
                dedupeBy,
                sourceColumn,
                columns,
                header,
                createSheet: createSheet !== false,
                backup: backup === false ? false : undefined,
                autoStyle,
                sortGroups,
                maxSheets,
                blankLabel,
                linkMode,
                headroomRows,
                fallbackStatic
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
        inspect_sheet({ address, book, maxRows, header }) {
            return sheetApi.sheetSnapshot(withBook(address, book), { maxRows, header })
        },
        profile_range({ address, book, addresses, topN, header, exclude, groupBy, aggs, sortBy, sortDir, asTable, pivot, where, skipEmpty }) {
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
            if (groupBy || (Array.isArray(aggs) && aggs.length) || where) {
                return sheetApi.groupSummary(withBooks(targets, book) || withBook(address, book), {
                    groupBy, aggs, sortBy, sortDir, topN, header, exclude, where, skipEmpty,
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
        coerce_numbers({ address, book, backup }) {
            return sheetApi.coerceNumbers(withBook(address, book), { backup: backup === false ? false : undefined })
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
        restore_backup({ backup, sheet, to, book, restoreMode }) {
            return sheetApi.restoreBackup({
                backup, sheet, to, restoreMode,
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
        verify_text_claims({ address, text, book, checks, tolerance }) {
            return sheetApi.verifyTextClaims(address, { text, book, checks, tolerance })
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
        find_cells({ address, book, what, max }) {
            return sheetApi.find(withBook(address, book), what, { max })
        },
        locate_extent({ address, book }) {
            const addr = withBook(address, book)
            return {
                lastRow: sheetApi.lastRow(addr).row,
                lastColumn: sheetApi.lastColumn(addr).column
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
        calculate({ expression, expressions, expr, items }) {
            const list = Array.isArray(expressions)
                ? expressions
                : (Array.isArray(expression) ? expression : (Array.isArray(items) ? items : null))
            if (list) {
                if (!list.length) {
                    const err = new Error('[EARGS] calculate 的 expressions 不能为空数组')
                    err.code = 'EARGS'
                    err.retryable = false
                    throw err
                }
                if (list.length > 50) {
                    const err = new Error(`[EARGS] calculate 单次最多批量算 50 条（收到 ${list.length} 条），请分批`)
                    err.code = 'EARGS'
                    err.retryable = false
                    throw err
                }
                const results = list.map((item, idx) => {
                    const raw = (item && typeof item === 'object') ? (item.expression ?? item.expr ?? '') : item
                    const label = (item && typeof item === 'object' && item.label) ? String(item.label) : undefined
                    try {
                        const r = evaluate(String(raw ?? ''))
                        return { index: idx + 1, ...(label ? { label } : {}), ...r }
                    } catch (e) {
                        return { index: idx + 1, ...(label ? { label } : {}), expression: String(raw ?? ''), error: String(e?.message || e) }
                    }
                })
                const failed = results.filter((r) => r.error).length
                return {
                    batch: true,
                    count: results.length,
                    ok: results.length - failed,
                    failed,
                    results
                }
            }
            return evaluate(expression ?? expr)
        },
        manage_chart(args) {
            return sheetApi.manageChart(args || {})
        },
        manage_image(args) {
            return sheetApi.manageImage(args || {})
        },
        create_pivot({ address, book, rows, columns, values, filters, filterValues, target, name, mode }) {
            return sheetApi.createPivot(address, {
                book, rows, columns, values, filters, filterValues, target, name, mode
            })
        },
        link_formulas(args) {
            return sheetApi.linkFormulas(args || {})
        },
        async word_bridge(args = {}) {
            const action = String(args.action || 'status').toLowerCase()
            const baseRaw = (typeof opt.getServiceBase === 'function' ? opt.getServiceBase() : opt.serviceBase) ||
                globalThis.__SHEET_AGENT_HTTP ||
                (typeof location !== 'undefined' && /^https?:/i.test(location.origin || '') ? location.origin : 'http://127.0.0.1:8787')
            const base = String(baseRaw).replace(/\/+$/, '')
            const tok = String((typeof opt.getToken === 'function' ? opt.getToken() : opt.token) || globalThis.__SHEET_AGENT_TOKEN || '')
            const headers = { 'Content-Type': 'application/json' }
            if (tok) headers.Authorization = `Bearer ${tok}`

            const callWord = async (method, path, body, timeoutMs = 30000) => {
                if (typeof fetch !== 'function') throw new Error('当前环境不支持 fetch，无法连接本地 Word 桥接服务')
                const ctrl = typeof AbortController === 'function' ? new AbortController() : null
                const timer = ctrl ? setTimeout(() => ctrl.abort(), timeoutMs) : null
                let res
                try {
                    res = await fetch(`${base}${path}`, {
                        method,
                        headers,
                        ...(body ? { body: JSON.stringify(body) } : {}),
                        ...(ctrl ? { signal: ctrl.signal } : {})
                    })
                } finally {
                    if (timer) clearTimeout(timer)
                }
                const data = await res.json().catch(() => ({}))
                if (!res.ok || (data && data.ok === false)) {
                    const rawMsg = (data && data.error) || `HTTP ${res.status}`
                    const noWordHost = /没有已连接的 WPS 加载项/.test(rawMsg)
                    const hint = noWordHost ? '请在 WPS 文字中打开文档并连接「文档 Agent」面板后再重试。' : ''
                    const err = new Error(hint ? `${rawMsg}\n→ ${hint}` : rawMsg)
                    if (noWordHost) {
                        err.code = 'ENOWORD_HOST'
                        err.hint = hint
                        err.retryable = false
                    }
                    throw err
                }
                return data && data.result !== undefined ? data.result : data
            }

            if (action === 'status') return callWord('GET', '/api/word/info')
            if (action === 'context') return callWord('GET', '/api/word/context')
            if (action === 'read') {
                return callWord('POST', '/api/word/read', {
                    ...(args.startPara !== undefined ? { startPara: args.startPara } : {}),
                    ...(args.endPara !== undefined ? { endPara: args.endPara } : {}),
                    ...(args.maxRows !== undefined ? { maxChars: Math.min(20000, Math.max(500, args.maxRows * 120)) } : {})
                })
            }
            if (action === 'search') {
                if (!args.query) {
                    const err = new Error('[EARGS] word_bridge(search) 必须指定 query')
                    err.code = 'EARGS'
                    throw err
                }
                return callWord('POST', '/api/word/search', { query: args.query })
            }
            if (action === 'push_table') {
                const maxRows = Math.min(80, Math.max(1, Number(args.maxRows) || 60))
                const readOut = sheetApi.read(withBook(args.address, args.book), { maxRows })
                const vals = Array.isArray(readOut?.values) ? readOut.values : []
                if (!vals.length || !Array.isArray(vals[0]) || !vals[0].length) {
                    const err = new Error('[ENOENT] 源表格区域为空，无法推送到 Word')
                    err.code = 'ENOENT'
                    throw err
                }
                const data = vals.map((row) => (Array.isArray(row) ? row : [row]).map((c) => (c === null || c === undefined ? '' : String(c))))
                const wordRes = await callWord('POST', '/api/word/table', {
                    data,
                    ...(args.caption ? { caption: args.caption } : {}),
                    stylePreset: args.style || 'three_line',
                    position: args.position || 'end',
                    ...(args.paraIndex !== undefined ? { paraIndex: args.paraIndex } : {}),
                    ...(args.match ? { match: args.match } : {})
                })
                return {
                    pushed: true,
                    sourceSheet: readOut?.sheet || '',
                    sourceAddress: readOut?.address || args.address || '',
                    rows: data.length,
                    cols: Math.max(...data.map((r) => r.length)),
                    wordTable: wordRes
                }
            }
            if (action === 'push_text') {
                if (!args.text) {
                    const err = new Error('[EARGS] word_bridge(push_text) 必须指定 text')
                    err.code = 'EARGS'
                    throw err
                }
                const path = args.level ? '/api/word/heading' : '/api/word/insert'
                return callWord('POST', path, {
                    text: args.text,
                    ...(args.level ? { level: args.level } : {}),
                    position: args.position || 'end',
                    ...(args.paraIndex !== undefined ? { paraIndex: args.paraIndex } : {}),
                    ...(args.match ? { match: args.match } : {})
                })
            }
            const err = new Error(`[EARGS] word_bridge 不支持的 action="${args.action}"`)
            err.code = 'EARGS'
            throw err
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
            const err = new Error(`[ETOOL] 未知工具：${name}。可用工具：${Object.keys(ops).join('、')}`)
            err.code = 'ETOOL'
            err.retryable = false
            throw err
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
        const normArgs = normalizeToolArgs(name, args)
        assertKnownArgs(name, normArgs)
        const out = fn(normArgs || {})
        return (out && typeof out.then === 'function') ? out : out
    }

    const runBatch = createBatchRunner({ sheetApi, runOne, isReadOnlyTool, withBook })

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
