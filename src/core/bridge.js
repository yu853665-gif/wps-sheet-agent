/**
 * bridge.js —— 加载项侧桥接客户端
 *
 * 在加载项（运行于 WPS 进程内）建立到本地 API 服务的 WebSocket 连接，
 * 使外部 HTTP 调用能够操作当前打开的表格。
 */

import sheetApi from './sheet.js'
import { createToolRunner } from './tools.js'

/** 默认服务端地址（file:// 场景下的回落值）。 */
export const DEFAULT_SERVER = 'ws://127.0.0.1:8787/bridge'

/**
 * 解析桥接地址。
 *
 * 加载项与 API 服务同源部署时，直接用当前页面来源最稳妥：
 * 既避免硬编码端口，也天然绕过同源限制。
 *
 * @param {string} [override] 手动指定的地址
 * @returns {string} WebSocket 地址
 */
export function resolveBridgeUrl(override) {
    if (override) return override
    // http/https 页面 -> 同源 ws/wss
    if (typeof location !== 'undefined' && location.origin &&
        location.origin !== 'null' && location.origin.startsWith('http')) {
        return location.origin.replace(/^http/, 'ws') + '/bridge'
    }
    // file:// 场景（离线加载项）回落到默认地址
    return DEFAULT_SERVER
}

/** 桥接客户端。 */
export class BridgeClient {
    /**
     * @param {object} opt
     * @param {string} [opt.url] 服务端 WebSocket 地址
     * @param {string} [opt.token] 鉴权 token
     */
    constructor(opt = {}) {
        // 未显式指定时按当前页面来源推断，同源部署可免配置
        this.url = resolveBridgeUrl(opt.url)
        this.token = opt.token || ''
        this.appType = opt.appType === 'wps' ? 'wps' : 'et'
        this.wordApi = opt.wordApi || null
        this.ws = null
        this.connected = false
        this.retry = 0
        this.retryTimer = null
        this.handlers = new Map()
        this.onStatusChange = opt.onStatusChange || (() => {})
    }

    /** 建立连接（带自动重连）。 */
    connect() {
        if (this.ws && (this.ws.readyState === 0 || this.ws.readyState === 1)) return

        let url = this.url
        const qs = []
        const tok = this.token || (typeof window !== 'undefined' ? window.__WPS_AGENT_TOKEN__ : '') || ''
        if (tok) qs.push(`token=${encodeURIComponent(tok)}`)
        if (this.appType) qs.push(`appType=${encodeURIComponent(this.appType)}`)
        if (qs.length) {
            const sep = url.includes('?') ? '&' : '?'
            url = `${url}${sep}${qs.join('&')}`
        }
        /*
         * 把 HTTP 基地址交给 blocks.js：localStorage 在 WPS 的 CEF 里可能
         * 一次 reload 就空掉，块登记必须再落一份到服务端才不会「只剩 2 条」。
         * 由 ws://host:port/bridge 推出 http://host:port，不额外配置。
         */
        try {
            globalThis.__SHEET_AGENT_HTTP = url.replace(/^ws/, 'http').replace(/\/bridge.*$/, '')
            globalThis.__SHEET_AGENT_TOKEN = tok
        } catch { /* 非浏览器环境忽略 */ }

        try {
            this.ws = new WebSocket(url)
        } catch (e) {
            this.scheduleReconnect()
            return
        }

        this.ws.onopen = () => {
            this.connected = true
            this.retry = 0
            this.onStatusChange({ connected: true })
            this.sendHello()
        }

        this.ws.onmessage = (ev) => {
            let msg
            try {
                msg = JSON.parse(ev.data)
            } catch {
                return
            }
            if (!msg || !msg.op) return
            const handler = this.handlers.get(msg.op)
            if (!handler) {
                this.reply(msg.id, null, `未支持的操作：${msg.op}`)
                return
            }
            try {
                const result = handler(msg.params || {})
                /*
                 * 处理函数可能返回 Promise（例如 list_blocks 要合并服务端落盘的登记）。
                 * 直接 reply 一个 Promise 会被 JSON.stringify 成 `{}` ——
                 * 表现成「清单是空的」，比报错更难查。
                 */
                if (result && typeof result.then === 'function') {
                    result.then((r) => this.reply(msg.id, r)).catch((err) => this.reply(msg.id, null, String(err?.message || err)))
                } else {
                    this.reply(msg.id, result)
                }
            } catch (err) {
                this.reply(msg.id, null, String(err?.message || err))
            }
        }

        this.ws.onclose = () => {
            this.connected = false
            this.onStatusChange({ connected: false })
            this.scheduleReconnect()
        }

        this.ws.onerror = () => {
            // onclose 会紧随其后，这里不重复处理
        }
    }

    /** 断开连接。 */
    disconnect() {
        if (this.retryTimer) clearTimeout(this.retryTimer)
        this.retryTimer = null
        if (this.ws) {
            this.ws.onclose = null
            try { this.ws.close() } catch { /* ignore */ }
        }
        this.ws = null
        this.connected = false
    }

    /** 断线重连退避。 */
    scheduleReconnect() {
        if (this.retryTimer) return
        const delay = Math.min(1000 * Math.pow(1.6, this.retry++), 15000)
        this.retryTimer = setTimeout(() => {
            this.retryTimer = null
            this.connect()
        }, delay)
    }

    /** 上报当前文档状态。 */
    sendHello() {
        try {
            if (this.appType === 'wps' && this.wordApi) {
                const info = this.wordApi.docInfo({ fast: true })
                this.send({ type: 'hello', appType: 'wps', document: info.name, paragraphs: info.paragraphs })
                return
            }
            const info = sheetApi.workbookInfo()
            this.send({ type: 'hello', appType: 'et', document: info.name, sheets: info.sheets })
        } catch {
            this.send({ type: 'hello', appType: this.appType, document: null, sheets: [] })
        }
    }

    /** 发送原始消息。 */
    send(obj) {
        if (this.ws && this.ws.readyState === 1) {
            this.ws.send(JSON.stringify(obj))
        }
    }

    /** 回复一次调用。 */
    reply(id, result, error) {
        if (!id) return
        this.send(error ? { id, error } : { id, result })
    }

    /** 注册操作处理器。 */
    on(op, handler) {
        this.handlers.set(op, handler)
    }

    /** 注册全部表格操作。 */
    registerSheetOps() {
        this.on('read', (p) => sheetApi.read(sheetApi.attachBook(p.address, p.book), {
            formula: !!p.formula, maxRows: p.maxRows, verify: !!p.verify,
            offset: p.offset, visibleOnly: p.visibleOnly,
            ...(p.header !== undefined ? { header: p.header } : {}),
            ...(p.where ? { where: p.where } : {})
        }))
        this.on('write', (p) => {
            const broadcasting = Array.isArray(p.sheets) && p.sheets.length > 0
            return sheetApi.write(
                broadcasting ? p.address : sheetApi.attachBook(p.address, p.book),
                p.value,
                {
                    formula: !!p.formula, asText: !!p.asText, createSheet: !!p.createSheet,
                    book: p.book,
                    sheets: broadcasting ? p.sheets : undefined,
                    values: p.values && typeof p.values === 'object' && !Array.isArray(p.values) ? p.values : undefined,
                    verify: !!p.verify
                }
            )
        })
        this.on('set_formula', (p) => sheetApi.write(sheetApi.attachBook(p.address, p.book), p.formula, { formula: true }))
        this.on('fill_formula', (p) => sheetApi.fillFormula(sheetApi.attachBook(p.address, p.book), p.template, { anchor: p.anchor }))
        this.on('fill_series', (p) => sheetApi.fillSeries(p.address, { start: p.start, step: p.step, direction: p.direction }))
        this.on('paste_values', (p) => sheetApi.pasteValues(p.address, {
            to: p.to, createSheet: !!p.createSheet, backup: p.backup === false ? false : undefined
        }))
        this.on('clear', (p) => sheetApi.clear(p.address, { formats: !!p.formats }))
        this.on('replace', (p) => sheetApi.replace(p.address, p.what, p.to, {
            matchCase: !!p.matchCase, wholeCell: !!p.wholeCell
        }))
        this.on('dedupe', (p) => sheetApi.removeDuplicates(p.address, {
            columns: p.columns, header: p.header, backup: p.backup === false ? false : undefined
        }))
        this.on('filter', (p) => sheetApi.setFilter(p.address, p.on !== false, { field: p.field, criteria: p.criteria }))
        this.on('format', (p) => sheetApi.format(p.address, p.format || {}))
        this.on('merge', (p) => sheetApi.merge(p.address, p.on !== false))
        /* 读格式：只加了写没有读，harness 走 REST 时 read_format 直接不可用 */
        this.on('read_format', (p) => sheetApi.readFormat(p.address, { book: p.book }))
        this.on('list_sheets', () => sheetApi.workbookInfo())
        // 表结构文本（供外部 API 与 Agent 共用，口径完全一致）
        this.on('context', () => ({ text: sheetApi.context() }))
        this.on('manage_sheet', (p) => sheetApi.manageSheet(p.action || 'list', p.name, p.newName, {
            activate: !!p.activate,
            backup: p.backup === false ? false : undefined,
            confirm: p.confirm === true,
            ...(p.book ? { book: p.book } : {})
        }))
        this.on('manage_workbook', (p) => sheetApi.manageWorkbook(p.action || 'list', {
            name: p.name,
            save: p.save === true,
            allowActive: p.allowActive === true
        }))
        this.on('recalculate', (p) => sheetApi.recalculate(!!p.full))
        // 选区：preview=true 时才读内容（面板发送时用），只问地址时不要读值
        this.on('selection', (p) => (p.preview
            ? sheetApi.selectionSnapshot({ maxRows: p.maxRows })
            : sheetApi.selection()))
        this.on('inspect', (p) => sheetApi.sheetSnapshot(p.address, { maxRows: p.maxRows }))
        this.on('profile', (p) => sheetApi.profile(sheetApi.attachBook(p.address, p.book), { topN: p.topN, header: p.header, exclude: p.exclude }))
        this.on('audit_range', (p) => sheetApi.auditRange(
            (Array.isArray(p.addresses) && p.addresses.length ? p.addresses : p.address),
            { key: p.key, header: p.header, required: p.required, book: p.book }
        ))
        /* 多表一站式分析 + 已写块清单：REST 与面板工具共用一套实现 */
        this.on('analyze', (p) => sheetApi.analyzeSheets(p.sheets, {
            address: p.address, header: p.header, groupBy: p.groupBy, aggs: p.aggs,
            sortBy: p.sortBy, sortDir: p.sortDir, topN: p.topN, book: p.book,
            out: p.out, outSheet: p.outSheet, exclude: p.exclude, verify: p.verify, spec: p.spec
        }))
        this.on('blocks', (p) => sheetApi.listBlocksDurable({
            book: p.book, sheet: p.sheet, limit: p.limit, minutes: p.minutes
        }))
        /*
         * 分组聚合单独开一个 op。
         *
         * profile_range 在面板里是直接调本模块的 sheetApi.groupSummary，
         * 但走 REST 的调用方（harness.mjs、外部脚本）拿不到它 ——
         * 实测时模型 profile_range 直接收到「sheetApi.groupSummary is not a function」，
         * 只好退化成「读整表 + 手写 COUNTIF/AVERAGEIF」，5 次调用 30 秒才干完。
         * 把同一份实现挂到 op 上，两条路共用一套代码，不会算出两个答案。
         */
        this.on('group_summary', (p) => sheetApi.groupSummary(
            Array.isArray(p.addresses) && p.addresses.length
                ? p.addresses.map((ad) => sheetApi.attachBook(ad, p.book))
                : sheetApi.attachBook(p.address, p.book),
            {
                groupBy: p.groupBy, aggs: p.aggs, sortBy: p.sortBy, sortDir: p.sortDir, topN: p.topN,
                header: p.header, exclude: p.exclude, where: p.where, asTable: p.asTable !== false
            }
        ))
        this.on('coerce_numbers', (p) => sheetApi.coerceNumbers(p.address, { backup: p.backup === false ? false : undefined }))
        this.on('cleanup_backups', (p) => sheetApi.cleanupBackups({ keep: p.keep, dryRun: p.dryRun, sheet: p.sheet }))
        this.on('find', (p) => sheetApi.find(p.address, p.what, { max: p.max }))
        this.on('locate_extent', (p) => ({
            lastRow: sheetApi.lastRow(p.address || 'A1').row,
            lastColumn: sheetApi.lastColumn(p.address || 'A1').column
        }))
        this.on('sort', (p) => sheetApi.sortRange(p.address, {
            column: p.column, keys: p.keys, order: p.order, header: p.header, native: !!p.native,
            backup: p.backup === false ? false : undefined
        }))
        this.on('shift', (p) => sheetApi.shiftRows(p.address, {
            action: p.action, axis: p.axis, count: p.count,
            backup: p.backup === false ? false : undefined
        }))
        this.on('filter_to_sheet', (p) => {
            const isMulti = Array.isArray(p.sources) && p.sources.length > 0
            const srcArg = isMulti
                ? p.sources.map((s) => sheetApi.attachBook(s, p.book))
                : sheetApi.attachBook(p.source || p.address, p.book)
            return sheetApi.filterToSheet(srcArg, {
                ...(isMulti ? { sources: srcArg } : {}),
                filter: p.filter, where: p.where, target: p.target, targetBook: p.targetBook, columns: p.columns,
                header: p.header, createSheet: p.createSheet !== false,
                backup: p.backup === false ? false : undefined,
                ...(p.dedupeBy ? { dedupeBy: p.dedupeBy } : {}),
                ...(p.sourceColumn ? { sourceColumn: p.sourceColumn } : {}),
                ...(p.splitBy ? { splitBy: p.splitBy } : {}),
                ...(p.linkMode ? { linkMode: p.linkMode } : {}),
                ...(p.overwrite !== undefined ? { overwrite: p.overwrite } : {}),
                ...(p.maxSheets !== undefined ? { maxSheets: p.maxSheets } : {}),
                ...(p.book ? { book: p.book } : {}),
                ...(p.style !== undefined ? { style: p.style } : {}),
                ...(p.autoStyle !== undefined ? { autoStyle: p.autoStyle } : {}),
                ...(p.sortGroups !== undefined ? { sortGroups: p.sortGroups } : {}),
                ...(p.blankLabel !== undefined ? { blankLabel: p.blankLabel } : {}),
                ...(p.headroomRows !== undefined ? { headroomRows: p.headroomRows } : {}),
                ...(p.fallbackStatic !== undefined ? { fallbackStatic: p.fallbackStatic } : {})
            })
        })
        this.on('batch_tx', (p) => createToolRunner(sheetApi).batch(p || {}))
        this.on('copy', (p) => sheetApi.copyRange(p.from, p.to, {
            onlyValues: !!p.onlyValues, createSheet: !!p.createSheet
        }))
        this.on('autofit', (p) => sheetApi.autoFit(p.address, { axis: p.axis }))
        this.on('freeze', (p) => sheetApi.freezePanes(p.target || 'row', p.sheet))
        this.on('manage_chart', (p) => sheetApi.manageChart(p))
        this.on('manage_image', (p) => sheetApi.manageImage(p))
        this.on('create_pivot', (p) => sheetApi.createPivot(p.address, p))
        this.on('link_formulas', (p) => sheetApi.linkFormulas(p || {}))

        // 诊断：真机上「为什么慢 / 为什么弹框」只能靠在这里量，
        // 服务端日志看不到 WPS 对象模型的能力差异。
        this.on('probe', () => probe())

        // 重新载入面板页面。
        // 加载项里的模块是从本地服务按需拉取的 ES 模块，改完代码要刷新才生效；
        // 没有这个开关就只能手动关掉任务窗格再打开。
        this.on('reload', () => {
            setTimeout(() => {
                try { location.reload() } catch { /* ignore */ }
            }, 120)
            return { reloading: true }
        })
    }

    /** 注册全部 WPS 文字（Word）操作。 */
    registerWordOps(wordApi) {
        this.wordApi = wordApi
        this.appType = 'wps'
        this.on('word_info', () => wordApi.docInfo())
        this.on('word_context', () => ({ context: wordApi.context() }))
        this.on('word_selection', () => wordApi.selectionSnapshot())
        this.on('word_read', (p) => wordApi.readDoc(p))
        this.on('word_read_range', (p) => wordApi.readRange(p))
        this.on('word_search', (p) => wordApi.searchDoc(p))
        this.on('word_find_positions', (p) => wordApi.findPositions(p))
        this.on('word_manage_doc', (p) => wordApi.manageDoc(p))
        this.on('word_insert', (p) => wordApi.insertText(p))
        this.on('word_replace_para', (p) => wordApi.replaceParagraph(p))
        this.on('word_replace_range', (p) => wordApi.replaceRange(p))
        this.on('word_replace', (p) => wordApi.replaceDocText(p))
        this.on('word_delete_para', (p) => wordApi.deleteParagraphs(p))
        this.on('word_heading', (p) => wordApi.insertHeading(p))
        this.on('word_smart_fill', (p) => wordApi.smartFillField(p))
        this.on('word_lists', (p) => wordApi.manageLists(p))
        this.on('word_table_read', (p) => wordApi.readWordTable(p))
        this.on('word_table_insert', (p) => wordApi.insertWordTable(p))
        this.on('word_table_manage', (p) => wordApi.manageWordTable(p))
        this.on('word_bookmarks', (p) => wordApi.manageBookmarks(p))
        this.on('word_image', (p) => wordApi.insertImage(p))
        this.on('word_hyperlinks', (p) => wordApi.manageHyperlinks(p))
        this.on('word_notes', (p) => wordApi.manageNotes(p))
        this.on('word_captions', (p) => wordApi.manageCaptions(p))
        this.on('word_format', (p) => wordApi.formatParagraphs(p))
        this.on('word_format_text', (p) => wordApi.formatTextRange(p))
        this.on('word_copy_format', (p) => wordApi.copyFormat(p))
        this.on('word_preset', (p) => wordApi.applyDocPreset(p))
        this.on('word_thesis', (p) => wordApi.formatThesis(p))
        this.on('word_thesis_analyze', () => wordApi.analyzeThesisStructure())
        this.on('word_page_setup', (p) => wordApi.setPageSetup(p))
        this.on('word_header_footer', (p) => wordApi.manageHeaderFooter(p))
        this.on('word_section_outline', () => wordApi.getSectionOutline())
        this.on('word_break', (p) => wordApi.insertBreak(p))
        this.on('word_toc', (p) => wordApi.insertToc(p))
        this.on('word_update_fields', () => wordApi.updateFields())
        this.on('word_proofread', (p) => wordApi.proofreadDoc(p))
        this.on('word_track_changes', (p) => wordApi.trackChanges(p))
        this.on('word_comments', (p) => wordApi.manageComments(p))
        this.on('word_undo', (p) => wordApi.undoDoc(p))
        this.on('word_undo_list', () => wordApi.listUndo())
        this.on('word_audit', () => wordApi.auditDoc())
        this.on('reload', () => {
            setTimeout(() => {
                try { location.reload() } catch { /* ignore */ }
            }, 120)
            return { reloading: true }
        })
    }
}

/** 采集运行环境与关键 API 的能力/耗时，用于定位真机问题。 */
function probe() {
    const out = { at: new Date().toISOString(), ok: true }

    try {
        out.href = typeof location !== 'undefined' ? location.href : ''
        out.ua = typeof navigator !== 'undefined' ? navigator.userAgent : ''
    } catch { /* ignore */ }

    let ws = null
    try {
        const A = sheetApi.app()
        ws = sheetApi.sheet()

        // ① DisplayAlerts 是否可写（决定删除工作表会不会弹框卡住线程）
        const da = { exists: false, value: null, writable: false, readBack: null }
        try {
            da.value = A.DisplayAlerts
            da.exists = true
        } catch { da.exists = false }
        try {
            const old = A.DisplayAlerts
            A.DisplayAlerts = false
            da.readBack = A.DisplayAlerts
            da.writable = A.DisplayAlerts === false
            A.DisplayAlerts = old
        } catch (e) { da.error = String(e?.message || e) }
        out.displayAlerts = da

        // ② 整列语法到底慢在哪一步
        const t = (fn) => {
            const s = Date.now()
            let v
            try { v = fn() } catch (e) { v = `ERR:${e?.message || e}` }
            return { ms: Date.now() - s, value: v }
        }
        out.timing = {
            rangeWholeCol: t(() => ws.Range('A:A').Rows.Count),
            rangeExplicit: t(() => ws.Range(`A1:A${MAX_ROWS}`).Rows.Count),
            usedRange: t(() => String(ws.UsedRange.Address ? ws.UsedRange.Address() : ws.UsedRange)),
            lastCell: t(() => {
                const c = ws.Cells.SpecialCells(11)
                return c ? String(c.Address()) : null
            }),
            workbookName: t(() => String(sheetApi.workbook().Name))
        }

        // ②b 计算模式 / 屏幕刷新能否临时关掉（决定批量写公式快不快）
        const probeSwitch = (get, set, values) => {
            const r = { exists: false, writable: false }
            try { r.value = get(); r.exists = true } catch { return r }
            for (const v of values) {
                try {
                    set(v)
                    if (get() === v) { r.writable = true; r.accepted = v }
                    set(r.value)
                } catch (e) { r.error = String(e?.message || e) }
                if (r.writable) break
            }
            try { set(r.value) } catch { /* ignore */ }
            return r
        }
        out.writeSwitches = {
            // xlCalculationManual = -4135, xlCalculationAutomatic = -4105
            calculation: probeSwitch(() => A.Calculation, (v) => { A.Calculation = v }, [-4135, -4105]),
            screenUpdating: probeSwitch(() => A.ScreenUpdating, (v) => { A.ScreenUpdating = v }, [false, true]),
            enableEvents: probeSwitch(() => A.EnableEvents, (v) => { A.EnableEvents = v }, [false, true])
        }

        // ③ 对象能力探测
        const wb = sheetApi.workbook()
        out.caps = {
            sheets: wb ? wb.Sheets.Count : 0,
            active: wb ? String(wb.ActiveSheet.Name) : '',
            hasActiveWindow: !!(sheetApi.app().ActiveWindow),
            sheetActivate: typeof ws.Activate === 'function',
            cellsClear: typeof ws.Cells?.Clear === 'function',
            displayAlertsType: typeof sheetApi.app().DisplayAlerts
        }
    } catch (e) {
        out.ok = false
        out.error = String(e?.message || e)
    }

    return out
}

const MAX_ROWS = 1048576
