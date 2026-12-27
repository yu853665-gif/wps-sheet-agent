/**
 * word-tools.js —— WPS 文字（Word）Agent 工具执行器与选项装配
 *
 * Schema/提示词/技能已拆至 word-tool-schemas.js，本模块保持 100% 导出兼容。
 */
import { extractBatchRawOps } from './batch-tx.js'
import { assertKnownArgsFromSchemas } from './common.js'
import {
    WORD_BASE_SYSTEM_PROMPT, WORD_CHAT_MODE_PROMPT,
    WORD_PURE_READ_TOOLS, WORD_READ_ONLY_TOOLS,
    WORD_TOOL_SCHEMAS, WORD_TOOL_NAMES,
    isWordReadOnlyTool, isWordMutatingCall, isWordDestructiveCall,
    selectWordTools, WORD_SKILLS, matchWordSkills, renderWordSkills, buildWordSelectionBlock,
    unwrapBatchOperations
} from './word-tool-schemas.js'

export {
    WORD_BASE_SYSTEM_PROMPT, WORD_CHAT_MODE_PROMPT,
    WORD_PURE_READ_TOOLS, WORD_READ_ONLY_TOOLS,
    WORD_TOOL_SCHEMAS, WORD_TOOL_NAMES,
    isWordReadOnlyTool, isWordMutatingCall, isWordDestructiveCall,
    selectWordTools, WORD_SKILLS, matchWordSkills, renderWordSkills, buildWordSelectionBlock
}

const isCountChangingStep = (tn, args = {}) => {
    const a = args && typeof args === 'object' ? args : {}
    if (tn === 'delete_paragraphs') return a.dryRun !== true
    if (tn === 'insert_text' || tn === 'insert_heading' || tn === 'insert_word_table' || tn === 'insert_image' || tn === 'insert_break') return true
    if (tn === 'insert_toc') {
        const act = String(a.action || 'insert').toLowerCase()
        return act === 'insert' || act === 'delete' || act === 'remove' || act === 'update_fields' || act === 'update'
    }
    if (tn === 'manage_captions') {
        const act = String(a.action || 'list').toLowerCase()
        return act === 'add' || act === 'insert'
    }
    if (tn === 'undo_doc') {
        return String(a.action || 'undo').toLowerCase() !== 'list'
    }
    return false
}
const hasNumericParaRef = (a = {}) => {
    if (a.match || a.section) return false
    if (a.paraIndex !== undefined || a.index !== undefined || a.startPara !== undefined || a.endPara !== undefined ||
        a.fromPara !== undefined || a.start !== undefined || a.end !== undefined || a.startPos !== undefined || a.endPos !== undefined) return true
    if (Array.isArray(a.paragraphs) && a.paragraphs.some((x) => typeof x === 'number' || /^\d+$/.test(String(x)))) return true
    return false
}

export const WORD_EXTRA_ARGS = {
    replace_paragraph: ['paraIndex'],
    replace_range: ['startPos', 'endPos'],
    replace_doc_text: ['findText', 'replaceText', 'replaceAll'],
    smart_fill_field: ['fill_mode'],
    manage_lists: ['match', 'paraIndex'],
    format_paragraphs: ['paraIndex', 'index', 'widowControl'],
    format_text_range: ['startPara', 'endPara', 'match'],
    copy_format: ['match', 'paraIndex', 'paraRef'],
    set_page_setup: ['pageWidth', 'pageHeight', 'columnSpacing'],
    manage_header_footer: ['unlink', 'bold', 'showFirstPage'],
    insert_toc: ['useHyperlinks', 'trackFieldUpdates'],
    manage_doc: ['path', 'template'],
    insert_word_table: ['style', 'fontName', 'size', 'cellAlign', 'headerBold', 'headerBg', 'headerTextColor', 'zebraBg', 'borderColor'],
    manage_word_table: ['style', 'fontName', 'size', 'cellAlign', 'headerBold', 'headerTextColor', 'borderColor', 'maxRows'],
    manage_bookmarks: ['position'],
    insert_image: ['imagePath', 'filePath', 'url', 'linkToFile', 'saveWithDoc'],
    manage_hyperlinks: ['address', 'subAddress', 'textToDisplay', 'paraRef'],
    manage_notes: ['start', 'end', 'position', 'paraRef'],
    manage_captions: ['paraRef'],
    proofread_doc: ['paraIndex', 'startOffset']
}

const OMISSION_STUB_RE = /^\[[^\]]*此参数为省略标记[^\]]*\]$/
const WORD_ENUM_ALIASES = {
    'manage_lists.listType': ['ordered', 'none'],
    'format_paragraphs.listType': ['remove', 'ordered'],
    'manage_header_footer.pageNumberFormat': ['chinese_dash'],
    'manage_header_footer.numberStyle': ['letter_upper', 'letter_lower'],
    'insert_word_table.stylePreset': ['academic', '三线表'],
    'manage_word_table.stylePreset': ['academic', '三线表']
}

/**
 * Word 工具小模型参数容错归一化（在 assertKnownWordArgs 前执行，仅归并无歧义同义键与标量/字符串数字包装）。
 */
export function normalizeWordToolArgs(name, rawArgs) {
    if (!rawArgs || typeof rawArgs !== 'object' || Array.isArray(rawArgs)) return rawArgs
    const out = { ...rawArgs }

    const toNum = (k) => {
        if (typeof out[k] === 'string' && /^-?\d+(?:\.\d+)?$/.test(out[k].trim())) {
            out[k] = Number(out[k].trim())
        }
    }
    const moveKey = (from, to) => {
        if (out[to] === undefined && out[from] !== undefined) {
            out[to] = out[from]
            delete out[from]
        }
    }

    if (name === 'replace_paragraph') {
        moveKey('paraIndex', 'index')
        moveKey('content', 'text')
        moveKey('newText', 'text')
        toNum('index')
    } else if (name === 'insert_text') {
        moveKey('content', 'text')
        moveKey('index', 'paraIndex')
        moveKey('headingLevel', 'level')
        toNum('paraIndex'); toNum('level')
    } else if (name === 'insert_heading') {
        moveKey('title', 'text')
        moveKey('content', 'text')
        moveKey('index', 'paraIndex')
        moveKey('headingLevel', 'level')
        toNum('paraIndex'); toNum('level')
    } else if (name === 'replace_doc_text') {
        moveKey('oldText', 'find'); moveKey('search', 'find'); moveKey('findText', 'find')
        moveKey('newText', 'replace'); moveKey('replaceText', 'replace')
        moveKey('replaceAll', 'all')
    } else if (name === 'search_doc') {
        moveKey('keyword', 'query'); moveKey('find', 'query'); moveKey('text', 'query')
    } else if (name === 'find_positions') {
        moveKey('query', 'findText'); moveKey('find', 'findText'); moveKey('keyword', 'findText')
    } else if (name === 'delete_paragraphs') {
        if (out.paragraphs !== undefined && !Array.isArray(out.paragraphs)) out.paragraphs = [out.paragraphs]
        if (out.paragraphs === undefined && out.paraIndex !== undefined) { out.paragraphs = [out.paraIndex]; delete out.paraIndex }
        if (out.paragraphs === undefined && out.index !== undefined) { out.paragraphs = [out.index]; delete out.index }
        toNum('startPara'); toNum('endPara'); toNum('count')
    } else if (name === 'format_paragraphs') {
        if (out.paragraphs !== undefined && !Array.isArray(out.paragraphs)) out.paragraphs = [out.paragraphs]
        moveKey('fontSize', 'size')
        moveKey('level', 'headingLevel')
        moveKey('alignment', 'align')
        if (typeof out.align === 'string' && out.align.trim().toLowerCase() === 'middle') out.align = 'center'
        toNum('headingLevel'); toNum('size'); toNum('startPara'); toNum('endPara')
    } else if (name === 'format_text_range') {
        moveKey('fontSize', 'size')
        toNum('size'); toNum('paraIndex'); toNum('start'); toNum('end')
    } else if (name === 'insert_word_table') {
        moveKey('preset', 'stylePreset')
        if (out.data === undefined && Array.isArray(out.rows)) { out.data = out.rows; delete out.rows }
    } else if (name === 'manage_word_table') {
        moveKey('preset', 'stylePreset')
        moveKey('text', 'value'); moveKey('content', 'value')
        toNum('tableIndex'); toNum('row'); toNum('col')
    } else if (name === 'manage_comments') {
        moveKey('content', 'text'); moveKey('comment', 'text')
        if (String(out.action || '').toLowerCase() === 'add') moveKey('index', 'paraIndex')
        toNum('paraIndex'); toNum('index')
    } else if (name === 'set_page_setup') {
        moveKey('top', 'marginTop'); moveKey('bottom', 'marginBottom')
        moveKey('left', 'marginLeft'); moveKey('right', 'marginRight')
        toNum('marginTop'); toNum('marginBottom'); toNum('marginLeft'); toNum('marginRight'); toNum('columns')
    } else if (name === 'manage_header_footer') {
        moveKey('content', 'text')
        toNum('section'); toNum('size'); toNum('startNumber')
    } else if (name === 'undo_doc') {
        toNum('steps')
    } else if (name === 'read_doc') {
        toNum('startPara'); toNum('endPara'); toNum('maxChars')
    } else if (name === 'batch') {
        moveKey('steps', 'operations'); moveKey('ops', 'operations'); moveKey('calls', 'operations')
    }

    return out
}

/**
 * 未知参数与非法枚举值直接报 EARGS（学习 Sheet Agent `tools.js` 的 assertKnownArgs）。
 * 以前传了 schema 里没有的参数或非法枚举（如 stylePreset:"foo" / align:"middle"）会被静默忽略并报“成功”。
 */
function assertKnownWordArgs(name, args) {
    assertKnownArgsFromSchemas(WORD_TOOL_SCHEMAS, WORD_EXTRA_ARGS, name, args, 'Word ')
    if (!args || typeof args !== 'object' || Array.isArray(args)) return
    const schema = WORD_TOOL_SCHEMAS.find((t) => t.function.name === name)
    if (!schema) return
    const props = (schema.function.parameters && schema.function.parameters.properties) || {}
    for (const [k, v] of Object.entries(args)) {
        if (typeof v === 'string' && OMISSION_STUB_RE.test(v.trim())) {
            const err = new Error(
                `[EARGS] ${name} 的参数 ${k} 收到了历史压缩生成的「省略标记」占位文本，不能作为真实参数值执行。` +
                '\n→ 请勿照抄历史省略标记，重新给出完整的真实参数值。'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        const def = props[k]
        if (def && Array.isArray(def.enum) && def.enum.length && v !== undefined && v !== null && v !== '') {
            const norm = String(v).toLowerCase().trim()
            const aliases = WORD_ENUM_ALIASES[`${name}.${k}`] || []
            const okSet = new Set([...def.enum, ...aliases].map((x) => String(x).toLowerCase().trim()))
            if (!okSet.has(norm)) {
                const err = new Error(`[EARGS] ${name} 的参数 ${k}="${v}" 无效。\n→ 可选值：${def.enum.join('、')}`)
                err.code = 'EARGS'
                err.retryable = false
                throw err
            }
        }
    }
}

function replayOfWord(step, tool, args) {
    let text = ''
    try { text = JSON.stringify(args ?? {}) } catch { text = '' }
    if (text && text.length <= 1200) {
        return { step, tool, args, hint: '改这里出错的字段后重发本步即可' }
    }
    return {
        step, tool,
        argsSummary: { keys: Object.keys(args || {}), chars: text.length },
        hint: '参数过长未回显：沿用上一轮调用里的参数，只改出错字段后重发本步'
    }
}

function buildWordStateSummary(wordApi) {
    try {
        const info = wordApi && wordApi.docInfo ? wordApi.docInfo({ allowCache: true, fastIfLarge: true }) : null
        if (!info || !info.open) return null
        return {
            paragraphs: info.paragraphs,
            words: info.words,
            tocCount: info.tocCount,
            headingsCount: (info.headings && info.headings.length) || 0,
            tables: info.tables,
            tableChars: info.tableChars || 0,
            revisionsCount: info.revisionsCount || 0,
            commentsCount: info.commentsCount || 0
        }
    } catch { return null }
}

/** 构造 WPS 文字（Word）工具执行器。 */
export function createWordToolRunner(wordApi, opt = {}) {
    let docVersion = 0
    let readCursor = { version: -1, fp: '', coveredEnd: 0, total: 0 }
    const currentDocFp = () => {
        try {
            if (wordApi && typeof wordApi.docFingerprint === 'function' && typeof wordApi.activeDoc === 'function') {
                return wordApi.docFingerprint(wordApi.activeDoc())
            }
            const info = wordApi?.docInfo?.({ allowCache: true, fastIfLarge: true })
            return info ? `${info.name || ''}|${info.paragraphs || 0}|${info.totalChars || 0}` : ''
        } catch { return '' }
    }

    const snapState = () => buildWordStateSummary(wordApi)

    const resolveBase = () => (typeof opt.getServiceBase === 'function' ? opt.getServiceBase() : opt.serviceBase) ||
        (typeof location !== 'undefined' && /^https?:/i.test(location.origin || '') ? location.origin : 'http://127.0.0.1:8787')
    const resolveToken = () => String((typeof opt.getToken === 'function' ? opt.getToken() : opt.token) || '')

    async function pullSheetData(args = {}) {
        const action = String(args.action || 'context').toLowerCase()
        const base = String(resolveBase()).replace(/\/+$/, '')
        const headers = { 'Content-Type': 'application/json' }
        const tok = resolveToken()
        if (tok) headers.Authorization = `Bearer ${tok}`

        const callApi = async (method, path, body, timeoutMs = 30000) => {
            if (typeof fetch !== 'function') throw new Error('当前环境不支持 fetch，无法连接本地表格服务')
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
            } catch (e) {
                if (e && e.name === 'AbortError') {
                    const err = new Error(`跨应用读取 WPS 表格超时（${Math.round(timeoutMs / 1000)}s），请确认 WPS 表格未弹出阻塞对话框且数据范围合理。`)
                    err.code = 'ETIMEOUT'
                    throw err
                }
                throw e
            } finally {
                if (timer) clearTimeout(timer)
            }
            const data = await res.json().catch(() => ({}))
            if (!res.ok || (data && data.ok === false)) {
                const rawMsg = (data && data.error) || `HTTP ${res.status}`
                const noSheetHost = /没有已连接的 WPS 加载项/.test(rawMsg)
                const hint = noSheetHost ? '请在 WPS 表格里打开工作簿并连接「表格 Agent」面板后再重试。' : ''
                const err = new Error(hint ? `${rawMsg}\n→ ${hint}` : rawMsg)
                if (noSheetHost) {
                    err.code = 'ENOSHEET_HOST'
                    err.hint = hint
                    err.retryable = false
                }
                throw err
            }
            return data && data.result !== undefined ? data.result : data
        }

        if (action === 'context') return callApi('POST', '/api/context', {})
        if (action === 'sheets') return callApi('GET', '/api/sheets')
        if (action === 'read') {
            const hasWhere = Array.isArray(args.where) ? args.where.length > 0 : !!(args.where && typeof args.where === 'object')
            const res = await callApi('POST', '/api/read', { address: args.address || '', ...(args.book ? { book: args.book } : {}), maxRows: args.maxRows || 80, ...(args.header !== undefined ? { header: args.header } : {}), ...(hasWhere ? { where: args.where } : {}) }, 65000)
            if (hasWhere && !(res && (res.whereApplied === true || res.filtered === true))) {
                const err = new Error('[ESERVER_OUTDATED] where 过滤条件未被本地服务端执行（旧版 server.js 忽略了 where 参数，已拒绝返回未过滤数据）。\n→ 请重启本地服务（如 npm run daemon:stop; npm run daemon）并重载任务窗格后重试。')
                err.code = 'ESERVER_OUTDATED'
                err.retryable = false
                throw err
            }
            return res
        }
        if (action === 'profile') {
            const hasWhere = Array.isArray(args.where) ? args.where.length > 0 : !!(args.where && typeof args.where === 'object')
            if (args.groupBy || args.aggs || hasWhere) {
                const res = await callApi('POST', '/api/group-summary', { address: args.address || '', ...(args.book ? { book: args.book } : {}), groupBy: args.groupBy || '__ALL__', aggs: args.aggs, ...(args.header !== undefined ? { header: args.header } : {}), ...(hasWhere ? { where: args.where } : {}) }, 65000)
                if (hasWhere && !(res && res.whereApplied === true)) {
                    const err = new Error('[ESERVER_OUTDATED] where 过滤条件未被本地服务端执行（旧版 server.js 忽略了 where 参数，已拒绝返回未过滤数据）。\n→ 请重启本地服务（如 npm run daemon:stop; npm run daemon）并重载任务窗格后重试。')
                    err.code = 'ESERVER_OUTDATED'
                    err.retryable = false
                    throw err
                }
                return res
            }
            return callApi('POST', '/api/profile', { address: args.address || '', ...(args.book ? { book: args.book } : {}), ...(args.header !== undefined ? { header: args.header } : {}) }, 65000)
        }
        if (action === 'charts') {
            return callApi('POST', '/api/chart', { action: 'list', ...(args.address ? { sheet: args.address } : {}), ...(args.book ? { book: args.book } : {}) }, 30000)
        }
        if (action === 'export_chart') {
            const exported = await callApi('POST', '/api/chart', {
                action: 'export',
                ...(args.chartName ? { name: args.chartName } : {}),
                ...(args.chartIndex !== undefined ? { index: args.chartIndex } : {}),
                ...(args.outputPath ? { path: args.outputPath } : {}),
                ...(args.address ? { sheet: args.address } : {}),
                ...(args.book ? { book: args.book } : {})
            }, 30000)
            return {
                ...exported,
                hint: '图表导出后可调用 insert_image({ path }) 将图片插入 Word 文档。'
            }
        }
        if (action === 'insert_table') {
            const hasWhere = Array.isArray(args.where) ? args.where.length > 0 : !!(args.where && typeof args.where === 'object')
            const maxRows = Math.min(80, Math.max(1, Number(args.maxRows) || 60))
            let srcRes
            let grid = []
            if (args.groupBy || args.aggs) {
                srcRes = await callApi('POST', '/api/group-summary', {
                    address: args.address || '',
                    ...(args.book ? { book: args.book } : {}),
                    groupBy: args.groupBy || '__ALL__',
                    aggs: args.aggs,
                    ...(args.header !== undefined ? { header: args.header } : {}),
                    ...(hasWhere ? { where: args.where } : {}),
                    asTable: true
                }, 65000)
                if (Array.isArray(srcRes?.table) && srcRes.table.length) {
                    grid = srcRes.table.slice(0, maxRows)
                } else if (Array.isArray(srcRes?.rows) && srcRes.rows.length) {
                    const cols = Object.keys(srcRes.rows[0] || {})
                    if (cols.length) {
                        grid = [cols, ...srcRes.rows.slice(0, Math.max(1, maxRows - 1)).map((r) => cols.map((c) => (r[c] ?? '')))]
                    }
                }
            } else {
                srcRes = await callApi('POST', '/api/read', {
                    address: args.address || '',
                    ...(args.book ? { book: args.book } : {}),
                    maxRows,
                    ...(args.header !== undefined ? { header: args.header } : {}),
                    ...(hasWhere ? { where: args.where } : {})
                }, 65000)
                if (Array.isArray(srcRes?.values)) grid = srcRes.values
            }
            if (!grid.length || !Array.isArray(grid[0]) || !grid[0].length) {
                const err = new Error('[ENOENT] 未从 WPS 表格读取到可插入的二维数据（区域为空或表头缺失）')
                err.code = 'ENOENT'
                throw err
            }
            const data = grid.map((row) => (Array.isArray(row) ? row : [row]).map((c) => (c === null || c === undefined ? '' : String(c))))
            const tableRes = wordApi.insertWordTable({
                data,
                ...(args.caption ? { caption: args.caption } : {}),
                stylePreset: args.tableStyle || 'three_line',
                position: args.position || 'end',
                ...(args.paraIndex !== undefined ? { paraIndex: args.paraIndex } : {}),
                ...((args.match || args.paraRef) ? { match: args.match || args.paraRef } : {})
            })
            return {
                inserted: true,
                sourceSheet: srcRes?.sheet || '',
                sourceAddress: srcRes?.address || args.address || '',
                rows: data.length,
                cols: Math.max(...data.map((r) => r.length)),
                table: tableRes
            }
        }
        const err = new Error(`pull_sheet_data 不支持的 action="${args.action}"`)
        err.code = 'EARGS'
        throw err
    }

    async function fetchWordDiskCheckpoints(docName = '') {
        if (typeof fetch !== 'function') return null
        const explicitBase = typeof opt.getServiceBase === 'function' ? opt.getServiceBase() : opt.serviceBase
        const locBase = (typeof location !== 'undefined' && /^https?:/i.test(location.origin || '')) ? location.origin : ''
        const base = String(explicitBase || locBase || '').replace(/\/+$/, '')
        if (!base) return null
        const ctrl = typeof AbortController === 'function' ? new AbortController() : null
        const timer = ctrl ? setTimeout(() => ctrl.abort(), 2000) : null
        try {
            const qs = new URLSearchParams({ kind: 'word' })
            if (docName) qs.set('doc', docName)
            const headers = {}
            const tok = resolveToken()
            if (tok) headers.Authorization = `Bearer ${tok}`
            const res = await fetch(`${base}/api/checkpoints?${qs.toString()}`, {
                headers,
                ...(ctrl ? { signal: ctrl.signal } : {})
            })
            if (!res.ok) return null
            const data = await res.json().catch(() => null)
            const r = data && data.result !== undefined ? data.result : data
            const list = Array.isArray(r?.checkpoints) ? r.checkpoints : []
            return list
        } catch {
            return null
        } finally {
            if (timer) clearTimeout(timer)
        }
    }

    async function restoreWordDiskCheckpoint(a = {}) {
        const id = String(a.checkpointId || '').trim()
        if (!id) {
            const err = new Error('[EARGS] restore_checkpoint 必须指定 checkpointId（先调 undo_doc({ action:"list" }) 查看 diskCheckpoints）')
            err.code = 'EARGS'
            throw err
        }
        if (typeof fetch !== 'function') throw new Error('当前环境不支持 fetch，无法读取持久化存档')
        const base = String(resolveBase()).replace(/\/+$/, '')
        const headers = {}
        const tok = resolveToken()
        if (tok) headers.Authorization = `Bearer ${tok}`
        const ctrl = typeof AbortController === 'function' ? new AbortController() : null
        const timer = ctrl ? setTimeout(() => ctrl.abort(), 5000) : null
        let res
        try {
            res = await fetch(`${base}/api/checkpoints?id=${encodeURIComponent(id)}`, {
                headers,
                ...(ctrl ? { signal: ctrl.signal } : {})
            })
        } finally {
            if (timer) clearTimeout(timer)
        }
        const body = await res.json().catch(() => ({}))
        if (!res.ok || body?.ok === false) {
            throw new Error(body?.error || `读取持久化存档失败（HTTP ${res.status}）`)
        }
        const cp = body && body.result !== undefined ? body.result : body
        if (!cp || cp.kind !== 'word' || !Array.isArray(cp.items)) {
            const err = new Error(`[EARGS] 存档「${id}」不是有效的 Word 文档快照`)
            err.code = 'EARGS'
            throw err
        }
        const curDoc = (() => {
            try { return String(wordApi.activeDoc?.()?.Name || wordApi.docInfo?.({ fast: true })?.name || '') } catch { return '' }
        })()
        if (!a.force && cp.doc && curDoc && cp.doc !== curDoc) {
            const err = new Error(`[EARGS] 存档「${id}」属于文档「${cp.doc}」，当前打开的是「${curDoc}」。如需强制恢复请传 force:true。`)
            err.code = 'EARGS'
            throw err
        }
        const restored = wordApi.restoreDocCheckpoint(cp)
        return {
            undone: true,
            source: 'disk_checkpoint',
            checkpointId: id,
            restoredLabel: cp.label || '文档存档',
            ...restored
        }
    }

    const ops = {
        read_doc: (a) => {
            const arg = a || {}
            const keepBudget = (src, dst) => {
                if (src && typeof src === 'object' && Number.isFinite(src._maxChars)) {
                    try { Object.defineProperty(dst, '_maxChars', { value: src._maxChars, enumerable: false, configurable: true }) } catch { /* ignore */ }
                }
                return dst
            }
            const curFp = currentDocFp()
            const isBareFullRead = !arg.force && !arg.includeAll && !arg.includeFormat && arg.startPara === undefined && arg.endPara === undefined && !arg.section && !arg.outlineOnly && !arg.includeOffsets
            if (isBareFullRead && readCursor.version === docVersion && readCursor.fp === curFp && readCursor.total > 0) {
                const info = (wordApi.docInfo && wordApi.docInfo({ allowCache: true, fastIfLarge: true })) || {}
                if (readCursor.coveredEnd < readCursor.total) {
                    const res = wordApi.readDoc({ ...arg, startPara: readCursor.coveredEnd + 1 })
                    readCursor.coveredEnd = Math.max(readCursor.coveredEnd, Number(res.endPara) || readCursor.coveredEnd)
                    return keepBudget(res, { ...res, docVersion, autoAdvancedFrom: 1, note: '前半部分已在本轮上下文中，已自动为您继续读取后续未读段落；如需重读请传 force: true。' })
                }
                return {
                    doc: info.name || '',
                    docVersion,
                    totalParagraphs: readCursor.total,
                    totalChars: info.totalChars || 0,
                    alreadyInContext: true,
                    omitted: true,
                    omittedParagraphs: readCursor.total,
                    omittedChars: info.totalChars || 0,
                    headingsCount: (info.headings && info.headings.length) || 0,
                    headings: info.headings || [],
                    sections: info.sections || [],
                    message: `已省略 ${readCursor.total} 段正文（文档未修改，全文已缓存于上文上下文）；如需重新取回正文请传 force: true 或指定具体 startPara/endPara。`
                }
            }
            const res = wordApi.readDoc(arg)
            const sameDocState = readCursor.version === docVersion && readCursor.fp === curFp
            const prevCovered = sameDocState ? readCursor.coveredEnd : 0
            if (!arg.section && !arg.outlineOnly && !arg.includeOffsets && !arg.includeFormat && (!arg.startPara || Number(arg.startPara) <= prevCovered + 1)) {
                readCursor = {
                    version: docVersion,
                    fp: curFp,
                    coveredEnd: Math.max(prevCovered, Number(res.endPara) || 0),
                    total: Number(res.totalParagraphs) || 0
                }
            }
            return keepBudget(res, {
                ...res,
                docVersion,
                ...(docVersion === 0 ? { docVersionNote: '内存态版本号，仅计当前面板会话内的写操作次数；重载面板后归 0。' } : {})
            })
        },
        read_range: (a) => wordApi.readRange(a || {}),
        search_doc: (a) => wordApi.searchDoc(a || {}),
        find_positions: (a) => wordApi.findPositions(a || {}),
        manage_doc: (a) => wordApi.manageDoc(a || {}),
        audit_doc: () => wordApi.auditDoc(),
        pull_sheet_data: (a) => pullSheetData(a || {}),
        insert_text: (a) => wordApi.insertText(a || {}),
        replace_paragraph: (a) => wordApi.replaceParagraph(a || {}),
        replace_range: (a) => wordApi.replaceRange(a || {}),
        replace_doc_text: (a) => wordApi.replaceDocText(a || {}),
        delete_paragraphs: (a) => wordApi.deleteParagraphs(a || {}),
        insert_heading: (a) => wordApi.insertHeading(a || {}),
        smart_fill_field: (a) => wordApi.smartFillField(a || {}),
        manage_lists: (a) => wordApi.manageLists(a || {}),
        format_paragraphs: (a) => wordApi.formatParagraphs(a || {}),
        format_text_range: (a) => wordApi.formatTextRange(a || {}),
        copy_format: (a) => wordApi.copyFormat(a || {}),
        apply_doc_preset: (a) => wordApi.applyDocPreset(a || {}),
        format_thesis: (a) => wordApi.formatThesis(a || {}),
        set_page_setup: (a) => wordApi.setPageSetup(a || {}),
        manage_header_footer: (a) => wordApi.manageHeaderFooter(a || {}),
        get_section_outline: () => wordApi.getSectionOutline(),
        insert_break: (a) => wordApi.insertBreak(a || {}),
        insert_toc: (a) => wordApi.insertToc(a || {}),
        read_word_table: (a) => wordApi.readWordTable(a || {}),
        insert_word_table: (a) => wordApi.insertWordTable(a || {}),
        manage_word_table: (a) => wordApi.manageWordTable(a || {}),
        manage_bookmarks: (a) => wordApi.manageBookmarks(a || {}),
        insert_image: (a) => wordApi.insertImage(a || {}),
        manage_hyperlinks: (a) => wordApi.manageHyperlinks(a || {}),
        manage_notes: (a) => wordApi.manageNotes(a || {}),
        manage_captions: (a) => wordApi.manageCaptions(a || {}),
        proofread_doc: (a) => wordApi.proofreadDoc(a || {}),
        track_changes: (a) => wordApi.trackChanges(a || {}),
        manage_comments: (a) => wordApi.manageComments(a || {}),
        undo_doc: async (a) => {
            const arg = a || {}
            const act = String(arg.action || (arg.checkpointId ? 'restore_checkpoint' : 'undo')).toLowerCase()
            if (act === 'restore_checkpoint') {
                return restoreWordDiskCheckpoint(arg)
            }
            const res = wordApi.undoDoc(arg)
            if (act === 'list') {
                const diskAll = await fetchWordDiskCheckpoints(res?.doc || '')
                if (Array.isArray(diskAll)) {
                    const diskCheckpoints = diskAll.slice(0, 10).map((c) => ({
                        id: c.id,
                        label: c.label,
                        source: c.source,
                        paragraphs: c.paragraphs,
                        words: c.words,
                        createdAt: c.createdAt
                    }))
                    const out = {
                        ...res,
                        diskCheckpointsCount: diskAll.length,
                        diskCheckpoints
                    }
                    if (!res.count && diskAll.length > 0) {
                        out.diskCheckpointNote = `内存撤销栈为空，但磁盘中保留了 ${diskAll.length} 份持久化文档存档；可调用 undo_doc({ action:"restore_checkpoint", checkpointId:"${diskAll[0].id}" }) 回退。`
                    }
                    return out
                }
            }
            return res
        }
    }

    const runOne = async (name, args, runOpt = {}) => {
        if (name === 'batch') throw new Error('batch 内不能再嵌套 batch')
        const fn = ops[name]
        if (!fn) {
            const err = new Error(`[EARGS] 未知 Word 工具：${name}。\n→ 可用工具：${Object.keys(ops).join('、')}`)
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        const normArgs = normalizeWordToolArgs(name, args)
        if (normArgs && Object.prototype.hasOwnProperty.call(normArgs, 'skipUndo') && !runOpt._allowSkipUndo) {
            const err = new Error('[EARGS] 安全策略：skipUndo 为内部参数，禁止模型直接跳过撤销栈')
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        if (runOpt.readOnly && !isWordReadOnlyTool(name, normArgs)) {
            const err = new Error(`[EREADONLY] 当前处于「Chat 只读模式」，已拦截修改文档操作（${name}）。\n→ 请先给出方案并提醒切换到「Agent 编辑模式」。`)
            err.code = 'EREADONLY'
            err.retryable = false
            throw err
        }
        assertKnownWordArgs(name, normArgs)
        let callArgs = normArgs || {}
        if (runOpt._skipUndo && callArgs && typeof callArgs === 'object' && !Array.isArray(callArgs)) {
            callArgs = { ...callArgs, skipUndo: true }
        }
        if (callArgs.paraRef && typeof callArgs.paraRef === 'string' && !callArgs.match && callArgs.paraIndex === undefined && callArgs.index === undefined &&
            ['insert_text', 'replace_paragraph', 'delete_paragraphs', 'insert_heading', 'insert_word_table', 'insert_image', 'manage_bookmarks', 'manage_hyperlinks', 'manage_notes', 'manage_captions', 'manage_comments', 'copy_format'].includes(name)) {
            callArgs = { ...callArgs, match: callArgs.paraRef }
        }
        const mutating = !isWordReadOnlyTool(name, callArgs)
        const before = mutating && !runOpt._inBatch ? snapState() : null
        const out = fn(callArgs)
        const res = (out && typeof out.then === 'function') ? await out : out
        if (mutating) {
            docVersion++
            if (wordApi && typeof wordApi.invalidateDocCaches === 'function') wordApi.invalidateDocCaches()
        }
        if (before && res && typeof res === 'object' && !runOpt._inBatch) {
            const after = snapState()
            if (after) {
                res.docDelta = {
                    paragraphs: `${before.paragraphs}→${after.paragraphs}`,
                    words: `${before.words}→${after.words}`,
                    tableChars: `${before.tableChars || 0}→${after.tableChars || 0}`,
                    headings: `${before.headingsCount}→${after.headingsCount}`,
                    tocCount: after.tocCount
                }
            }
        }
        return res
    }

    const runBatch = async (payload, runOpt = {}) => {
        const raw = normalizeWordToolArgs('batch', payload && typeof payload === 'object' ? payload : {}) || {}
        const unwrapped = unwrapBatchOperations(raw)
        if (unwrapped.omissionStub) {
            const err = new Error(
                '[EARGS] batch 的 operations 收到了历史压缩生成的「省略标记」占位文本，而非真实的步骤数组。\n' +
                '→ 省略标记仅用于上下文展示，请重新构造对象数组：{"operations":[{"tool":"replace_paragraph","args":{"index":1,"text":"..."}}]}，或拆分为单步调用。'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        const operations = unwrapped.operations
        const autoWrapped = unwrapped.autoWrapped
        if (!Array.isArray(operations) || !operations.length) {
            const got = raw.operations === undefined ? 'undefined（没有 operations 字段）' : JSON.stringify(raw.operations)
            const err = new Error(
                `[EARGS] batch 的 operations 必须是非空数组（实际收到：${got}）。\n` +
                '→ 正确写法：{"operations":[{"tool":"replace_paragraph","args":{"index":1,"text":"..."}}]}'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        // 执行前预检嵌套 batch，确保前序 0 步已执行
        for (let i = 0; i < operations.length; i++) {
            const o = operations[i] || {}
            const tn = o.tool || o.name || ''
            if (tn === 'batch') {
                const err = new Error(`[EARGS] batch 内不能再嵌套 batch（第 ${i + 1} 步），请把步骤平铺在 operations 里`)
                err.code = 'EARGS'
                err.retryable = false
                err.appliedSteps = 0
                err.totalSteps = operations.length
                err.failedAtStep = i + 1
                err.rolledBack = false
                err.docUnchanged = true
                throw err
            }
        }
        const fixes = autoWrapped ? {
            autoWrapped: true,
            autoWrapNote: autoWrapped + '。多步调用请仍然用 {"operations":[…]}。'
        } : {}
        if (runOpt.readOnly) {
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                const tn = o.tool || o.name || ''
                if (!tn || !isWordReadOnlyTool(tn, o.args)) {
                    const curState = snapState()
                    const err = new Error(`[EREADONLY] 当前处于「Chat 只读模式」，已拦截第 ${i + 1} 步修改调用（${tn}）。（预检拦截：前序 0 步已执行，文档未发生任何改动）`)
                    err.code = 'EREADONLY'
                    err.retryable = false
                    err.appliedSteps = 0
                    err.totalSteps = operations.length
                    err.failedAtStep = i + 1
                    err.rolledBack = false
                    err.docUnchanged = true
                    err.currentState = curState
                    throw err
                }
            }
        }

        let sawCountMutator = false
        let hasMutator = false
        for (let i = 0; i < operations.length; i++) {
            const step = operations[i] || {}
            const tn = step.tool || step.name || ''
            if (!isWordReadOnlyTool(tn, step.args)) hasMutator = true
            if (sawCountMutator && hasNumericParaRef(step.args)) {
                const curState = snapState()
                const err = new Error(
                    `[EARGS] 禁止在同一次 batch 中将增删段落与后续数字段号混用（第 ${i + 1} 步 ${tn} 使用了绝对段号，前面增删会造成串号）。` +
                    '请改用 match 文本锚点 / section 章节名，或拆分为独立调用。' +
                    `（预检拦截：前序 0 步已执行，文档未发生任何改动${curState ? `，当前共 ${curState.paragraphs} 段 / ${curState.words} 字` : ''}）`
                )
                err.code = 'EARGS'
                err.retryable = false
                err.appliedSteps = 0
                err.totalSteps = operations.length
                err.failedAtStep = i + 1
                err.rolledBack = false
                err.docUnchanged = true
                err.currentState = curState
                throw err
            }
            if (isCountChangingStep(tn, step.args)) sawCountMutator = true
        }

        const before = hasMutator ? snapState() : null
        const preCp = hasMutator && typeof wordApi.captureDocCheckpoint === 'function'
            ? wordApi.captureDocCheckpoint({ label: 'Word batch 自动事务保护点', source: 'word-batch-auto' })
            : null

        const results = []
        let ok = 0
        let failed = 0
        let mutatedDone = 0
        let mutatedAttempted = 0
        const stopOnError = !payload || payload.stopOnError !== false
        for (let i = 0; i < operations.length; i++) {
            const step = operations[i] || {}
            const tn = step.tool || step.name || ''
            let stepArgs = step.args !== undefined ? step.args : (step.arguments !== undefined ? step.arguments : (step.params !== undefined ? step.params : {}))
            if (typeof stepArgs === 'string') {
                try { stepArgs = JSON.parse(stepArgs) } catch { /* ignore */ }
            }
            const stepIsRo = isWordReadOnlyTool(tn, stepArgs)
            if (!stepIsRo) mutatedAttempted++
            try {
                // batch 已预抓整体 preCp 时，通过内部 _skipUndo 标志避免失败回滚后在撤销栈留下半成品中间快照
                const skipInnerUndo = Boolean(preCp && !stepIsRo && tn !== 'undo_doc' && tn !== 'manage_doc')
                const r = await runOne(tn, stepArgs || {}, { ...runOpt, _inBatch: true, _skipUndo: skipInnerUndo })
                if (!stepIsRo) mutatedDone++
                ok++
                results.push({ step: i + 1, tool: tn, ok: true, result: r })
            } catch (e) {
                failed++
                results.push({
                    step: i + 1,
                    tool: tn,
                    ok: false,
                    ...(e && e.code ? { code: e.code } : {}),
                    error: String((e && e.message) || e),
                    ...(tn ? { replay: replayOfWord(i + 1, tn, stepArgs) } : {})
                })
                if (stopOnError) break
            }
        }

        let rolledBack = false
        let rollbackError = null
        // 使用 mutatedAttempted 而非 mutatedDone：即使第 1 步写操作在半改状态抛错，也要触发全量回滚
        if (stopOnError && failed > 0 && mutatedAttempted > 0 && preCp && typeof wordApi.restoreDocCheckpoint === 'function') {
            try {
                wordApi.restoreDocCheckpoint(preCp)
                docVersion++
                rolledBack = true
            } catch (eRb) {
                rollbackError = String((eRb && eRb.message) || eRb)
            }
        } else if (((failed === 0 && mutatedDone > 0) || (!stopOnError && !rolledBack && mutatedAttempted > 0)) && preCp && typeof wordApi.pushWordUndoSnapshot === 'function') {
            wordApi.pushWordUndoSnapshot(preCp)
        }

        const after = hasMutator ? snapState() : null
        const firstFail = results.find((x) => !x.ok)
        return {
            total: operations.length,
            ok,
            failed,
            appliedSteps: ok,
            stopped: stopOnError && failed > 0,
            stoppedAtStep: failed > 0 ? firstFail.step : null,
            rolledBack,
            ...(rollbackError ? { rollbackError } : {}),
            docUnchanged: rolledBack || mutatedAttempted === 0,
            ...fixes,
            ...(firstFail ? { failedError: firstFail.error } : {}),
            ...(after ? { currentState: after } : {}),
            ...(before && after ? {
                docDelta: {
                    paragraphs: `${before.paragraphs}→${after.paragraphs}`,
                    words: `${before.words}→${after.words}`,
                    tableChars: `${before.tableChars || 0}→${after.tableChars || 0}`,
                    headings: `${before.headingsCount}→${after.headingsCount}`,
                    tocCount: after.tocCount
                }
            } : {}),
            results
        }
    }

    return {
        batch: (a, runOpt) => runBatch(a || {}, runOpt),
        __run: (name, args, runOpt) => (name === 'batch' ? runBatch(args || {}, runOpt) : runOne(name, args, runOpt))
    }
}

export function createWordAgentOptions(wordApi, opt = {}) {
    const runner = createWordToolRunner(wordApi, opt)
    const { serviceBase, getServiceBase, token, getToken, ...agentRest } = opt
    return {
        ...agentRest,
        sheetApi: wordApi,
        runner,
        profile: {
            kind: 'word',
            basePrompt: WORD_BASE_SYSTEM_PROMPT,
            chatPrompt: WORD_CHAT_MODE_PROMPT,
            contextTitle: '当前文档',
            opTitle: '上一轮文档操作',
            selectTools: selectWordTools,
            allToolSchemas: WORD_TOOL_SCHEMAS,
            readOnlyTools: WORD_READ_ONLY_TOOLS,
            isMutatingCall: isWordMutatingCall,
            isDestructiveCall: isWordDestructiveCall,
            matchSkills: matchWordSkills,
            renderSkills: renderWordSkills,
            buildSelectionBlock: buildWordSelectionBlock,
            getStateSummary: () => buildWordStateSummary(wordApi)
        }
    }
}
