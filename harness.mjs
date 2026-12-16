/**
 * harness.mjs —— 把面板里的 Agent 搬到 Node 里跑
 *
 * 为什么需要它：面板里的 Agent 跑在 WPS 内嵌 webview 里，出了问题只能靠用户
 * 转述，日志里也只有 LLM 请求（工具的调用发生在页面内，服务端看不见）。
 * 这个脚本用同一份 agent.js / tools.js / skills.js，把「表格操作层」换成
 * 走 REST 的代理（REST 再接真实 WPS），于是：
 *
 *   真模型 + 真提示词 + 真工具 schema + 真表格
 *
 * 每一轮的工具调用、参数、结果、报错都会打到终端上 —— 面板里到底卡在哪一步，
 * 在这里跑一遍就看得一清二楚。
 *
 * 用法：
 *   node harness.mjs "把 Sheet1 按 GPA 从高到低排序"
 *   node harness.mjs --rounds 4 "新建汇总表，按学院统计人数"
 *   node harness.mjs --no-thinking "读一下 Sheet1 有多少行"
 */

const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'

function arg(name, fallback) {
    const i = process.argv.indexOf(name)
    if (i >= 0 && process.argv[i + 1]) return process.argv[i + 1]
    return fallback
}

const PROMPT = process.argv.slice(2).filter((a) => !a.startsWith('--') && !/^\d+$/.test(a) && a !== arg('--rounds', '')).join(' ').trim()

/**
 * 工作簿快照：agent.js 在同步上下文里读这两个值，只能靠这里缓存。
 *   bookCache —— workbookInfo() 的返回值（表清单、活动表、保存状态）
 *   ctxCache  —— context() 的文本（塞进系统提示的【当前工作簿】）
 */
let bookCache = { open: false }
let ctxCache = ''

/** 拿不到 context 时的兜底：至少把真实表名说清楚，不要留空。 */
function fallbackCtx() {
    const info = bookCache || {}
    if (!info.open) return '未打开文档。'
    const sheets = Array.isArray(info.sheets) ? info.sheets : []
    return `文档：${info.name}\n工作表（共 ${sheets.length} 张）：\n` +
        sheets.map((n, i) => `  ${i + 1}. ${n}${n === info.activeSheet ? ' ← 当前' : ''}`).join('\n')
}

async function refreshBook() {
    try { bookCache = await rawApi('/api/sheets') } catch { /* 保持旧快照 */ }
    // /api/context 只注册了 POST，body 必须给（空对象即可），否则落到 GET 会 404
    try { ctxCache = (await rawApi('/api/context', {})).text || '' } catch { /* 保持旧文本 */ }
}

async function rawApi(path, body) {
    const res = await fetch(BASE + path, {
        method: body === undefined || body === null ? 'GET' : 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: body === undefined || body === null ? undefined : JSON.stringify(body)
    })
    const json = await res.json().catch(() => ({ error: '响应不是 JSON' }))
    if (json.error) throw new Error(json.error)
    return json.result
}

async function api(path, body) {
    const out = await rawApi(path, body)
    /*
     * 每次调用后刷新快照。
     *
     * 不刷新的后果：新建/删除工作表之后，buildDocNotice 和 _plan 看到的还是旧清单，
     * 模型会以为表不存在，或者对一个刚被删掉的表继续操作。
     * 两次往返 ~40ms，比让模型多跑一轮便宜得多。刷新失败不影响主流程。
     */
    if (path === '/api/sheets') { if (out) bookCache = out }
    else if (path === '/api/context') { ctxCache = (out && out.text) || '' }
    else await refreshBook()
    return out
}

/**
 * 表格操作层代理：签名与 src/core/sheet.js 对齐，内部走 REST。
 * 这样 agent.js / tools.js 一行都不用改。
 */
const proxySheetApi = {
    read: (address, opt = {}) => api('/api/read', { address, formula: !!opt.formula, maxRows: opt.maxRows, verify: !!opt.verify }),
    write: (address, value, opt = {}) => api('/api/write', {
        address, value, formula: !!opt.formula, asText: !!opt.asText, createSheet: !!opt.createSheet
    }),
    fillFormula: (address, template) => api('/api/fill-formula', { address, template }),
    fillSeries: (address, opt = {}) => api('/api/fill-series', { address, ...opt }),
    pasteValues: (address, opt = {}) => api('/api/paste-values', { address, to: opt.to, createSheet: !!opt.createSheet }),
    clear: (address, opt = {}) => api('/api/clear', { address, formats: !!opt.formats }),
    replace: (address, what, to, opt = {}) => api('/api/replace', {
        address, what, to, matchCase: !!opt.matchCase, wholeCell: !!opt.wholeCell
    }),
    removeDuplicates: (address, opt = {}) => api('/api/dedupe', {
        address, columns: opt.columns, header: opt.header
    }),
    setFilter: (address, on) => api('/api/filter', { address, on }),
    format: (address, format) => api('/api/format', { address, format }),
    /*
     * 读格式。曾经只有写没有读，真机跑到「这列是不是日期格式」就报
     * 「sheetApi.readFormat is not a function」，模型只好改读整表猜格式。
     */
    readFormat: (address, opt = {}) => api('/api/read-format', { address, book: opt.book }),
    merge: (address, on) => api('/api/merge', { address, on }),
    profile: (address, opt = {}) => api('/api/profile', { address, topN: opt.topN }),
    /* 脏数据体检。与 profile 同理：漏了代理，模型就退化成读全表自己看。 */
    auditRange: (address, opt = {}) => api('/api/audit', { address, key: opt.key, header: opt.header }),
    /*
     * 分组聚合。
     *
     * agent.js 的 profile_range 在带 groupBy 时调的是 sheetApi.groupSummary ——
     * 面板里直接命中，代理这边一开始漏了这个方法，实测第一轮就收到
     * 「sheetApi.groupSummary is not a function」，模型改走「读整表 + 手写公式」。
     * 现在转发到 /api/group-summary，跑的是和面板同一份 sheet.js 实现。
     */
    groupSummary: (address, opt = {}) => api('/api/group-summary', {
        address,
        groupBy: opt.groupBy, aggs: opt.aggs,
        sortBy: opt.sortBy, sortDir: opt.sortDir,
        header: opt.header, exclude: opt.exclude,
        asTable: opt.asTable !== false
    }),
    /*
     * 表清单必须同步返回：agent.js 的 buildDocNotice / _plan 都在同步上下文里取它，
     * 返回 Promise 会被拼成字符串 "[object Promise]"，模型看不懂就白跑一次 list_sheets。
     * 所以这里维持一份缓存，每次 REST 成功返回后顺手刷新（一次往返 ~20ms）。
     */
    workbookInfo: () => bookCache,
    addSheet: (name) => api('/api/sheet', { action: 'add', name }),
    deleteSheet: (name) => api('/api/sheet', { action: 'delete', name }),
    renameSheet: (name, newName) => api('/api/sheet', { action: 'rename', name, newName }),
    manageSheet: (action, name, newName) => api('/api/sheet', { action, name, newName }),
    recalculate: (full) => api('/api/recalculate', { full: !!full }),
    sheetSnapshot: (address, opt = {}) => api('/api/inspect', { address, maxRows: opt.maxRows }),
    find: (address, what, opt = {}) => api('/api/find', { address, what, max: opt.max }),
    lastRow: (address) => api('/api/extent', { address }).then((r) => ({ row: r.lastRow })),
    lastColumn: (address) => api('/api/extent', { address }).then((r) => ({ column: r.lastColumn })),
    sortRange: (address, opt = {}) => api('/api/sort', {
        address, column: opt.column, keys: opt.keys, order: opt.order, header: opt.header, native: !!opt.native
    }),
    shiftRows: (address, opt = {}) => api('/api/insert-delete', {
        address, action: opt.action, axis: opt.axis, count: opt.count
    }),
    copyRange: (from, to, opt = {}) => api('/api/copy', {
        from, to, onlyValues: !!opt.onlyValues, createSheet: !!opt.createSheet
    }),
    autoFit: (address, opt = {}) => api('/api/autofit', { address, axis: opt.axis }),
    freezePanes: (target, sheetRef) => api('/api/freeze', { target, sheet: sheetRef }),
    /*
     * 事务快照。
     *
     * 面板里 captureCells 在本进程内存里抓「值 + 公式」；这边只能借 REST：
     * 用 formula:true 读回原始文本（公式格是 '=…'，普通格是字面值），
     * restore 时按 write 的既有语义写回（'=' 开头自动当公式）。
     * 没有这两个方法，batch{transaction:true} 会直接报
     * 「sheetApi.captureCells is not a function」—— 实测时模型就被这条卡过一轮。
     */
    captureCells: async (address, size = {}) => {
        const r = await api('/api/read', { address, formula: true, visibleOnly: false, maxRows: 20000 })
        return {
            sheet: r.sheet,
            address: r.address,
            box: { rows: r.rows, cols: r.cols, ...(size || {}) },
            values: r.values
        }
    },
    restoreCells: async (cap) => {
        const res = await api('/api/write', {
            address: `${cap.sheet}!${cap.address}`,
            value: cap.values
        })
        return { restored: true, cells: res.affected }
    },
    /*
     * 必须同步返回字符串。
     *
     * buildSystemPrompt 里是 `ctx = this.sheetApi.context()`，不会 await ——
     * 原先这里是 async，于是系统提示里那段【当前工作簿】就变成
     * 「[object Promise]」。模型读到这行不知道有哪些表，每轮开头都先
     * blind 调一次 list_sheets，白花一轮（实测 4~5 秒）。
     */
    context: () => ctxCache || fallbackCtx()
}

async function main() {
    if (!PROMPT) {
        console.log('用法：node harness.mjs [--rounds N] [--no-thinking] "你的需求"')
        process.exit(1)
    }

    const cfg = await api('/config', null)
    const llm = cfg.llm || {}
    if (!llm.baseUrl || !llm.apiKey) {
        console.error('面板配置里没有 LLM Base URL / API Key，先在面板设置里填好。')
        process.exit(1)
    }

    const { SheetAgent } = await import('./src/core/agent.js')

    const rounds = []
    const agent = new SheetAgent({
        sheetApi: proxySheetApi,
        config: {
            ...llm,
            thinking: !process.argv.includes('--no-thinking'),
            planFirst: llm.planFirst !== false,
            maxRounds: Number(arg('--rounds', 0)) || undefined
        },
        onEvent: (ev) => {
            if (ev.type === 'thinking_start') {
                console.log('\n── 思考 ──')
            } else if (ev.type === 'thinking') {
                process.stdout.write(ev.delta)
            } else if (ev.type === 'text') {
                rounds.push({ type: 'text', v: ev.delta })
                process.stdout.write(ev.delta)
            } else if (ev.type === 'tool_start') {
                console.log(`\n▸ 工具 ${ev.name} ${JSON.stringify(ev.args).slice(0, 300)}`)
            } else if (ev.type === 'tool_end') {
                const r = ev.result || {}
                const brief = JSON.stringify(r)
                console.log(`  ${r.error ? '✗' : '✓'} ${brief.slice(0, 400)}`)
            }
        }
    })

    console.log(`模型：${llm.model}  思考：${agent.config.thinking ? '开' : '关'}`)
    console.log(`需求：${PROMPT}\n`)

    const t0 = Date.now()
    const out = await agent.send(PROMPT, { stream: false })
    console.log('\n── 结果 ──')
    console.log(out.reply || '(空回复)')
    console.log(`\n耗时 ${Date.now() - t0}ms，工具调用 ${out.toolCalls.length} 次`)
    for (const t of out.toolCalls) {
        const err = t.result && t.result.error
        console.log(`  ${err ? '✗' : '✓'} ${t.name}(${JSON.stringify(t.args).slice(0, 120)})${err ? ` — ${err}` : ''}`)
    }
    console.log(`上下文：${JSON.stringify(out.usage)}`)
    process.exit(0)
}

main().catch((e) => {
    console.error('\n[harness] 失败：', e?.message || e)
    process.exit(1)
})
