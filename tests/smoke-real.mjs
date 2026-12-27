/**
 * smoke-real.mjs —— 双宿主（WPS 表格 + WPS 文字）非破坏性真机一键冒烟脚本
 *
 * 设计原则：
 *   1. 完全非破坏性：优先新建临时工作簿/临时文档进行隔离测试，结束后 save:false 直接关闭（不弹保存框、不污染用户当前文档）；
 *      若老版 WPS 表格不支持 Workbooks.Add，则自动降级到 __smoke_* 临时表并在 finally 中清理。
 *   2. 覆盖近期核心与易踩坑链路：
 *      - 表格侧：probe / 读写公式 / filter_to_sheet(linkMode: filter & vstack 动态联动) / manage_image 全周期 / batch(transaction:"full") 原子回滚
 *      - 文档侧：标题正文 / 目录域 insert-inspect-update / 页脚 PAGE 域 4 处口径一致性 / 原生表格+三线表 / 书签+重叠超链接保护 / thesis-analyze + audit + undo
 *   3. 支持 --mock 离线全链路自验（临时拉起真实 server/server.js + 双端 WebSocket BridgeClient）。
 *
 * 用法：
 *   node tests/smoke-real.mjs                    # 打本地服务当前连接的 WPS 表格 & 文字
 *   node tests/smoke-real.mjs --host sheet       # 只测 WPS 表格
 *   node tests/smoke-real.mjs --host word        # 只测 WPS 文字
 *   node tests/smoke-real.mjs --url http://127.0.0.1:8787
 *   node tests/smoke-real.mjs --mock             # 离线自验（假宿主 + 真 HTTP/WS 桥）
 */

import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn } from 'node:child_process'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const __dirname = dirname(fileURLToPath(import.meta.url))
const require = createRequire(import.meta.url)

// 1×1 合法 PNG 像素（最小测试图片，不依赖外部素材）
const TINY_PNG = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
    'base64'
)

const argv = process.argv.slice(2)
const mockMode = argv.includes('--mock')
const hostIdx = argv.indexOf('--host')
const hostMode = hostIdx >= 0 ? String(argv[hostIdx + 1] || 'all').toLowerCase() : 'all'
const urlIdx = argv.indexOf('--url')
let BASE = (urlIdx >= 0 && argv[urlIdx + 1]) ? String(argv[urlIdx + 1]).replace(/\/+$/, '') : (process.env.AGENT_URL || 'http://127.0.0.1:8787')
let TOKEN = String(process.env.WPS_AGENT_TOKEN || '').trim()
if (!TOKEN && !mockMode) {
    try {
        const { TOKEN_FILE } = await import('../server/paths.js')
        if (fs.existsSync(TOKEN_FILE)) TOKEN = fs.readFileSync(TOKEN_FILE, 'utf8').trim()
    } catch { /* ignore */ }
}

let pass = 0
let fail = 0
const failures = []

function check(name, ok, detail = '') {
    if (ok) {
        pass++
        console.log(`  ✓ ${name}`)
    } else {
        fail++
        const msg = detail ? `${name} — ${detail}` : name
        failures.push(msg)
        console.log(`  ✗ ${msg}`)
    }
}

async function api(route, body, method = 'POST') {
    const t0 = Date.now()
    const res = await fetch(BASE + route, {
        method,
        headers: {
            'Content-Type': 'application/json',
            ...(TOKEN ? { Authorization: `Bearer ${TOKEN}` } : {})
        },
        body: method === 'GET' ? undefined : JSON.stringify(body || {})
    })
    const ms = Date.now() - t0
    let json
    try { json = await res.json() } catch { json = { ok: false, error: `响应非 JSON (HTTP ${res.status})` } }
    return { status: res.status, ok: json.ok !== false && res.status < 400, ...json, ms }
}

/** 仅在 --mock 模式下：拉起临时 server/server.js 并挂载 ET + WPS 双端 BridgeClient。 */
async function startMockEnvironment() {
    if (typeof globalThis.WebSocket === 'undefined') {
        globalThis.WebSocket = require('ws')
    }
    globalThis.window = globalThis

    const port = 18700 + Math.floor(Math.random() * 1000)
    BASE = `http://127.0.0.1:${port}`
    TOKEN = 'smoke-mock-token-0123456789'
    const srv = spawn(process.execPath, [resolve(__dirname, '../server/server.js'), '--port', String(port), '--token', TOKEN], {
        stdio: ['ignore', 'pipe', 'pipe'],
        env: { ...process.env, WPS_AGENT_NO_GUARDIAN: '1' }
    })

    // 等待服务就绪
    let ready = false
    for (let i = 0; i < 40; i++) {
        try {
            const h = await fetch(`${BASE}/health`)
            if (h.ok) { ready = true; break }
        } catch { /* retry */ }
        await new Promise((r) => setTimeout(r, 100))
    }
    if (!ready) {
        srv.kill()
        throw new Error(`Mock server 启动超时：${BASE}`)
    }

    const { makeWpsApp } = await import('../server/fakewps.js')
    const { installMockWordApplication } = await import('../src/core/wps-mock.js')
    const sheetMod = await import('../src/core/sheet.js')
    const wordMod = await import('../src/core/word.js')
    const { BridgeClient } = await import('../src/core/bridge.js')

    // 挂载独立的 ET 与 WPS Application（因为真实环境中是两个独立进程）
    const etWps = makeWpsApp({ sheetNames: ['UserOriginal'], evaluate: true, docName: '用户原工作簿.xlsx' })
    const wordMock = installMockWordApplication({ force: true })

    // 暂存并按调用切换 window.Application（兼容异步 Promise，防止 await 期间宿主对象被提前切回）
    const makeProxyHandler = (appObj, fn) => (...args) => {
        const prev = globalThis.window.Application
        globalThis.window.Application = appObj
        try {
            const out = fn(...args)
            if (out && typeof out.then === 'function') {
                return out.finally(() => { globalThis.window.Application = prev })
            }
            globalThis.window.Application = prev
            return out
        } catch (err) {
            globalThis.window.Application = prev
            throw err
        }
    }

    const wrapClient = (bridge, appObj) => {
        for (const [op, fn] of bridge.handlers.entries()) {
            bridge.handlers.set(op, makeProxyHandler(appObj, fn))
        }
    }

    const etBridge = new BridgeClient({ url: `ws://127.0.0.1:${port}/bridge`, token: TOKEN, appType: 'et' })
    etBridge.registerSheetOps()
    wrapClient(etBridge, etWps.app)

    const wpsBridge = new BridgeClient({ url: `ws://127.0.0.1:${port}/bridge`, token: TOKEN, appType: 'wps' })
    wpsBridge.registerWordOps(wordMod.default)
    wrapClient(wpsBridge, wordMock.app)

    etBridge.connect()
    wpsBridge.connect()

    // 验证鉴权收紧：未带 token 调受保护接口返回 401，未鉴权 /health 仅返回最小信息
    const unauthRes = await fetch(`${BASE}/api/sheets`)
    check('未鉴权调 /api/sheets 返回 401', unauthRes.status === 401, `HTTP ${unauthRes.status}`)
    const unauthSess = await fetch(`${BASE}/api/sessions`)
    check('未鉴权调 /api/sessions 返回 401', unauthSess.status === 401, `HTTP ${unauthSess.status}`)
    const unauthHealth = await (await fetch(`${BASE}/health`)).json()
    check('未鉴权 /health 仅回最小信息（无 clientStates/pid）',
        unauthHealth.ok === true && unauthHealth.clientStates === undefined && unauthHealth.pid === undefined,
        JSON.stringify(unauthHealth))

    // 等待双端连上桥
    for (let i = 0; i < 40; i++) {
        const h = await api('/health', null, 'GET')
        const types = new Set((h.clientStates || []).map((c) => c.appType || 'et'))
        if (types.has('et') && types.has('wps')) break
        await new Promise((r) => setTimeout(r, 80))
    }

    // 写入用户原始占位数据，验证测试结束后完全未受污染
    const prev = globalThis.window.Application
    globalThis.window.Application = etWps.app
    sheetMod.default.write('UserOriginal!A1', 'KEEP_ME')
    globalThis.window.Application = prev

    return {
        etWps,
        wordMock,
        async teardown() {
            try { etBridge.disconnect() } catch { /* ignore */ }
            try { wpsBridge.disconnect() } catch { /* ignore */ }
            try { srv.kill() } catch { /* ignore */ }
        }
    }
}

async function runSheetSmoke() {
    console.log('\n[Sheet] 非破坏性真机冒烟测试')
    const createdTempSheets = []
    let tempBook = ''
    let tmpPngIn = ''
    let tmpPngOut = ''
    const qualify = (sheet, addr) => (tempBook ? `[${tempBook}]${sheet}!${addr}` : `${sheet}!${addr}`)

    try {
        // 1. 尽量新建独立临时工作簿（绝对不碰用户当前簿）
        const nb = await api('/api/workbook', { action: 'new' })
        if (nb.ok && nb.result?.name) {
            tempBook = nb.result.name
            check('新建隔离临时工作簿', true)
            console.log(`    临时工作簿：${tempBook}`)
        } else {
            console.log(`    (宿主不支持新建工作簿：${nb.error || 'n/a'}，降级使用 __smoke_* 临时表)`)
        }

        // 2. Probe + 写源数据 + 公式
        const probe = await api('/api/probe')
        check('probe 可达', probe.ok && !!probe.result?.caps, JSON.stringify(probe).slice(0, 160))

        const srcSheet = tempBook ? 'Sheet1' : '__smoke_src__'
        if (!tempBook) {
            await api('/api/sheet', { action: 'add', name: srcSheet })
            createdTempSheets.push(srcSheet)
        }
        const w = await api('/api/write', {
            address: qualify(srcSheet, 'A1:C5'),
            value: [
                ['省份', '姓名', '金额'],
                ['山东', '张三', 100],
                ['广东', '李四', 200],
                ['山东', '王五', 150],
                ['广东', '赵六', 50]
            ]
        })
        check('写入冒烟源数据', w.ok, JSON.stringify(w).slice(0, 160))

        const ff = await api('/api/fill-formula', {
            address: qualify(srcSheet, 'D2:D5'),
            template: '=C{row}*2'
        })
        check('批量填公式并回读校验', ff.ok && ff.result?.filled === 4, JSON.stringify(ff).slice(0, 160))
        const rf = await api('/api/read', { address: qualify(srcSheet, 'D2:D5') })
        check('公式计算值准确（D2=200）', rf.ok && Number(rf.result?.values?.[0]?.[0]) === 200, JSON.stringify(rf.result?.values))

        // 3. filter_to_sheet 动态联动（filter 拆表 + vstack 汇总）
        const splitRes = await api('/api/filter-to-sheet', {
            source: qualify(srcSheet, 'A1:C5'),
            splitBy: '省份',
            linkMode: 'filter',
            overwrite: true,
            ...(tempBook ? { book: tempBook } : {})
        })
        check('filter_to_sheet(linkMode:filter) 按省动态拆表成功',
            splitRes.ok && (splitRes.result?.sheetsCreated >= 2 || splitRes.result?.sheetCount >= 2),
            JSON.stringify(splitRes).slice(0, 220))
        if (!tempBook && Array.isArray(splitRes.result?.sheets)) {
            for (const s of splitRes.result.sheets) createdTempSheets.push(s.sheet || s)
        }
        const sdFormula = await api('/api/read', { address: qualify('山东', 'A2'), formula: true })
        const sdFmlText = String(sdFormula.result?.values?.[0]?.[0] || '')
        check('分表使用真 =FILTER 动态数组公式（未降级 @FILTER）',
            /FILTER\(/i.test(sdFmlText) && !/@FILTER/i.test(sdFmlText),
            `A2=${sdFmlText}`)

        const sumSheet = tempBook ? '动态汇总' : '__smoke_vstack__'
        if (!tempBook) createdTempSheets.push(sumSheet)
        const vstackRes = await api('/api/filter-to-sheet', {
            sources: [qualify('山东', 'A1:C10'), qualify('广东', 'A1:C10')],
            target: qualify(sumSheet, 'A1'),
            linkMode: 'vstack',
            overwrite: true,
            ...(tempBook ? { book: tempBook } : {})
        })
        check('filter_to_sheet(linkMode:vstack) 动态汇总成功',
            vstackRes.ok && !vstackRes.result?.error,
            JSON.stringify(vstackRes).slice(0, 220))
        const vsFormula = await api('/api/read', { address: qualify(sumSheet, 'A2'), formula: true })
        const vsFmlText = String(vsFormula.result?.values?.[0]?.[0] || '')
        check('汇总表使用 VSTACK 动态数组公式（未降级 @VSTACK）',
            /VSTACK\(/i.test(vsFmlText) && !/@VSTACK/i.test(vsFmlText),
            `A2=${vsFmlText}`)

        // 4. manage_image 全生命周期（插入 → 列出 → 调整 → 区域导出 → 删除）
        tmpPngIn = path.join(os.tmpdir(), `wps-smoke-in-${Date.now()}.png`)
        tmpPngOut = path.join(os.tmpdir(), `wps-smoke-out-${Date.now()}.png`)
        fs.writeFileSync(tmpPngIn, TINY_PNG)

        const imgIns = await api('/api/image', {
            action: 'insert',
            path: tmpPngIn,
            address: qualify(srcSheet, 'F2'),
            name: '__smoke_img__',
            width: 80,
            height: 60
        })
        check('manage_image insert', imgIns.ok, JSON.stringify(imgIns).slice(0, 200))

        const imgList = await api('/api/image', { action: 'list', sheet: srcSheet, ...(tempBook ? { book: tempBook } : {}) })
        check('manage_image list 可见新插图片',
            imgList.ok && Number(imgList.result?.count) >= 1,
            JSON.stringify(imgList).slice(0, 200))

        const imgUpd = await api('/api/image', {
            action: 'update',
            name: '__smoke_img__',
            sheet: srcSheet,
            width: 100,
            ...(tempBook ? { book: tempBook } : {})
        })
        check('manage_image update', imgUpd.ok, JSON.stringify(imgUpd).slice(0, 200))

        const imgExp = await api('/api/image', {
            action: 'export_range',
            address: qualify(srcSheet, 'A1:C5'),
            outputPath: tmpPngOut
        })
        check('manage_image export_range', imgExp.ok, JSON.stringify(imgExp).slice(0, 200))

        const imgDel = await api('/api/image', {
            action: 'delete',
            name: '__smoke_img__',
            sheet: srcSheet,
            ...(tempBook ? { book: tempBook } : {})
        })
        check('manage_image delete', imgDel.ok, JSON.stringify(imgDel).slice(0, 200))

        // 4b. manage_chart v2（非相邻列绑定 + 自动排除学号 + inspect + delete）
        const chSrcSheet = tempBook ? 'Sheet1' : srcSheet
        await api('/api/write', {
            address: qualify(chSrcSheet, 'A10:D13'),
            value: [
                ['学号', '姓名', '出勤', '总成绩'],
                [20230001, '张一', 95, 91],
                [20230002, '李二', 88, 84],
                [20230003, '王三', 92, 89]
            ]
        })
        const chCreate = await api('/api/chart', {
            action: 'create',
            address: qualify(chSrcSheet, 'A10:D13'),
            categoryColumn: '姓名',
            valueColumns: ['总成绩'],
            type: 'bar',
            title: '冒烟总成绩',
            name: '__smoke_chart__',
            ...(tempBook ? { book: tempBook } : {})
        })
        check('manage_chart create(bar, 非相邻列总成绩)',
            chCreate.ok && chCreate.result?.created === true &&
            Array.isArray(chCreate.result?.series) && chCreate.result.series[0]?.name === '总成绩',
            JSON.stringify(chCreate).slice(0, 260))
        const chInsp = await api('/api/chart', {
            action: 'inspect',
            name: '__smoke_chart__',
            sheet: chSrcSheet,
            ...(tempBook ? { book: tempBook } : {})
        })
        check('manage_chart inspect 回读系列与位置',
            chInsp.ok && chInsp.result?.name === '__smoke_chart__' && Number(chInsp.result?.seriesCount) >= 1,
            JSON.stringify(chInsp).slice(0, 220))
        const chDel = await api('/api/chart', {
            action: 'delete',
            name: '__smoke_chart__',
            sheet: chSrcSheet,
            ...(tempBook ? { book: tempBook } : {})
        })
        check('manage_chart delete', chDel.ok, JSON.stringify(chDel).slice(0, 180))

        // 5. batch(transaction: "full") 全量事务原子回滚（值 + 格式 + 新建表）
        const txSheet = '__smoke_tx_tmp__'
        const txBefore = await api('/api/read', { address: qualify(srcSheet, 'B2') })
        const txRes = await api('/api/batch-tx', {
            transaction: 'full',
            stopOnError: true,
            operations: [
                { tool: 'write_range', args: { address: qualify(srcSheet, 'B2'), value: 'MUTATED_TX' } },
                { tool: 'format_range', args: { address: qualify(srcSheet, 'B2'), format: { bold: true, bgColor: 'FFCCCC' } } },
                { tool: 'manage_sheet', args: { action: 'add', name: txSheet } },
                { tool: 'read_range', args: { address: '不存在的冒烟表!A1' } }
            ]
        })
        check('batch-tx 触发 full 全量事务回滚',
            txRes.ok && txRes.result?.transaction?.mode === 'full' && txRes.result?.transaction?.rolledBack === true,
            JSON.stringify(txRes).slice(0, 260))
        const txAfter = await api('/api/read', { address: qualify(srcSheet, 'B2') })
        check('batch-tx 回滚还原单元格原值',
            txAfter.ok && txAfter.result?.values?.[0]?.[0] === txBefore.result?.values?.[0]?.[0],
            `before=${txBefore.result?.values?.[0]?.[0]} after=${txAfter.result?.values?.[0]?.[0]}`)
        if (tempBook) {
            const sheetsAfter = await api('/api/read', { address: qualify(txSheet, 'A1') })
            check('batch-tx 回滚清理了中途新建的工作表', !sheetsAfter.ok, JSON.stringify(sheetsAfter).slice(0, 160))
        }
    } finally {
        if (tempBook) {
            const closed = await api('/api/workbook', { action: 'close', name: tempBook, save: false })
            check('隔离临时工作簿已无保存关闭（不污染原簿）', closed.ok && closed.result?.closed === true, JSON.stringify(closed).slice(0, 160))
        } else {
            for (const s of [...new Set(createdTempSheets)]) {
                await api('/api/sheet', { action: 'delete', name: s, confirm: true, backup: false })
            }
            await api('/api/cleanup-backups', { keep: 0 })
        }
        for (const f of [tmpPngIn, tmpPngOut]) {
            if (f && fs.existsSync(f)) {
                try { fs.unlinkSync(f) } catch { /* ignore */ }
            }
        }
    }
}

async function runWordSmoke() {
    console.log('\n[Word] 非破坏性真机冒烟测试')
    let createdDoc = false
    let docName = ''
    try {
        const nd = await api('/api/word/doc', { action: 'new' })
        check('新建隔离临时 Word 文档', nd.ok, JSON.stringify(nd).slice(0, 180))
        if (!nd.ok) return
        createdDoc = true
        docName = nd.result?.name || ''
        console.log(`    临时文档：${docName || '(未命名)'}`)

        // 1. 写入标题 + 正文 + 目录域 insert / inspect / update_fields
        await api('/api/word/heading', { text: '一、引言', level: 1, position: 'end' })
        await api('/api/word/insert', { text: '这是冒烟测试引言正文，包含关键内容。', position: 'end' })
        await api('/api/word/heading', { text: '二、实验结果', level: 1, position: 'end' })
        await api('/api/word/insert', { text: '这是实验结果段落。', position: 'end' })

        const tocIns = await api('/api/word/toc', { action: 'insert', position: 'start' })
        check('insert_toc(insert) 创建目录域', tocIns.ok && Number(tocIns.result?.fieldsStatus?.tocCount ?? tocIns.result?.tocCount) >= 1, JSON.stringify(tocIns).slice(0, 220))
        const tocUpd = await api('/api/word/update-fields', {})
        check('update_fields 刷新域成功', tocUpd.ok, JSON.stringify(tocUpd).slice(0, 180))
        const tocInsp = await api('/api/word/toc', { action: 'inspect' })
        const entryCount = Number(tocInsp.result?.fieldsStatus?.tocs?.[0]?.entryCount || 0)
        // 真实 WPS Writer 刷新后 entryCount >= 2；离线简化 mock 若未模拟域文本展开则至少确认 tocCount === 1
        const tocInspOk = mockMode
            ? (tocInsp.ok && Number(tocInsp.result?.fieldsStatus?.tocCount) >= 1)
            : (tocInsp.ok && entryCount >= 2)
        check(mockMode ? 'insert_toc(inspect) 回读目录域状态正常' : 'insert_toc(inspect) 回读目录条目 ≥ 2',
            tocInspOk,
            JSON.stringify(tocInsp).slice(0, 220))

        // 2. 页脚 PAGE 域 4 处口径一致性（header-footer/get + sections + audit + toc/inspect）
        const hfSet = await api('/api/word/header-footer', { action: 'set', target: 'footer', text: '{PAGE}', align: 'center' })
        check('manage_header_footer 设置 PAGE 页脚域', hfSet.ok, JSON.stringify(hfSet).slice(0, 180))
        const hfGet = await api('/api/word/header-footer', { action: 'get', target: 'footer' })
        const secOut = await api('/api/word/sections', null, 'GET')
        const aud = await api('/api/word/audit', {})
        const insp2 = await api('/api/word/toc', { action: 'inspect' })

        const p1 = hfGet.result?.footer?.text ?? hfGet.result?.text
        const p2 = secOut.result?.sections?.[0]?.footers?.primary?.text
        const p3 = aud.result?.fieldsStatus?.footerPreviews?.[0]?.text
        const p4 = insp2.result?.fieldsStatus?.footerPreviews?.[0]?.text
        check('页脚 PAGE 域 4 处 text 严格一致',
            p1 !== undefined && p1 === p2 && p2 === p3 && p3 === p4,
            `hf=${p1} sec=${p2} audit=${p3} inspect=${p4}`)

        // 3. 原生表格插入 + 三线表样式 + 回读
        const tblIns = await api('/api/word/table', { headers: ['指标', '数值'], data: [['准确率', '99%'], ['耗时', '12ms']] })
        check('insert_word_table 创建原生表格', tblIns.ok && Number(tblIns.result?.tableIndex) >= 1, JSON.stringify(tblIns).slice(0, 180))
        const tblIdx = Number(tblIns.result?.tableIndex || 1)
        const tblStyle = await api('/api/word/table-manage', { action: 'style', tableIndex: tblIdx, preset: 'three_line' })
        check('manage_word_table style(three_line)', tblStyle.ok, JSON.stringify(tblStyle).slice(0, 180))
        const tblRd = await api('/api/word/table-read', { tableIndex: tblIdx })
        check('read_word_table 回读表格内容一致',
            tblRd.ok && Number(tblRd.result?.rows) === 3 && /准确率/.test(JSON.stringify(tblRd.result?.data || tblRd.result?.rows || [])),
            JSON.stringify(tblRd).slice(0, 200))

        // 4. 书签 + 重叠超链接保护
        const bmAdd = await api('/api/word/bookmarks', { action: 'add', name: 'smoke_bm', match: '关键内容' })
        check('manage_bookmarks add', bmAdd.ok, JSON.stringify(bmAdd).slice(0, 180))
        const hlAdd = await api('/api/word/hyperlinks', { action: 'add', match: '关键内容', url: 'https://example.com' })
        check('manage_hyperlinks add（重叠书签）', hlAdd.ok, JSON.stringify(hlAdd).slice(0, 180))
        const bmAfter = await api('/api/word/bookmarks', { action: 'list' })
        check('添加重叠超链接后书签仍完好保留',
            bmAfter.ok && (bmAfter.result?.bookmarks || []).some((b) => b.name === 'smoke_bm'),
            JSON.stringify(bmAfter).slice(0, 220))

        // 5. 论文结构分析 + 体检 + 撤销栈
        const thesis = await api('/api/word/thesis-analyze', null, 'GET')
        check('GET /api/word/thesis-analyze 可用',
            thesis.ok && Number(thesis.result?.paragraphs) > 0 && thesis.result?.doc !== undefined,
            JSON.stringify(thesis).slice(0, 180))
        const undoList = await api('/api/word/undo', null, 'GET')
        check('GET /api/word/undo 撤销栈非空', undoList.ok && Number(undoList.result?.count) >= 1, JSON.stringify(undoList).slice(0, 160))
        const undoRes = await api('/api/word/undo', {})
        check('POST /api/word/undo 撤销成功', undoRes.ok, JSON.stringify(undoRes).slice(0, 160))
    } finally {
        if (createdDoc) {
            const cl = await api('/api/word/doc', { action: 'close', save: false, discardChanges: true })
            check('隔离临时文档已无保存关闭（不污染原文档）', cl.ok, JSON.stringify(cl).slice(0, 160))
        }
    }
}

async function main() {
    let mockEnv = null
    try {
        if (mockMode) {
            console.log('=== 启动离线 Mock 双宿主环境（真 server/server.js + 双端 WS 桥） ===')
            mockEnv = await startMockEnvironment()
        }

        const health = await api('/health', null, 'GET')
        check('本地服务可达 (/health)', health.ok, JSON.stringify(health).slice(0, 180))
        if (!health.ok) process.exit(1)

        const clients = Array.isArray(health.clientStates) ? health.clientStates : []
        const hasSheet = clients.some((c) => (c.appType || 'et') === 'et')
        const hasWord = clients.some((c) => c.appType === 'wps')
        console.log(`  服务：${BASE} | 连接数：${clients.length}（ET=${hasSheet ? '在线' : '离线'}，WPS文字=${hasWord ? '在线' : '离线'}）`)

        if (hostMode === 'all' || hostMode === 'sheet') {
            if (hasSheet) await runSheetSmoke()
            else check('ET 表格加载项在线', false, '请在 WPS 表格打开「表格 Agent」面板（或加 --mock 离线运行）')
        }
        if (hostMode === 'all' || hostMode === 'word') {
            if (hasWord) await runWordSmoke()
            else check('WPS 文字加载项在线', false, '请在 WPS 文字打开「文档 Agent」面板（或加 --mock 离线运行）')
        }
    } finally {
        if (mockEnv) await mockEnv.teardown()
    }

    console.log('\n================================================')
    console.log(`冒烟测试结果：${pass} 通过，${fail} 失败`)
    if (failures.length) {
        for (const f of failures) console.log(`  ✗ ${f}`)
    }
    console.log('================================================')
    process.exit(fail === 0 ? 0 : 1)
}

main().catch((e) => {
    console.error('冒烟测试异常终止:', e)
    process.exit(1)
})
