/**
 * 自动拆分自 server/selftest.js 的领域单元测试模块。
 * 由 node server/selftest.js 统一调度执行（也可 --only <关键字> 单独运行）。
 * @param {any} ctx
 */
export async function run(ctx) {
    const {
        check, makeWpsApp, toBgrTest, readFileSync,
        estimateTokens, ContextBudget, truncateToolResult, TARGET_LIMIT,
        matchSkills, renderSkills, selectTools, TOOL_SCHEMAS, TOOL_NAMES,
        createToolRunner, isReadOnlyTool, isMutatingCall, isDestructiveCall,
        evaluate, SheetAgent, BASE_SYSTEM_PROMPT, sheetApi
    } = ctx

/* ------------------------------------------------------------------ *
 * [23] 上下文压缩升级：校准、成对裁剪、参数级去重、缓存稳定与手动折叠
 * ------------------------------------------------------------------ */

console.log('\n[23] 上下文压缩升级（缓存友好 / 校准 / LRU / 折叠）')
{
    const {
        SheetAgent, toWireMessage, dedupeReads, shrinkToolHistory
    } = await import('../../src/core/agent.js')

    // 1) ContextBudget.calibrate()：首轮直达、EMA 平滑、钳位 [0.6, 1.8]、reset 清零
    const cal = new ContextBudget({ limit: 10000 })
    cal.set('system', 'a'.repeat(400), { pinned: true }) // 100 tok
    const rawBefore = cal.used()
    const s1 = cal.calibrate(150, 100) // ratio = 1.5
    check('calibrate 首次校准按实际比值生效', s1 === 1.5 && cal.breakdown().calibrated === true, String(s1))
    check('calibrate 按缩放后更新 used()', cal.used() === Math.round(rawBefore * 1.5), String(cal.used()))
    const s2 = cal.calibrate(1000, 100) // clamped to 1.8 -> EMA (1.5 + 1.8) / 2 = 1.65
    check('calibrate 钳位与 EMA 平滑有效', s2 === 1.65, String(s2))
    cal.reset()
    check('reset 清除校准缩放系数', cal.tokenScale === 1 && cal.breakdown().calibrated === false)

    // 2) ContextBudget.trim() 成对裁剪 + droppedOut 导出
    const paired = new ContextBudget({ limit: 900, compactRatio: 0.5 })
    paired.set('system', 's'.repeat(40), { pinned: true })
    for (let i = 0; i < 10; i++) {
        paired.pushMessage({ role: 'user', content: `问题${i} ` + '字'.repeat(80) })
        paired.pushMessage({ role: 'assistant', content: `回答${i} ` + '答'.repeat(80) })
    }
    const droppedOut = []
    paired.trim({ keepTurns: 2, target: paired.compactTarget, droppedOut })
    const rolesOk = paired.history.every((m, idx) => idx === 0 || m.role !== paired.history[idx - 1].role)
    check('trim 成对裁剪保持 user/assistant 严格交替', rolesOk && paired.history[0].role === 'user',
        paired.history.map((m) => m.role).join(','))
    check('trim 保留首轮目标并在 droppedOut 返回被裁消息',
        /问题0/.test(paired.history[0].content) && droppedOut.length >= 2 && droppedOut.length % 2 === 0,
        `dropped=${droppedOut.length}`)

    // 3) dedupeReads 区分参数 & 覆盖新增只读工具
    const diffParams = [
        { role: 'tool', tool_call_id: '1', name: 'read_range', content: 'v1', _args: { address: 'A1:C20', formula: false }, _result: { sheet: 'S', address: 'A1:C20' } },
        { role: 'tool', tool_call_id: '2', name: 'read_range', content: 'v2', _args: { address: 'A1:C20', formula: true }, _result: { sheet: 'S', address: 'A1:C20', formulas: [['=A1']] } },
        { role: 'tool', tool_call_id: '3', name: 'read_range', content: 'v3', _args: { address: 'A1:C20', offset: 1 }, _result: { sheet: 'S', address: 'A1:C20', offset: 1 } },
        { role: 'tool', tool_call_id: '4', name: 'read_range', content: 'v4', _args: { address: 'A1:C20', offset: 50 }, _result: { sheet: 'S', address: 'A1:C20', offset: 50 } }
    ]
    check('dedupeReads 不误删值/公式双读与分页续读', dedupeReads(diffParams) === 0, JSON.stringify(diffParams.map((m) => m._deduped)))

    const traceDiffMode = [
        { role: 'tool', tool_call_id: 't1', name: 'trace_formula', content: 'p', _args: { address: 'B2', mode: 'precedents' }, _result: { sheet: 'S', address: 'B2' } },
        { role: 'tool', tool_call_id: 't2', name: 'trace_formula', content: 'd', _args: { address: 'B2', mode: 'dependents' }, _result: { sheet: 'S', address: 'B2' } }
    ]
    check('trace_formula 不同方向不互相去重', dedupeReads(traceDiffMode) === 0)

    const auditSame = [
        { role: 'tool', tool_call_id: 'a1', name: 'audit_range', content: 'old', _args: { address: 'A1:D10' }, _result: { sheet: 'S', address: 'A1:D10' } },
        { role: 'tool', tool_call_id: 'a2', name: 'audit_range', content: 'new', _args: { address: 'A1:D10' }, _result: { sheet: 'S', address: 'A1:D10' } }
    ]
    check('新增只读工具 audit_range 同参数重复读可去重', dedupeReads(auditSame) === 1 && /同一区域/.test(auditSame[0].content))

    // 4) shrinkToolHistory 保护最近 2 条工具结果原文
    const recentProtect = [{ role: 'assistant', content: null, tool_calls: [] }]
    for (let i = 0; i < 6; i++) {
        recentProtect.push({
            role: 'tool', tool_call_id: `p${i}`, name: 'read_range', content: 'x'.repeat(1000),
            _args: { address: `A${i + 1}` }, _result: { sheet: 'S', address: `A${i + 1}`, rows: 10 }
        })
    }
    shrinkToolHistory(recentProtect, { targetTokens: 100, keepRecent: 2 })
    const pTools = recentProtect.filter((m) => m.role === 'tool')
    check('shrinkToolHistory 保留最近 2 条工具结果原文不被压缩',
        pTools.slice(0, 4).every((m) => m.content.length < 300) &&
        pTools[4].content.length === 1000 && pTools[5].content.length === 1000,
        JSON.stringify(pTools.map((m) => m.content.length)))

    // 5) toWireMessage 剥离内部诊断字段
    const wired = toWireMessage({
        role: 'tool', tool_call_id: 'w1', name: 'read_range', content: 'ok',
        _result: { secret: 1 }, _args: { a: 1 }, _deduped: false
    })
    check('toWireMessage 剥离内部字段且保留协议字段',
        wired.role === 'tool' && wired.tool_call_id === 'w1' && wired.name === 'read_range' &&
        wired.content === 'ok' && !('_result' in wired) && !('_args' in wired) && !('_deduped' in wired))

    // 6) SheetAgent 技能 LRU、静态前缀稳定性、单调工具集、规则折叠 + 状态导出恢复
    const lruWps = makeWpsApp({ sheetNames: ['Sheet1'], docName: 'lru.xlsx' })
    const prevWinLru = globalThis.window
    globalThis.window = lruWps.window
    const ag = new SheetAgent({ sheetApi, config: { baseUrl: 'http://localhost', apiKey: '', model: 'm' } })
    const prompts = ['用公式求和', 'VLOOKUP 查找匹配', '按分数排序排名', '设置字体颜色和边框格式', '工作表重命名和删除']
    for (const q of prompts) ag._updateSkillsLru(q)
    check('活跃技能按 LRU 上限 <= 3 滑动淘汰', ag.skills.length <= 3 && ag.skills.length > 0, String(ag.skills.length))

    const static1 = ag.buildStaticSystemPrompt({ readOnly: false })
    ag.addTurn('问题一', '答复一', { tools: 1 })
    ag.addRecap('write_range', { address: 'A1' }, { affected: 1 })
    const static2 = ag.buildStaticSystemPrompt({ readOnly: false })
    check('buildStaticSystemPrompt 跨轮保持严格不可变以稳住 KV 缓存', static1 === static2)

    const t1 = ag._selectSessionTools('请写入公式求和').map((t) => t.function.name)
    const t2 = ag._selectSessionTools('请按分数排序').map((t) => t.function.name)
    check('_selectSessionTools 在同模式会话内单调扩展不回删工具',
        t1.every((n) => t2.includes(n)) && t2.length >= t1.length, `${t1.length} -> ${t2.length}`)

    // 灌入多轮对话后执行规则折叠 compact({ useLLM: false })
    ag.budget.pushMessage({ role: 'user', content: '原始总目标：整理毕业生表' })
    ag.budget.pushMessage({ role: 'assistant', content: '好的，我先看一下表结构。' })
    for (let i = 1; i <= 5; i++) {
        ag.budget.pushMessage({ role: 'user', content: `第 ${i} 轮口径约束：按专业汇总不要改原表` })
        ag.budget.pushMessage({ role: 'assistant', content: `第 ${i} 轮已完成统计列计算。` })
    }
    const cmpRes = await ag.compact({ useLLM: false, keepTurns: 2 })
    check('compact({ useLLM: false }) 成功折叠旧轮次并沉淀 memorySummary',
        cmpRes.compacted === true && cmpRes.usedLLM === false &&
        ag.memorySummary.length > 0 && ag.budget.history.length <= 6 &&
        /原始总目标/.test(ag.budget.history[0].content),
        JSON.stringify({ dropped: cmpRes.droppedMessages, hist: ag.budget.history.length }))

    const exportedCmp = ag.exportState()
    const ag2 = new SheetAgent({ sheetApi })
    ag2.importState(exportedCmp)
    check('memorySummary 随 exportState / importState 完整持久恢复',
        ag2.memorySummary === ag.memorySummary && ag2.renderRecap().includes('历史会话结构化摘要'))

    globalThis.window = prevWinLru
}

/* ------------------------------------------------------------------ *
 * [24] 图表与数据透视表（manage_chart / create_pivot / skill / 路由）
 * ------------------------------------------------------------------ */

console.log('\n[24] 图表与数据透视表（manage_chart / create_pivot / skill / 路由）')
{
    const { matchSkills } = await import('../../src/core/skills.js')
    const visWps = makeWpsApp({ sheetNames: ['销售明细', '部门汇总'], docName: 'visual.xlsx' })
    const prevWinVis = globalThis.window
    globalThis.window = visWps.window
    const visRunner = createToolRunner(sheetApi)

    sheetApi.write('销售明细!A1:D6', [
        ['部门', '品类', '数量', '销售额'],
        ['华东', '硬件', 10, 1000],
        ['华东', '软件', 5, 2500],
        ['华北', '硬件', 8, 800],
        ['华北', '软件', 2, 1200],
        ['华东', '硬件', 4, 400]
    ])
    sheetApi.write('部门汇总!A1:B3', [
        ['部门', '总销售额'],
        ['华东', 3900],
        ['华北', 2000]
    ])

    // 1) manage_chart: create / auto non-overlapping layout / list / delete
    const ch1 = await visRunner.__run('manage_chart', {
        address: '部门汇总!A1:B3',
        type: 'column',
        title: '各部门销售额',
        dataLabels: true,
        name: 'DeptSalesChart'
    })
    check('manage_chart create 成功创建原生柱状图',
        ch1.created === true && ch1.chartType === 'column' && ch1.chartName === 'DeptSalesChart' &&
        ch1.position.left >= 24 && ch1.position.top === 20,
        JSON.stringify(ch1))

    const ch2 = await visRunner.__run('manage_chart', {
        address: '部门汇总!A1:B3',
        type: 'pie',
        title: '占比'
    })
    check('同表第二个图表自动错位排布不重叠',
        ch2.created === true && ch2.chartType === 'pie' && ch2.position.top > ch1.position.top,
        JSON.stringify({ top1: ch1.position.top, top2: ch2.position.top }))

    // list 允许在 Chat 只读模式下执行；create/delete 被 EREADONLY 拦截
    const listedRo = await visRunner.__run('manage_chart', { action: 'list', sheet: '部门汇总' }, { readOnly: true })
    check('Chat 只读模式放行 manage_chart list 并正确返回 2 个图表',
        listedRo.count === 2 && listedRo.charts[0].title === '各部门销售额',
        JSON.stringify(listedRo))

    let roBlockedCreate = false
    try {
        await visRunner.__run('manage_chart', { address: '部门汇总!A1:B3', type: 'line' }, { readOnly: true })
    } catch (e) { roBlockedCreate = e.code === 'EREADONLY' }
    check('Chat 只读模式拦截 manage_chart create', roBlockedCreate)

    let roBlockedDel = false
    try {
        await visRunner.__run('manage_chart', { action: 'delete', sheet: '部门汇总', name: 'DeptSalesChart' }, { readOnly: true })
    } catch (e) { roBlockedDel = e.code === 'EREADONLY' }
    check('Chat 只读模式拦截 manage_chart delete', roBlockedDel)

    check('isDestructiveCall 识别 delete 图表为高危操作，create/list 非高危',
        isDestructiveCall('manage_chart', { action: 'delete', name: 'DeptSalesChart' }).destructive === true &&
        isDestructiveCall('manage_chart', { action: 'create', address: 'A1:B3' }).destructive === false &&
        isDestructiveCall('manage_chart', { action: 'list' }).destructive === false)

    const del1 = await visRunner.__run('manage_chart', { action: 'delete', sheet: '部门汇总', name: 'DeptSalesChart' })
    const listedAfterDel = await visRunner.__run('manage_chart', { action: 'list', sheet: '部门汇总' })
    check('manage_chart delete 按名删图成功且剩余数量正确',
        del1.deleted === true && listedAfterDel.count === 1)

    let missingErr = false
    try {
        await visRunner.__run('manage_chart', { action: 'delete', sheet: '部门汇总', name: 'NotExist' })
    } catch (e) { missingErr = e.code === 'ENOENT' }
    check('manage_chart 删除不存在图表返回 ENOENT', missingErr)

    let tinyChartErr = false
    try {
        await visRunner.__run('manage_chart', { address: '部门汇总!A1' })
    } catch (e) { tinyChartErr = e.code === 'EARGS' }
    check('manage_chart 单格区域返回 EARGS', tinyChartErr)

    // 2) create_pivot: native / matrix / auto-fallback
    const pvNative = await visRunner.__run('create_pivot', {
        address: '销售明细!A1:D6',
        rows: ['部门'],
        columns: ['品类'],
        values: [{ column: '销售额', fn: 'sum' }],
        target: '原生透视!A1',
        name: 'SalesPivot'
    })
    check('create_pivot 默认 auto 在支持原生接口时走 native 模式',
        pvNative.mode === 'native' && pvNative.sheet === '原生透视' &&
        visWps.sheet('原生透视').PivotTables().Count === 1,
        JSON.stringify(pvNative))

    // 模拟宿主不支持 PivotCaches 时自动降级 matrix
    visWps.wb._disableNativePivot = true
    const pvFallback = await visRunner.__run('create_pivot', {
        address: '销售明细!A1:D6',
        rows: ['部门'],
        columns: ['品类'],
        values: [{ column: '销售额', fn: 'sum' }],
        target: '矩阵透视!A1'
    })
    const mat = sheetApi.read(`矩阵透视!${pvFallback.address}`).values
    // 列头排序（locale zh-CN）：硬件 / 软件，行排序：华北 / 华东
    // 华北: 硬件 800, 软件 1200, 行合计 2000; 华东: 硬件 1400, 软件 2500, 行合计 3900; 总计 2200, 3700, 5900
    check('create_pivot 在 PivotCaches 不可用时自动降级 matrix 且交叉计算与合计准确',
        pvFallback.mode === 'matrix' && !!pvFallback.fallbackReason &&
        mat[3][0] === '总计' && mat[3][mat[3].length - 1] === 5900 &&
        mat.some((row) => row[0] === '华东' && row[row.length - 1] === 3900) &&
        mat.some((row) => row[0] === '华北' && row[row.length - 1] === 2000),
        JSON.stringify(mat))

    let badColErr = false
    try {
        await visRunner.__run('create_pivot', {
            address: '销售明细!A1:D6',
            rows: ['不存在的列'],
            values: [{ column: '销售额', fn: 'sum' }],
            mode: 'matrix'
        })
    } catch (e) { badColErr = e.code === 'ENOENT' }
    check('create_pivot 传入不存在列名返回 ENOENT', badColErr)

    // 3) 按需路由与常驻预算不变性 + skill 命中
    const baseNames = selectTools('你好').map((t) => t.function.name)
    const chartNames = selectTools('帮我按部门画个柱状图').map((t) => t.function.name)
    const pivotNames = selectTools('给销售明细做一个数据透视表').map((t) => t.function.name)
    check('manage_chart / create_pivot 不占常驻预算且按意图精准路由',
        !baseNames.includes('manage_chart') && !baseNames.includes('create_pivot') &&
        chartNames.includes('manage_chart') && pivotNames.includes('create_pivot'))

    const hitVisSkill = matchSkills('帮我画折线图并生成透视表')
    check('chart-pivot 技能可被图表/透视表关键词命中',
        hitVisSkill.some((s) => s.id === 'chart-pivot'),
        JSON.stringify(hitVisSkill.map((s) => s.id)))

    globalThis.window = prevWinVis
}

/* ------------------------------------------------------------------ *
 * [25] WPS Word Agent（word.js / word-tools / 存档回退 / 跨应用拉数）
 * ------------------------------------------------------------------ */

console.log('\n[25] WPS Word Agent（双宿主内核 / 工具护栏 / 存档回退 / 跨应用拉数）')
{
    const http = await import('node:http')
    const { detectHostApp, isWordHost } = await import('../../src/core/host.js')
    const { default: wordApi } = await import('../../src/core/word.js')
    const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
    const {
        WORD_TOOL_SCHEMAS, createWordAgentOptions, isWordReadOnlyTool, isWordDestructiveCall,
        matchWordSkills
    } = await import('../../src/core/word-tools.js')
    const { SheetAgent } = await import('../../src/core/agent.js')

    const prevWinW = globalThis.window
    const wordMock = installMockWordApplication({ force: true })

    check('host.js 准确识别 Word 宿主', detectHostApp() === 'wps' && isWordHost() === true)

    const info = wordApi.docInfo()
    check('word.docInfo 返回段落、字数、表格数与大纲标题',
        info.open === true && info.kind === 'word' && info.paragraphs >= 9 &&
        info.tables === 1 && info.headings.length >= 4,
        JSON.stringify({ paras: info.paragraphs, tables: info.tables, headings: info.headings.length }))

    const ctxText = wordApi.context()
    check('word.context 包含文档规模与大纲目录',
        /文档大纲/.test(ctxText) && /一、总体销售表现概述/.test(ctxText))

    const rd = wordApi.readDoc({ startPara: 1, endPara: 3 })
    check('word.readDoc 分页读取正确（去除尾部 \\r）',
        rd.paragraphs.length === 3 && rd.hasMore === true && rd.nextStartPara === 4 &&
        !/\r$/.test(rd.paragraphs[0].text))

    const sr = wordApi.searchDoc({ query: '华北区' })
    check('word.searchDoc 搜索命中预期段落',
        sr.totalHits >= 1 && sr.hits[0].index === 5)

    const tbl = wordApi.readWordTable({ tableIndex: 1 })
    check('word.readWordTable 读取原生表格且剥离控制符',
        tbl.rows === 4 && tbl.cols === 3 && tbl.data[0][0] === '部门' && tbl.data[1][2] === '25600',
        JSON.stringify(tbl.data[0]))

    const aud = wordApi.auditDoc()
    check('word.auditDoc 检出预设连续空行',
        aud.issueCount >= 1 && aud.issues.consecutiveEmptyParagraphs.length >= 1,
        JSON.stringify(aud.issues))

    // 存档抓取 → 修改 → Diff → 回退恢复
    const cpWord = wordApi.captureDocCheckpoint({ label: '测试改前存档' })
    const origCount = cpWord.paragraphs

    wordApi.insertHeading({ text: '四、季度附录', level: 2 })
    wordApi.insertText({ text: '第一段新增说明。\n第二段新增说明。' })
    wordApi.replaceParagraph({ index: 3, text: '已改写第三段。' })
    wordApi.insertWordTable({ headers: ['项目', '数值'], data: [['测试A', '100']] })
    wordApi.formatParagraphs({ startPara: 3, endPara: 3, bold: true, size: 12 })

    const diffW = wordApi.diffDocCheckpoint(cpWord)
    check('word 编辑生效且 diffDocCheckpoint 检出差异',
        diffW.changedParagraphs >= 3 && wordApi.docInfo().paragraphs === origCount + 3 &&
        wordApi.docInfo().tables === 2,
        JSON.stringify({ diff: diffW.changedParagraphs, paras: wordApi.docInfo().paragraphs }))

    wordApi.replaceDocText({ find: '已改写', replace: '二次替换' })
    check('word.replaceDocText 全文替换生效',
        wordApi.searchDoc({ query: '二次替换' }).totalHits === 1)

    wordApi.deleteParagraphs({ startPara: origCount + 1, endPara: origCount + 3 })
    check('word.deleteParagraphs 删除新增段落正确',
        wordApi.docInfo().paragraphs === origCount)

    wordApi.restoreDocCheckpoint(cpWord)
    const diffAfter = wordApi.diffDocCheckpoint(cpWord)
    check('restoreDocCheckpoint 完整还原 Word 段落与大纲',
        diffAfter.changedParagraphs === 0 && wordApi.readDoc({ startPara: 3, endPara: 3 }).paragraphs[0].text.includes('华东'),
        JSON.stringify(diffAfter))

    // Word 工具集 + Chat 只读护栏 + 高危识别 + 跨应用 pull_sheet_data
    const noBadWordProps = WORD_TOOL_SCHEMAS.every((t) => {
        if (!t.function.description || t.function.description.length < 8) return false
        const props = t.function.parameters?.properties || {}
        return Object.values(props).every((v) => v && (v.description || v.enum || v.type === 'object'))
    })
    check('WORD_TOOL_SCHEMAS 全部工具与参数描述完备', noBadWordProps)

    check('isWordReadOnlyTool 与 isWordDestructiveCall 判定准确',
        isWordReadOnlyTool('read_doc') && isWordReadOnlyTool('pull_sheet_data') &&
        !isWordReadOnlyTool('insert_text') &&
        isWordDestructiveCall('delete_paragraphs', { startPara: 2, endPara: 4 }).destructive &&
        isWordDestructiveCall('replace_doc_text', { find: 'a', replace: 'b' }).destructive)

    // 起一个临时 HTTP 服务验证 pull_sheet_data 跨应用拉取
    const stubSrv = http.createServer((req, res) => {
        res.writeHead(200, { 'Content-Type': 'application/json' })
        if (req.url === '/api/sheets') {
            res.end(JSON.stringify({ ok: true, result: { sheets: ['销售明细', '部门汇总'] } }))
            return
        }
        res.end(JSON.stringify({ ok: true, result: { rows: 2, values: [['部门', '金额'], ['华东', 25600]] } }))
    })
    await new Promise((r) => stubSrv.listen(0, '127.0.0.1', r))
    const stubPort = stubSrv.address().port

    const wordOpts = createWordAgentOptions(wordApi, {
        serviceBase: `http://127.0.0.1:${stubPort}`
    })
    const wAgent = new SheetAgent(wordOpts)

    let roBlockedWord = false
    try {
        await wAgent.runner.__run('insert_text', { text: '禁止改写' }, { readOnly: true })
    } catch (e) { roBlockedWord = e.code === 'EREADONLY' }
    check('Word Chat 只读模式拦截 insert_text 写操作', roBlockedWord)

    const pulled = await wAgent.runner.__run('pull_sheet_data', { action: 'sheets' }, { readOnly: true })
    check('pull_sheet_data 跨应用拉取 WPS 表格清单成功',
        Array.isArray(pulled.sheets) && pulled.sheets.includes('部门汇总'),
        JSON.stringify(pulled))

    await new Promise((r) => stubSrv.close(r))

    check('Word 按需技能可命中跨应用协同与排版技能',
        matchWordSkills('从隔壁表格拉取统计写一份排版规范的报告').some((s) => s.id === 'sheet-to-word'))

    check('Word Agent buildStaticSystemPrompt 保持 Word 专属静态前缀',
        wAgent.buildStaticSystemPrompt({ readOnly: false }).includes('WPS 文字（Word）') &&
        wAgent.buildStaticSystemPrompt({ readOnly: true }).includes('Chat 只读模式'))

    // 测试 Word 升级能力：原地提升标题、清洗网页残留样式、定点插入着色、倒序批量删段、分页符、目录域、全面审计与读去重
    wordApi.insertText({
        text: [
            '目录',
            '1  引言',
            '2  现状分析',
            '3  参考文献',
            '1 引言',
            '正文包含引用【1】，但末尾暂无条目。',
            '网页粘贴段落样式残留测试。',
            '待删冗余A',
            '保留段落B',
            '待删冗余C',
            '参考文献'
        ].join('\n'),
        position: 'end'
    })
    const docPre = wordMock.app.ActiveDocument
    const baseCnt = docPre.Paragraphs.Count
    const webIdx = baseCnt - 4
    docPre.Paragraphs.Item(webIdx).Style = '普通(网站)'
    const auditBefore = wordApi.auditDoc()
    check('auditDoc 检出网页残留样式(dirtyStyles)', (auditBefore.issues?.dirtyStyles || []).some(d => d.index === webIdx && /普通\(网站\)/.test(d.style)), JSON.stringify(auditBefore.issues?.dirtyStyles))
    check('auditDoc 检出伪文本目录(fakeTocParagraphs)', (auditBefore.issues?.fakeTocParagraphs || []).length >= 3, JSON.stringify(auditBefore.issues?.fakeTocParagraphs))
    check('auditDoc 检出悬空引用(danglingCitations)', (auditBefore.issues?.danglingCitations || []).includes(1), JSON.stringify(auditBefore.issues?.danglingCitations))

    // 1) 原地提升既有段落为标题并加段前分页 + 清洗网页样式回正文
    const introIdx = baseCnt - 6
    const refIdx = baseCnt
    const promo = wordApi.formatParagraphs({ paragraphs: [introIdx, refIdx], headingLevel: 1, pageBreakBefore: true })
    check('formatParagraphs 原地提升多段标题且未新增段落', promo.formatted === 2 && promo.headingsCount >= 2 && docPre.Paragraphs.Count === baseCnt)
    check('formatParagraphs 原地设置 PageBreakBefore 与 OutlineLevel', Boolean(docPre.Paragraphs.Item(introIdx).Format.PageBreakBefore) && docPre.Paragraphs.Item(introIdx).Format.OutlineLevel === 1)
    const cleanWeb = wordApi.formatParagraphs({ match: '网页粘贴段落样式残留', style: '正文' })
    check('formatParagraphs 将普通(网站)清洗回正文并重置大纲级', cleanWeb.formatted === 1 && docPre.Paragraphs.Item(webIdx).Style === '正文' && docPre.Paragraphs.Item(webIdx).Format.OutlineLevel === 10)

    // 2) 非末尾定点 insertText(level) 应作用于实际插入段而非文末
    const refStyleBefore = docPre.Paragraphs.Item(refIdx).Style
    const midIns = wordApi.insertText({ text: '2.1 小节动态插入', position: 'after', paraIndex: introIdx, level: 2 })
    check('insertText(position=after,level=2) 正中插入且不误改文末段落样式',
        midIns.paragraphsAdded === 1 &&
        docPre.Paragraphs.Item(introIdx + 1).Format.OutlineLevel === 2 &&
        docPre.Paragraphs.Item(docPre.Paragraphs.Count).Style === refStyleBefore)

    // 3) 分页符 & 原生 Word 目录域
    const brRes = wordApi.insertBreak({ type: 'page', match: '参考文献', position: 'before' })
    check('insertBreak 按 match 锚点插入分页符', brRes.breakType === 'page' && docPre._breaks.length >= 1)
    const tocIns = wordApi.insertToc({ action: 'insert', match: '目录', position: 'after', upperLevel: 1, lowerLevel: 3 })
    const tocUpd = wordApi.insertToc({ action: 'update' })
    check('insertToc 插入与更新原生 TablesOfContents 目录域', tocIns.tocCount === 1 && tocUpd.tocCount === 1 && docPre.TablesOfContents.Count === 1)

    // 4) 多段倒序删除不串行漂移
    const delA = wordApi.searchDoc({ query: '待删冗余A' }).hits[0].index
    const delC = wordApi.searchDoc({ query: '待删冗余C' }).hits[0].index
    const multiDel = wordApi.deleteParagraphs({ paragraphs: [delA, delC] })
    const keepHits = wordApi.searchDoc({ query: '保留段落B' }).hits
    check('deleteParagraphs 多段倒序删除保留目标不越界', multiDel.deleted === 2 && keepHits.length === 1 && wordApi.searchDoc({ query: '待删冗余' }).hits.length === 0)

    // 5) 删除包含「目录」应触发依赖保护拦截；仅删 3 条手工假目录行 + 补全参考文献后问题归零
    let tocGuardBlocked = false
    try { wordApi.deleteParagraphs({ match: '目录', count: 4 }) } catch (e) { tocGuardBlocked = e.code === 'ECONFIRM_REQUIRED' && e.tocAffected === true }
    check('deleteParagraphs 删除目录关联段落触发 ECONFIRM_REQUIRED 保护', tocGuardBlocked)
    wordApi.deleteParagraphs({ match: '1  引言', count: 3 })
    wordApi.insertText({ text: '[1] 测试文献条目。', position: 'end' })
    const auditClean = wordApi.auditDoc()
    check('auditDoc 在真实目录域+文献补全+清洗后问题归零',
        (auditClean.issues?.dirtyStyles || []).length === 0 &&
        (auditClean.issues?.fakeTocParagraphs || []).length === 0 &&
        (auditClean.issues?.danglingCitations || []).length === 0,
        JSON.stringify(auditClean.issues))

    // 6) dedupeReads 对等同参数 read_doc({}) 与 read_doc({ startPara: 1 }) 去重
    const { dedupeReads } = await import('../../src/core/agent.js')
    const { WORD_READ_ONLY_TOOLS, buildWordSelectionBlock, createWordToolRunner } = await import('../../src/core/word-tools.js')
    const msgs = [
        { role: 'tool', name: 'read_doc', _args: {}, _result: { startPara: 1, endPara: 38, doc: 'a.docx' }, content: '{"paragraphs":[...]}' },
        { role: 'tool', name: 'read_doc', _args: { startPara: 1 }, _result: { startPara: 1, endPara: 38, doc: 'a.docx' }, content: '{"paragraphs":[...]}' }
    ]
    const dedupedCnt = dedupeReads(msgs, WORD_READ_ONLY_TOOLS)
    check('dedupeReads 去重重复的 read_doc 全文/同范围调用', dedupedCnt === 1 && msgs[0]._deduped === true && !msgs[1]._deduped, `cnt=${dedupedCnt}`)

    // 7) 章节块(section+scope)、超长正文防误设标题、模糊 match 与候选返回
    const longBodyText = '中午下课后，我们走到食堂二楼窗口排队打饭，大家边聊课程边看称重屏幕上的营养标签和价格汇总。这是超过七十字的一段典型论述性正文内容用于验证防误设标题保护。'
    wordApi.insertText({ text: longBodyText, position: 'after', match: '2.1 小节动态插入' })
    let overlongBlocked = false
    try { wordApi.formatParagraphs({ match: '中午下课后，我们走到食堂', headingLevel: 1 }) } catch (e) { overlongBlocked = e.code === 'EARGS' }
    check('formatParagraphs 阻止将超长正文论述误设为 H1 标题', overlongBlocked)

    const secRead = wordApi.readDoc({ section: '1 引言' })
    const secBodyFmt = wordApi.formatParagraphs({ section: '1 引言', scope: 'body', firstLineIndent: 24 })
    const subStillH2 = wordApi.searchDoc({ query: '2.1 小节动态插入' }).hits[0].level === 2
    check('readDoc/formatParagraphs 按章节块与 scope="body" 隔离操作且不降级子标题',
        secRead.paragraphs.length >= 2 && secBodyFmt.formatted >= 1 && subStillH2)

    const fuzzyIdx = wordApi.replaceParagraph({ match: '1引言', text: '1 引言（已核对）', preserveStyle: true })
    let candErr = null
    try { wordApi.replaceParagraph({ match: '一段完全不存在于文档中的文字内容xyz', text: 'noop' }) } catch (e) { candErr = e }
    check('resolveParaIndex 支持去空格模糊匹配并在未命中时返回 top3 candidates',
        fuzzyIdx.replaced === true && Array.isArray(candErr?.candidates) && candErr.candidates.length === 3)

    // 8) 富选区定位（单字选中也能定位段落号、偏移与上下文）
    const introCurIdx = wordApi.searchDoc({ query: '1 引言' }).hits[0].index
    wordMock.setSelection(introCurIdx, { text: '引', offset: 2 })
    const snap = wordApi.selectionSnapshot()
    const selBlock = buildWordSelectionBlock(snap)
    check('selectionSnapshot + buildWordSelectionBlock 对单字选中返回段号与上下文',
        snap?.paraIndex === introCurIdx && snap?.offsetInPara === 2 && selBlock.includes(`P${introCurIdx}`) && selBlock.includes('所在段落全文预览'),
        JSON.stringify(snap))

    // 9) 删除保护(dryRun + ECONFIRM_REQUIRED + undo_doc)、字数降幅审计与空章节检查
    wordApi.insertHeading({ text: '空章占位测试', level: 1, position: 'end' })
    const audEmptyH = wordApi.auditDoc()
    check('auditDoc 检出无正文空章节(emptyHeadings)', (audEmptyH.issues?.emptyHeadings || []).some((h) => h.heading === '空章占位测试'))

    wordApi.resetDocBaseline()
    const allBeforeDel = wordApi.docInfo()
    const bulkRange = { startPara: Math.max(2, allBeforeDel.paragraphs - 5), endPara: allBeforeDel.paragraphs }
    const dryRes = wordApi.deleteParagraphs({ ...bulkRange, dryRun: true })
    let bulkBlocked = false
    try { wordApi.deleteParagraphs(bulkRange) } catch (e) { bulkBlocked = e.code === 'ECONFIRM_REQUIRED' }
    check('deleteParagraphs 支持 dryRun 预览且大比例删除拦截并报 ECONFIRM_REQUIRED',
        dryRes.dryRun === true && dryRes.deletedWords > 0 && bulkBlocked)

    const delExec = wordApi.deleteParagraphs({ ...bulkRange, confirmDelete: true })
    const audDrop = wordApi.auditDoc()
    check('confirmDelete 后字数骤降在 auditDoc 触发 contentLossAlert（issueCount > 0）',
        delExec.deleted >= 2 && Boolean(audDrop.issues?.contentLossAlert) && audDrop.issueCount > 0)

    const undone = wordApi.undoDoc()
    check('undoDoc 从自动快照一键完整还原被删段落与字数',
        undone.undone === true && wordApi.docInfo().paragraphs === allBeforeDel.paragraphs && wordApi.docInfo().words === allBeforeDel.words)

    // 10) Word runner：read_doc 游标防重复 + batch 默认 stopOnError/禁混用/失败自动回滚 + buildDocNotice 不误报"新增表"
    const wRunner = createWordToolRunner(wordApi)
    const r1 = await wRunner.__run('read_doc', {})
    const r2 = await wRunner.__run('read_doc', {})
    check('word runner read_doc 重复读取未变更全文返回 alreadyInContext 而非盲目阻断',
        Array.isArray(r1.paragraphs) && r2.alreadyInContext === true)

    let mixBlocked = false
    try {
        await wRunner.batch({ operations: [{ tool: 'delete_paragraphs', args: { match: '保留段落B' } }, { tool: 'format_paragraphs', args: { startPara: 2, bold: true } }] })
    } catch (e) { mixBlocked = e.code === 'EARGS' }
    check('Word batch 禁止同批内「删段后接数字段号」提前报 EARGS', mixBlocked)

    const parasPreRollback = wordApi.docInfo().paragraphs
    const rbBatch = await wRunner.batch({
        operations: [
            { tool: 'insert_text', args: { text: '事务测试临时段', position: 'end' } },
            { tool: 'replace_paragraph', args: { match: '绝对不存在的事务失败锚点zzz', text: 'x' } }
        ]
    })
    check('Word batch 默认 stopOnError=true 且中途失败自动回滚(rolledBack)',
        rbBatch.stopped === true && rbBatch.rolledBack === true && wordApi.docInfo().paragraphs === parasPreRollback)

    const noticeAgent = new SheetAgent(wordOpts)
    noticeAgent.buildDocNotice()
    wordApi.deleteParagraphs({ ...bulkRange, confirmDelete: true })
    const wordNotice = noticeAgent.buildDocNotice()
    wordApi.undoDoc()
    check('buildDocNotice 对 Word 汇报段落/字数降幅警示且不误报"新增表"',
        wordNotice.includes('文档状态变化') && wordNotice.includes('undo_doc') && !wordNotice.includes('新增表') && !wordNotice.includes('read_range'))

    wordMock.setReadOnly(true)
    let wordRoErr = false
    try { wordApi.insertText({ text: '只读不能写' }) } catch (e) { wordRoErr = e.code === 'EREADONLY' }
    check('Word 只读文档拒绝写入并返回 EREADONLY', wordRoErr)

    globalThis.window = prevWinW
}

/* ------------------------------------------------------------------ *
 * [26] WPS Word 五轮全功能增强（参考 lc2panda/wps-skills 并超越）
 * ------------------------------------------------------------------ */
console.log('\n[26] WPS Word 五轮全功能增强（生命周期 / 排版布局 / 表格与智能填槽 / 校对修订批注 / 路由与 Bridge）')
{
    const { default: wordApi } = await import('../../src/core/word.js')
    const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
    const {
        WORD_TOOL_SCHEMAS, WORD_TOOL_NAMES, isWordReadOnlyTool, isWordDestructiveCall,
        selectWordTools, createWordToolRunner, matchWordSkills
    } = await import('../../src/core/word-tools.js')
    const { BridgeClient } = await import('../../src/core/bridge.js')
    const prevWin26 = globalThis.window
    const mock26 = installMockWordApplication({ force: true })
    const doc26 = mock26.app.ActiveDocument

    // Schema 完备性与规模
    const badSchema = WORD_TOOL_SCHEMAS.some((t) => {
        if (!t.function?.name || !t.function?.description || t.function.description.length < 8) return true
        const props = t.function.parameters?.properties || {}
        return Object.values(props).some((v) => !v || (!v.description && !v.enum && v.type !== 'object'))
    })
    check('五轮升级后 WORD_TOOL_SCHEMAS 覆盖 35 个工具且描述完备',
        WORD_TOOL_NAMES.length >= 35 && !badSchema,
        `count=${WORD_TOOL_NAMES.length}, bad=${badSchema}`)

    // Round 1: 生命周期 + 精准查找/读范围/范围替换 + 正则替换 + 多步撤销
    wordApi.manageDoc({ action: 'new', title: '临时新建文档' })
    wordApi.manageDoc({ action: 'save_as', filePath: 'D:/tmp/test.docx' })
    wordApi.manageDoc({ action: 'export_pdf', filePath: 'D:/tmp/test.pdf' })
    const docsOpen = wordApi.manageDoc({ action: 'list_open' })
    wordApi.manageDoc({ action: 'close' })
    const stats = wordApi.manageDoc({ action: 'stats' })
    check('Round1 manage_doc 支持多文档新建/另存/导PDF/关闭/字数统计',
        docsOpen.count === 2 && docsOpen.documents[1].name === 'test.docx' && stats.cjkChars > 40 && stats.tables === 1)

    const fp26 = wordApi.findPositions({ findText: '华北区' })
    const hit26 = fp26.results[0]
    const rrRead = wordApi.readRange({ start: hit26.start, end: hit26.end })
    wordApi.replaceRange({ start: hit26.start, end: hit26.end, text: '西北区', expectedText: '华北区' })
    const pCntBefore = wordApi.docInfo().paragraphs
    wordApi.replaceParagraph({ index: 3, text: '段落替换不合并测试' })
    const drRep = wordApi.replaceDocText({ find: '华[东南]区', replace: '重点区', regex: true, dryRun: true })
    const tbRep = wordApi.replaceDocText({ find: '华东区', replace: '华东大区', scope: 'all' })
    check('Round1 find_positions/read_range/replace_range/不合并段/正则预览与表内替换生效',
        rrRead.text === '华北区' && wordApi.docInfo().paragraphs === pCntBefore &&
        drRep.dryRun && drRep.replaced >= 2 && tbRep.matchedCells >= 1)
    wordApi.undoDoc({ steps: 2 })

    // Round 2: 高级排版 / 行内格式化 / 格式刷 / 页面布局 / 页眉页脚页码 / 公文预设 / 域更新
    wordApi.formatParagraphs({
        startPara: 3, endPara: 3,
        fontNameEastAsia: '宋体', fontNameAscii: 'Times New Roman',
        underline: 'double', strikethrough: true, highlight: 'yellow',
        lineSpacingRule: 'exact', lineSpacing: 28, hangingIndent: 21,
        shadingColor: '#F3F4F6', borderBottom: true, listType: 'bullet'
    })
    const p3Fmt = doc26.Paragraphs.Item(3)
    const p3BeforeFont = p3Fmt.Range.Font.NameFarEast
    const p3BeforeIndent = p3Fmt.Format.FirstLineIndent
    const inlineRes = wordApi.formatTextRange({ find: '华东', bold: true, color: '#FF0000', superscript: true })
    const cfRes = wordApi.copyFormat({ fromPara: 3, paragraphs: [5] })
    const psRes = wordApi.setPageSetup({ paperSize: 'A4', orientation: 'landscape', marginTop: 2, unit: 'cm', columns: 2, differentFirstPage: true })
    wordApi.insertBreak({ type: 'section_next' })
    wordApi.manageHeaderFooter({ action: 'set', target: 'header', section: 1, text: '机密报告页眉', align: 'right', borderBottom: true })
    const pnRes = wordApi.manageHeaderFooter({ action: 'add_page_number', target: 'footer', pageNumberFormat: 'dash' })
    const preDry = wordApi.applyDocPreset({ preset: 'official', dryRun: true })
    const preRun = wordApi.applyDocPreset({ preset: 'official', headerText: '公文头' })
    check('Round2 高级排版/行内格式/格式刷/页面分栏/页眉页码/GB/T9704公文预设生效',
        p3BeforeFont === '宋体' && p3BeforeIndent === -21 &&
        inlineRes.formattedCount >= 1 && cfRes.formatted === 1 &&
        psRes.pageSetup.orientation === 'landscape' && psRes.pageSetup.columns === 2 &&
        pnRes.preview === '— {PAGE} —' && preDry.dryRun && preRun.preset === 'official' &&
        doc26.Paragraphs.Item(3).Range.Font.NameFarEast === '仿宋_GB2312')
    wordApi.undoDoc()

    // Round 3: 原生表格全功能 + 三线表 + 智能填槽 + 书签重建 + 图片/超链接/脚注尾注/题注/列表
    const nt3 = wordApi.insertWordTable({
        headers: ['指标', '数值'],
        data: [['营收', '200'], ['利润', '50'], ['毛利', '120']],
        stylePreset: 'three_line',
        caption: '关键指标表'
    })
    wordApi.manageWordTable({ action: 'add_row', tableIndex: nt3.tableIndex, values: ['成本', '80'] })
    wordApi.manageWordTable({ action: 'add_col', tableIndex: nt3.tableIndex, values: ['备注', 'A', 'B', 'C', 'D'] })
    wordApi.manageWordTable({ action: 'sort', tableIndex: nt3.tableIndex, column: '数值', order: 'desc' })
    const csv3 = wordApi.manageWordTable({ action: 'to_csv', tableIndex: nt3.tableIndex }).csv
    wordApi.manageWordTable({ action: 'merge_cells', tableIndex: nt3.tableIndex, startRow: 2, startCol: 1, endRow: 2, endCol: 2 })
    const mergedRd = wordApi.readWordTable({ tableIndex: nt3.tableIndex })
    wordApi.manageWordTable({ action: 'split_cell', tableIndex: nt3.tableIndex, row: 2, col: 1, numRows: 1, numCols: 2 })
    wordApi.manageWordTable({ action: 'delete', tableIndex: nt3.tableIndex })
    check('Round3 原生表格三线表/增删行列/排序/CSV/合并拆分/删除生效',
        csv3.includes('指标,数值,备注') && mergedRd.mergedCellsSkipped >= 1 && wordApi.manageWordTable({ action: 'list' }).count === 1)

    wordApi.insertText({ text: '项目名：{{proj}}\n甲方：____\n编号：' })
    const ftIdx = wordApi.insertWordTable({ headers: ['栏位', '内容'], data: [['联系人', '']] }).tableIndex
    const sfRes = wordApi.smartFillField({
        fields: [
            { keyword: 'proj', value: '智慧楼宇' },
            { keyword: '甲方', value: '阳光集团' },
            { keyword: '编号', value: 'HT-2026-88' },
            { keyword: '联系人', value: '李四' }
        ]
    })
    check('Round3 smart_fill_field 批量自动识别占位符/下划线/冒号/表格右邻格',
        sfRes.filled === 4 && wordApi.readWordTable({ tableIndex: ftIdx }).data[1][1] === '李四' &&
        wordApi.findPositions({ findText: '智慧楼宇' }).count === 1)

    wordApi.manageBookmarks({ action: 'add', name: 'bm_title', match: '一、总体销售表现概述' })
    wordApi.manageBookmarks({ action: 'replace', name: 'bm_title', text: '一、整体销售概览' })
    const img3 = wordApi.insertImage({ path: 'C:/demo/a.png', width: 10, unit: 'cm', caption: '趋势图' })
    wordApi.manageHyperlinks({ action: 'add', url: 'https://example.com', text: '参考页' })
    wordApi.manageNotes({ action: 'add', type: 'footnote', text: '财务口径说明', match: '二、分区域业务对比' })
    wordApi.manageLists({ action: 'apply', listType: 'number', paragraphs: [3, 5] })
    check('Round3 书签替换重建/插图题注/超链接/脚注/列表管理生效',
        wordApi.manageBookmarks({ action: 'read', name: 'bm_title' }).text === '一、整体销售概览' &&
        img3.imagesCount === 1 && wordApi.manageHyperlinks({ action: 'list' }).count === 1 &&
        wordApi.manageNotes({ action: 'list', type: 'footnote' }).count === 1 &&
        wordApi.manageLists({ action: 'list' }).runs.length >= 1)

    // Round 4: 中文校对(带叠词白名单) + 修订模式 + 批注协作
    const prOk = wordApi.proofreadDoc({ text: '谢谢大家，请慢慢看看各个部门的材料，确保人人都能稳稳落实。' })
    const prBad = wordApi.proofreadDoc({ text: '做为负责人，截止目前布署系统，，做的很好，飞快的推进。。目的是为了在次提速（未闭合，这样子搞定！', mode: 'formal' })
    const badTypes = new Set(prBad.issues.map((x) => x.type))
    wordApi.trackChanges({ action: 'enable' })
    wordApi.insertText({ text: '截止目前，布署做的很好，，请登录系统。' })
    const autoPr = wordApi.proofreadDoc({ autoFix: true, annotateAsComments: true })
    const revCnt = wordApi.trackChanges({ action: 'list' }).count
    wordApi.trackChanges({ action: 'accept_all' })
    wordApi.trackChanges({ action: 'disable' })
    wordApi.manageComments({ action: 'reply', index: 1, text: '已确认修改' })
    wordApi.manageComments({ action: 'resolve', index: 1 })
    check('Round4 校对引擎零误报叠词/检出全类型/自动修复/修订留痕与批注回复解决',
        prOk.issueCount === 0 && badTypes.has('错别字') && badTypes.has('的得混淆') && badTypes.has('标点未配对') && badTypes.has('口语化') &&
        autoPr.fixedCount >= 3 && revCnt >= 1 && wordApi.manageComments({ action: 'list' }).comments[0].resolved === true)

    // Round 5: action 级只读护栏 / 高危判定 / 意图动态工具路由 / Bridge 注册完整性
    const r26 = createWordToolRunner(wordApi)
    let roBlockTbl = false
    try { await r26.__run('manage_word_table', { action: 'delete', tableIndex: 1 }, { readOnly: true }) } catch (e) { roBlockTbl = e.code === 'EREADONLY' }
    let roBlockPr = false
    try { await r26.__run('proofread_doc', { autoFix: true }, { readOnly: true }) } catch (e) { roBlockPr = e.code === 'EREADONLY' }
    const roAllowStats = await r26.__run('manage_doc', { action: 'stats' }, { readOnly: true })
    const roAllowPr = await r26.__run('proofread_doc', { mode: 'standard' }, { readOnly: true })
    check('Round5 action 级 Chat 只读护栏精准放行读动作并拦截写动作',
        roBlockTbl && roBlockPr && roAllowStats.paragraphs > 0 && typeof roAllowPr.issueCount === 'number' &&
        isWordReadOnlyTool('manage_word_table', { action: 'list' }) && !isWordReadOnlyTool('manage_word_table', { action: 'write_cell' }) &&
        isWordDestructiveCall('track_changes', { action: 'accept_all' }).destructive &&
        isWordDestructiveCall('manage_word_table', { action: 'delete', tableIndex: 1 }).destructive &&
        isWordDestructiveCall('manage_comments', { action: 'delete_all' }).destructive)

    const roTools = selectWordTools('', { readOnly: true }).map((t) => t.function.name)
    const layoutTools = selectWordTools('帮我设置A4横向页边距和页眉页码').map((t) => t.function.name)
    const proofTools = selectWordTools('开启修订模式并校对错别字加批注').map((t) => t.function.name)
    check('Round5 selectWordTools 与 matchWordSkills 按意图精准路由',
        !roTools.includes('insert_text') && layoutTools.includes('set_page_setup') && layoutTools.includes('manage_header_footer') &&
        proofTools.includes('proofread_doc') && proofTools.includes('track_changes') && proofTools.includes('manage_comments') &&
        matchWordSkills('把合同模板下划线填写完并替换书签').some((s) => s.id === 'doc-template') &&
        matchWordSkills('开启修订模式校对错别字').some((s) => s.id === 'doc-proofread'))

    const br = new BridgeClient({ appType: 'wps', wordApi })
    br.registerWordOps(wordApi)
    const needOps = [
        'word_info', 'word_read', 'word_read_range', 'word_find_positions', 'word_manage_doc',
        'word_replace_range', 'word_smart_fill', 'word_lists', 'word_table_manage',
        'word_bookmarks', 'word_image', 'word_hyperlinks', 'word_notes', 'word_captions',
        'word_format_text', 'word_copy_format', 'word_preset', 'word_page_setup',
        'word_header_footer', 'word_update_fields', 'word_proofread', 'word_track_changes',
        'word_comments', 'word_undo_list'
    ]
    check('Round5 BridgeClient 注册全部新版 Word RPC 操作',
        needOps.every((op) => br.handlers.has(op)))

    globalThis.window = prevWin26
}

}
