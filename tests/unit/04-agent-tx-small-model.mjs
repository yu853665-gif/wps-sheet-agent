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
 * [27] Sheet 初始提示词、工具对齐、技能门控与防震荡语义回归
 * ------------------------------------------------------------------ */

console.log('\n[27] Sheet 初始提示词、工具对齐、技能门控与防震荡语义回归')
{
    const { SKILLS } = await import('../../src/core/skills.js')
    const alwaysNames = new Set(selectTools('你好').map((t) => t.function.name))

    // 1) 静态系统提示词中点名的所有工具必须 100% 在 ALWAYS_ON 中，杜绝「提示教了、清单没有」
    const promptMentioned = TOOL_NAMES.filter((n) =>
        new RegExp(`(^|[^a-z_])${n}([^a-z_:]|$)`, 'i').test(BASE_SYSTEM_PROMPT)
    )
    const phantomInPrompt = promptMentioned.filter((n) => !alwaysNames.has(n))
    check('BASE_SYSTEM_PROMPT 点名的工具全部在 ALWAYS_ON 中（零幻影工具）',
        promptMentioned.length >= 15 && phantomInPrompt.length === 0,
        `mentioned=${promptMentioned.length}, missing=${phantomInPrompt.join(',')}`)
    for (const must of ['calculate', 'format_range', 'auto_fit', 'freeze_panes', 'manage_sheet', 'restore_backup']) {
        check(`高频基础工具 ${must} 已常驻`, alwaysNames.has(must), must)
    }

    // 2) 技能正文引用的工具全部在 requiresTools 或 ALWAYS_ON 中，且每个技能关键词都能触发其 requiresTools
    const skillToolGaps = []
    const skillKwGaps = []
    for (const s of SKILLS) {
        const req = new Set(s.requiresTools || [])
        const bodyTools = TOOL_NAMES.filter((n) =>
            new RegExp(`(^|[^a-z_])${n}([^a-z_:]|$)`, 'i').test(s.body)
        )
        const undeclared = bodyTools.filter((n) => !req.has(n) && !alwaysNames.has(n))
        if (undeclared.length) skillToolGaps.push(`${s.id}:${undeclared.join(',')}`)
        for (const kw of s.keywords) {
            const sel = new Set(selectTools(kw).map((t) => t.function.name))
            const miss = (s.requiresTools || []).filter((t) => !sel.has(t))
            if (miss.length) skillKwGaps.push(`${s.id}[${kw}]->${miss.join(',')}`)
        }
    }
    check('所有技能正文工具引用均有 requiresTools 或 ALWAYS_ON 保障',
        skillToolGaps.length === 0, skillToolGaps.join('; '))
    check('所有技能关键词均可触发其 requiresTools 工具加载',
        skillKwGaps.length === 0, skillKwGaps.join('; '))

    // 3) 避免无关技能误注入（「专业/标题/规范」不再误触发报表排版）
    const fakeStudentHits = matchSkills('帮我模拟10个学生的计算机专业成绩表并给表头写规范')
    check('学生专业模拟表不误注入 report-layout 技能',
        !fakeStudentHits.some((s) => s.id === 'report-layout'),
        fakeStudentHits.map((s) => s.id).join(','))
    const realLayoutHits = matchSkills('把这张报表排版美化一下')
    check('明确排版需求精准命中 report-layout 技能',
        realLayoutHits.some((s) => s.id === 'report-layout'),
        realLayoutHits.map((s) => s.id).join(','))

    // 4) Chat 只读模式下技能门控自动屏蔽依赖写工具的技能
    const chatAg = new SheetAgent({ sheetApi, mode: 'chat' })
    const chatPrompt = chatAg.buildSystemPrompt('把这张报表排版美化并排序')
    check('Chat 只读模式自动过滤写工具技能（不注入报表排版/排序与排名）',
        !chatPrompt.includes('【报表排版】') && !chatPrompt.includes('【排序与排名】'))

    // 5) 口径统一：read_range 12000/40000 一致、模拟数据例外、写前读边界、{cell} 优先
    const readSchema = TOOL_SCHEMAS.find((t) => t.function.name === 'read_range')
    const maxCharsDesc = String(readSchema?.function?.parameters?.properties?.maxChars?.description || '')
    check('read_range 预算在提示词与 schema 中口径一致（默认 12000 / 上限 40000）',
        /12000/.test(BASE_SYSTEM_PROMPT) && /40000/.test(BASE_SYSTEM_PROMPT) &&
        /12000/.test(maxCharsDesc) && /40000/.test(maxCharsDesc),
        maxCharsDesc)
    check('提示词明确「模拟数据」例外与「覆盖已有数据前先读」边界',
        /模拟数据/.test(BASE_SYSTEM_PROMPT) && /覆盖已有数据前/.test(BASE_SYSTEM_PROMPT) &&
        /\{cell\}/.test(BASE_SYSTEM_PROMPT))

    // 6) tools.js 透传 where / skipEmpty 且未知工具带 code=ETOOL / retryable=false
    const prevWin27 = globalThis.window
    const wps27 = makeWpsApp({ sheetNames: ['学生'], evaluate: true, docName: '对齐测试.xlsx' })
    globalThis.window = wps27.window
    const s27 = (await import('../../src/core/sheet.js')).default
    s27.write('学生!A1:D6', [
        ['姓名', '专业', '分数', '学分'],
        ['甲', '计科', 90, 4],
        ['乙', '计科', 80, 2],
        ['丙', '软工', 85, 3],
        ['', '', '', ''],
        ['合计', '合计', 255, 9]
    ])
    const r27 = createToolRunner(s27)
    const filteredRead = await r27.__run('read_range', {
        address: '学生!A1:D6',
        where: [{ column: '专业', op: 'not_contains', value: '合计' }]
    })
    const filteredProf = await r27.__run('profile_range', {
        address: '学生!A1:D6',
        groupBy: '专业',
        where: [{ column: '专业', op: 'not_contains', value: '合计' }],
        skipEmpty: true,
        aggs: [{ column: '分数', fn: 'wavg', weightColumn: '学分', as: '加权分' }]
    })
    check('tools.js 透传 read_range.where 与 profile_range.where/skipEmpty 无 EARGS',
        filteredRead.whereApplied === true && filteredProf.whereApplied === true &&
        Array.isArray(filteredProf.groups) && filteredProf.groups.length === 2,
        JSON.stringify({ r: filteredRead.whereApplied, g: filteredProf.groups?.length }))

    let etoolErr = null
    try { await r27.__run('no_such_tool', {}) } catch (e) { etoolErr = e }
    check('未知工具抛出 ETOOL 且 retryable=false',
        etoolErr && etoolErr.code === 'ETOOL' && etoolErr.retryable === false,
        String(etoolErr?.message || ''))

    // 7) 防震荡语义：修改参数不计入上限；同参（含键序重排）熔断时展示工作簿状态、非事务说明与下一步
    const prevFetch27 = globalThis.fetch
    try {
        let roundIdx = 0
        // 场景 A：5 次不同地址的 fill_formula（每次修参），应全部成功不熔断
        const callsDiff = [
            { address: '学生!E2:E2', template: '=C2*1' },
            { address: '学生!E3:E3', template: '=C3*1' },
            { address: '学生!E4:E4', template: '=C4*1' },
            { address: '学生!F2:F2', template: '=D2*1' },
            { address: '学生!F3:F3', template: '=D3*1' }
        ]
        ;/** @type {any} */ (globalThis).fetch = async () => {
            if (roundIdx < callsDiff.length) {
                const a = callsDiff[roundIdx++]
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant', content: null,
                            tool_calls: [{ id: `d_${roundIdx}`, type: 'function', function: { name: 'fill_formula', arguments: JSON.stringify(a) } }]
                        }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '全部写完' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const agDiff = new SheetAgent({
            sheetApi: s27,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'deepseek-chat', thinking: false, planFirst: false },
            maxRounds: 10
        })
        const resDiff = await agDiff.send('填 5 处不同公式')
        check('防震荡：修改参数的 5 次 fill_formula 均正常执行不被误拦',
            resDiff.reply === '全部写完' && resDiff.toolCalls.length === 5 &&
            resDiff.toolCalls.every((c) => !c.result?.error),
            resDiff.reply)

        // 场景 B：完全同参（含 JSON 键序不同）连续第 3 次触发拦截，回报当前工作簿状态 + 计数口径 + 非事务未回滚 + 下一步
        let dupStep = 0
        const dupRawArgs = [
            '{"address":"学生!E2:E2","template":"=C2*2"}',
            '{"template":"=C2*2","address":"学生!E2:E2"}',
            '{"address":"学生!E2:E2","template":"=C2*2"}'
        ]
        ;/** @type {any} */ (globalThis).fetch = async () => {
            const raw = dupRawArgs[Math.min(dupStep++, dupRawArgs.length - 1)]
            return new Response(JSON.stringify({
                choices: [{
                    finish_reason: 'tool_calls',
                    message: {
                        role: 'assistant', content: null,
                        tool_calls: [{ id: `dup_${dupStep}`, type: 'function', function: { name: 'fill_formula', arguments: raw } }]
                    }
                }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const agDup = new SheetAgent({
            sheetApi: s27,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'deepseek-chat', thinking: false, planFirst: false },
            maxRounds: 8
        })
        const resDup = await agDup.send('重复填同一公式测试')
        check('防震荡：键序不同的完全同参第 3 次被拦，且回执含工作簿状态、口径说明、非事务提示与下一步',
            /已停止/.test(resDup.reply) &&
            /当前工作簿状态（未回滚）/.test(resDup.reply) &&
            /对齐测试\.xlsx/.test(resDup.reply) &&
            /参数完全相同/.test(resDup.reply) &&
            /transaction/.test(resDup.reply) &&
            /restore_backup/.test(resDup.reply),
            resDup.reply)
    } finally {
        Object.assign(globalThis, { fetch: prevFetch27 })
        globalThis.window = prevWin27
    }
}

/* ------------------------------------------------------------------ *
 * [28] 全量结构+格式事务回滚（batch transaction:true/"full" + 删表后 restore_backup）
 * ------------------------------------------------------------------ */

console.log('\n[28] 全量结构+格式事务回滚（batch transaction:true/"full" + 删表后 restore_backup）')
{
    const prevWin28 = globalThis.window
    const wps28 = makeWpsApp({ sheetNames: ['主表', '待删表', '待改名'], evaluate: true, docName: '全量事务.xlsx' })
    globalThis.window = wps28.window
    const s28 = (await import('../../src/core/sheet.js')).default
    const r28 = createToolRunner(s28)

    s28.write('主表!A1:D5', [
        ['姓名', '专业', '分数', '双倍'],
        ['张三', '计科', 80, '=C2*2'],
        ['李四', '软工', 95, '=C3*2'],
        ['王五', '计科', 70, '=C4*2'],
        ['李四', '软工', 95, '=C5*2']
    ])
    s28.write('待删表!A1:B2', [['科目', '学分'], ['高数', 5]])
    s28.write('待改名!A1:B2', [['编号', '状态'], [1, '正常']])

    // 记录事务前初始格式与视图状态
    const wsMain = wps28.window.Application.ActiveWorkbook.Sheets.Item('主表')
    const initBold = wsMain.Range('A1:D1').Font.Bold
    const initBg = wsMain.Range('A1:D1').Interior.Color
    const initColW = wsMain.Range('A1').ColumnWidth
    const initBorder = wsMain.Range('A1:D5').Borders.LineStyle

    // 1) 混入写值 + 格式（加粗/底色/数字格式/边框/条件格式/列宽）+ 冻结 + 自动筛选 → 末步失败，全部精准还原
    const txFmt = await r28.batch({
        transaction: true,
        operations: [
            { tool: 'write_range', args: { address: '主表!A2', value: '被改名' } },
            {
                tool: 'format_range',
                args: {
                    address: '主表!A1:D1',
                    format: { bold: true, bgColor: 'DDEBF7', columnWidth: 22, border: true, conditional: { type: 'formula', formula: '$C2<75', bgColor: 'FFC7CE' } }
                }
            },
            { tool: 'format_range', args: { address: '主表!C2:C5', format: { numberFormat: '0.00%' } } },
            { tool: 'freeze_panes', args: { target: 'row', sheet: '主表' } },
            { tool: 'set_filter', args: { address: '主表!A1:D5', on: true, field: 2, criteria: '计科' } },
            { tool: 'write_range', args: { address: '不存在的表!A1', value: '触发失败' } }
        ]
    })
    check('混入格式/冻结/筛选的 transaction:true 自动升级为 mode=full 且回滚成功',
        txFmt.failed === 1 && txFmt.transaction?.mode === 'full' && txFmt.transaction?.rolledBack === true &&
        txFmt.transaction?.restoredFormats >= 2 && txFmt.transaction?.restoredViews >= 2,
        JSON.stringify(txFmt.transaction))
    check('全量回滚还原了单元格值、字体加粗、底色、列宽、边框与条件格式',
        s28.read('主表!A2').values[0][0] === '张三' &&
        wsMain.Range('A1:D1').Font.Bold === initBold &&
        wsMain.Range('A1:D1').Interior.Color === initBg &&
        wsMain.Range('A1').ColumnWidth === initColW &&
        wsMain.Range('A1:D5').Borders.LineStyle === initBorder &&
        wsMain.Range('A1:D1').FormatConditions._rules.length === 0 &&
        wsMain.Range('C2').NumberFormat === 'General',
        JSON.stringify({
            val: s28.read('主表!A2').values[0][0],
            bold: wsMain.Range('A1:D1').Font.Bold,
            bg: wsMain.Range('A1:D1').Interior.Color,
            colW: wsMain.Range('A1').ColumnWidth,
            border: wsMain.Range('A1:D5').Borders.LineStyle,
            cf: wsMain.Range('A1:D1').FormatConditions._rules.length,
            nf: wsMain.Range('C2').NumberFormat
        }))
    check('全量回滚还原了冻结窗格与自动筛选',
        wps28.window.Application.ActiveWindow.FreezePanes === false &&
        wps28.window.Application.ActiveWindow.SplitRow === 0 &&
        wsMain.AutoFilterMode === false,
        JSON.stringify({
            fp: wps28.window.Application.ActiveWindow.FreezePanes,
            sr: wps28.window.Application.ActiveWindow.SplitRow,
            af: wsMain.AutoFilterMode
        }))

    // 2) 混入结构变更（插行 + 排序 + 合并 + 去重）→ 末步失败，行序/行数/公式/合并全部还原且不留中途 _备份_*
    const beforeRows = s28.read('主表!A1:D5').values
    const beforeForms = s28.read('主表!D2:D5', { formula: true }).values
    const txStruct = await r28.batch({
        transaction: true,
        operations: [
            { tool: 'insert_delete', args: { address: '主表!A3', action: 'insert', axis: 'row', count: 2 } },
            { tool: 'remove_duplicates', args: { address: '主表!A1:D7', columns: ['姓名'] } },
            { tool: 'sort_range', args: { address: '主表!A1:D5', column: 'C', order: 'desc' } },
            { tool: 'merge_cells', args: { address: '主表!A1:B1', on: true } },
            { tool: 'write_range', args: { address: '不存在的表!A1', value: '触发回滚' } }
        ]
    })
    const afterRows = s28.read('主表!A1:D5').values
    const afterForms = s28.read('主表!D2:D5', { formula: true }).values
    const infoAfterStruct = s28.workbookInfo()
    check('混入插行/去重/排序/合并的 batch 失败后全量回滚且不留孤立备份表',
        txStruct.transaction?.mode === 'full' && txStruct.transaction?.rolledBack === true &&
        JSON.stringify(afterRows) === JSON.stringify(beforeRows) &&
        JSON.stringify(afterForms) === JSON.stringify(beforeForms) &&
        (s28.readFormat('主表!A1:D5').merges || []).length === 0 &&
        (infoAfterStruct.backupCount || 0) === 0,
        JSON.stringify({ tx: txStruct.transaction, rowsMatch: JSON.stringify(afterRows) === JSON.stringify(beforeRows), backups: infoAfterStruct.backupCount }))

    // 3) 混入删表 + 改名 + 建新表 + 建图 → 末步失败，被删表重建且数据完整，改名表还原，新表与新图删除
    const txSheets = await r28.batch({
        transaction: true,
        operations: [
            { tool: 'manage_sheet', args: { action: 'delete', name: '待删表', confirm: true } },
            { tool: 'manage_sheet', args: { action: 'rename', name: '待改名', newName: '已改名' } },
            { tool: 'manage_sheet', args: { action: 'add', name: '临时新表' } },
            { tool: 'manage_chart', args: { action: 'create', address: '主表!A1:C4', type: 'column', title: '测试图' } },
            { tool: 'write_range', args: { address: '不存在的表!A1', value: '触发失败' } }
        ]
    })
    const sheetListNow = s28.workbookInfo().sheets
    check('删表+改名+建表+建图事务失败回滚：被删表重建数据完整、改名表恢复、新表与新图清理',
        txSheets.transaction?.mode === 'full' && txSheets.transaction?.rolledBack === true &&
        sheetListNow.includes('待删表') && sheetListNow.includes('待改名') &&
        !sheetListNow.includes('已改名') && !sheetListNow.includes('临时新表') &&
        s28.read('待删表!A2:B2').values[0][0] === '高数' &&
        s28.read('待改名!A2:B2').values[0][1] === '正常' &&
        s28.listCharts({ sheet: '主表' }).count === 0 &&
        (s28.workbookInfo().backupCount || 0) === 0,
        JSON.stringify({ sheets: sheetListNow, tx: txSheets.transaction, charts: s28.listCharts({ sheet: '主表' }).count }))

    // 4) 全量事务全部成功时不回滚并回报 coveredStructuralAndFormat:true
    const txFullOk = await r28.batch({
        transaction: 'full',
        operations: [
            { tool: 'format_range', args: { address: '主表!A1:D1', format: { bold: true } } },
            { tool: 'freeze_panes', args: { target: 'row', sheet: '主表' } }
        ]
    })
    check('显式 transaction:"full" 全部成功时不回滚且标记 coveredStructuralAndFormat',
        txFullOk.failed === 0 && txFullOk.transaction?.mode === 'full' &&
        txFullOk.transaction?.rolledBack === false && txFullOk.transaction?.coveredStructuralAndFormat === true &&
        !txFullOk.transaction?.uncoveredSteps,
        JSON.stringify(txFullOk.transaction))

    // 5) 独立删表后，restore_backup({ sheet: 被删表名 }) 可一键自动重建并还原数据
    const delRes = await r28.__run('manage_sheet', { action: 'delete', name: '待删表', confirm: true })
    check('独立删表成功并生成备份提示 restore_backup',
        !s28.workbookInfo().sheets.includes('待删表') && /restore_backup/.test(delRes.backupNote || ''),
        JSON.stringify(delRes))
    const rbDel = await r28.__run('restore_backup', { sheet: '待删表' })
    check('restore_backup 支持直接还原已被删除的工作表（自动重建并写回原数据）',
        rbDel.recreatedSheet === '待删表' &&
        s28.workbookInfo().sheets.includes('待删表') &&
        s28.read('待删表!A2:B2').values[0][0] === '高数' &&
        s28.read('待删表!A2:B2').values[0][1] === 5,
        JSON.stringify({ rbDel, vals: s28.read('待删表!A1:B2').values }))

    globalThis.window = prevWin28
}

/* ------------------------------------------------------------------ *
 * [29] 小模型（Qwen4 35B-A3B 等）友好度：推理识别、参数宽容归一化与明确回执
 * ------------------------------------------------------------------ */

console.log('\n[29] 小模型友好度：推理识别、参数宽容归一化与明确回执')
{
    const { isReasoningModel } = await import('../../src/core/llm.js')
    const { normalizeToolArgs } = await import('../../src/core/tools.js')
    const { evaluate } = await import('../../src/core/calc.js')

    check('isReasoningModel 识别 qwen4-35b-a3b / qwen3-30b-a3b',
        isReasoningModel('qwen4-35b-a3b') && isReasoningModel('qwen3-30b-a3b'))

    // 1) 参数宽容归一化单元测试
    const n1 = normalizeToolArgs('read_range', { sheet: '成绩表', range: 'A1:D5' })
    check('normalizeToolArgs 合并 sheet+range 为带表名 address',
        n1.address === '成绩表!A1:D5' && n1.sheet === undefined && n1.range === undefined, JSON.stringify(n1))

    const n2 = normalizeToolArgs('fill_formula', { target: 'F2:F9', formula: '=D2*0.4+E2*0.6' })
    check('normalizeToolArgs 兼容 fill_formula 的 target/formula 别名',
        n2.address === 'F2:F9' && n2.template === '=D2*0.4+E2*0.6', JSON.stringify(n2))

    const n3 = normalizeToolArgs('format_range', { address: 'A1:F1', bold: true, bgColor: '#ddebf7', align: 'middle' })
    check('normalizeToolArgs 提升顶层样式进 format、去 # 前缀并转 middle→center',
        n3.format?.bold === true && n3.format?.bgColor === 'DDEBF7' && n3.format?.align === 'center' && n3.bold === undefined,
        JSON.stringify(n3))

    const n4 = normalizeToolArgs('profile_range', {
        address: 'A1:D10',
        where: { column: '专业', op: '=', value: '计科' },
        aggs: [{ col: '分数', func: 'weighted_avg', weight: '学分' }]
    })
    check('normalizeToolArgs 包装单对象 where 并归一 aggs 别名',
        Array.isArray(n4.where) && n4.where.length === 1 &&
        n4.aggs[0].column === '分数' && n4.aggs[0].fn === 'wavg' && n4.aggs[0].weightColumn === '学分',
        JSON.stringify(n4))

    const n5 = normalizeToolArgs('sort_range', { address: 'A1:E10', column: 'E', order: 'descending' })
    const n6 = normalizeToolArgs('freeze_panes', { target: '首行' })
    const n7 = normalizeToolArgs('remove_duplicates', { address: 'A1:D10', column: '订单号' })
    const n8 = normalizeToolArgs('write_range', { address: 'A1', data: [['a', 1]] })
    check('normalizeToolArgs 兼容 sort/freeze/dedup/write 常见小模型写法',
        n5.order === 'desc' && n6.target === 'row' &&
        Array.isArray(n7.columns) && n7.columns[0] === '订单号' &&
        Array.isArray(n8.value),
        JSON.stringify({ n5, n6, n7, n8 }))

    // 2) 真实 runner 端到端验证宽容执行 + 真正未知参数仍报 EARGS + batch steps/arguments
    const prevWin29 = globalThis.window
    const wps29 = makeWpsApp({ sheetNames: ['测试'], evaluate: true, docName: 'small.xlsx' })
    globalThis.window = wps29.window
    const s29 = (await import('../../src/core/sheet.js')).default
    const r29 = createToolRunner(s29)
    const btAlias = await r29.batch({
        steps: [
            { tool: 'write_range', arguments: JSON.stringify({ sheet: '测试', range: 'A1:C3', data: [['项', '量', '价'], ['甲', 2, 10], ['乙', 3, 20]] }) },
            { tool: 'fill_formula', args: { sheet: '测试', target: 'D2:D3', formula: '=B2*C2' } },
            { tool: 'format_range', args: { sheet: '测试', address: 'A1:D1', bold: true, bgColor: '#f2f2f2' } }
        ]
    })
    const ffStep = btAlias.results?.[1]?.result
    check('batch steps/arguments + 小模型别名端到端全部成功且 fill_formula 回传计算值与缺表头预警',
        btAlias.failed === 0 && btAlias.ok === 3 &&
        ffStep?.preview?.[0]?.value === 20 &&
        ffStep?.previewRows?.[1]?.value === 60 &&
        /不必再读一遍验证/.test(ffStep?.settledNote || '') &&
        /表头格 D1 当前为空/.test(ffStep?.headerWarning || '') &&
        Array.isArray(btAlias.headerWarnings) && btAlias.headerWarnings.length === 1,
        JSON.stringify({ ok: btAlias.ok, failed: btAlias.failed, ff: ffStep?.preview, hw: ffStep?.headerWarning }))

    let badArgCode = ''
    try { await r29.__run('read_range', { address: '测试!A1:B2', bogus_param: 123 }) } catch (e) { badArgCode = e.code || '' }
    check('真正未知参数仍严格拦截 [EARGS]', badArgCode === 'EARGS', badArgCode)

    // 3) calculate 收到单元格/表名引用时给出精准引导
    let calcRefMsg = ''
    try { evaluate('sum(高薪研发!E2:E5)*0.1') } catch (e) { calcRefMsg = String(e.message || '') }
    check('calculate 遇表名/区域引用时明确提示改用 profile_range 或具体数字',
        /不支持工作表名或单元格区域引用/.test(calcRefMsg) && /profile_range/.test(calcRefMsg),
        calcRefMsg)

    // 4) coerce_numbers / fill_formula / set_formula 均宽容接收 book 参数不报 EARGS
    s29.write('测试!E2:E3', [['12.5'], ['30']])
    const cnBook = await r29.__run('coerce_numbers', { book: 'small.xlsx', address: '测试!E2:E3' })
    const ffBook = await r29.__run('fill_formula', { book: 'small.xlsx', address: '测试!F2:F3', template: '=E2*2' })
    check('coerce_numbers / fill_formula 兼容传入 book 参数无 EARGS',
        cnBook.converted === 2 && ffBook.filled === 2 && ffBook.preview?.[0]?.value === 25,
        JSON.stringify({ cn: cnBook.converted, ff: ffBook.preview }))

    // 4b) 多区域 profile_range 传 header:1（首行表头）应放行而不报 EARGS
    s29.addSheet('测试2')
    s29.write('测试2!A1:C3', [['项', '量', '价'], ['甲', 5, 10], ['丙', 4, 20]])
    const multiH1 = await r29.__run('profile_range', {
        addresses: ['测试!A1:C3', '测试2!A1:C3'],
        groupBy: '项',
        aggs: [{ column: '量', fn: 'sum', as: '总量' }],
        header: 1
    })
    check('多区域 profile_range 传 header:1 正常合并统计不报 EARGS',
        multiH1.mergedFrom === 2 && Array.isArray(multiH1.groups) && multiH1.groups.length === 3,
        JSON.stringify({ m: multiH1.mergedFrom, g: multiH1.groups?.length }))

    // 5) 幻觉执行拦截：小模型 0 次工具调用却声称「已恢复 ✅」时自动拦截并强迫真正执行
    const prevFetch29 = globalThis.fetch
    try {
        s29.addSheet('临时草稿')
        s29.write('临时草稿!A1:B2', [['项', '值'], ['X', 99]])
        await r29.__run('manage_sheet', { action: 'delete', name: '临时草稿', confirm: true })
        let step29 = 0
        ;/** @type {any} */ (globalThis).fetch = async () => {
            step29++
            if (step29 === 1) {
                return new Response(JSON.stringify({
                    choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已恢复 ✅ 「临时草稿」已原样恢复。' } }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            if (step29 === 2) {
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant', content: null,
                            tool_calls: [{ id: 'resc_1', type: 'function', function: { name: 'restore_backup', arguments: '{"sheet":"临时草稿"}' } }]
                        }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已真正从备份恢复「临时草稿」。' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const notices29 = []
        const agHall = new SheetAgent({
            sheetApi: s29,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4-35b-a3b', thinking: false, planFirst: false },
            onEvent: (ev) => { if (ev.type === 'notice') notices29.push(ev.text) }
        })
        const resHall = await agHall.send('请立刻把「临时草稿」原样恢复回来')
        check('幻觉执行拦截：0 工具调用声称已恢复时自动重试并真正调用 restore_backup',
            resHall.toolCalls.some((c) => c.name === 'restore_backup' && !c.result?.error) &&
            s29.workbookInfo().sheets.includes('临时草稿') &&
            notices29.some((n) => /未调用任何工具却声称已完成/.test(n)),
            JSON.stringify({ calls: resHall.toolCalls.map((c) => c.name), notices: notices29 }))
    } finally {
        Object.assign(globalThis, { fetch: prevFetch29 })
    }

    globalThis.window = prevWin29
}

/* ------------------------------------------------------------------ *
 * [30] 深度发散优化：公式全角容错 / <think>分流 / JSON容错 / Word引擎与参数归一
 * ------------------------------------------------------------------ */

console.log('\n[30] 深度发散优化：公式全角容错 / <think>分流 / JSON容错 / Word 引擎与参数归一')
{
    const { normalizeExcelFormula, normalizeToolArgs } = await import('../../src/core/tools.js')
    const { splitInlineThink, createThinkTagSplitter, extractReasoning } = await import('../../src/core/llm.js')
    const { parseToolArgs, SheetAgent } = await import('../../src/core/agent.js')
    const {
        normalizeWordToolArgs, matchWordSkills, selectWordTools, createWordToolRunner
    } = await import('../../src/core/word-tools.js')
    const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
    const { default: wordApi } = await import('../../src/core/word.js')

    // 1) Excel 公式全角标点与反引号容错
    check('normalizeExcelFormula 自动修正全角等号/括号/逗号/弯引号与反引号',
        normalizeExcelFormula('`＝IF（A2>=60，“及格”，“不及格”）`') === '=IF(A2>=60,"及格","不及格")' &&
        normalizeExcelFormula('普通文本（保留全角，不乱动）') === '普通文本（保留全角，不乱动）',
        normalizeExcelFormula('`＝IF（A2>=60，“及格”，“不及格”）`'))

    const nSetF = normalizeToolArgs('set_formula', { address: 'B2', formula: '＝SUM（A1:A5，10）' })
    const nWriteText = normalizeToolArgs('write_range', { address: 'A1', value: '＝SUM（A1:A5）', asText: true })
    const nCalc = normalizeToolArgs('calculate', { expression: '`（10 + 20） * 2`' })
    check('normalizeToolArgs 仅归一真实公式与 calculate，asText 原样保留',
        nSetF.formula === '=SUM(A1:A5,10)' &&
        nWriteText.value === '＝SUM（A1:A5）' &&
        nCalc.expression === '(10 + 20) * 2',
        JSON.stringify({ nSetF, nWriteText, nCalc }))

    // 2) LLM 内联 <think>...</think> 非流式与流式跨块分流
    const sp = splitInlineThink('<think>先算总和</think>\n\n最终结论：100')
    check('splitInlineThink 精准剥离非流式 <think> 并提取 reasoning',
        sp.reasoning === '先算总和' && sp.content === '最终结论：100',
        JSON.stringify(sp))

    let sReason = ''
    let sText = ''
    const splitter = createThinkTagSplitter({
        onReasoning: (t) => { sReason += t },
        onText: (t) => { sText += t }
    })
    for (const ch of ['<th', 'ink>第一步', '检查表头</th', 'ink>\n\n完成', '啦']) splitter.push(ch)
    splitter.flush()
    check('createThinkTagSplitter 正确处理被切碎在多个 SSE chunk 间的 <think> 标签',
        sReason === '第一步检查表头' && sText === '完成啦',
        JSON.stringify({ sReason, sText }))

    check('extractReasoning 在无 reasoning_content 时兼容回落到内联 <think>',
        extractReasoning({ choices: [{ message: { content: '<think>内联推理</think>正文' } }] }) === '内联推理')

    // 3) parseToolArgs 容忍 markdown 代码块与尾逗号
    const pFence = parseToolArgs('```json\n{"address": "A1:B2", "values": [1, 2,],}\n```')
    const pTrunc = parseToolArgs('{"address": "A1", "value": [[1, 2')
    check('parseToolArgs 容忍 markdown 代码块与尾逗号，同时仍拦截截断 JSON',
        pFence.args?.address === 'A1:B2' && Array.isArray(pFence.args?.values) && pFence.args.values.length === 2 &&
        pTrunc.args === null,
        JSON.stringify({ pFence, pTrunc }))

    // 4) 升级版幻觉执行拦截：仅执行只读调用后声称「已完成」也自动拦截并重试
    const prevWin30 = globalThis.window
    const prevFetch30 = globalThis.fetch
    try {
        const wps30 = makeWpsApp({
            workbooks: [
                { name: '工资表.xlsx', sheetNames: ['工资'], evaluate: true },
                { name: '社保参数.xlsx', sheetNames: ['缴费比例'], evaluate: true }
            ]
        })
        globalThis.window = wps30.window
        const { default: s30 } = await import('../../src/core/sheet.js')
        s30.write('[社保参数.xlsx]缴费比例!A1:B4', [['项目', '比例'], ['养老', 0.08], ['医疗', 0.02], ['公积金', 0.07]])
        s30.write('工资!A1:D2', [['姓名', '基数', '扣款', '备注'], ['陈晨', 10000, '=B2*SUM([社保参数.xlsx]缴费比例!$B$2:$B$4)', '']])
        const crossVal = s30.read('工资!C2').values[0][0]
        check('fakewps 支持跨工作簿 SUM([簿名]表!范围) 精确求值',
            Math.abs(Number(crossVal) - 1700) < 0.01,
            String(crossVal))

        let step30 = 0
        ;/** @type {any} */ (globalThis).fetch = async () => {
            step30++
            if (step30 === 1) {
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant', content: null,
                            tool_calls: [{ id: 'r_only', type: 'function', function: { name: 'read_range', arguments: '{"address":"工资!A1:D2"}' } }]
                        }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            if (step30 === 2) {
                return new Response(JSON.stringify({
                    choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已完成 ✅ 已把 D2 修改为「已核对」。' } }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            if (step30 === 3) {
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant', content: null,
                            tool_calls: [{ id: 'w_real', type: 'function', function: { name: 'write_range', arguments: '{"address":"工资!D2","value":"已核对"}' } }]
                        }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已真实写入 D2=已核对。' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const notices30 = []
        const ag30 = new SheetAgent({
            sheetApi: s30,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4-35b-a3b', thinking: false, planFirst: false },
            onEvent: (ev) => { if (ev.type === 'notice') notices30.push(ev.text) }
        })
        const res30 = await ag30.send('请把 D2 备注修改为「已核对」')
        check('升级版幻觉拦截：仅调只读工具后宣称已完成也会触发二次重写并落盘',
            res30.toolCalls.some((c) => c.name === 'write_range' && !c.result?.error) &&
            s30.read('工资!D2').values[0][0] === '已核对' &&
            notices30.some((n) => /未执行任何有效写操作/.test(n)),
            JSON.stringify({ calls: res30.toolCalls.map((c) => c.name), d2: s30.read('工资!D2').values[0][0], notices: notices30 }))
    } finally {
        Object.assign(globalThis, { fetch: prevFetch30 })
        globalThis.window = prevWin30
    }

    // 5) Word 工具参数容错归一化 + 技能只读门禁
    const wNorm1 = normalizeWordToolArgs('replace_paragraph', { paraIndex: '2', content: '新内容' })
    const wNorm2 = normalizeWordToolArgs('format_paragraphs', { paragraphs: 3, fontSize: '14', level: '1', alignment: 'middle' })
    const wNorm3 = normalizeWordToolArgs('manage_word_table', { action: 'write_cell', row: '2', col: '3', text: '92s', preset: 'three_line' })
    const wNorm4 = normalizeWordToolArgs('set_page_setup', { top: '2.54', bottom: '2.54', left: '3.17', right: '3.17' })
    check('normalizeWordToolArgs 正确归一化常见 Word 小模型参数别名与字符串数字',
        wNorm1.index === 2 && wNorm1.text === '新内容' &&
        Array.isArray(wNorm2.paragraphs) && wNorm2.paragraphs[0] === 3 && wNorm2.size === 14 && wNorm2.headingLevel === 1 && wNorm2.align === 'center' &&
        wNorm3.row === 2 && wNorm3.col === 3 && wNorm3.value === '92s' && wNorm3.stylePreset === 'three_line' &&
        wNorm4.marginTop === 2.54 && wNorm4.marginRight === 3.17,
        JSON.stringify({ wNorm1, wNorm2, wNorm3, wNorm4 }))

    const roWordToolNames = new Set(selectWordTools('', { readOnly: true }).map((t) => t.function.name))
    const roMatchedSkills = matchWordSkills('帮我排版、填槽模板并做体检和校对', { availableTools: roWordToolNames })
    check('Word Chat 只读模式下 WORD_SKILLS 自动过滤写工具技能并保留只读技能',
        !roMatchedSkills.some((s) => s.id === 'doc-format' || s.id === 'doc-template') &&
        roMatchedSkills.some((s) => s.id === 'doc-audit' || s.id === 'doc-proofread'),
        JSON.stringify(roMatchedSkills.map((s) => s.id)))

    // 6) Word 引擎三大实战缺陷回归：thesis 关键词分区切换 / smart_fill_field 后缀+占位符 / proofread autoFix 刷新 paraRef
    const prevWinW30 = globalThis.window
    globalThis.window = globalThis
    installMockWordApplication({ name: '回归测试.docx', force: true })
    const docW30 = globalThis.window.Application.ActiveDocument

    // 6a) format_thesis：关键词后立即退出 abstract_zh，一、绪论 / 二、核心方法正确识别为 h1
    docW30._restoreParagraphs([
        { text: '小模型工具协同架构研究', style: '正文' },
        { text: '摘要：本文研究轻量模型在办公插件中的工具协同机制。', style: '正文' },
        { text: '关键词：小模型；工具调用；WPS', style: '正文' },
        { text: '一、绪论', style: '正文' },
        { text: '近年来轻量模型快速发展。', style: '正文' },
        { text: '二、核心方法', style: '正文' },
        { text: '本文提出双层参数校验机制。', style: '正文' },
        { text: '参考文献', style: '正文' },
        { text: '[1] 张三. 大模型工具调用[J]. 计算机学报, 2025, 48(1): 1-10.', style: '正文' }
    ])
    wordApi.invalidateDocCaches()
    const th30 = wordApi.formatThesis({ action: 'analyze', profile: 'undergrad' })
    check('format_thesis 关键词行后自动退出摘要区，正确识别全部章节标题与正文',
        th30.planDetails.abstractZh.length === 1 &&
        th30.planDetails.h1.length === 3 &&
        th30.planDetails.body.length === 2,
        JSON.stringify({ abs: th30.planDetails.abstractZh, h1: th30.planDetails.h1, body: th30.planDetails.body }))

    // 6b) smart_fill_field：甲方 → 甲方名称：________；合同金额 → 合同金额：{{amount}}
    docW30._restoreParagraphs([
        { text: '技术服务合同', style: '标题 1' },
        { text: '甲方名称：________', style: '正文' },
        { text: '合同金额：{{amount}}', style: '正文' },
        { text: '签订日期：【日期】', style: '正文' }
    ])
    wordApi.invalidateDocCaches()
    const sf30 = wordApi.smartFillField({
        fields: [
            { keyword: '甲方', value: '星辰科技' },
            { keyword: '合同金额', value: '128000 元' },
            { keyword: '签订日期', value: '2026-12-24' }
        ]
    })
    const afterSf = wordApi.readDoc({ startPara: 1, endPara: 4 }).paragraphs.map((p) => p.text)
    check('smart_fill_field 支持短关键字匹配带后缀下划线与冒号后占位符并回传新 paraRef',
        sf30.filled === 3 &&
        afterSf[1] === '甲方名称：星辰科技' &&
        afterSf[2] === '合同金额：128000 元' &&
        afterSf[3] === '签订日期：2026-12-24' &&
        sf30.results.every((r) => typeof r.paraRef === 'string' && r.paraRef.startsWith('p_')),
        JSON.stringify({ afterSf, refs: sf30.results.map((r) => r.paraRef) }))

    // 6c) proofread_doc(autoFix:true) 返回更新后的 paraRef，可直接用于 manage_comments 零 ENOENT
    docW30._restoreParagraphs([
        { text: '通知标题', style: '标题 1' },
        { text: '截止目前，各部门布署已完成，，请核对。', style: '正文' }
    ])
    wordApi.invalidateDocCaches()
    const pr30 = wordApi.proofreadDoc({ mode: 'formal', autoFix: true })
    const freshRef = pr30.updatedParagraphs?.[0]?.paraRef
    const cm30 = freshRef ? wordApi.manageComments({ action: 'add', paraRef: freshRef, text: '已复核' }) : null
    check('proofread_doc(autoFix) 返回最新 updatedParagraphs[].paraRef 并可直接用于加批注',
        pr30.fixedCount >= 2 && typeof freshRef === 'string' && freshRef.startsWith('p_') &&
        cm30 && cm30.added === true,
        JSON.stringify({ fixed: pr30.fixedCount, freshRef, cm30 }))

    // 6d) Word runner 真正未知参数仍严格报 EARGS
    const wRunner30 = createWordToolRunner(wordApi)
    let wBadCode = ''
    try { await wRunner30.__run('read_doc', { totally_bogus: 1 }) } catch (e) { wBadCode = e.code || '' }
    check('Word runner 真正未知参数仍严格拦截 [EARGS]', wBadCode === 'EARGS', wBadCode)

    globalThis.window = prevWinW30
}

/* ------------------------------------------------------------------ *
 * [31] 真机 2009 行 30 省卡死事故专项根治（多源拆表 / CSE 拦截 / 跨表判重 / 免重算）
 * ------------------------------------------------------------------ */

console.log('\n[31] 真机 2009 行 30 省卡死事故专项根治（多源拆表 / CSE 拦截 / 跨表判重 / 免重算）')
{
    const { selectTools, createToolRunner } = await import('../../src/core/tools.js')
    const { default: s31 } = await import('../../src/core/sheet.js')

    // 1) 意图路由 & 常驻保障：口语「单独拉出来」「每个省份单独拉出来一个sheet」必含 filter_to_sheet
    const tA = selectTools('帮我把各省份名单单独拉出来，注意根据姓名学号去重').map((t) => t.function.name)
    const tB = selectTools('我是让你每个省份单独拉出来一个sheet').map((t) => t.function.name)
    check('filter_to_sheet 已常驻且覆盖「单独拉出来 / 单独拉出来一个sheet」意图',
        tA.includes('filter_to_sheet') && tB.includes('filter_to_sheet'))

    const prevWin31 = globalThis.window
    const wps31 = makeWpsApp({ sheetNames: ['团队报名', '个人报名'], evaluate: true, docName: '母校行.xlsx' })
    globalThis.window = wps31.window
    const r31 = createToolRunner(s31)

    const provs = [
        '山东', '河南', '河北', '新疆', '安徽', '四川', '陕西', '湖南', '辽宁', '甘肃',
        '黑龙江', '山西', '江苏', '湖北', '重庆', '江西', '内蒙古', '福建', '贵州', '青海',
        '宁夏', '广西', '云南', '吉林', '浙江', '广东', '天津', '北京', '上海', '海南'
    ]
    const teamRows = [['宣传组名称', '学号', '姓名', '省份', '团队负责中学']]
    for (let i = 1; i <= 1790; i++) {
        const p = provs[(i - 1) % provs.length]
        teamRows.push([`${p}团`, `2026${String(i).padStart(5, '0')}`, `队员${i}`, p, `${p}一中`])
    }
    const soloRows = [['宣传组名称', '学号', '姓名', '省份', '个人负责中学']]
    for (let i = 1; i <= 5; i++) {
        const p = provs[(i - 1) % provs.length]
        soloRows.push(['个人', `2026${String(i).padStart(5, '0')}`, `队员${i}`, p, `${p}实验`])
    }
    for (let i = 6; i <= 219; i++) {
        const p = provs[(i - 1) % provs.length]
        soloRows.push(['个人', `2027${String(i).padStart(5, '0')}`, `个人${i}`, p, `${p}二中`])
    }
    s31.write('团队报名!A1:E1791', teamRows)
    s31.write('个人报名!A1:E220', soloRows)

    // 2) CSE 数组公式拦截：SMALL(IF(...)) / LARGE(IF(...)) / INDEX+MATCH(1,(...)*(...),0) 立即报 ECSE_ARRAY
    let cseFillCode = ''
    let cseSetCode = ''
    let cseMatchCode = ''
    try {
        await r31.__run('fill_formula', {
            address: '团队报名!F2:F10',
            template: '=IFERROR(INDEX(团队报名!$D$2:$D$1791,SMALL(IF(团队报名!$D$2:$D$1791="新疆",ROW(团队报名!$D$2:$D$1791)),ROW()-1)),"")'
        })
    } catch (e) { cseFillCode = e.code || '' }
    try {
        await r31.__run('set_formula', {
            address: '团队报名!F2',
            formula: '=LARGE(IF(A2:A10="山东",B2:B10),1)'
        })
    } catch (e) { cseSetCode = e.code || '' }
    try {
        await r31.__run('fill_formula', {
            address: '团队报名!F2:F5',
            template: '=INDEX(C$2:C$10,MATCH(1,(A$2:A$10="山东")*(B$2:B$10="组长"),0))'
        })
    } catch (e) { cseMatchCode = e.code || '' }
    check('fill_formula / set_formula 严格拦截传统 CSE 数组公式并报 ECSE_ARRAY',
        cseFillCode === 'ECSE_ARRAY' && cseSetCode === 'ECSE_ARRAY' && cseMatchCode === 'ECSE_ARRAY',
        JSON.stringify({ cseFillCode, cseSetCode, cseMatchCode }))

    // 3) 多表 audit_range 跨表复合主键判重（捕获同时出现在团队报名与个人报名的 5 人）
    const aud31 = await r31.__run('audit_range', {
        addresses: ['团队报名!A1:E1791', '个人报名!A1:E220'],
        key: '["学号", "姓名"]',
        header: '1'
    })
    check('多表 audit_range 精准捕获跨表重复主键（5 人）且不误报单表重复',
        aud31.checks?.crossSheetDuplicates?.found === 5 &&
        aud31.issues.some((x) => x.kind === 'crossSheetDuplicate' && x.count === 5),
        JSON.stringify({ cs: aud31.checks?.crossSheetDuplicates, issues: aud31.issues.map((x) => x.kind) }))

    // 4) filter_to_sheet 一次完成 2009 行双源合并 + 异构表头对齐 + 跨表去重 + 30 省拆表 + 来源列 + 美化
    const tStart31 = Date.now()
    const splitRes = await r31.__run('filter_to_sheet', {
        sources: ['团队报名!A1:E1791', '个人报名!A1:E220'],
        splitBy: '省份',
        dedupeBy: ['学号', '姓名'],
        sourceColumn: '报名类型'
    })
    const splitMs = Date.now() - tStart31
    const xjVals = s31.read('新疆!A1:G100').values
    const xjHeader = xjVals[0]
    const xjProvCol = xjHeader.indexOf('省份')
    const xjSrcCol = xjHeader.indexOf('报名类型')
    const xjData = xjVals.slice(1).filter((r) => r.some((v) => v !== '' && v !== null))
    const xjAllMatch = xjData.length > 0 && xjData.every((r) => r[xjProvCol] === '新疆')
    const xjHasBothSrc = xjData.some((r) => r[xjSrcCol] === '团队报名') && xjData.some((r) => r[xjSrcCol] === '个人报名')
    check('filter_to_sheet 一步完成 2009 行 30 省拆分（去重 5 人 = 2004 人，零串省，保留异构列与来源列）',
        splitRes.mode === 'split' &&
        splitRes.sheetCount === 30 &&
        splitRes.sheetsCreated === 30 &&
        splitRes.deduped === 5 &&
        splitRes.totalWrittenRows === 2004 &&
        xjHeader.includes('团队负责中学') && xjHeader.includes('个人负责中学') &&
        xjAllMatch && xjHasBothSrc && splitMs < 5000,
        JSON.stringify({ sheets: splitRes.sheetCount, written: splitRes.totalWrittenRows, deduped: splitRes.deduped, ms: splitMs, xjRows: xjData.length }))

    // 5) 对已存在的 30 张省表再次拆表：安全覆写（sheetsUpdated=30，sheetsCreated=0）
    const reSplit = await r31.__run('filter_to_sheet', {
        sources: ['团队报名!A1:E1791', '个人报名!A1:E220'],
        splitBy: '省份',
        dedupeBy: ['学号', '姓名'],
        sourceColumn: '报名类型'
    })
    check('filter_to_sheet 重复执行对已有 30 张分表幂等覆写（sheetsUpdated=30）',
        reSplit.sheetsCreated === 0 && reSplit.sheetsUpdated === 30 && reSplit.totalWrittenRows === 2004,
        JSON.stringify({ created: reSplit.sheetsCreated, updated: reSplit.sheetsUpdated }))

    // 6) 单目标多源合并去重模式（不传 splitBy，传 target:"总名单"）
    const mergeRes = await r31.__run('filter_to_sheet', {
        sources: ['团队报名!A1:E1791', '个人报名!A1:E220'],
        dedupeBy: ['学号', '姓名'],
        sourceColumn: '报名类型',
        target: '总名单'
    })
    check('filter_to_sheet 支持多源合并去重落单张表（总名单 2004 人）',
        mergeRes.mode === 'merge' && mergeRes.matched === 2004 && mergeRes.deduped === 5 &&
        s31.workbookInfo().sheets.includes('总名单'),
        JSON.stringify({ mode: mergeRes.mode, matched: mergeRes.matched, deduped: mergeRes.deduped }))

    globalThis.window = prevWin31
}

}
