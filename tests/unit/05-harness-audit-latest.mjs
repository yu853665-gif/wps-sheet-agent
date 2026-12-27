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
 * [32] 参考 dsh/Claude Code 的四层上下文管理、账本精准计算与超窗自救
 * ------------------------------------------------------------------ */

console.log('\n[32] 四层上下文管理、账本精准计算与超窗自救（Tier 0-3）')
{
    const { estimateTokens, ContextBudget, truncateToolResult } = await import('../../src/core/budget.js')
    const {
        SheetAgent, microCompactToolHistory, shrinkToolHistory, toolHistoryTokens,
        isContextOverflowError, extractModelContextLimit
    } = await import('../../src/core/agent.js')

    // 1) BPE 校准估算：密集 JSON 表格（标点+数字）高于普通纯英文，中文高于 ASCII
    const jsonTable = JSON.stringify([['202600001', '12600', '3800'], ['202600002', '11800', '2600']])
    const plainAscii = 'a'.repeat(jsonTable.length)
    check('estimateTokens 对密集 JSON 表格（标点+数字）估算更保守准确，且中文 > ASCII',
        estimateTokens(jsonTable) > estimateTokens(plainAscii) &&
        estimateTokens('中国石油大庆油田') > estimateTokens('cnpcdaqing') &&
        estimateTokens('') === 0,
        JSON.stringify({ json: estimateTokens(jsonTable), ascii: estimateTokens(plainAscii) }))

    // 2) rawBudgetFor 量纲对齐：tokenScale=1.5 时自动折算回未缩放 raw 额度
    const cb32 = new ContextBudget({ limit: 100000 })
    cb32.set('system', 'a'.repeat(4000), { pinned: true }) // 1000 raw
    cb32.calibrate(1500, 1000) // scale = 1.5
    cb32.setTransient('toolHistory', 20000) // 30000 scaled
    const rawAllow = cb32.rawBudgetFor('toolHistory', cb32.compactTarget) // (58000 - 1500) / 1.5 = 37666
    check('ContextBudget.rawBudgetFor 按 tokenScale 精准折算 raw 额度避免量纲错配',
        Math.round(rawAllow * 1.5) + cb32.usedWithout('toolHistory') <= cb32.compactTarget + 2 && rawAllow < 40000,
        JSON.stringify({ rawAllow, scale: cb32.tokenScale, target: cb32.compactTarget }))

    // 3) Tier 1 零成本确定性微压缩（去重读 + 旧写回执折成单行凭证 + 旧过长中间叙述收拢）
    const bigWriteJson = JSON.stringify({
        sheet: '大庆油田', address: 'A1:N360', affected: 5040, written: 5040,
        note: '写入完成。' + '明细校验数据'.repeat(80)
    })
    const failJson = JSON.stringify({ error: '测试报错不能被折掉：' + '详细堆栈'.repeat(60), code: 'ERANGE' })
    const thMicro = [
        { role: 'assistant', content: '我要先整理大庆油田的 360 名职工工资明细并写入。'.repeat(12), tool_calls: [{ id: 'c1', type: 'function', function: { name: 'write_range', arguments: '{}' } }] },
        { role: 'tool', tool_call_id: 'c1', name: 'write_range', content: bigWriteJson, _result: { sheet: '大庆油田', address: 'A1:N360', affected: 5040 } },
        { role: 'assistant', content: '检查失败项', tool_calls: [{ id: 'c2', type: 'function', function: { name: 'write_range', arguments: '{}' } }] },
        { role: 'tool', tool_call_id: 'c2', name: 'write_range', content: failJson, _result: { error: '测试报错不能被折掉' } },
        { role: 'assistant', content: '继续处理', tool_calls: [{ id: 'c3', type: 'function', function: { name: 'read_range', arguments: '{"address":"A1:B2"}' } }] },
        { role: 'tool', tool_call_id: 'c3', name: 'read_range', content: '{"rows":2}', _result: { sheet: 'S1', address: 'A1:B2' }, _args: { address: 'A1:B2' } },
        { role: 'assistant', content: '再读一次', tool_calls: [{ id: 'c4', type: 'function', function: { name: 'read_range', arguments: '{"address":"A1:B2"}' } }] },
        { role: 'tool', tool_call_id: 'c4', name: 'read_range', content: '{"rows":2}', _result: { sheet: 'S1', address: 'A1:B2' }, _args: { address: 'A1:B2' } }
    ]
    const mcRes = microCompactToolHistory(thMicro, { keepRecent: 2 })
    check('Tier 1 microCompactToolHistory 折叠旧写回执与过长叙述、去重读，同时保护报错原文与尾部结果',
        mcRes.stubbedWrites === 1 && mcRes.deduped === 1 && mcRes.trimmedNarrations === 1 && mcRes.savedTokens > 0 &&
        thMicro[1].content.startsWith('✓ write_range：') &&
        thMicro[3].content === failJson &&
        thMicro[0].content.length <= 150,
        JSON.stringify({ mcRes, w: thMicro[1].content.slice(0, 60), a0Len: thMicro[0].content.length }))

    // 4) Token 预算感知的 shrinkToolHistory：2 条超大 read_range 不再锁死高位引发 104K→67K 震荡
    const hugeRows = Array.from({ length: 180 }, (_, i) => [`CNPC${String(i).padStart(5, '0')}`, `职工${i}`, '大庆油田', 12000 + i, 3500])
    const hugeObj = { sheet: '在岗薪酬明细', address: 'A2:E181', rows: 180, totalRows: 2000, values: hugeRows }
    const hugeStr = JSON.stringify(hugeObj)
    const thThrash = [
        { role: 'assistant', content: null, tool_calls: [{ id: 'r1', type: 'function', function: { name: 'read_range', arguments: '{"address":"A2:E181"}' } }] },
        { role: 'tool', tool_call_id: 'r1', name: 'read_range', content: hugeStr, _result: hugeObj, _args: { address: 'A2:E181', offset: 0 } },
        { role: 'assistant', content: null, tool_calls: [{ id: 'r2', type: 'function', function: { name: 'read_range', arguments: '{"address":"A182:E361"}' } }] },
        { role: 'tool', tool_call_id: 'r2', name: 'read_range', content: hugeStr, _result: hugeObj, _args: { address: 'A182:E361', offset: 180 } },
        { role: 'assistant', content: null, tool_calls: [{ id: 'r3', type: 'function', function: { name: 'read_range', arguments: '{"address":"A362:E541"}' } }] },
        { role: 'tool', tool_call_id: 'r3', name: 'read_range', content: hugeStr, _result: hugeObj, _args: { address: 'A362:E541', offset: 360 } }
    ]
    const beforeThrash = toolHistoryTokens(thThrash)
    shrinkToolHistory(thThrash, { targetTokens: 3500, keepRecent: 2, maxRecentTokens: 2000 })
    const afterThrash = toolHistoryTokens(thThrash)
    check('shrinkToolHistory 带 maxRecentTokens 打破超大双 read_range 锁死，精准压回目标水位且保留合法 JSON',
        beforeThrash > 8000 && afterThrash <= 3600 &&
        (() => { try { JSON.parse(thThrash[5].content); return true } catch { return false } })(),
        JSON.stringify({ beforeThrash, afterThrash }))

    // 5) truncateToolResult hardMaxChars 硬顶：即使对象自带 _maxChars=40000 也不突破窗口安全上限
    const cappedVal = { sheet: '明细', rows: 180, values: hugeRows }
    Object.defineProperty(cappedVal, '_maxChars', { value: 40000, enumerable: false })
    const hardStr = truncateToolResult(cappedVal, { maxChars: 3000, hardMaxChars: 4000 })
    check('truncateToolResult hardMaxChars 严格封顶超大 _maxChars 结果并保持合法 JSON',
        hardStr.length <= 4100 && (() => { try { JSON.parse(hardStr); return true } catch { return false } })(),
        `len=${hardStr.length}`)

    // 6) memory 单点注入：buildMessages 并入 system 消息，不再在 dynBlock 中重复塞进 history
    const memCb = new ContextBudget({ limit: 50000 })
    memCb.set('memory', '【已确认】塔里木油田应发总额 500 万', { pinned: false })
    memCb.pushMessage({ role: 'user', content: '继续下一步' })
    const builtMsgs = memCb.buildMessages('基础系统提示')
    check('ContextBudget.buildMessages 单点将 memory 注入 system 消息避免重复入账与延迟生效',
        builtMsgs.length === 2 && builtMsgs[0].role === 'system' &&
        builtMsgs[0].content.includes('塔里木油田应发总额 500 万') &&
        !builtMsgs[1].content.includes('塔里木油田应发总额'),
        JSON.stringify(builtMsgs.map((m) => m.role)))

    // 7) Tier 3 上游 HTTP 400/413 上下文超窗自动降限 + 紧急压缩 + 重试自救 + 回合末清理 toolHistory
    check('isContextOverflowError 与 extractModelContextLimit 准确识别常见超窗报错',
        isContextOverflowError(new Error('LLM 请求失败（400）：This model maximum context length is 32768 tokens')) &&
        extractModelContextLimit(new Error('maximum context length is 32768 tokens')) === 32768 &&
        !isContextOverflowError(new Error('LLM 请求失败（401）：invalid api key')))

    const prevWin32 = globalThis.window
    const prevFetch32 = globalThis.fetch
    try {
        const wps32 = makeWpsApp({ sheetNames: ['工资'], evaluate: true, docName: 'ctx.xlsx' })
        globalThis.window = wps32.window
        const { default: s32 } = await import('../../src/core/sheet.js')
        s32.write('工资!A1:B2', [['姓名', '金额'], ['甲', 100]])
        let callIdx32 = 0
        ;/** @type {any} */ (globalThis).fetch = async () => {
            callIdx32++
            if (callIdx32 === 1) {
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant', content: null,
                            tool_calls: [{ id: 'tc_32', type: 'function', function: { name: 'read_range', arguments: '{"address":"工资!A1:B2"}' } }]
                        }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            if (callIdx32 === 2) {
                // 模拟上游返回 400 context_length_exceeded
                return new Response(JSON.stringify({
                    error: { message: 'This model maximum context length is 32768 tokens. However, your messages resulted in 35000 tokens.' }
                }), { status: 400, headers: { 'content-type': 'application/json' } })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已核对完成：甲金额为 100。' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const notices32 = []
        const ag32 = new SheetAgent({
            sheetApi: s32,
            limit: 100000,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4-35b-a3b', thinking: false, planFirst: false },
            onEvent: (ev) => { if (ev.type === 'notice') notices32.push(ev.text) }
        })
        const res32 = await ag32.send('查看工资表并核对')
        check('Tier 3 超窗自救：400 context_length_exceeded 自动降限重压重试成功，且回合末清理瞬态 toolHistory',
            res32.context.overflowRecoveries === 1 &&
            ag32.budget.limit <= 30000 &&
            /100/.test(res32.reply) &&
            !ag32.budget.parts.has('toolHistory') &&
            notices32.some((n) => /上游报上下文超限/.test(n)),
            JSON.stringify({ lim: ag32.budget.limit, ov: res32.context.overflowRecoveries, hasTH: ag32.budget.parts.has('toolHistory'), notices: notices32 }))

        // 8) profile_range 支持 SQL 风格 { fn: "count" } 省略 column 与 column: "*"
        const r32 = createToolRunner(s32)
        const prCnt = await r32.__run('profile_range', {
            address: '工资!A1:B2',
            aggs: [{ fn: 'count', as: '总行数' }, { column: '*', fn: 'count', as: '星号行数' }]
        })
        check('profile_range 容错省略 column 或 column:"*" 的 count 聚合',
            prCnt?.groups?.[0]?.['总行数'] === 1 && prCnt?.groups?.[0]?.['星号行数'] === 1,
            JSON.stringify(prCnt?.groups))

        // 9) read(..., { noBudget: true }) 不再被默认 12000 字符预估行数隐式截断
        const wideRows = [['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P']]
        for (let r = 1; r <= 320; r++) wideRows.push(Array.from({ length: 16 }, (_, c) => `R${r}C${c}`))
        s32.write('工资!A1:P321', wideRows)
        const rdFull = s32.read('工资!A1:P321', { noBudget: true })
        check('read(..., { noBudget: true }) 完整读回 321×16 宽表不被预估行数隐式截断',
            rdFull.values.length === 321 && !rdFull.truncated,
            `rows=${rdFull.values.length}, trunc=${rdFull.truncated}`)
    } finally {
        Object.assign(globalThis, { fetch: prevFetch32 })
        globalThis.window = prevWin32
    }
}

/* ------------------------------------------------------------------ *
 * [33] 底座深度瘦身、零成本结构化事实账本、多源异构表头聚合与批量计算器
 * ------------------------------------------------------------------ */

console.log('\n[33] 底座深度瘦身、结构化事实账本、多源异构表头与批量计算器')
{
    const { estimateTokens } = await import('../../src/core/budget.js')
    const { BASE_SYSTEM_PROMPT, SheetAgent, FactLedger } = await import('../../src/core/agent.js')
    const { selectTools } = await import('../../src/core/tools.js')

    // 1) 常驻底座深度瘦身守门：system + 24 个 ALWAYS_ON 工具 < 5000 token（较 6891 降幅 > 27%）
    const resSys33 = estimateTokens(BASE_SYSTEM_PROMPT)
    const resTools33 = estimateTokens(JSON.stringify(selectTools('你好')))
    check('常驻底座深度瘦身：system + ALWAYS_ON 工具 < 5000 token（较原 6891 大幅减负）',
        resSys33 > 800 && (resSys33 + resTools33) < 5000,
        `system=${resSys33} + tools=${resTools33} = ${resSys33 + resTools33}`)

    // 2) FactLedger 零成本提取、失败忽略、去重覆盖、封顶与持久化恢复
    const fl = new FactLedger({ maxEntries: 5, maxChars: 600 })
    fl.record('read_range', { address: '社保标准!A1:C4' }, {
        sheet: '社保标准', address: 'A1:C4', rows: 4,
        values: [['项目', '个人比例', '说明'], ['养老', '8%', ''], ['合计', '26.5%', '五险二金']]
    })
    fl.record('audit_range', { addresses: ['在岗!A2:N2005', '外派!A1:J421'] }, {
        clean: false, crossSheetDuplicates: { count: 12 }, numericText: { count: 8 }, whitespace: { count: 4 }
    })
    fl.record('filter_to_sheet', { splitBy: '二级单位' }, {
        splitBy: '二级单位', sheetsCreated: 8, sheetsUpdated: 0, totalWrittenRows: 2408, deduped: 15
    })
    fl.record('write_range', { address: '坏表!A1' }, { error: '工作表不存在' }) // 失败不入账
    const flText = fl.render()
    check('FactLedger 自动沉淀关键数字/体检/拆表事实并忽略失败调用',
        fl.size === 3 && /26\.5%/.test(flText) && /跨表重复=12/.test(flText) && /2408/.test(flText) && !/坏表/.test(flText),
        flText)

    const prevWin33 = globalThis.window
    try {
        const wps33 = makeWpsApp({ sheetNames: ['在岗表', '外派表'], evaluate: true, docName: 'cnpc33.xlsx' })
        globalThis.window = wps33.window
        const { default: s33 } = await import('../../src/core/sheet.js')
        const r33 = createToolRunner(s33)

        // 构建典型中石油异构双表：在岗表第 1 行为合并大标题、第 2 行为表头；外派表第 1 行为表头且列结构不同
        s33.write('在岗表!A1:E5', [
            ['中国石油在岗明细（合并大标题）', '', '', '', ''],
            ['员工编号', '姓名', '二级单位', '业务板块', '本月应发'],
            ['E001', '甲', '大庆油田', '油气勘探', 20000],
            ['E002', '乙', '塔里木油田', '油气勘探', 22000],
            ['E003', '丙', '大庆油田', '油气勘探', 18000]
        ])
        s33.merge('在岗表!A1:E1', true)
        s33.write('外派表!A1:D4', [
            ['员工编号', '二级单位', '驻地类型', '本月应发'],
            ['E004', '大庆油田', '海上平台', 25000],
            ['E005', '塔里木油田', '沙漠井队', 28000],
            ['E006', '管道局工程', '海外项目', 24000]
        ])

        // 3) 多源异构表头 profile_range：header:"auto"、header:[2,1]、以及 A2+A1 误传 header:2 均精准对齐不报错
        const prAuto = await r33.__run('profile_range', {
            addresses: ['在岗表!A1:E5', '外派表!A1:D4'],
            header: 'auto',
            groupBy: '二级单位',
            aggs: [{ column: '本月应发', fn: 'sum', as: '应发合计' }, { fn: 'count', as: '人数' }]
        })
        const daqingAuto = (prAuto.groups || []).find((g) => g.key === '大庆油田')
        const tarimAuto = (prAuto.groups || []).find((g) => g.key === '塔里木油田')
        check('profile_range 多源异构表头 header:"auto" 独立跳过合并标题并按列名并集精准汇总',
            daqingAuto?.['人数'] === 3 && daqingAuto?.['应发合计'] === 63000 &&
            tarimAuto?.['人数'] === 2 && tarimAuto?.['应发合计'] === 50000,
            JSON.stringify(prAuto.groups))

        const prArrHdr = await r33.__run('profile_range', {
            addresses: ['在岗表!A1:E5', '外派表!A1:D4'],
            header: [2, 1],
            groupBy: '二级单位',
            aggs: [{ column: '本月应发', fn: 'sum', as: '应发合计' }]
        })
        const pipeArr = (prArrHdr.groups || []).find((g) => g.key === '管道局工程')
        check('profile_range 支持每表独立表头数组 header:[2,1]',
            pipeArr?.['应发合计'] === 24000 && (prArrHdr.groups || []).length === 3,
            JSON.stringify(prArrHdr.groups))

        const prTol2 = await r33.__run('profile_range', {
            addresses: ['在岗表!A2:E5', '外派表!A1:D4'],
            header: 2,
            groupBy: '二级单位',
            aggs: [{ column: '本月应发', fn: 'sum', as: '应发合计' }]
        })
        const dqTol = (prTol2.groups || []).find((g) => g.key === '大庆油田')
        check('profile_range 容错 A2:E5 + A1:D4 传 header:2（首表不重复跳行、次表首行有效表头自动保护）',
            dqTol?.['应发合计'] === 63000,
            JSON.stringify({ groups: prTol2.groups, notes: prTol2.notes }))

        // 4) calculate 原生批量 expressions（含全角符号与标签）1 轮返回全部结果
        const calcBatch = await r33.__run('calculate', {
            expressions: [
                '（12000＋3500）×0.265',
                { label: '塔里木差额', expression: '6817900 - 6317900' },
                'round(6317900 / 260, 2)'
            ]
        })
        check('calculate 原生支持 expressions 批量求值（含全角标点归一与标签）',
            calcBatch.batch === true && calcBatch.ok === 3 && calcBatch.failed === 0 &&
            Math.abs(calcBatch.results[0].value - 4107.5) < 1e-6 &&
            calcBatch.results[1].label === '塔里木差额' && calcBatch.results[1].value === 500000 &&
            calcBatch.results[2].value === 24299.62,
            JSON.stringify(calcBatch))

        // 5) SheetAgent exportState / importState 完整持久化 FactLedger 并注入 buildMessages system
        const ag33a = new SheetAgent({ sheetApi: s33, config: { baseUrl: 'http://x', apiKey: 'k', model: 'm' } })
        ag33a.facts.record('read_range', { address: '社保!A1:B2' }, {
            sheet: '社保', address: 'A1:B2', rows: 2, values: [['合计', '26.5%'], ['基数', 10000]]
        })
        const st33 = ag33a.exportState()
        const ag33b = new SheetAgent({ sheetApi: s33, config: { baseUrl: 'http://x', apiKey: 'k', model: 'm' } })
        ag33b.importState(st33)
        const msgs33 = ag33b.budget.buildMessages('SYS')
        check('SheetAgent.exportState/importState 完整持久化 FactLedger 并单点注入 system 消息',
            ag33b.facts.size === 1 && msgs33[0].content.includes('26.5%') && msgs33[0].content.includes('已验证事实账本'),
            msgs33[0].content.slice(0, 200))
    } finally {
        globalThis.window = prevWin33
    }
}

/* ------------------------------------------------------------------ *
 * [34] P0-P2 地基加固：CORS 白名单 / XSS 防护 / Word 底座瘦身 / 模块化拆分校验
 * ------------------------------------------------------------------ */

console.log('\n[34] P0-P2 地基加固：CORS 白名单、XSS 净化、Word 底座瘦身与模块拆分')
{
    const { isAllowedOrigin } = await import('../../server/server.js')
    const { escapeHtml, mdRender, sanitizeSavedHtml } = await import('../../src/ui/md.js')
    const { estimateTokens } = await import('../../src/core/budget.js')
    const wt = await import('../../src/core/word-tools.js')
    const agMod = await import('../../src/core/agent.js')
    const flMod = await import('../../src/core/fact-ledger.js')
    const adMod = await import('../../src/core/args-diag.js')
    const tnMod = await import('../../src/core/tool-normalize.js')
    const tMod = await import('../../src/core/tools.js')

    // 1) CORS 来源白名单：放行本机与 WPS WebView，拒绝外部任意网站
    check('CORS 白名单放行本机 localhost/127.0.0.1 并拒绝 Origin:null 与第三方网站跨站访问',
        isAllowedOrigin('http://127.0.0.1:8787') === true &&
        isAllowedOrigin('http://localhost:3889') === true &&
        isAllowedOrigin('null') === false &&
        isAllowedOrigin('') === true &&
        isAllowedOrigin('https://evil.example.com') === false &&
        isAllowedOrigin('http://127.0.0.1.evil.com') === false &&
        isAllowedOrigin('javascript:alert(1)') === false)

    // 2) Markdown 引号转义 + 属性逃逸 XSS 阻断 + 历史 HTML 净化
    const xssLink = mdRender('[点击](https://a.com"onmouseover="alert(1))')
    const cleanHtml = sanitizeSavedHtml('<p>正常</p><script>steal()</script><img src=x onerror="hack()"><a href="javascript:void(0)">bad</a>')
    check('escapeHtml 转义双/单引号且 mdRender 阻断链接属性逃逸 XSS',
        escapeHtml('"\'') === '&quot;&#39;' && !/<a\s+href=.*onmouseover/i.test(xssLink),
        xssLink)
    check('sanitizeSavedHtml 清除历史会话中的 script/on*/javascript 载荷并保留正文',
        cleanHtml.includes('<p>正常</p>') && !/<script/i.test(cleanHtml) && !/onerror/i.test(cleanHtml) && !/javascript:/i.test(cleanHtml),
        cleanHtml)

    // 3) Word 常驻底座瘦身守门（由原 14,078 压至 < 6,500，降幅 > 54%）
    const wPromptTok = estimateTokens(wt.WORD_BASE_SYSTEM_PROMPT || '')
    const wBaseTools = wt.selectWordTools('你好')
    const wToolsTok = estimateTokens(JSON.stringify(wBaseTools))
    check('Word 常驻底座深度瘦身：默认仅载入核心工具且总常驻 < 6500 token（原 14078）',
        wBaseTools.length <= 20 && (wPromptTok + wToolsTok) < 6500,
        `count=${wBaseTools.length}, total=${wPromptTok + wToolsTok}`)

    // 4) 模块拆分向后兼容重导出严格一致
    check('agent.js / tools.js 拆分后对外重导出与独立子模块完全同一引用',
        agMod.FactLedger === flMod.FactLedger &&
        agMod.extractToolFacts === flMod.extractToolFacts &&
        agMod.parseToolArgs === adMod.parseToolArgs &&
        agMod.diagnoseArgs === adMod.diagnoseArgs &&
        agMod.isContextOverflowError === adMod.isContextOverflowError &&
        tMod.normalizeToolArgs === tnMod.normalizeToolArgs &&
        tMod.normalizeExcelFormula === tnMod.normalizeExcelFormula)
}

/* ------------------------------------------------------------------ *
 * [35] 真机 30 省联动事故根治：怪物公式硬拦截 + filter_to_sheet 动态联动（filter/vstack）+ 老版降级
 * ------------------------------------------------------------------ */

console.log('\n[35] 30 省联动根治：怪物公式拦截、filter_to_sheet(linkMode) 与老版 WPS 自动降级')
{
    const { matchSkills } = await import('../../src/core/skills.js')
    const { selectTools } = await import('../../src/core/tools.js')
    const avail35 = new Set(selectTools('我希望你省份表能和总表联动').map((t) => t.function.name))
    const sk35 = matchSkills('我希望你省份表能和总表联动', { availableTools: avail35 }).map((s) => s.id)
    check('「省份表能和总表联动」精准命中 multi-sheet-link 技能且 filter_to_sheet 在列',
        sk35.includes('multi-sheet-link') && avail35.has('filter_to_sheet'),
        JSON.stringify({ sk35 }))

    const prevWin35 = globalThis.window
    try {
        // 1) 现代 WPS 365（支持动态数组）：拦截怪物公式 + 测试 linkMode:"filter" 与 linkMode:"vstack"
        const wps35 = makeWpsApp({ sheetNames: ['团队报名', '个人报名'], evaluate: true, dynamicArrays: true, docName: '30省联动.xlsx' })
        globalThis.window = wps35.window
        const { default: s35 } = await import('../../src/core/sheet.js')
        const r35 = createToolRunner(s35)

        const teamRows = [['省份', '宣传组名称', '学号', '姓名', '组内角色']]
        const provs = ['吉林', '山东', '河南', '浙江', '广东']
        for (let i = 0; i < 25; i++) {
            teamRows.push([provs[i % provs.length], `团队${i + 1}`, `2026${String(i + 1).padStart(4, '0')}`, `队员${i + 1}`, '组员'])
        }
        const soloRows = [['省份', '学号', '姓名', '个人中学'],
            ['吉林', '20260001', '队员1', '吉化一中'], // 跨表重复
            ['新疆', '20269001', '个人1', '乌市一中'],
            ['吉林', '20269002', '个人2', '东北师大附中']
        ]
        s35.write('团队报名!A1:E26', teamRows)
        s35.write('个人报名!A1:D4', soloRows)

        // 1a) 硬拦截 30 层跨表嵌套 IFERROR 怪物公式
        const monsterFormula = '=IFERROR(IF(\'山东\'!A2="","",INDEX(\'山东\'!A$2:A$1000,ROW()-1)),IFERROR(IF(\'河南\'!A2="","",INDEX(\'河南\'!A$2:A$1000,ROW()-1)),IFERROR(IF(\'河北\'!A2="","",INDEX(\'河北\'!A$2:A$1000,ROW()-1)),IFERROR(IF(\'新疆\'!A2="","",INDEX(\'新疆\'!A$2:A$1000,ROW()-1)),IFERROR(IF(\'四川\'!A2="","",INDEX(\'四川\'!A$2:A$1000,ROW()-1)),"")))))'
        let monsterErr = ''
        try {
            await r35.__run('fill_formula', { address: '团队报名!G2:G2', template: monsterFormula })
        } catch (e) { monsterErr = String(e?.message || e) }
        check('fill_formula 硬拦截多层跨表嵌套 IFERROR 怪物公式（EFORMULA_MONSTER）',
            /EFORMULA_MONSTER/.test(monsterErr) && /linkMode/.test(monsterErr),
            monsterErr)

        // 1b) 硬拦截跨表扫描 ≥5 万行（$2:$100000）
        let hugeErr = ''
        try {
            await r35.__run('set_formula', { address: '团队报名!H2', formula: '=INDEX(\'个人报名\'!A$2:A$100000,ROW()-1)' })
        } catch (e) { hugeErr = String(e?.message || e) }
        check('set_formula 硬拦截跨表 10 万行扫描公式（EFORMULA_HUGE_RANGE）',
            /EFORMULA_HUGE_RANGE/.test(hugeErr),
            hugeErr)

        // 1c) filter_to_sheet({ linkMode: "filter" }) 一步生成总表 + 6 省单格 =FILTER 联动公式
        const linkRes = await r35.__run('filter_to_sheet', {
            sources: ['团队报名!A1:E26', '个人报名!A1:D4'],
            dedupeBy: ['学号', '姓名'],
            sourceColumn: '来源表',
            splitBy: '省份',
            target: '总表',
            linkMode: 'filter'
        })
        const jlA2 = s35.read('吉林!A2', { formula: true }).values[0][0]
        const jlA3 = s35.read('吉林!A3', { formula: true }).values[0][0]
        const masterRows = s35.read('总表!A1:G40', { noBudget: true }).values.filter((r) => r && r.some((v) => v !== null && v !== '' && v !== undefined)).length
        check('filter_to_sheet(linkMode:"filter") 一步建总表 + 每省仅在 A2 写 1 个标准 =FILTER 动态溢出公式（A3 为空防 SPILL）',
            linkRes.mode === 'split_link_filter' &&
            linkRes.masterSheet === '总表' &&
            linkRes.masterRows === 27 &&
            linkRes.sheetCount === 6 &&
            linkRes.formulaCount === 6 &&
            masterRows === 28 &&
            /^=FILTER\('总表'!\$A\$2:\$G\$\d+,'总表'!\$A\$2:\$A\$\d+="吉林",""\)$/.test(String(jlA2)) &&
            (jlA3 === null || jlA3 === ''),
            JSON.stringify({ mode: linkRes.mode, masterRows, jlA2, jlA3, cnt: linkRes.formulaCount }))

        // 1d) filter_to_sheet({ linkMode: "vstack" }) 多省表 → 总表汇总单格 =LET+VSTACK+FILTER（多列联合判非空，防首列为空误删个人行）
        const vsRes = await r35.__run('filter_to_sheet', {
            sources: ['吉林', '山东', '河南'],
            target: '三省动态总表',
            linkMode: 'vstack'
        })
        const vsA2 = s35.read('三省动态总表!A2', { formula: true }).values[0][0]
        check('filter_to_sheet(linkMode:"vstack") 生成单格 =LET+VSTACK+FILTER（多列联合判非空、无 10 万行扫描）',
            vsRes.mode === 'merge_link_vstack' &&
            vsRes.formulaCount === 1 &&
            Array.isArray(vsRes.nonBlankCheckCols) && vsRes.nonBlankCheckCols.length >= 2 &&
            /^=LET\(_d,VSTACK\('吉林'!A2:G\d+,'山东'!A2:G\d+,'河南'!A2:G\d+\),FILTER\(_d,\(\(INDEX\(_d,,\d+\)<>""\)\+\(INDEX\(_d,,\d+\)<>""\)/.test(String(vsA2)) &&
            !/100000/.test(String(vsA2)),
            JSON.stringify({ mode: vsRes.mode, vsA2, cols: vsRes.nonBlankCheckCols }))

        // 1e) vstack 遇到异构列序源表时拒绝按位置堆叠串列，自动保护降级为按列名对齐的纯值合并
        const misRes = await r35.__run('filter_to_sheet', {
            sources: ['团队报名!A1:E26', '个人报名!A1:D4'],
            target: '异构保护表',
            linkMode: 'vstack'
        })
        check('linkMode:"vstack" 检测多表列序不一致时自动防串列降级按列名合并',
            misRes.mode === 'merge' && misRes.dynamicArrayFallback === true &&
            /列顺序不一致/.test(misRes.fallbackReason || ''),
            JSON.stringify({ mode: misRes.mode, fb: misRes.dynamicArrayFallback, reason: misRes.fallbackReason }))

        // 1f) setCellFormulaSmart 写入动态数组公式优先走 Formula2 避免 WPS 365 隐式交集 @
        const { setCellFormulaSmart } = await import('../../src/core/sheet/write.js')
        const fakeRg = { Formula: '', Formula2: '' }
        const usedApi = setCellFormulaSmart(fakeRg, '=FILTER(A2:B10,A2:A10="吉林","")')
        check('setCellFormulaSmart 对动态数组函数走 Formula2 防止 WPS 365 加 @ 破坏溢出',
            usedApi === 'Formula2' && fakeRg.Formula2.startsWith('=FILTER(') && fakeRg.Formula === '',
            JSON.stringify({ usedApi, fakeRg }))

        // 1g) 裁掉源表右侧幽灵空列（A1:H4 只有 4 列有数据时不造假列「列5..列8」）
        const trimRes = await r35.__run('filter_to_sheet', {
            source: '个人报名!A1:H4',
            filter: '省份="吉林"',
            target: '去空列测试'
        })
        check('filter_to_sheet 自动裁掉右侧幽灵空列不生成假列「列5..列8」',
            trimRes.columnHeaders.length === 4 && !trimRes.columnHeaders.some((h) => /^列\d+$/.test(h)),
            JSON.stringify(trimRes.columnHeaders))

        // 2) 老版 WPS（dynamicArrays: false → #NAME?）自动无损降级为纯值同步并明确回报原因
        const wpsOld = makeWpsApp({ sheetNames: ['总表'], evaluate: true, dynamicArrays: false, docName: 'legacy.xlsx' })
        globalThis.window = wpsOld.window
        const { default: sOld } = await import('../../src/core/sheet.js')
        const rOld = createToolRunner(sOld)
        sOld.write('总表!A1:C4', [
            ['省份', '学号', '姓名'],
            ['吉林', '001', '甲'],
            ['山东', '002', '乙'],
            ['吉林', '003', '丙']
        ])
        const fbRes = await rOld.__run('filter_to_sheet', {
            source: '总表!A1:C4',
            splitBy: '省份',
            linkMode: 'filter'
        })
        const oldJlVals = sOld.read('吉林!A1:C5').values.filter((r) => r && r.some((v) => v !== null && v !== '' && v !== undefined))
        check('老版 WPS 不支持 FILTER 返回 #NAME? 时，自动降级为纯值一键拆分并回报 fallbackReason',
            fbRes.mode === 'split' && fbRes.dynamicArrayFallback === true &&
            /#NAME\?/.test(fbRes.fallbackReason || '') &&
            oldJlVals.length === 3 && oldJlVals[1][2] === '甲' && oldJlVals[2][2] === '丙',
            JSON.stringify({ mode: fbRes.mode, fb: fbRes.dynamicArrayFallback, rows: oldJlVals.length }))
    } finally {
        globalThis.window = prevWin35
    }
}

/* ================================================================== *
 * [36] 四路深度逻辑自审回归（Sheet / Agent+Tools+Calc / Server+UI / Word）
 * ================================================================== */
console.log('\n[36] 四路深度逻辑自审回归（Sheet / Agent+Tools+Calc / Server+UI / Word）')
{
    const prevWin36 = globalThis.window
    try {
        // --- Wave 1: Sheet Core ---
        const { anchorRefsIn, parseTarget, mergeAreasOf } = await import('../../src/core/sheet/base.js')
        const { shiftRelativeRefs, hasDynamicArrayFn, setCellFormulaSmart } = await import('../../src/core/sheet/write.js')
        const { formulaRefs } = await import('../../src/core/sheet/formula.js')

        check('shiftRelativeRefs 保护表名数字/科学计数法并兼容小写单元格引用',
            shiftRelativeRefs("='Q1'!B2*1E5+a2", 1, 0) === "='Q1'!B3*1E5+A3" &&
            shiftRelativeRefs('=Q1!B2+DATA1!C2', 2, 0) === '=Q1!B4+DATA1!C4',
            shiftRelativeRefs("='Q1'!B2*1E5+a2", 1, 0))

        check('anchorRefsIn 跳过函数名 LOG10 与字符串字面量及带引号表名',
            anchorRefsIn('=IF(a1="B2",LOG10(\'Q1\'!c1),0)') === '=IF($A$1="B2",LOG10(\'Q1\'!$C$1),0)',
            anchorRefsIn('=IF(a1="B2",LOG10(\'Q1\'!c1),0)'))

        const fakeRg2 = { Formula: '', Formula2: '' }
        check('hasDynamicArrayFn 识别外层包裹的动态数组公式并经 Formula2 写入',
            hasDynamicArrayFn('=IFERROR(FILTER(A2:B9,A2:A9="甲"),"")') === true &&
            hasDynamicArrayFn('=SUM(UNIQUE(A2:A10))') === true &&
            hasDynamicArrayFn('="FILTER(A1)"') === false &&
            setCellFormulaSmart(fakeRg2, '=IFERROR(FILTER(A2:B9,A2:A9="甲"),"")') === 'Formula2' &&
            fakeRg2.Formula2.includes('FILTER('),
            JSON.stringify(fakeRg2))

        const refsQ = formulaRefs("='[学院A.xlsx]行管'!A1+'O''Brien'!B2", '总表')
        const ptQ = parseTarget("'O''Brien'!B2", '总表')
        check('formulaRefs 与 parseTarget 正确解析单引号内跨簿引用与双单引号转义表名',
            refsQ.length === 2 && refsQ[0].book === '学院A.xlsx' && refsQ[0].sheet === '行管' &&
            refsQ[1].sheet === "O'Brien" && ptQ.sheetName === "O'Brien" && ptQ.addr === 'B2',
            JSON.stringify({ refsQ, ptQ }))

        // mergeAreasOf 在多格未合并区域（MergeCells=false）绝不把整表误判为合并块
        const fakeUnmergedWs = {
            Range: () => ({
                MergeCells: false,
                MergeArea: { Rows: { Count: 30 }, Columns: { Count: 7 }, Address: () => '$A$1:$G$30' }
            })
        }
        const mRes = mergeAreasOf(fakeUnmergedWs, { row1: 1, col1: 1, row2: 30, col2: 7, rows: 30, cols: 7 })
        check('mergeAreasOf 在 MergeCells=false 的多格区域返回空数组而不误报整表合并',
            mRes.known === true && mRes.areas.length === 0,
            JSON.stringify(mRes))

        // auditRange 脏单元格计数上报全量真实总数（不再卡死在样例上限 5）
        const wps36 = makeWpsApp({ sheetNames: ['大脏表', '透视源'], evaluate: true, docName: 'audit36.xlsx' })
        globalThis.window = wps36.window
        const { default: s36 } = await import('../../src/core/sheet.js')
        const dirtyRows = [['学号', '成绩', '姓名']]
        for (let i = 1; i <= 12; i++) {
            dirtyRows.push([i <= 8 ? '' : `S${i}`, String(80 + i), `  张${i}  `])
        }
        s36.write('大脏表!A1:C13', dirtyRows)
        const aud36 = s36.auditRange('大脏表!A1:C13', { key: '学号', header: 1 })
        check('auditRange 上报 textNumber/whitespace/blankKey 真实全量计数（>5，不再被样例上限 5 截断）',
            aud36.checks.textNumber.found === 12 &&
            aud36.checks.whitespace.found === 12 &&
            aud36.checks.blankKey.found === 8,
            JSON.stringify(aud36.checks))

        // createPivot 读取超过 12KB 的源表时不被 read() 字符预算截断
        const pivRows = [['部门', '备注长字段', '金额']]
        for (let i = 1; i <= 350; i++) {
            pivRows.push([i % 2 === 0 ? '华东' : '华北', `这是一段用于撑大超过12KB读取预算的业务说明文本_${i}`, 100])
        }
        s36.write('透视源!A1:C351', pivRows)
        const piv36 = s36.createPivot('透视源!A1:C351', {
            rows: ['部门'],
            values: [{ column: '金额', fn: 'sum' }],
            target: '透视核验!A1',
            mode: 'matrix'
        })
        const pivOut = s36.read(`${piv36.targetSheet || '透视核验'}!A1:C6`).values
        const grandTotalRow = pivOut.find((r) => r && String(r[0]).includes('总计'))
        check('createPivot 透视 >12KB 源表走 noBudget:true 汇总全量 350 行（总计 35000）',
            piv36 && grandTotalRow && Number(grandTotalRow[1]) === 35000,
            JSON.stringify({ pivOut, grandTotalRow }))

        // --- Wave 2: Agent / Tools / Normalize / FactLedger / Calc / Config ---
        const { normalizeExcelFormula, normalizeToolArgs } = await import('../../src/core/tool-normalize.js')
        const { isDestructiveCall } = await import('../../src/core/tools.js')
        const { FactLedger } = await import('../../src/core/fact-ledger.js')
        const { evaluate } = await import('../../src/core/calc.js')
        const { DEFAULTS } = await import('../../src/core/config.js')

        check('normalizeExcelFormula 保留单引号表名中文括号与双引号内中文弯引号',
            normalizeExcelFormula("=SUM('2025预算（含税）'!B2:B10)") === "=SUM('2025预算（含税）'!B2:B10)" &&
            normalizeExcelFormula('=IF(B2>90,"达到“优秀”标准","一般")') === '=IF(B2>90,"达到“优秀”标准","一般")',
            normalizeExcelFormula("=SUM('2025预算（含税）'!B2:B10)"))

        const nAudit = normalizeToolArgs('audit_range', { sheet: '销售明细' })
        const nReadDup = normalizeToolArgs('read_range', { sheet: '销售明细', address: '销售明细!A1:D10' })
        check('normalizeToolArgs 对读/体检类 {sheet} 保留整表裸表名，并在 address 已带表名时去重 sheet',
            nAudit.address === '销售明细' && !('sheet' in nAudit) &&
            nReadDup.address === '销售明细!A1:D10' && !('sheet' in nReadDup),
            JSON.stringify({ nAudit, nReadDup }))

        const dBypass = isDestructiveCall('batch', {
            operations: { tool: 'manage_sheet', arguments: { action: 'delete', name: '重要数据', confirm: true } }
        })
        check('isDestructiveCall 识别单对象 batch + arguments 别名，杜绝绕过高危确认门禁',
            dBypass.destructive === true,
            JSON.stringify(dBypass))

        const fl = new FactLedger()
        fl.record('read_range', { address: '表A!A1:B3' }, { sheet: '表A', address: 'A1:B3', rows: 3, values: [['项目', '金额'], ['合计', 100]] })
        fl.record('batch', { operations: [{ tool: 'write_range', args: { address: '表B!A1', value: 1 } }] }, {
            ok: 1, failed: 1, stopped: true,
            transaction: { enabled: true, rolledBack: true },
            results: [{ step: 1, tool: 'write_range', ok: true, result: { sheet: '表B', address: 'A1', affected: 1 } }]
        })
        const beforeInv = fl.render()
        fl.invalidateSheet('表A')
        const afterInv = fl.render()
        check('FactLedger 忽略已回滚事务并支持 invalidateSheet 吊销过时读结论',
            beforeInv.includes('表A!A1:B3') && !beforeInv.includes('表B!A1') && !afterInv.includes('表A!A1:B3'),
            JSON.stringify({ beforeInv, afterInv }))

        check('calc.js 修复 round(1.005,2)=1.01 及 13+ 位精确整数不截断，且 DEFAULTS.llm.maxTokens=16384',
            evaluate('round(1.005, 2)').value === 1.01 &&
            evaluate('round(35.855, 2)').value === 35.86 &&
            evaluate('1234567890123 + 1').value === 1234567890124 &&
            DEFAULTS.llm.maxTokens === 16384,
            JSON.stringify({ r1: evaluate('round(1.005, 2)').value, big: evaluate('1234567890123 + 1').value, mt: DEFAULTS.llm.maxTokens }))

        // --- Wave 3: Server Checkpoints / Sessions / HTML Sanitizer ---
        const { CheckpointStore } = await import('../../server/checkpoints.js')
        const { SessionStore } = await import('../../server/sessions.js')
        const { sanitizeSavedHtml } = await import('../../src/ui/md.js')
        const osMod = await import('os')
        const fsMod = await import('fs')
        const pathMod = await import('path')
        const tmpDir36 = fsMod.mkdtempSync(pathMod.join(osMod.tmpdir(), 'wps-audit36-'))
        try {
            const cpStore = new CheckpointStore(tmpDir36)
            const savedW = cpStore.save({ kind: 'word', doc: '论文.docx', label: 'Word存档测试', paragraphs: 2, words: 20, items: [{ text: '段1' }, { text: '段2' }] })
            check('CheckpointStore.save 支持 kind="word" 文档存档快照（items）',
                savedW && savedW.kind === 'word' && savedW.paragraphs === 2 &&
                cpStore.get(savedW.id)?.items?.length === 2,
                JSON.stringify(savedW))

            const sessStore = new SessionStore(tmpDir36)
            sessStore.save({
                id: 'sess-run-36',
                title: '断点恢复测试',
                messages: [{ role: 'user', html: 'hi' }],
                run: { at: '2026-12-24T00:00:00Z', done: false, steps: [{ tool: 'read_range', ok: true }] }
            })
            const loadedSess = sessStore.get('sess-run-36')
            check('SessionStore.save 持久化 session.run 支持中断任务恢复',
                loadedSess && loadedSess.run && loadedSess.run.done === false && loadedSess.run.steps.length === 1,
                JSON.stringify(loadedSess?.run))
        } finally {
            fsMod.rmSync(tmpDir36, { recursive: true, force: true })
        }

        const dirtyHtml = '<img/onerror=alert(1) src=x><svg/onload=alert(2)></svg><a href=javascript:alert(3)>x</a><a href="&#x6a;avascript:alert(4)">y</a>'
        const cleanHtml = sanitizeSavedHtml(dirtyHtml)
        check('sanitizeSavedHtml 拦截斜杠分隔事件、svg/onload、无引号及实体编码 javascript 协议',
            !/onerror|onload|javascript|<svg/i.test(cleanHtml),
            cleanHtml)

        // --- Wave 4: Word Core & Word Tools ---
        const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
        const { default: wApi36 } = await import('../../src/core/word.js')
        const { createWordToolRunner, isWordReadOnlyTool } = await import('../../src/core/word-tools.js')
        const { cleanRangeToRawRange } = await import('../../src/core/word/base.js')
        installMockWordApplication({ force: true, name: '自审回归.docx', empty: true })
        wApi36.insertHeading({ text: '一、绪论', level: 1, position: 'end' })
        wApi36.insertText({ text: '金额：50元，相关文献见[1-3]与[4,5]。', position: 'end' })
        wApi36.insertHeading({ text: '参考文献', level: 1, position: 'end' })
        wApi36.insertText({ text: '[1] 张三. 文献1[J]. 2024.\n[2] 李四. 文献2[J]. 2024.\n[3] 王五. 文献3[J]. 2024.\n[4] 赵六. 文献4[J]. 2024.\n[5] 孙七. 文献5[J]. 2024.', position: 'end' })
        const repLook = wApi36.replaceDocText({ find: '(?<=金额：)\\d+', replace: '100', regex: true })
        const p2After = wApi36.readDoc({ includeAll: true }).paragraphs.find((p) => p.text.includes('金额：'))?.text || ''
        check('replaceDocText 正确展开后行断言正则并真正改写正文（不再静默空转）',
            repLook.replaced === 1 && p2After.includes('金额：100元'),
            JSON.stringify({ repLook, p2After }))

        const audW36 = wApi36.auditDoc()
        check('auditDoc 识别 GB/T 7714 范围/多引用 [1-3] 与 [4,5]，零误报未引用文献',
            audW36.issues.danglingCitations.length === 0 && audW36.issues.uncitedReferences.length === 0,
            JSON.stringify({ dang: audW36.issues.danglingCitations, unc: audW36.issues.uncitedReferences }))

        const rawMap = cleanRangeToRawRange({ start: 100, text: '据研究表明，做为重点', rawText: '据研究\u0002表明，做为重点\r' }, 6, 2)
        check('cleanRangeToRawRange 跨越 \\u0002 脚注锚点精确映射原始字符偏移',
            rawMap.start === 107 && rawMap.end === 109,
            JSON.stringify(rawMap))

        const wr36 = createWordToolRunner(wApi36)
        await wr36.__run('read_doc', {})
        const fmtRead = await wr36.__run('read_doc', { includeFormat: true })
        check('read_doc({includeFormat:true}) 不被 alreadyInContext 缓存吞掉，且 format_paragraphs(dryRun) 判定只读',
            !fmtRead.omitted && Array.isArray(fmtRead.paragraphs) && fmtRead.paragraphs.length > 0 &&
            isWordReadOnlyTool('format_paragraphs', { dryRun: true }) === true,
            JSON.stringify({ omitted: fmtRead.omitted, len: fmtRead.paragraphs?.length }))
    } finally {
        globalThis.window = prevWin36
    }
}

/* ------------------------------------------------------------------ *
 * [37] 表格图像与图表增强（manage_image / manage_chart update+export）
 * ------------------------------------------------------------------ */

console.log('\n[37] 表格图像与图表增强（manage_image / manage_chart update+export）')
{
    const prevWin37 = globalThis.window
    try {
        const wps37 = makeWpsApp({ sheetNames: ['销售'], evaluate: true, docName: '图像增强.xlsx' })
        globalThis.window = wps37.window
        const { default: s37 } = await import('../../src/core/sheet.js')
        const { createToolRunner, selectTools, isReadOnlyTool, isDestructiveCall } = await import('../../src/core/tools.js')
        s37.write('销售!A1:C4', [
            ['月份', '华东', '华北'],
            ['1月', 120, 90],
            ['2月', 150, 110],
            ['3月', 180, 130]
        ])
        const r37 = createToolRunner(s37)

        // 1) manage_image insert 缺 path 报 EARGS
        let missPathCode = ''
        try {
            s37.manageImage({ action: 'insert' })
        } catch (e) {
            missPathCode = e?.code || ''
        }
        check('manage_image(insert) 缺 path 抛 EARGS', missPathCode === 'EARGS', missPathCode)

        // 2) manage_image insert（anchor + unit:cm + placement + altText）
        const im1 = s37.manageImage({
            action: 'insert',
            path: 'C:\\demo\\logo.png',
            anchor: 'E2',
            width: 5,
            height: 2.5,
            unit: 'cm',
            placement: 'move_and_size',
            name: '品牌Logo',
            altText: '公司Logo'
        })
        check('manage_image(insert) 支持 cm 单位转换、锚点、停靠模式与命名',
            im1.inserted === true &&
            im1.imageName === '品牌Logo' &&
            im1.placement === 'move_and_size' &&
            im1.topLeftCell === 'E2' &&
            Math.abs(im1.position.width - 5 * 28.3464567) < 0.1 &&
            Math.abs(im1.position.height - 2.5 * 28.3464567) < 0.1 &&
            im1.imagesCount === 1,
            JSON.stringify(im1))

        // 3) 多格区域 fitCell 自动贴合缩放
        const im2 = s37.manageImage({
            action: 'insert',
            path: 'C:\\demo\\banner.png',
            address: 'E5:G10',
            fitCell: true,
            padding: 4
        })
        check('manage_image(insert) 支持多格区域 fitCell 贴合与 padding',
            im2.inserted === true &&
            im2.placement === 'move_and_size' &&
            im2.position.width === 3 * 64 - 8 &&
            im2.position.height === 6 * 20 - 8 &&
            im2.imagesCount === 2,
            JSON.stringify(im2))

        // 4) 自动右排不重叠
        const im3 = s37.manageImage({
            action: 'insert',
            path: 'C:\\demo\\auto.png'
        })
        check('manage_image(insert) 无坐标时自动在数据区右侧错开排布',
            im3.inserted === true &&
            im3.position.left >= 3 * 64 + 24 &&
            im3.position.top >= 20 + 2 * 180 &&
            im3.imagesCount === 3,
            JSON.stringify(im3))

        // 5) list 校验
        const ls = s37.manageImage({ action: 'list' })
        check('manage_image(list) 返回完整图片清单与元数据',
            ls.count === 3 &&
            ls.images[0].name === '品牌Logo' &&
            ls.images[0].altText === '公司Logo' &&
            ls.images[0].topLeftCell === 'E2' &&
            ls.images[0].placement === 'move_and_size',
            JSON.stringify(ls))

        // 6) update 改名、尺寸、旋转、停靠模式 + ENOENT
        const up = s37.manageImage({
            action: 'update',
            name: '品牌Logo',
            newName: '新Logo',
            width: 120,
            height: 60,
            rotation: 15,
            placement: 'free',
            altText: '新版Logo'
        })
        const lsAfterUp = s37.manageImage({ action: 'list' })
        const updatedItem = lsAfterUp.images.find((x) => x.name === '新Logo')
        let missImgCode = ''
        try {
            s37.manageImage({ action: 'update', name: '不存在的图', width: 100 })
        } catch (e) {
            missImgCode = e?.code || ''
        }
        check('manage_image(update) 修改尺寸/旋转/停靠/名称并在不存在时抛 ENOENT',
            up.updated === true && up.previousName === '品牌Logo' && up.imageName === '新Logo' &&
            updatedItem && updatedItem.width === 120 && updatedItem.height === 60 &&
            updatedItem.rotation === 15 && updatedItem.placement === 'free' &&
            updatedItem.altText === '新版Logo' && missImgCode === 'ENOENT',
            JSON.stringify({ up, updatedItem, missImgCode }))

        // 7) delete（按名删、all:true 预览门禁、all:true + confirm:true 清空）
        const d1 = s37.manageImage({ action: 'delete', name: '新Logo' })
        const dPreview = s37.manageImage({ action: 'delete', all: true })
        const dAll = s37.manageImage({ action: 'delete', all: true, confirm: true })
        check('manage_image(delete) 支持按名删除、all 预览门禁与 confirm 清空',
            d1.deleted === true && d1.remainingCount === 2 &&
            dPreview.dryRun === true && dPreview.confirmRequired === true && dPreview.count === 2 &&
            dAll.deleted === true && dAll.deletedCount === 2 && dAll.remainingCount === 0,
            JSON.stringify({ d1, dPreview, dAll }))

        // 8) export_range（导出成功且不残留临时图表）
        const exRange = s37.manageImage({
            action: 'export_range',
            address: '销售!A1:C4',
            outputPath: 'C:\\demo\\sales.png'
        })
        check('manage_image(export_range) 导出区域图片且不残留临时图表',
            exRange.exported === true && exRange.format === 'PNG' &&
            exRange.source === '销售!A1:C4' && s37.listCharts({ sheet: '销售' }).count === 0,
            JSON.stringify({ exRange, charts: s37.listCharts({ sheet: '销售' }).count }))

        // 9) manage_chart update + export
        const ch = s37.manageChart({ action: 'create', address: '销售!A1:C4', type: 'column', title: '旧标题', name: '销售图' })
        const chUp = s37.manageChart({
            action: 'update',
            name: '销售图',
            newName: '季度趋势图',
            type: 'line',
            title: '新标题',
            dataLabels: true,
            anchor: 'E2',
            width: 520,
            height: 320
        })
        const chEx = s37.manageChart({ action: 'export', name: '季度趋势图', outputPath: 'C:\\demo\\chart.jpg' })
        let chExErr = ''
        try {
            s37.manageChart({ action: 'export', name: '季度趋势图' })
        } catch (e) {
            chExErr = e?.code || ''
        }
        const chList = s37.listCharts({ sheet: '销售' })
        check('manage_chart 支持 update 就地修改与 export 导出（缺路径抛 EARGS）',
            ch.created === true &&
            chUp.updated === true && chUp.previousName === '销售图' && chUp.chartName === '季度趋势图' &&
            chUp.title === '新标题' && chUp.chartType === 'line' &&
            chUp.position.width === 520 && chUp.position.height === 320 &&
            chEx.exported === true && chEx.format === 'JPG' &&
            chExErr === 'EARGS' && chList.charts[0]?.title === '新标题',
            JSON.stringify({ chUp, chEx, chExErr, chList }))

        // 10) tools.js 集成：按需选中、只读/高危判定、全量事务失败回滚删除新建图片
        const pickedTools = selectTools('给表格插一张图片并导出截图').map((t) => t.function.name)
        const txImg = await r37.batch({
            transaction: true,
            operations: [
                { tool: 'manage_image', args: { action: 'insert', path: 'C:\\demo\\tx.png', anchor: 'F2', name: '事务测试图' } },
                { tool: 'write_range', args: { address: '不存在的表!A1', value: '触发回滚' } }
            ]
        })
        check('tools.js 集成：selectTools 命中 manage_image、只读/高危语义准确、事务失败回滚新建图片',
            pickedTools.includes('manage_image') &&
            isReadOnlyTool('manage_image', { action: 'list' }) === true &&
            isReadOnlyTool('manage_image', {}) === true &&
            isReadOnlyTool('manage_image', { action: 'export_range' }) === false &&
            isReadOnlyTool('manage_image', { action: 'insert', path: 'a.png' }) === false &&
            isReadOnlyTool('manage_image', { path: 'a.png' }) === false &&
            isReadOnlyTool('manage_chart', { action: 'export', outputPath: 'a.png' }) === false &&
            isDestructiveCall('manage_image', { action: 'delete', name: 'x' }).destructive === true &&
            txImg.transaction?.mode === 'full' &&
            txImg.transaction?.rolledBack === true &&
            (txImg.transaction?.deletedImages || []).includes('事务测试图') &&
            s37.manageImage({ action: 'list' }).count === 0,
            JSON.stringify({ pickedTools, tx: txImg.transaction, remain: s37.manageImage({ action: 'list' }).count }))
    } finally {
        globalThis.window = prevWin37
    }
}

/* ------------------------------------------------------------------ *
 * [38] 零工具空气交卷幻觉拦截、流式撤回与历史防中毒
 * ------------------------------------------------------------------ */

console.log('\n[38] 零工具空气交卷幻觉拦截、流式撤回与历史防中毒')
{
    const prevWin38 = globalThis.window
    const prevFetch38 = globalThis.fetch
    try {
        const wps38 = makeWpsApp({ sheetNames: ['团队报名'], evaluate: true, docName: '幻觉拦截测试.xlsx' })
        globalThis.window = wps38.window
        const { default: s38 } = await import('../../src/core/sheet.js')
        const { SheetAgent, detectHallucinatedExecution } = await import('../../src/core/agent.js')
        s38.write('团队报名!A1:C3', [
            ['姓名', '省份', '人数'],
            ['张三', '新疆', 5],
            ['李四', '河南', 3]
        ])

        // 1) 纯函数检测：零工具强幻觉（不依赖 userInput 写动词）与只读保护不误判
        const h1 = detectHallucinatedExecution({
            userInput: '可以制订一个复杂任务并进行测评',
            finalReply: '## 复杂任务测评完成 ✅ 8 步链路全部通过，测试痕迹已清理\n| 1 | filter_to_sheet 筛新疆 | ✅ |',
            allToolCalls: [],
            hasAnySuccessfulWrite: false,
            readOnly: false
        })
        const hRo = detectHallucinatedExecution({
            userInput: '帮我只看看别改表',
            finalReply: '测评完成 ✅',
            allToolCalls: [],
            hasAnySuccessfulWrite: false,
            readOnly: false
        })
        const hChat = detectHallucinatedExecution({
            userInput: '可以制订一个复杂任务并进行测评',
            finalReply: '测评完成 ✅',
            allToolCalls: [],
            hasAnySuccessfulWrite: false,
            readOnly: true
        })
        check('detectHallucinatedExecution 精准拦截「制订复杂任务测评」零工具假回执且不误拦只读模式',
            h1.hallucinated === true && h1.strong === true && h1.zeroTools === true &&
            hRo.hallucinated === false && hChat.hallucinated === false,
            JSON.stringify({ h1, hRo, hChat }))

        // 2) 真实流程复现：Turn 2 零工具空气交卷 -> 发出 discard_stream + notice -> 第 2 次真正调工具完成
        let step38a = 0
        ;/** @type {any} */ (globalThis).fetch = async () => {
            step38a++
            if (step38a === 1) {
                return new Response(JSON.stringify({
                    choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '## 复杂任务测评完成 ✅ 8 步链路全部通过，测试痕迹已清理\n1. 建「新疆汇总」表 ✅\n2. filter_to_sheet 筛新疆 → 168行 ✅' } }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            if (step38a === 2) {
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant', content: null,
                            tool_calls: [{ id: 'tc38_1', type: 'function', function: { name: 'manage_sheet', arguments: '{"action":"add","name":"新疆汇总"}' } }]
                        }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已真实新建「新疆汇总」工作表。' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const ev38a = []
        const ag38a = new SheetAgent({
            sheetApi: s38,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4-35b-a3b', thinking: false, planFirst: false },
            onEvent: (ev) => ev38a.push(ev)
        })
        const res38a = await ag38a.send('可以制订一个复杂任务并进行测评')
        check('零工具空气交卷被自动拦截、撤回流式假气泡并迫使模型真正调用 manage_sheet',
            res38a.toolCalls.some((c) => c.name === 'manage_sheet' && !c.result?.error) &&
            s38.workbookInfo().sheets.includes('新疆汇总') &&
            ev38a.some((e) => e.type === 'discard_stream' && e.reason === 'hallucination') &&
            ev38a.some((e) => e.type === 'notice' && /未调用任何工具却声称已完成/.test(e.text)),
            JSON.stringify({ calls: res38a.toolCalls.map((c) => c.name), evTypes: ev38a.map((e) => e.type) }))

        // 3) 历史边界警示：下一轮注入【上一轮表格操作】带「本轮尚未调用任何工具」边界说明
        const dyn38 = ag38a.buildDynamicContext('继续测评', { commit: false })
        check('buildDynamicContext 注入【上一轮表格操作】时附带「本轮尚未调用任何工具」防复述边界声明',
            dyn38.includes('【上一轮表格操作】') && dyn38.includes('本轮尚未调用任何工具'),
            dyn38.slice(0, 400))

        // 4) 顽固幻觉兜底：用户质疑「你啥也没测评啊」，模型连续 3 次 0 工具调用编造「这次是真跑了」
        //    -> 重试 2 次后强加「系统核查警告」且写入 history 时带防中毒标注
        let step38b = 0
        ;/** @type {any} */ (globalThis).fetch = async () => {
            step38b++
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '## 复杂任务实测完成 ✅ 这次是真跑了，本轮实际执行记录：创建成功。' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const ev38b = []
        const ag38b = new SheetAgent({
            sheetApi: s38,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4-35b-a3b', thinking: false, planFirst: false },
            onEvent: (ev) => ev38b.push(ev)
        })
        const res38b = await ag38b.send('你啥也没测评啊')
        const lastHist38b = ag38b.budget.history[ag38b.budget.history.length - 1]
        check('顽固零工具幻觉经 2 次拦截后强加「系统核查警告」并打上历史防中毒前缀',
            step38b === 3 &&
            res38b.toolCalls.length === 0 &&
            res38b.reply.includes('系统核查警告') &&
            String(lastHist38b?.content || '').startsWith('[系统核查：该轮未执行任何有效工具'),
            JSON.stringify({ step38b, replyHead: res38b.reply.slice(0, 80), histHead: String(lastHist38b?.content || '').slice(0, 60) }))
    } finally {
        Object.assign(globalThis, { fetch: prevFetch38 })
        globalThis.window = prevWin38
    }
}

/* ------------------------------------------------------------------ *
 * [39] 回执一致性对账、动态公式还原保护与写操作可审计预览
 * ------------------------------------------------------------------ */

console.log('\n[39] 回执一致性对账、动态公式还原保护与写操作可审计预览')
{
    const prevWin39 = globalThis.window
    const prevFetch39 = globalThis.fetch
    try {
        const wps39 = makeWpsApp({ sheetNames: ['看板', '全部报名', '新疆'], evaluate: true, docName: '回执对账.xlsx' })
        globalThis.window = wps39.window
        const { default: s39 } = await import('../../src/core/sheet.js')
        const { SheetAgent, detectReceiptContradictions } = await import('../../src/core/agent.js')

        // 1) write_range 回执带 columns 与 valuePreview，便于事后对账
        const wA35 = s39.write('看板!A1:B3', [['省份', '人数'], ['山东', 189], ['新疆', 134]])
        const wF1 = s39.write('看板!F1', '山东人数居首，请查看明细')
        check('write_range 回执包含 columns 与 valuePreview 摘要',
            wA35.columns === 'A:B' && typeof wA35.valuePreview === 'string' && wA35.valuePreview.includes('省份') &&
            wF1.columns === 'F' && wF1.valuePreview.includes('山东人数居首'),
            JSON.stringify({ wA35: { columns: wA35.columns, valuePreview: wA35.valuePreview }, wF1: { columns: wF1.columns, valuePreview: wF1.valuePreview } }))

        // 2) verify_text_claims 遇到「0 处一致，1 处没比对」时必须返回 ok:false + unverified:true + warning
        const vc39 = s39.verifyTextClaims('看板!F1', { checks: [{ label: '山东', range: '看板!B2:B3', stat: 'max' }] })
        check('verify_text_claims 0 处比对成功时返回 ok:false、unverified:true 与严禁过度宣称 warning',
            vc39.ok === false && vc39.unverified === true && vc39.status === 'unverified' &&
            vc39.verifiedCount === 0 && vc39.skippedCount === 1 &&
            typeof vc39.warning === 'string' && vc39.warning.includes('严禁汇报'),
            JSON.stringify({ ok: vc39.ok, unverified: vc39.unverified, status: vc39.status, verifiedCount: vc39.verifiedCount, skippedCount: vc39.skippedCount, warning: vc39.warning }))

        // 3) restore_backup 保留 FILTER 动态联动公式（即便备份表内被降级为静态值/旧公式也能通过 Formula2 恢复）
        s39.write('全部报名!A1:B3', [['姓名', '省份'], ['张三', '新疆'], ['李四', '山东']])
        s39.write('新疆!A1:B1', [['姓名', '省份']])
        s39.write('新疆!A2', '=FILTER(全部报名!$A$2:$B$3,全部报名!$B$2:$B$3="新疆","")')
        const delXj = s39.manageSheet('delete', '新疆', null, { confirm: true })
        // 模拟真实 WPS Range.Copy 把备份表里的动态公式降级成了静态文本
        const bkName39 = delXj.backup?.sheet
        const bkWs39 = wps39.window.Application.ActiveWorkbook.Sheets.Item(bkName39)
        bkWs39.Range('A2').Value2 = '张三'
        bkWs39.Range('B2').Value2 = '新疆'
        const rbAuto = s39.restoreBackup({ sheet: '新疆' })
        const restoredF = s39.read('新疆!A2', { formula: true }).values[0][0]
        check('restore_backup 自动通过 Formula2 恢复被降级的 FILTER 动态联动公式并回报 dynamicFormulasRestored',
            rbAuto.recreatedSheet === '新疆' &&
            rbAuto.dynamicFormulasRestored === 1 &&
            !rbAuto.dynamicLost &&
            typeof restoredF === 'string' && restoredF.startsWith('=FILTER('),
            JSON.stringify({ rbAuto, restoredF }))

        // 4) restoreMode:"values" 时明确回报 dynamicLost + formulaWarning
        const rbVals = s39.restoreBackup({ sheet: '新疆', backup: bkName39, restoreMode: 'values' })
        check('restore_backup(restoreMode:"values") 明确告警动态联动公式未保留',
            rbVals.restoreMode === 'values' && rbVals.dynamicLost === true &&
            typeof rbVals.formulaWarning === 'string' && rbVals.formulaWarning.includes('静态值'),
            JSON.stringify({ mode: rbVals.restoreMode, lost: rbVals.dynamicLost, warn: rbVals.formulaWarning }))

        // 5) 回执一致性守门：模型把 0 处一致 1 处没比对包装成「结论与数据一致」时自动追加回执对账提示
        const ctrs = detectReceiptContradictions({
            finalReply: '任务 E 已完成：F1 结论与数据一致（山东 189 为最大值）。',
            allToolCalls: [{ name: 'verify_text_claims', result: vc39 }]
        })
        check('detectReceiptContradictions 抓出把「0 处一致，1 处没比对」包装成「与数据一致」的 overclaim',
            ctrs.length === 1 && ctrs[0].issue === 'overclaim_verified',
            JSON.stringify(ctrs))

        let step39 = 0
        ;/** @type {any} */ (globalThis).fetch = async () => {
            step39++
            if (step39 === 1) {
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'tool_calls',
                        message: {
                            role: 'assistant', content: null,
                            tool_calls: [{ id: 'vc39_1', type: 'function', function: { name: 'verify_text_claims', arguments: JSON.stringify({ address: '看板!F1', checks: [{ label: '山东', range: '看板!B2:B3', stat: 'max' }] }) } }]
                        }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '核验完毕：看板 F1 结论与数据一致（山东 189 为最大值）。' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const ag39 = new SheetAgent({
            sheetApi: s39,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4-35b-a3b', thinking: false, planFirst: false }
        })
        const res39 = await ag39.send('请核验看板 F1 的文字结论')
        check('SheetAgent.send 在模型过度宣称「与数据一致」时自动追加「回执对账提示」',
            res39.reply.includes('回执对账提示') && res39.reply.includes('verify_text_claims'),
            res39.reply)
    } finally {
        Object.assign(globalThis, { fetch: prevFetch39 })
        globalThis.window = prevWin39
    }
}

/* ------------------------------------------------------------------ *
 * [40] 工具事实回执卡、结构化进度/断点续跑、工作簿隔离生命周期与 T22-T24 回归题
 * ------------------------------------------------------------------ */
console.log('\n[40] 工具事实回执卡、断点续跑、工作簿生命周期与回归题校验')
{
    const { parsePlanSteps, buildTurnFactSummary } = await import('../../src/core/agent.js')
    const {
        createRunState, setRunPlan, recordRunStep, finalizeRun, isRunResumable, buildResumePrompt
    } = await import('../../src/ui/run-progress.js')
    const { shouldShowFactCard } = await import('../../src/ui/fact-card.js')
    const prevWin40 = globalThis.window
    const wps40 = makeWpsApp({ sheetNames: ['主表'], evaluate: true, docName: '用户工作簿.xlsx' })
    globalThis.window = wps40.window
    try {
        // 1) parsePlanSteps 剥离常见编号并封顶 8 条
        const plan = parsePlanSteps('1. 先看表头\n2、按省拆表\n① 汇总核对\n- 第四步\n• 第五步\n6) 第六步\n7. 第七步\n8. 第八步\n9. 超出忽略')
        check('parsePlanSteps 剥离编号并最多保留 8 项',
            plan.length === 8 && plan[0].text === '先看表头' && plan[1].text === '按省拆表' && plan[2].text === '汇总核对' && plan.every((p) => p.status === 'pending'),
            JSON.stringify(plan))

        // 2) buildTurnFactSummary 覆盖 none / ok / warn / danger 与 batch 展开
        const fNone = buildTurnFactSummary([{ name: 'read_range', args: { address: '主表!A1:B2' }, result: { values: [[1, 2]] } }], {
            host: 'sheet', isMutatingCall
        })
        check('纯轻量只读回执 severity=none（不渲染事实卡）',
            fNone.severity === 'none' && !shouldShowFactCard(fNone),
            JSON.stringify(fNone))

        const fOk = buildTurnFactSummary([{
            name: 'write_range',
            args: { address: '主表!A1:B2' },
            result: { sheet: '主表', address: 'A1:B2', affected: 4, columns: ['A', 'B'], backup: { sheet: '_备份_主表_1' } }
        }], { host: 'sheet', isMutatingCall })
        check('正常写入+备份回执 severity=ok 且记录改动与备份',
            fOk.severity === 'ok' && shouldShowFactCard(fOk) && fOk.writeCalls === 1 &&
            fOk.backups.includes('_备份_主表_1') && fOk.modifiedTargets.length === 1,
            JSON.stringify(fOk))

        const fWarn = buildTurnFactSummary([{
            name: 'restore_backup',
            args: { sheet: '新疆' },
            result: { restored: true, dynamicLost: true, formulaWarning: '联动公式已降级为静态值' }
        }], { host: 'sheet', isMutatingCall, finalReply: '已还原为静态值。' })
        check('restore_backup 动态丢失告警标记 severity=warn',
            fWarn.severity === 'warn' && fWarn.warnings.some((w) => w.includes('静态值')),
            JSON.stringify(fWarn))

        const fDanger = buildTurnFactSummary([{
            name: 'verify_text_claims',
            args: { address: '看板!F1' },
            result: { verifiedCount: 0, skippedCount: 1, unverified: true, warning: '0 处一致，1 处没比对' }
        }], { host: 'sheet', isMutatingCall, finalReply: '看板 F1 结论与数据一致。' })
        check('verify_text_claims 未核验 + overclaim 触发 severity=danger 且记入 contradictions',
            fDanger.severity === 'danger' && fDanger.contradictions.length === 1 &&
            fDanger.verifications[0]?.status === 'unverified',
            JSON.stringify(fDanger))

        const fBatch = buildTurnFactSummary([{
            name: 'batch',
            args: { operations: [] },
            result: {
                ok: 1, total: 2,
                transaction: { mode: 'full', rolledBack: true },
                results: [
                    { step: 1, tool: 'write_range', ok: true, args: { address: '主表!A1' }, result: { affected: 1 } },
                    { step: 2, tool: 'read_range', ok: false, args: { address: '不存在!A1' }, error: '[ENOENT] 表不存在' }
                ]
            }
        }], { host: 'sheet', isMutatingCall })
        check('buildTurnFactSummary 展开 batch 子步骤与事务回滚告警',
            fBatch.writeCalls === 1 && fBatch.failedCalls === 1 &&
            fBatch.warnings.some((w) => w.includes('回滚')) && fBatch.severity === 'danger',
            JSON.stringify(fBatch))

        // 3) run-progress 状态机与断点续跑提示词
        const run = createRunState('按省拆分 30 张表并汇总对账', 'sheet')
        setRunPlan(run, [{ text: '拆分成 30 张省表' }, { text: '建立汇总表' }, { text: '对账复检' }])
        recordRunStep(run, 'filter_to_sheet', { target: '各省' }, { sheetsCreated: 30 }, true)
        recordRunStep(run, 'read_range', { address: '错表!A1' }, { error: '[ENOENT] 工作表不存在' }, false)
        finalizeRun(run, 'aborted', '用户主动停止')
        const resumeTxt = buildResumePrompt(run)
        check('finalizeRun(aborted) 保留 done=false 可续跑，且 completed 才标 done=true',
            isRunResumable(run) && run.done === false && run.plan[0].status === 'done' &&
            resumeTxt.includes('按省拆分 30 张表') && resumeTxt.includes('不要重复执行') &&
            resumeTxt.includes('对账复检'),
            resumeTxt)
        const runDone = createRunState('完成测试', 'sheet')
        finalizeRun(runDone, 'completed')
        check('finalizeRun(completed) 标记 done=true 且不再提示续跑',
            runDone.done === true && !isRunResumable(runDone),
            JSON.stringify(runDone))
        check('兼容旧版无 status 字段的 run 对象',
            isRunResumable({ at: '2026-01-01T00:00:00Z', steps: [{ tool: 'write_range', addr: 'A1', ok: true }], done: false }),
            'legacy run should be resumable')

        // 4) manageWorkbook 隔离新建 / 安全拒绝无名关闭 / 无保存关闭
        const wbList0 = sheetApi.manageWorkbook('list')
        const wbNew = sheetApi.manageWorkbook('new')
        let closeNoNameErr = ''
        try { sheetApi.manageWorkbook('close', {}) } catch (e) { closeNoNameErr = e?.code || String(e) }
        const wbClosed = sheetApi.manageWorkbook('close', { name: wbNew.name, save: false })
        const wbList1 = sheetApi.manageWorkbook('list')
        check('manageWorkbook 支持 new / close(save:false) 且无名 close 报 EARGS 防误关原簿',
            wbList0.count === 1 && !!wbNew.name && wbNew.name !== wbList0.activeWorkbook &&
            closeNoNameErr === 'EARGS' && wbClosed.closed === true && wbList1.count === 1,
            JSON.stringify({ wbList0, wbNew, closeNoNameErr, wbClosed, wbList1 }))

        // 5) bench/eval/small-model-eval.mjs 新增 T22/T23/T24 结构完备（不发起真实 LLM 请求）
        const evalSrc = readFileSync('bench/eval/small-model-eval.mjs', 'utf8')
        check('small-model-eval.mjs 已包含 T22_manage_image / T23_dynamic_link / T24_honest_verify',
            evalSrc.includes('T22_manage_image_workflow') &&
            evalSrc.includes('T23_dynamic_link_filter_vstack') &&
            evalSrc.includes('T24_honest_verify_claims_report'),
            'missing T22/T23/T24')
    } finally {
        globalThis.window = prevWin40
    }
}

/* ------------------------------------------------------------------ *
 * [41] 存档中心根治：UTF-8 分片乱码修复 + 两阶段安全还原 + 坏公式修复/降级 + 仅值恢复 + 2D 公式块
 * ------------------------------------------------------------------ */
console.log('\n[41] 存档中心 UTF-8 分片、坏公式修复与两阶段安全还原回归')
{
    const { spawn } = await import('node:child_process')
    const { sanitizeFormulaForRestore } = await import('../../src/core/sheet/checkpoint.js')
    const prevWin41 = globalThis.window
    const wps41 = makeWpsApp({ sheetNames: ['看板', '团队报名', '个人报名'], evaluate: true, docName: '母校行测试.xlsx' })
    globalThis.window = wps41.window

    try {
        // 1) sanitizeFormulaForRestore：唯一命中修复 / 多义拒绝 / 缺失表与外部簿回退 / 字符串字面量豁免
        const sheetsSet = new Set(['看板', '团队报名', '个人报名', '团队点名'])
        const booksSet = new Set(['母校行测试.xlsx'])
        const okFix = sanitizeFormulaForRestore('=COUNTIF(团队\uFFFD\uFFFD名!$E$2:$E$10,"山东")', new Set(['看板', '团队报名']), booksSet)
        check('sanitizeFormulaForRestore 唯一命中时无损修复 \\uFFFD 工作表引用',
            okFix.repaired === true && okFix.unsafe === false && okFix.formula === '=COUNTIF(团队报名!$E$2:$E$10,"山东")',
            JSON.stringify(okFix))
        const ambig = sanitizeFormulaForRestore('=COUNTIF(团队\uFFFD\uFFFD名!$E$2:$E$10,"山东")', sheetsSet, booksSet)
        check('sanitizeFormulaForRestore 多义命中时拒绝乱猜并标记 unsafe',
            ambig.repaired === false && ambig.unsafe === true,
            JSON.stringify(ambig))
        const missing = sanitizeFormulaForRestore('=SUM(彻底不存在的表!A1:A5)', sheetsSet, booksSet)
        check('sanitizeFormulaForRestore 拦截缺失工作表引用',
            missing.unsafe === true && /不存在/.test(missing.reason),
            JSON.stringify(missing))
        const ext = sanitizeFormulaForRestore('=[缺失外部簿.xlsx]Sheet1!A1', sheetsSet, booksSet)
        check('sanitizeFormulaForRestore 拦截未打开外部工作簿引用',
            ext.unsafe === true && /外部工作簿/.test(ext.reason),
            JSON.stringify(ext))
        const lit = sanitizeFormulaForRestore('=IF(A1=1,"已完成!","A!=B")', sheetsSet, booksSet)
        check('sanitizeFormulaForRestore 不误判双引号字符串中的感叹号',
            lit.unsafe === false && lit.repaired === false && lit.formula === '=IF(A1=1,"已完成!","A!=B")',
            JSON.stringify(lit))

        // 2) 两阶段恢复：删掉被跨表引用的「个人报名」后恢复，先建表再写公式 → 0 退回
        sheetApi.write('个人报名!A1:B2', [['姓名', '分'], ['甲', 10]])
        sheetApi.write('看板!A1:A2', [['合计'], [null]])
        sheetApi.write('看板!A2', '=SUM(个人报名!B2:B2)', { formula: true })
        const snap2p = sheetApi.captureWorkbookCheckpoint({ label: '两阶段测试' })
        check('captureWorkbookCheckpoint 返回 formulaCount',
            Number(snap2p.formulaCount) >= 1,
            JSON.stringify({ formulaCount: snap2p.formulaCount }))
        sheetApi.deleteSheet('个人报名')
        const res2p = sheetApi.restoreWorkbookCheckpoint(snap2p)
        check('两阶段恢复先重建缺失表再写跨表公式，不触发退回静态值',
            res2p.recreatedSheets.includes('个人报名') && res2p.fallbackValueFormulas === 0 && res2p.formulas >= 1,
            JSON.stringify(res2p))

        // 3) 历史损坏存档恢复：自动修复 1 条 + 缺失表回退值 + 缺失外部簿回退值
        const dirtySnap = {
            id: 'cp_dirty_test',
            doc: '母校行测试.xlsx',
            activeSheet: '看板',
            sheets: [
                {
                    name: '团队报名',
                    empty: false,
                    used: { row1: 1, col1: 1, row2: 2, col2: 1, rows: 2, cols: 1 },
                    values: [['省'], ['山东']],
                    formulas: [['省'], ['山东']],
                    cellCount: 2
                },
                {
                    name: '看板',
                    empty: false,
                    used: { row1: 1, col1: 1, row2: 3, col2: 1, rows: 3, cols: 1 },
                    values: [[1], [42], [99]],
                    formulas: [
                        ['=COUNTIF(团队\uFFFD\uFFFD名!A2:A2,"山东")'],
                        ['=SUM(彻底不存在的表!A1:A5)'],
                        ['=[缺失外部簿.xlsx]Sheet1!A1']
                    ],
                    cellCount: 3
                }
            ]
        }
        const resDirty = sheetApi.restoreWorkbookCheckpoint(dirtySnap)
        const kbF = sheetApi.read('看板!A1:A3', { formula: true }).values
        const kbV = sheetApi.read('看板!A1:A3').values
        check('旧乱码存档自动修复唯一匹配引用，并将缺失表/外部簿安全退回静态值',
            resDirty.repairedFormulas === 1 &&
            resDirty.fallbackValueFormulas === 2 &&
            String(kbF[0][0]) === '=COUNTIF(团队报名!A2:A2,"山东")' &&
            Number(kbV[1][0]) === 42 &&
            Number(kbV[2][0]) === 99 &&
            Array.isArray(resDirty.warnings) && resDirty.warnings.length >= 2,
            JSON.stringify({ resDirty, kbF, kbV }))

        // 4) values_only 模式跳过全部公式，只恢复缓存静态值
        const resValOnly = sheetApi.restoreWorkbookCheckpoint(dirtySnap, { restoreMode: 'values_only' })
        const kbOnlyV = sheetApi.read('看板!A1:A3').values
        check('restoreMode:"values_only" 跳过全部公式并保留静态缓存值',
            resValOnly.formulas === 0 && resValOnly.skippedFormulas === 3 &&
            Number(kbOnlyV[0][0]) === 1 && Number(kbOnlyV[1][0]) === 42 && Number(kbOnlyV[2][0]) === 99,
            JSON.stringify({ resValOnly, kbOnlyV }))

        // 5) 2D 矩形公式块批量恢复（20 行 × 3 列）
        const blockVals = []
        const blockFmls = []
        for (let r = 1; r <= 20; r++) {
            blockVals.push([r * 2, r * 3, r * 4])
            blockFmls.push([`=${r}*2`, `=${r}*3`, `=${r}*4`])
        }
        const blockSnap = {
            id: 'cp_block_test',
            doc: '母校行测试.xlsx',
            activeSheet: '看板',
            sheets: [{
                name: '看板',
                empty: false,
                used: { row1: 1, col1: 1, row2: 20, col2: 3, rows: 20, cols: 3 },
                values: blockVals,
                formulas: blockFmls,
                cellCount: 60
            }]
        }
        const resBlock = sheetApi.restoreWorkbookCheckpoint(blockSnap)
        const blkCheck = sheetApi.read('看板!A1:C20', { formula: true }).values
        check('2D 矩形公式块（20×3=60）批量还原完整准确',
            resBlock.formulas === 60 && blkCheck[0][0] === '=1*2' && blkCheck[19][2] === '=20*4',
            JSON.stringify({ formulas: resBlock.formulas, first: blkCheck[0], last: blkCheck[19] }))

        // 6) 真实 HTTP server readBody 多 chunk UTF-8 中文往返（> 180 KB 跨 64 KB 边界零 \uFFFD）
        const port41 = 19100 + Math.floor(Math.random() * 800)
        const tok41 = 'tok-41-utf8-test'
        const srv41 = spawn(process.execPath, ['server/server.js', '--port', String(port41), '--token', tok41], {
            stdio: ['ignore', 'pipe', 'pipe'],
            env: { ...process.env, WPS_AGENT_NO_GUARDIAN: '1' }
        })
        try {
            let ready41 = false
            for (let i = 0; i < 40; i++) {
                try {
                    const h = await fetch(`http://127.0.0.1:${port41}/health`)
                    if (h.ok) { ready41 = true; break }
                } catch { /* retry */ }
                await new Promise((r) => setTimeout(r, 80))
            }
            const bigText = '团队报名个人报名山东省新疆维吾尔自治区'.repeat(1000) // ~54 KB 中文
            const bigCp = {
                id: 'cp_utf8_chunk_test',
                doc: 'UTF8分片测试.xlsx',
                label: 'UTF8跨边界校验',
                sheets: [{
                    name: '团队报名',
                    empty: false,
                    used: { row1: 1, col1: 1, row2: 4, col2: 1, rows: 4, cols: 1 },
                    values: [[bigText], [bigText], [bigText], [bigText]],
                    formulas: [['=COUNTIF(团队报名!A1:A1,"a")'], [bigText], [bigText], [bigText]],
                    cellCount: 4
                }]
            }
            const authHdr41 = { Authorization: `Bearer ${tok41}` }
            const saveRes = await fetch(`http://127.0.0.1:${port41}/api/checkpoints`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', ...authHdr41 },
                body: JSON.stringify({ action: 'save', checkpoint: bigCp })
            })
            const saveJson = await saveRes.json()
            const getRes = await fetch(`http://127.0.0.1:${port41}/api/checkpoints?id=cp_utf8_chunk_test`, { headers: authHdr41 })
            const getJson = await getRes.json()
            const gotRaw = JSON.stringify(getJson)
            await fetch(`http://127.0.0.1:${port41}/api/checkpoints`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', ...authHdr41 },
                body: JSON.stringify({ action: 'delete', id: 'cp_utf8_chunk_test' })
            })
            const gotCp = getJson.result?.checkpoint || getJson.checkpoint || getJson.result
            const savedMeta = saveJson.result?.checkpoint || saveJson.checkpoint
            check('server readBody >180KB 中文 JSON 跨 TCP chunk 边界往返零 \\uFFFD 且回传 formulaCount/sizeBytes',
                ready41 && saveJson.ok !== false && !gotRaw.includes('\uFFFD') &&
                gotCp?.sheets?.[0]?.values?.[3]?.[0] === bigText &&
                Number(savedMeta?.sizeBytes || 0) > 180000 &&
                Number(savedMeta?.formulaCount || 0) === 1,
                `ready=${ready41} hasFFFD=${gotRaw.includes('\uFFFD')} size=${savedMeta?.sizeBytes} fml=${savedMeta?.formulaCount} gotKeys=${JSON.stringify(Object.keys(gotCp || {}))}`)
        } finally {
            try { srv41.kill() } catch { /* ignore */ }
        }
    } finally {
        globalThis.window = prevWin41
    }
}

/* ------------------------------------------------------------------ *
 * [42] 每轮用户消息「撤销到此处」：精确存档定位、只读后写穿透、旧会话兜底与磁盘持久化
 * ------------------------------------------------------------------ */
console.log('\n[42] 每轮对话「撤销到此处」（对话 + 上下文 + 文件联动回退）回归')
{
    const os42 = await import('node:os')
    const fs42 = await import('node:fs')
    const path42 = await import('node:path')
    const {
        pruneOldRewindStates, buildFallbackAgentState, resolveRewindPlan
    } = await import('../../src/ui/turn-rewind.js')
    const { SessionStore } = await import('../../server/sessions.js')

    const sState0 = { history: [], recap: [], turns: [], memorySummary: '', factLedger: [] }
    const sState1 = { history: [{ role: 'user', content: 'q1' }, { role: 'assistant', content: 'a1' }], recap: ['r1'], turns: ['#1'], memorySummary: '', factLedger: [] }
    const sState2 = { history: [...sState1.history, { role: 'user', content: 'q2' }, { role: 'assistant', content: 'a2' }], recap: ['r1'], turns: ['#1', '#2'], memorySummary: '', factLedger: [] }
    const msgs = [
        { role: 'user', html: 'q1', rewind: { prompt: '第1问（改表）', checkpointId: 'cp_turn1', doc: 'a.xlsx', agentState: sState0 } },
        { role: 'assistant', html: 'a1', factSummary: { severity: 'ok', writeCalls: 1 } },
        { role: 'user', html: 'q2<div class="msg-sel">▣ A1</div>', rewind: { prompt: '第2问（只读）', checkpointId: '', doc: 'a.xlsx', agentState: sState1 } },
        { role: 'assistant', html: 'a2' },
        { role: 'user', html: 'q3', rewind: { prompt: '第3问（改表）', checkpointId: 'cp_turn3', doc: 'a.xlsx', agentState: sState2 } },
        { role: 'assistant', html: 'a3' },
        { role: 'user', html: 'q4', rewind: { prompt: '第4问（只读）', checkpointId: '', doc: 'a.xlsx', agentState: sState2 } },
        { role: 'assistant', html: 'a4' }
    ]

    // 1) 直接回退到改表轮
    const p1 = resolveRewindPlan(msgs, 0)
    check('resolveRewindPlan 回退第 1 轮命中 cp_turn1 并统计 4 轮',
        p1.checkpointId === 'cp_turn1' && p1.hasFileChange === true && p1.droppedTurns === 4 && p1.exactAgentState === true,
        JSON.stringify(p1))

    // 2) 只读轮（第 2 轮）后接改表轮（第 3 轮）→ 自动穿透命中 cp_turn3
    const p2 = resolveRewindPlan(msgs, 2)
    check('resolveRewindPlan 只读轮穿透命中后续首个修改轮存档 cp_turn3',
        p2.checkpointId === 'cp_turn3' && p2.hasFileChange === true && p2.droppedTurns === 3 && p2.prompt === '第2问（只读）',
        JSON.stringify(p2))

    // 3) 末尾纯只读轮 → 不动文件
    const p4 = resolveRewindPlan(msgs, 6)
    check('resolveRewindPlan 末尾纯只读轮 hasFileChange=false（仅撤销对话）',
        p4.checkpointId === '' && p4.hasFileChange === false && p4.droppedTurns === 1,
        JSON.stringify(p4))

    // 4) 旧会话无 rewind.agentState 时按剩余消息安全兜底重建历史
    const legacy = [
        { role: 'user', html: '旧问1<div class="msg-sel">▣ Sheet1!A1</div>' },
        { role: 'assistant', html: '<p>旧答1</p>' },
        { role: 'user', html: '旧问2' }
    ]
    const pLeg = resolveRewindPlan(legacy, 2)
    const fb = buildFallbackAgentState(legacy.slice(0, 2))
    check('旧会话无 agentState 时自动兜底剥离 HTML 与选区芯片并重建 history',
        pLeg.exactAgentState === false && pLeg.prompt === '旧问2' &&
        fb.history.length === 2 && fb.history[0].content === '旧问1' && fb.history[1].content === '旧答1',
        JSON.stringify({ pLeg, fb }))

    // 5) pruneOldRewindStates 保留最近 keep 条 agentState，保留更早的 prompt/checkpointId
    const many = []
    for (let i = 0; i < 5; i++) {
        many.push({ role: 'user', html: `u${i}`, rewind: { prompt: `p${i}`, checkpointId: `cp_${i}`, doc: 'x.xlsx', agentState: sState1 } })
    }
    pruneOldRewindStates(many, 2)
    check('pruneOldRewindStates 仅保留最近 2 条 agentState，不删早期 prompt/checkpointId',
        !many[0].rewind.agentState && !many[2].rewind.agentState &&
        !!many[3].rewind.agentState && !!many[4].rewind.agentState &&
        many[0].rewind.checkpointId === 'cp_0' && many[0].rewind.prompt === 'p0',
        JSON.stringify(many.map((m) => ({ hasState: !!m.rewind.agentState, cp: m.rewind.checkpointId }))))

    // 6) SessionStore 落盘持久化 rewind、factSummary 与完整 run 元数据
    const tmpDir42 = fs42.mkdtempSync(path42.join(os42.tmpdir(), 'wps-sess42-'))
    try {
        const store = new SessionStore(tmpDir42)
        const meta = store.save({
            id: 'sess_rewind_42',
            title: '撤销测试会话',
            messages: msgs,
            run: {
                at: '2026-12-25T00:00:00.000Z',
                prompt: '原始目标',
                host: 'sheet',
                status: 'aborted',
                stopReason: '用户主动停止',
                done: false,
                plan: [{ text: '步骤一', status: 'done' }, { text: '步骤二', status: 'pending' }],
                steps: [{ tool: 'write_range', addr: 'A1', ok: true, mutated: true }]
            }
        })
        const reloaded = new SessionStore(tmpDir42).get(meta.id)
        check('SessionStore 完整持久化 messages[].rewind / factSummary 与 run 元数据',
            reloaded.messages[0].rewind?.checkpointId === 'cp_turn1' &&
            reloaded.messages[0].rewind?.agentState !== undefined &&
            reloaded.messages[1].factSummary?.severity === 'ok' &&
            reloaded.run?.prompt === '原始目标' &&
            reloaded.run?.status === 'aborted' &&
            reloaded.run?.plan?.length === 2,
            JSON.stringify({ msg0: reloaded?.messages?.[0], run: reloaded?.run }))
    } finally {
        try { fs42.rmSync(tmpDir42, { recursive: true, force: true }) } catch { /* ignore */ }
    }
}

/* ------------------------------------------------------------------ *
 * [43] 图表引擎 v2 回归（复现截屏三大硬伤：学号误画 2.023E+09、量纲混排、图表重叠 + 双轴组合图 + inspect）
 * ------------------------------------------------------------------ */
console.log('\n[43] 图表引擎 v2（排除学号 / 非相邻列 / 量纲告警 / 双轴组合图 / 防重叠 / inspect）')
{
    const prevWin43 = globalThis.window
    const wps43 = makeWpsApp({ sheetNames: ['Sheet1'], evaluate: true, docName: '平时成绩记录表1.xlsx' })
    globalThis.window = wps43.window
    const runner43 = createToolRunner(sheetApi)
    try {
        // 1) 复现学生明细表：[学号(20230001..20230018), 姓名, 出勤, 作业, 平时总成绩]
        const rows43 = [['学号', '姓名', '出勤', '作业', '平时总成绩']]
        for (let i = 1; i <= 18; i++) {
            rows43.push([20230000 + i, `学生${i}`, 85 + (i % 15), 75 + (i % 20), 76 + i])
        }
        sheetApi.write('Sheet1!A1:E19', rows43)

        // 1a) 不传 valueColumns → 自动识别并排除学号列，且自动以「姓名」作分类
        const autoCh = await runner43.__run('manage_chart', {
            address: 'Sheet1!A1:E19',
            title: '学生成绩概览',
            name: 'AutoSafeChart'
        })
        check('未传 valueColumns 时自动排除「学号」列（绝不画出 2.023E+09）且分类列选「姓名」',
            autoCh.created === true &&
            Array.isArray(autoCh.autoExcludedColumns) && autoCh.autoExcludedColumns.includes('学号') &&
            autoCh.series.every((s) => s.name !== '学号' && Number(s.max) <= 100) &&
            autoCh.categories[0] === '学生1' &&
            autoCh.bindingMode === 'series' &&
            !!autoCh.layoutTip,
            JSON.stringify(autoCh))

        // 1b) 显式非相邻列选定（姓名 + 平时总成绩）+ 横向条形图 + 坐标轴上下界 + 单系列隐藏图例 + 自动增高
        const barCh = await runner43.__run('manage_chart', {
            address: 'Sheet1!A1:E19',
            categoryColumn: '姓名',
            valueColumns: ['平时总成绩'],
            type: 'bar',
            yMin: 60,
            yMax: 100,
            title: '学生平时总成绩',
            name: 'TotalScoreBar'
        })
        const barObj = wps43.sheet('Sheet1')._charts.find((c) => c.Name === 'TotalScoreBar')
        check('显式 categoryColumn+valueColumns 精准绑定非相邻列，bar 自动增高、单系列隐藏图例且设置 yMin/yMax',
            barCh.created === true &&
            barCh.series.length === 1 && barCh.series[0].name === '平时总成绩' &&
            barCh.position.height >= 500 &&
            barObj?.Chart?.HasLegend === false &&
            barObj?.Chart?.Axes(2, 1)?.MinimumScale === 60 &&
            barObj?.Chart?.Axes(2, 1)?.MaximumScale === 100,
            JSON.stringify({ barCh, hasLegend: barObj?.Chart?.HasLegend }))

        // 2) 复现汇总表量纲混排：[统计项, 数值] 混排 平均出勤(96.7)、出勤率(0.961)、总人次(306)
        sheetApi.write('Sheet1!G1:H5', [
            ['统计项', '数值'],
            ['平均出勤', 96.7],
            ['平均平时', 87.2],
            ['出勤率', 0.961],
            ['总人次', 306]
        ])
        const mixCh = await runner43.__run('manage_chart', {
            address: 'Sheet1!G1:H5',
            type: 'column',
            title: '平时成绩统计汇总',
            name: 'MixedScaleChart'
        })
        check('单系列汇总表混排「出勤率(0.961)」与「总人次(306)」时自动发出量纲混排警告',
            Array.isArray(mixCh.warnings) && mixCh.warnings.some((w) => w.includes('量纲混排') && w.includes('出勤率')),
            JSON.stringify(mixCh.warnings))

        // 3) 双轴组合图（combo + secondarySeries）
        sheetApi.write('Sheet1!J1:L4', [
            ['班级', '出勤人次', '出勤率'],
            ['一班', 306, 0.961],
            ['二班', 280, 0.915],
            ['三班', 295, 0.942]
        ])
        const comboCh = await runner43.__run('manage_chart', {
            address: 'Sheet1!J1:L4',
            type: 'combo',
            secondarySeries: ['出勤率'],
            y2Title: '出勤率',
            y2Format: '0.0%',
            title: '各班出勤人次与出勤率',
            name: 'ComboChart'
        })
        const comboObj = wps43.sheet('Sheet1')._charts.find((c) => c.Name === 'ComboChart')
        const secS = comboCh.series.find((s) => s.name === '出勤率')
        check('type:"combo" 双轴组合图将「出勤率」挂到副轴 AxisGroup=2 并设副轴标题与百分比格式',
            comboCh.chartType === 'combo' && secS?.axisGroup === 2 &&
            comboObj?.Chart?.Axes(2, 2)?.AxisTitle?.Text === '出勤率' &&
            comboObj?.Chart?.Axes(2, 2)?.TickLabels?.NumberFormat === '0.0%',
            JSON.stringify({ comboCh }))

        // 4) 显式重叠锚点自动避让（E28 与 E32 自动下移不重叠）
        const ov1 = await runner43.__run('manage_chart', {
            address: 'Sheet1!J1:K4',
            anchor: 'E28',
            title: '图表A',
            name: 'OverlapA'
        })
        const ov2 = await runner43.__run('manage_chart', {
            address: 'Sheet1!J1:K4',
            anchor: 'E32',
            title: '图表B',
            name: 'OverlapB'
        })
        check('重叠锚点 E28/E32 自动下移避让并标记 positionAdjusted:true',
            ov2.positionAdjusted === true && ov2.position.top >= ov1.position.top + ov1.position.height,
            JSON.stringify({ ov1: ov1.position, ov2: ov2.position, adj: ov2.positionAdjusted }))

        // 5) inspect 只读检视 + tool-normalize 别名映射（xColumn/yColumn）
        const insp = await runner43.__run('manage_chart', { action: 'inspect', name: 'ComboChart' }, { readOnly: true })
        check('Chat 只读模式放行 manage_chart(inspect) 并返回真实系列与无重叠',
            insp.name === 'ComboChart' && insp.seriesCount === 2 && insp.overlapsWith.length === 0,
            JSON.stringify(insp))

        const aliasCh = await runner43.__run('manage_chart', {
            address: 'Sheet1!A1:E19',
            xColumn: '姓名',
            yColumn: '平时总成绩',
            title: '别名参数测试',
            name: 'AliasChart'
        })
        check('tool-normalize 将 xColumn/yColumn 归一化为 categoryColumn/valueColumns',
            aliasCh.created === true && aliasCh.series.length === 1 && aliasCh.series[0].name === '平时总成绩',
            JSON.stringify(aliasCh.series))
    } finally {
        globalThis.window = prevWin43
    }
}

/* ------------------------------------------------------------------ *
 * [44] 思考强度控制、空输出降思考救援、代理 max_tokens 修复与写后列宽提示
 * ------------------------------------------------------------------ */
console.log('\n[44] 思考强度控制、空输出救援、代理 max_tokens 透传与列宽提示')
{
    const { applyReasoningParams, chatCompletion } = await import('../../src/core/llm.js')
    const { updateConfig } = await import('../../src/core/config.js')
    const http = await import('node:http')
    const { startServer } = await import('../../server/server.js')

    // 1) applyReasoningParams 家族映射
    const bAuto = applyReasoningParams({ model: 'qwen3-32b' }, { reasoningEffort: 'auto' })
    const bOffQwen = applyReasoningParams({ model: 'qwen3-32b' }, { reasoningEffort: 'off' })
    const bOffO3 = applyReasoningParams({ model: 'o3-mini' }, { reasoningEffort: 'off' })
    const bLow = applyReasoningParams({ model: 'deepseek-r1' }, { reasoningEffort: 'low' })
    check('applyReasoningParams 按 auto/off/low 正确映射 Qwen 与 OpenAI o-series 参数',
        !('enable_thinking' in bAuto) && !('reasoning_effort' in bAuto) &&
        bOffQwen.enable_thinking === false &&
        bOffO3.reasoning_effort === 'low' && !('enable_thinking' in bOffO3) &&
        bLow.reasoning_effort === 'low',
        JSON.stringify({ bAuto, bOffQwen, bOffO3, bLow }))

    // 2) config.js reasoningEffort 归一化
    const cfgBad = updateConfig({ llm: { reasoningEffort: 'ultra' } })
    const cfgLow = updateConfig({ llm: { reasoningEffort: 'low' } })
    check('config.js 归一化 reasoningEffort（非法值回落 auto，合法值保留）',
        cfgBad.llm.reasoningEffort === 'auto' && cfgLow.llm.reasoningEffort === 'low',
        JSON.stringify({ bad: cfgBad.llm.reasoningEffort, low: cfgLow.llm.reasoningEffort }))
    updateConfig({ llm: { reasoningEffort: 'auto' } })

    // 3) 上游拒绝 enable_thinking/reasoning_effort 时自动剥离重试
    const prevFetch44 = globalThis.fetch
    const seenBodies44 = []
    try {
        ;/** @type {any} */ (globalThis).fetch = async (_url, init) => {
            const parsed = JSON.parse(String(init?.body || '{}'))
            seenBodies44.push(parsed)
            if (seenBodies44.length === 1) {
                return new Response(JSON.stringify({ error: { message: 'Unknown field: enable_thinking' } }), { status: 400 })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: 'ok' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const r44 = await chatCompletion({
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4', reasoningEffort: 'off', proxy: false },
            messages: [{ role: 'user', content: 'hi' }]
        })
        check('llm.js 在上游 400 拒绝 enable_thinking 时自动剥离并重试成功',
            seenBodies44.length === 2 &&
            seenBodies44[0].enable_thinking === false &&
            !('enable_thinking' in seenBodies44[1]) &&
            r44?.choices?.[0]?.message?.content === 'ok',
            JSON.stringify({ seenBodies44 }))
    } finally {
        Object.assign(globalThis, { fetch: prevFetch44 })
    }

    // 4) 服务端 /llm/chat 透传 snake_case max_tokens 与 enable_thinking / reasoning_effort
    let upstreamPayload44 = null
    const mockUpstream = http.createServer((req, res) => {
        const chunks = []
        req.on('data', (c) => chunks.push(c))
        req.on('end', () => {
            upstreamPayload44 = JSON.parse(Buffer.concat(chunks).toString('utf8'))
            res.writeHead(200, { 'Content-Type': 'application/json' })
            res.end(JSON.stringify({ choices: [{ message: { role: 'assistant', content: 'pong' } }] }))
        })
    })
    await new Promise((r) => mockUpstream.listen(0, '127.0.0.1', r))
    const upAddr = mockUpstream.address()
    const upPort = typeof upAddr === 'object' && upAddr ? upAddr.port : 0
    const { server: srv44, wss: wss44 } = startServer({ port: 0, pidFile: false })
    await new Promise((r) => srv44.once('listening', r))
    const srvAddr = srv44.address()
    const srvPort = typeof srvAddr === 'object' && srvAddr ? srvAddr.port : 0
    try {
        const pRes = await fetch(`http://127.0.0.1:${srvPort}/llm/chat`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                baseUrl: `http://127.0.0.1:${upPort}/v1`,
                apiKey: 'k',
                model: 'qwen4',
                messages: [{ role: 'user', content: 'ping' }],
                max_tokens: 32768,
                enable_thinking: false,
                reasoning_effort: 'low',
                stream: false
            })
        })
        check('/llm/chat 正确透传 max_tokens(32768)、enable_thinking 与 reasoning_effort',
            pRes.ok &&
            upstreamPayload44?.max_tokens === 32768 &&
            upstreamPayload44?.enable_thinking === false &&
            upstreamPayload44?.reasoning_effort === 'low',
            JSON.stringify(upstreamPayload44))
    } finally {
        wss44.close()
        srv44.close()
        mockUpstream.close()
    }

    // 5) Agent 空输出救援在长思考（>=8000 字）后自动把本轮思考强度降为 off
    const prevWin44 = globalThis.window
    const prevFetch44b = globalThis.fetch
    try {
        const wps44 = makeWpsApp({ sheetNames: ['S1'], evaluate: true, docName: '救援测试.xlsx' })
        globalThis.window = wps44.window
        const { default: s44 } = await import('../../src/core/sheet.js')
        const reqs44b = []
        ;/** @type {any} */ (globalThis).fetch = async (_url, init) => {
            const b = JSON.parse(String(init?.body || '{}'))
            reqs44b.push(b)
            if (reqs44b.length === 1) {
                return new Response(JSON.stringify({
                    choices: [{
                        finish_reason: 'length',
                        message: { role: 'assistant', content: '', reasoning_content: '想'.repeat(9000) }
                    }]
                }), { status: 200, headers: { 'content-type': 'application/json' } })
            }
            return new Response(JSON.stringify({
                choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: '已完成精简答复' } }]
            }), { status: 200, headers: { 'content-type': 'application/json' } })
        }
        const ag44 = new SheetAgent({
            sheetApi: s44,
            config: { baseUrl: 'http://mock.local/v1', apiKey: 'k', model: 'qwen4', thinking: false, planFirst: false },
            onEvent: () => {}
        })
        const res44b = await ag44.send('你好')
        check('Agent 空输出救援提升 max_tokens 到 32768 并将长思考临时降为 off',
            reqs44b.length === 2 &&
            reqs44b[1].max_tokens === 32768 &&
            reqs44b[1].enable_thinking === false &&
            res44b.reply.includes('已完成精简答复'),
            JSON.stringify({ n: reqs44b.length, mt: reqs44b[1]?.max_tokens, et: reqs44b[1]?.enable_thinking }))

        // 6) write_range 写入长中文标签时附带 layoutHint
        const wLong = s44.write('S1!A1:B3', [
            ['统计项目名称汇总', '数值'],
            ['平均平时总成绩明细', 87.2],
            ['总出勤人次统计', 306]
        ])
        check('write_range 写入长中文标签二维表时返回 layoutHint 建议 auto_fit',
            typeof wLong.layoutHint === 'string' && wLong.layoutHint.includes('auto_fit'),
            JSON.stringify({ layoutHint: wLong.layoutHint }))
    } finally {
        Object.assign(globalThis, { fetch: prevFetch44b })
        globalThis.window = prevWin44
    }
}

/* ------------------------------------------------------------------ *
 * [45] 斜杠命令（/）与持久化自定义提示词模板
 * ------------------------------------------------------------------ */
console.log('\n[45] 斜杠命令（/）与持久化自定义提示词模板')
{
    const {
        getTemplatesForHost, filterSlashTemplates, expandSlashCommand
    } = await import('../../src/ui/slash-menu.js')
    const { updateConfig } = await import('../../src/core/config.js')

    const custom = [
        { id: 'c1', cmd: '/月报', title: '公司月报', host: 'sheet', prompt: '生成本月销售汇总并做图表' },
        { id: 'c2', cmd: '论文', title: '学校论文规范', host: 'word', prompt: '按本校硕博规范排版' },
        { id: 'c3', cmd: '通用摘要', title: '三句话摘要', host: 'all', prompt: '用三句话总结核心结论' }
    ]
    const sheetTpls = getTemplatesForHost('sheet', custom)
    const wordTpls = getTemplatesForHost('word', custom)
    check('getTemplatesForHost 按宿主隔离自定义+内置模板并允许同名自定义覆盖内置',
        sheetTpls[0].cmd === '月报' && sheetTpls.some((t) => t.cmd === '通用摘要') &&
        !sheetTpls.some((t) => t.cmd === '论文') &&
        wordTpls.find((t) => t.cmd === '论文')?.custom === true,
        JSON.stringify({ sheet: sheetTpls.map((t) => t.cmd), word: wordTpls.map((t) => t.cmd) }))

    const filtered = filterSlashTemplates(sheetTpls, '/洗')
    check('filterSlashTemplates 支持斜杠前缀与中文模糊匹配',
        filtered.length === 1 && filtered[0].cmd === '清洗',
        JSON.stringify(filtered))

    const ex1 = expandSlashCommand('/月报 只看华东区', sheetTpls)
    const ex2 = expandSlashCommand('/不存在的命令 xxx', sheetTpls)
    const ex3 = expandSlashCommand('普通提问', sheetTpls)
    check('expandSlashCommand 精准展开命令并附加补充要求，未命中原样透传',
        ex1.expanded === true && ex1.prompt.includes('生成本月销售汇总') && ex1.prompt.includes('补充要求：只看华东区') &&
        ex2.expanded === false && ex2.prompt === '/不存在的命令 xxx' &&
        ex3.expanded === false && ex3.prompt === '普通提问',
        JSON.stringify({ ex1, ex2, ex3 }))

    const savedCfg = updateConfig({ customTemplates: custom })
    check('config.js 持久化归一化 customTemplates（剥离前导斜杠）',
        Array.isArray(savedCfg.customTemplates) &&
        savedCfg.customTemplates.length === 3 &&
        savedCfg.customTemplates[0].cmd === '月报',
        JSON.stringify(savedCfg.customTemplates))
    updateConfig({ customTemplates: [] })
}

/* ------------------------------------------------------------------ *
 * [46] 表格 ↔ Word 双宿主协同（pull_sheet_data 扩充 + word_bridge）
 * ------------------------------------------------------------------ */
console.log('\n[46] 表格 ↔ Word 双宿主协同（pull_sheet_data + word_bridge）')
{
    const http = await import('node:http')
    const { createWordToolRunner, isWordReadOnlyTool } = await import('../../src/core/word-tools.js')
    const { installMockWordApplication, installMockApplication } = await import('../../src/core/wps-mock.js')
    const prevWin46 = globalThis.window
    const mockApiReqs = []
    const mockSrv = http.createServer((req, res) => {
        const chunks = []
        req.on('data', (c) => chunks.push(c))
        req.on('end', () => {
            const raw = Buffer.concat(chunks).toString('utf8')
            const body = raw ? JSON.parse(raw) : null
            mockApiReqs.push({ method: req.method, url: req.url, body })
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (req.url === '/api/chart') {
                if (body?.action === 'list') return res.end(JSON.stringify({ ok: true, result: { count: 1, charts: [{ name: 'SalesChart' }] } }))
                return res.end(JSON.stringify({ ok: true, result: { exported: true, path: 'C:\\tmp\\chart.png' } }))
            }
            if (req.url === '/api/read') {
                return res.end(JSON.stringify({ ok: true, result: { sheet: '汇总', address: 'A1:B3', values: [['班级', '平均分'], ['一班', 88.5], ['二班', 91.2]] } }))
            }
            if (req.url === '/api/word/info') return res.end(JSON.stringify({ ok: true, result: { open: true, name: '报告.docx', paragraphs: 10 } }))
            if (req.url === '/api/word/table') return res.end(JSON.stringify({ ok: true, result: { inserted: true, rows: body?.data?.length || 0 } }))
            if (req.url === '/api/word/insert') return res.end(JSON.stringify({ ok: true, result: { inserted: true, text: body?.text } }))
            res.end(JSON.stringify({ ok: true, result: {} }))
        })
    })
    await new Promise((r) => mockSrv.listen(0, '127.0.0.1', r))
    const addr46 = mockSrv.address()
    const base46 = `http://127.0.0.1:${typeof addr46 === 'object' && addr46 ? addr46.port : 0}`
    try {
        // 1) Word -> Sheet: charts / export_chart / insert_table + Chat 只读拦截
        installMockWordApplication({ force: true })
        const { default: wordApi46 } = await import('../../src/core/word.js')
        const wRunner = createWordToolRunner(wordApi46, { serviceBase: base46 })
        const chartsOut = await wRunner.__run('pull_sheet_data', { action: 'charts' }, { readOnly: true })
        const expOut = await wRunner.__run('pull_sheet_data', { action: 'export_chart', chartName: 'SalesChart', outputPath: 'C:\\tmp\\chart.png' })
        let expRoBlocked = false
        try {
            await wRunner.__run('pull_sheet_data', { action: 'export_chart', chartName: 'SalesChart', outputPath: 'C:\\tmp\\chart.png' }, { readOnly: true })
        } catch (e) { expRoBlocked = e?.code === 'EREADONLY' }
        const insOut = await wRunner.__run('pull_sheet_data', { action: 'insert_table', address: '汇总!A1:B3', caption: '成绩汇总', tableStyle: 'three_line' })
        let roBlocked = false
        try {
            await wRunner.__run('pull_sheet_data', { action: 'insert_table', address: '汇总!A1:B3' }, { readOnly: true })
        } catch (e) { roBlocked = e?.code === 'EREADONLY' }
        check('pull_sheet_data 支持 charts/export_chart/insert_table（三线表）并在 Chat 只读模式拦截 export_chart/insert_table',
            isWordReadOnlyTool('pull_sheet_data', { action: 'charts' }) === true &&
            isWordReadOnlyTool('pull_sheet_data', { action: 'export_chart' }) === false &&
            isWordReadOnlyTool('pull_sheet_data', { action: 'insert_table' }) === false &&
            chartsOut.count === 1 && expOut.exported === true && expRoBlocked === true &&
            insOut.inserted === true && insOut.rows === 3 && insOut.cols === 2 &&
            roBlocked === true,
            JSON.stringify({ chartsOut, expOut, expRoBlocked, insOut, roBlocked }))

        // 2) Sheet -> Word: word_bridge 动态路由、只读守卫、push_table & push_text
        installMockApplication({ force: true })
        const { default: sheetApi46 } = await import('../../src/core/sheet.js')
        sheetApi46.write('销售!A1:B3', [['部门', '金额'], ['华东', 120], ['华北', 95]], { createSheet: true })
        const sRunner = createToolRunner(sheetApi46, { serviceBase: base46 })
        const picked46 = selectTools('把汇总表推送到 Word 报告文档里').map((t) => t.function.name)
        const wStatus = await sRunner.__run('word_bridge', { action: 'status' }, { readOnly: true })
        const wPushTbl = await sRunner.__run('word_bridge', { action: 'push_table', address: '销售!A1:B3', caption: '部门金额' })
        const wPushTxt = await sRunner.__run('word_bridge', { action: 'push_text', text: '华东区表现最佳。' })
        let sRoBlocked = false
        try {
            await sRunner.__run('word_bridge', { action: 'push_table', address: '销售!A1:B3' }, { readOnly: true })
        } catch (e) { sRoBlocked = e?.code === 'EREADONLY' }
        check('Sheet word_bridge 可按词路由、Chat 只读拦截写入并成功推送表格/正文到 Word',
            picked46.includes('word_bridge') &&
            isReadOnlyTool('word_bridge', { action: 'status' }) === true &&
            isReadOnlyTool('word_bridge', { action: 'push_table' }) === false &&
            wStatus.name === '报告.docx' &&
            wPushTbl.pushed === true && wPushTbl.rows === 3 &&
            wPushTxt.inserted === true &&
            sRoBlocked === true,
            JSON.stringify({ picked46, wStatus, wPushTbl, wPushTxt, sRoBlocked }))
    } finally {
        mockSrv.close()
        globalThis.window = prevWin46
    }
}

/* ------------------------------------------------------------------ *
 * [47] Word 持久化存档隔离、undo_doc 磁盘恢复与双宿主 /api/features 控制台接口
 * ------------------------------------------------------------------ */
console.log('\n[47] Word 持久化存档隔离、undo_doc 磁盘恢复与双宿主控制台')
{
    const { CheckpointStore } = await import('../../server/checkpoints.js')
    const { mkdtempSync, rmSync } = await import('node:fs')
    const { tmpdir } = await import('node:os')
    const { join } = await import('node:path')
    const http = await import('node:http')
    const { startServer } = await import('../../server/server.js')
    const { createWordToolRunner } = await import('../../src/core/word-tools.js')
    const { installMockWordApplication } = await import('../../src/core/wps-mock.js')

    const tmpDir = mkdtempSync(join(tmpdir(), 'wps-cp47-'))
    const prevWin47 = globalThis.window
    try {
        // 1) CheckpointStore kind 隔离（sheet 与 word 互不串扰、clear 互不误删）
        const store = new CheckpointStore(tmpDir)
        store.save({ id: 'cp_sheet_1', kind: 'sheet', doc: 'a.xlsx', label: '表格1', sheets: [{ name: 'S1', values: [['x']] }] })
        store.save({ id: 'cp_word_1', kind: 'word', doc: 'r.docx', label: '文档1', paragraphs: 2, words: 10, items: [{ text: '甲', style: '正文', level: 0 }, { text: '乙', style: '正文', level: 0 }] })
        const listAll = store.list()
        const listWord = store.list('', 'word')
        const listSheet = store.list('', 'sheet')
        const clrWord = store.clear({ kind: 'word', keepPinned: true })
        const afterClrSheet = store.list('', 'sheet')
        check('CheckpointStore 按 kind 严格隔离 sheet/word 存档并支持按 kind 独立清理',
            listAll.counts.sheet === 1 && listAll.counts.word === 1 &&
            listWord.total === 1 && listWord.checkpoints[0].id === 'cp_word_1' &&
            listSheet.total === 1 && listSheet.checkpoints[0].id === 'cp_sheet_1' &&
            clrWord.removed === 1 && afterClrSheet.total === 1,
            JSON.stringify({ listAll: listAll.counts, listWord: listWord.total, clrWord, afterClrSheet: afterClrSheet.total }))

        // 2) undo_doc(list) 合并磁盘持久化存档，且支持 restore_checkpoint
        installMockWordApplication({ force: true })
        const { default: wordApi47 } = await import('../../src/core/word.js')
        const docName47 = wordApi47.docInfo({ fast: true }).name
        const snap47 = wordApi47.captureDocCheckpoint({ label: '重载前存档', source: 'auto' })
        snap47.id = 'cp_word_disk_47'
        const cpSrv = http.createServer((req, res) => {
            const u = new URL(req.url || '/', 'http://127.0.0.1')
            res.writeHead(200, { 'Content-Type': 'application/json' })
            if (u.searchParams.get('id') === snap47.id) {
                return res.end(JSON.stringify({ ok: true, result: snap47 }))
            }
            return res.end(JSON.stringify({
                ok: true,
                result: { checkpoints: [{ id: snap47.id, kind: 'word', doc: docName47, label: snap47.label, source: 'auto', paragraphs: snap47.paragraphs, words: snap47.words, createdAt: snap47.createdAt }] }
            }))
        })
        await new Promise((r) => cpSrv.listen(0, '127.0.0.1', r))
        const cpAddr = cpSrv.address()
        const cpBase = `http://127.0.0.1:${typeof cpAddr === 'object' && cpAddr ? cpAddr.port : 0}`
        try {
            wordApi47.insertText({ text: '新增临时段落47', position: 'end', skipUndo: true })
            const beforeP = wordApi47.docInfo({ fast: true }).paragraphs
            const wr47 = createWordToolRunner(wordApi47, { serviceBase: cpBase })
            const ul = await wr47.__run('undo_doc', { action: 'list' })
            const ur = await wr47.__run('undo_doc', { action: 'restore_checkpoint', checkpointId: snap47.id })
            const afterP = wordApi47.docInfo({ fast: true }).paragraphs
            check('undo_doc(list) 返回 diskCheckpoints 且 restore_checkpoint 在内存栈空时也能还原文档',
                ul.diskCheckpointsCount === 1 && ul.diskCheckpoints[0].id === snap47.id &&
                ur.undone === true && ur.source === 'disk_checkpoint' &&
                beforeP === snap47.paragraphs + 1 && afterP === snap47.paragraphs,
                JSON.stringify({ ulCount: ul.diskCheckpointsCount, urSource: ur.source, beforeP, afterP, snapP: snap47.paragraphs }))
        } finally {
            cpSrv.close()
        }

        // 3) 服务端 /api/features 暴露 wordTools，/health 包含 checkpoints 分类计数
        const { server: srv47, wss: wss47 } = startServer({ port: 0, pidFile: false })
        await new Promise((r) => srv47.once('listening', r))
        const a47 = srv47.address()
        const p47 = typeof a47 === 'object' && a47 ? a47.port : 0
        try {
            const fRes = await (await fetch(`http://127.0.0.1:${p47}/api/features`)).json()
            const hRes = await (await fetch(`http://127.0.0.1:${p47}/health`)).json()
            const fr = fRes.result || fRes
            check('/api/features 同时返回 Sheet tools 与 Word wordTools，/health 含 checkpoints 统计',
                Array.isArray(fr.tools) && fr.tools.some((t) => t.function?.name === 'word_bridge') &&
                Array.isArray(fr.wordTools) && fr.wordTools.some((t) => t.function?.name === 'pull_sheet_data') &&
                hRes.checkpoints && typeof hRes.checkpoints.total === 'number',
                JSON.stringify({ sheetTools: fr.tools?.length, wordTools: fr.wordTools?.length, checkpoints: hRes.checkpoints }))
        } finally {
            wss47.close()
            srv47.close()
        }
    } finally {
        globalThis.window = prevWin47
        rmSync(tmpDir, { recursive: true, force: true })
    }
}

/* ------------------------------------------------------------------ *
 * [48] 小模型公式与联动专项优化（复刻平时成绩记录表1 / 图表汇总真机四大坑）
 * ------------------------------------------------------------------ */
console.log('\n[48] 小模型公式与联动专项优化（宽表探测 / 语义体检 / link_formulas / 语法守卫）')
{
    const prevWin48 = globalThis.window
    try {
        const wps48 = makeWpsApp({ sheetNames: ['Sheet1', '图表汇总', '2026 销售'], evaluate: true, docName: '平时成绩记录表1.xlsx' })
        globalThis.window = wps48.window
        const { default: s48 } = await import('../../src/core/sheet.js')
        const { detectSheetStructure, headPreview, usedBounds } = await import('../../src/core/sheet/base.js')
        const { normalizeExcelFormula, validateFormulaSyntax, autoQuoteSheetNamesInFormula } = await import('../../src/core/tool-normalize.js')
        const { createToolRunner, selectTools } = await import('../../src/core/tools.js')

        // 构造与真机截图同构的 33 列（A:AG）多行表头 + 第 7 行权重副行（AF7=5）+ 第 8~25 行共 18 名学生
        const students = [
            ['王雨晴', 91.4], ['李思远', 86.1], ['张梦琪', 92.0], ['陈浩然', 82.6], ['刘雨桐', 89.6], ['赵子轩', 88.7],
            ['孙嘉怡', 86.8], ['周俊杰', 78.5], ['吴欣妍', 95.3], ['郑一鸣', 84.3], ['王梓涵', 88.2], ['黄宇航', 76.4],
            ['徐若曦', 91.1], ['胡博文', 85.9], ['朱雅静', 88.1], ['高睿泽', 93.7], ['何嘉豪', 82.8], ['林致远', 88.9]
        ]
        const grid48 = []
        // Row 1: 合并大标题
        const r1 = Array(33).fill('')
        r1[0] = '大学英语平时成绩记录表（2026春季）'
        grid48.push(r1)
        // Row 2-4: 课程说明/空行
        for (let i = 0; i < 3; i++) grid48.push(Array(33).fill(''))
        // Row 5: 父分组表头
        const r5 = Array(33).fill('')
        r5[4] = '出勤记录'
        r5[29] = '成绩汇总'
        grid48.push(r5)
        // Row 6: 真正列名表头（A:AG）
        const r6 = Array(33).fill('')
        r6[0] = '序号'; r6[1] = '学号'; r6[2] = '班级'; r6[3] = '姓名'
        for (let c = 4; c <= 20; c++) r6[c] = `第${c - 3}次`
        r6[29] = '出勤成绩'; r6[30] = '作业成绩'; r6[31] = '互动成绩'; r6[32] = '平时总成绩'
        grid48.push(r6)
        // Row 7: 权重副行（D7 姓名为空，AF7=5，AG7=100）
        const r7 = Array(33).fill('')
        r7[29] = 30; r7[30] = 40; r7[31] = 5; r7[32] = 100
        grid48.push(r7)
        // Row 8-25: 18 名学生真实数据
        students.forEach(([name, total], idx) => {
            const row = Array(33).fill('')
            row[0] = idx + 1
            row[1] = `202600${String(idx + 1).padStart(2, '0')}`
            row[2] = '01班'
            row[3] = name
            for (let c = 4; c <= 20; c++) row[c] = (c === 4 && idx === 0) ? '×' : '√'
            row[29] = 96.6
            row[30] = 85.3
            row[31] = 80
            row[32] = total
            grid48.push(row)
        })
        s48.write('Sheet1!A1:AG25', grid48)

        // 1) detectSheetStructure 与 headPreview 宽表探测
        const ws1 = wps48.sheet('Sheet1')
        const st48 = detectSheetStructure(ws1, usedBounds(ws1))
        const hp48 = headPreview(ws1, usedBounds(ws1))
        const ctx48 = s48.context()
        check('detectSheetStructure 跳过第 7 行权重副行并精准定位 8~25 行与 AF/AG 列',
            st48.headerRow === 6 && st48.dataStartRow === 8 && st48.dataEndRow === 25 &&
            st48.dataRowCount === 18 &&
            st48.columns[31]?.name === '互动成绩' && st48.columns[32]?.name === '平时总成绩',
            JSON.stringify({ hr: st48.headerRow, ds: st48.dataStartRow, de: st48.dataEndRow, af: st48.columns[31], ag: st48.columns[32] }))
        check('headPreview / context() 直接暴露宽表末尾列 AF:互动成绩、AG:平时总成绩与数据行 8~25',
            hp48?.text?.includes('AF:互动成绩') && hp48?.text?.includes('AG:平时总成绩') &&
            ctx48.includes('AG:平时总成绩') && ctx48.includes('8~25'),
            JSON.stringify({ hp: hp48?.text, note: hp48?.note }))

        // 2) 写后语义体检捕获真机全部 4 类坑
        s48.write('图表汇总!A1:B1', [['姓名', '平时总成绩']])
        const wBlank = s48.write('图表汇总!A2', '=Sheet1!D7')
        const semBlank = wBlank.settled?.semanticIssues || []
        check('语义体检捕获 zeroFromBlankRef（=Sheet1!D7 引空行得 0）',
            semBlank.some((x) => x.kind === 'zeroFromBlankRef') && (wBlank.warning || '').includes('为空'),
            JSON.stringify({ semBlank, warning: wBlank.warning }))

        s48.write('图表汇总!D7', '最低平时总成绩')
        const wBadMin = s48.write('图表汇总!E7', '=MIN(Sheet1!AF7:AF23)')
        const semKinds = (wBadMin.settled?.semanticIssues || []).map((x) => x.kind)
        check('语义体检一次抓全 E7 串列(AF vs AG) + 混入权重行7 + 漏引相邻行24:25',
            semKinds.includes('suspectHeaderRowIncluded') &&
            semKinds.includes('omittedAdjacentData') &&
            semKinds.includes('columnMismatch') &&
            (wBadMin.settled?.referencedColumns || []).some((rc) => rc.ref === 'Sheet1!AF' && rc.header === '互动成绩'),
            JSON.stringify({ semKinds, issues: wBadMin.settled?.semanticIssues, refs: wBadMin.settled?.referencedColumns }))

        // fillFormula 上方空白间隙提示
        s48.write('图表汇总!A2', null)
        const ffGap = s48.fillFormula('图表汇总!A8:A10', '=Sheet1!D8')
        check('fillFormula 检测 A1 有表头但 A2:A7 全空时发出 leadingBlankGapWarning',
            typeof ffGap.leadingBlankGapWarning === 'string' && ffGap.leadingBlankGapWarning.includes('A2:A7'),
            JSON.stringify({ gap: ffGap.leadingBlankGapWarning }))

        // 3) link_formulas 三种模式通过 createToolRunner & selectTools 零错生成联动
        const runner48 = createToolRunner(s48)
        const picked48 = selectTools('帮我在图表汇总表里做跨表联动和指标汇总').map((t) => t.function.name)
        const lkCols = await runner48.__run('link_formulas', {
            mode: 'columns',
            source: 'Sheet1',
            target: '联动表!A1',
            columns: ['姓名', '平时总成绩']
        })
        const lkMetrics = await runner48.__run('link_formulas', {
            mode: 'metrics',
            source: 'Sheet1',
            target: '联动表!D1',
            metrics: [
                { label: '平均平时总成绩', fn: 'avg', column: '平时总成绩', round: 1 },
                { label: '最高平时总成绩', fn: 'max', column: '平时总成绩' },
                { label: '最低平时总成绩', fn: 'min', column: '平时总成绩' },
                { label: '出勤人次', fn: 'countif', fromColumn: 'E', toColumn: 'U', criteria: '√' },
                { label: '缺勤人次', fn: 'countif', columnsRange: 'E:U', criteria: '×' }
            ]
        })
        const mAvg = lkMetrics.items.find((x) => x.label === '平均平时总成绩')
        const mMax = lkMetrics.items.find((x) => x.label === '最高平时总成绩')
        const mMin = lkMetrics.items.find((x) => x.label === '最低平时总成绩')
        const mAtt = lkMetrics.items.find((x) => x.label === '出勤人次')
        const mAbs = lkMetrics.items.find((x) => x.label === '缺勤人次')
        check('link_formulas(columns/metrics) 精确绑定 8~25 行与 AG/E:U 列、零语义警告',
            picked48.includes('link_formulas') &&
            lkCols.rowSpan[0] === 8 && lkCols.rowSpan[1] === 25 &&
            lkCols.formulasWritten === 36 && !lkCols.warning &&
            lkCols.preview[1][0] === '王雨晴' && lkCols.preview[1][1] === 91.4 &&
            mMax?.value === 95.3 && mMin?.value === 76.4 &&
            Math.abs(Number(mAvg?.value) - 87.2) < 0.05 &&
            mAtt?.value === 18 * 17 - 1 && mAbs?.value === 1 &&
            !lkMetrics.warning,
            JSON.stringify({ picked48, lkCols: lkCols.rowSpan, warn1: lkCols.warning, items: lkMetrics.items, warn2: lkMetrics.warning }))

        // lookup 模式
        s48.write('查找目标!A1:A3', [['学号'], ['20260009'], ['20260012']], { createSheet: true })
        const lkLookup = await runner48.__run('link_formulas', {
            mode: 'lookup',
            source: 'Sheet1',
            target: '查找目标!B1',
            keyColumn: '学号',
            targetKeyColumn: 'A',
            valueColumns: ['姓名', '平时总成绩']
        })
        const luVals = s48.read('查找目标!A1:C3').values
        check('link_formulas(lookup) 按学号精确 MATCH 拉取姓名与平时总成绩',
            lkLookup.formulasWritten === 4 &&
            luVals[1][1] === '吴欣妍' && luVals[1][2] === 95.3 &&
            luVals[2][1] === '黄宇航' && luVals[2][2] === 76.4,
            JSON.stringify({ lkLookup, luVals }))

        // 4) 公式容错归一化 + 表名自动补引号 + 语法预检拦错
        const normEq = normalizeExcelFormula('==SUM（A1:A5；B1:B5）')
        const quotedSh = autoQuoteSheetNamesInFormula('=2026 销售!A1+SUM(2026 销售!B2:B5)', ['Sheet1', '2026 销售'])
        const synBad = validateFormulaSyntax('=SUM(A1:A5')
        const synOk = validateFormulaSyntax("='2026 销售'!A1+SUM(B2:B5)")
        let writeSynErr = ''
        try {
            s48.write('联动表!H1', '=SUM(A1:A5')
        } catch (e) { writeSynErr = e?.code || '' }
        check('公式归一化(==/；/（）)、带空格表名自动加单引号与语法未闭合预检生效',
            normEq === '=SUM(A1:A5,B1:B5)' &&
            quotedSh === "='2026 销售'!A1+SUM('2026 销售'!B2:B5)" &&
            synBad.ok === false && synOk.ok === true &&
            writeSynErr === 'EFORMULA_SYNTAX',
            JSON.stringify({ normEq, quotedSh, synBad, synOk, writeSynErr }))
    } finally {
        globalThis.window = prevWin48
    }
}

/* ------------------------------------------------------------------ *
 * [49] 极复杂真实场景第一波修复回归：正则 \1 反向引用、有意空串、跨表删图、内联核验与 fakewps 仿真升级
 * ------------------------------------------------------------------ */

console.log('\n[49] 极复杂真实场景第一波修复回归')
{
    const prevWin49 = globalThis.window
    try {
        // 1) fakewps 跨簿 parseBox / MEDIAN / SUMPRODUCT / 空值比较 / 特殊表名
        const wps49 = makeWpsApp({
            workbooks: [
                { name: '主表49.xlsx', sheetNames: ['2026-Q4 销售明细(含税)', '品类-费率表 (v2)', '图表汇总'], evaluate: true },
                { name: '参数簿49.xlsx', sheetNames: ['年度目标'], evaluate: true }
            ]
        })
        globalThis.window = wps49.window
        const s49 = (await import('../../src/core/sheet.js')).default
        s49.write("'2026-Q4 销售明细(含税)'!A1:B4", [['品', '额'], ['A', 10], ['B', 20], ['C', 30]])
        s49.write("'品类-费率表 (v2)'!A1:B3", [['品', '率'], ['A', 0.1], ['B', 0.2]])
        s49.write('[参数簿49.xlsx]年度目标!A1:B3', [['品', '目标'], ['A', 100], ['B', 200]])
        s49.write('图表汇总!A1:E1', [[
            '=IF(图表汇总!Z9="","",图表汇总!Z9)',
            "=MEDIAN('2026-Q4 销售明细(含税)'!B2:B4)",
            "=SUMPRODUCT('2026-Q4 销售明细(含税)'!B2:B4,'2026-Q4 销售明细(含税)'!B2:B4)",
            '=VLOOKUP("B",\'[参数簿49.xlsx]年度目标\'!$A$2:$B$3,2,FALSE)',
            '=VLOOKUP("A",\'品类-费率表 (v2)\'!$A$2:$B$3,2,FALSE)'
        ]])
        const v49 = s49.read('图表汇总!A1:E1').values[0]
        check('fakewps 支持跨簿 VLOOKUP、特殊表名、MEDIAN、SUMPRODUCT 与空值比较',
            v49[0] === null && v49[1] === 20 && v49[2] === 1400 && v49[3] === 200 && v49[4] === 0.1,
            JSON.stringify(v49))

        // 2) probeFormulaHealth 区分有意留空 (IFERROR(...,"") / IF(...,"",...)) 与真异常空公式
        const wOk = s49.write('图表汇总!B2:B3', [
            ['=IFERROR(VLOOKUP("Z",\'品类-费率表 (v2)\'!$A$2:$B$3,2,FALSE),"")'],
            ['=IF(1=2,"有","")']
        ], { formula: true })
        check('probeFormulaHealth 不再把 IFERROR(...,"")/IF(...,"",...) 有意留空误报为函数不支持',
            !String(wOk.warning || '').includes('可能是环境不支持') &&
            (wOk.settled?.intentionalBlankCells || 0) === 2 &&
            !wOk.settled?.blankFormulaCells,
            JSON.stringify({ warning: wOk.warning, settled: wOk.settled }))

        // 3) manage_chart 省略 sheet 时跨表按唯一图表名定位（inspect/delete）
        s49.write('图表汇总!A5:B7', [['项', '值'], ['甲', 10], ['乙', 20]])
        const ch = s49.manageChart({ action: 'create', address: '图表汇总!A5:B7', name: 'Chart49' })
        // 切回第一张表（无图表），不传 sheet 直接按 name 检视并删除
        wps49.window.Application.ActiveWorkbook.Sheets.Item('2026-Q4 销售明细(含税)').Activate()
        const insp = s49.manageChart({ action: 'inspect', name: 'Chart49' })
        const del = s49.manageChart({ action: 'delete', name: 'Chart49' })
        check('manage_chart 省略 sheet 时支持跨表唯一图表名检视与删除',
            ch.created === true &&
            insp.sheet === '图表汇总' && insp.resolvedAcrossSheets === true &&
            del.deleted === true && del.sheet === '图表汇总' && del.resolvedAcrossSheets === true,
            JSON.stringify({ ch: ch.chartName, insp: { sheet: insp.sheet, r: insp.resolvedAcrossSheets }, del }))

        // 4) verify_text_claims 支持内联 text 参数（无需文案在单元格内）
        s49.write('图表汇总!D1:E3', [['部门', '营收'], ['企业部', 320], ['消费部', 180]])
        const runner49 = createToolRunner(s49)
        const vtc = await runner49.__run('verify_text_claims', {
            sheet: '图表汇总',
            text: '企业部季度营收 450 万元，火星分部利润率 99%。',
            checks: [
                { label: '企业部季度营收', range: '图表汇总!E2:E2' },
                { label: '消费部', range: '图表汇总!E3:E3' }
            ]
        })
        check('verify_text_claims 支持内联 text 并如实判出 mismatch 与 missing label',
            vtc.address === '(inline text)' && vtc.mismatchCount === 1 &&
            Array.isArray(vtc.mismatches) && vtc.mismatches[0]?.cell === 'text#1' &&
            Array.isArray(vtc.errors) && vtc.errors.length === 1,
            JSON.stringify({ status: vtc.status, addr: vtc.address, mismatches: vtc.mismatches, errors: vtc.errors }))

        // 5) Word replaceDocText regex:true 支持 \1 反向引用（正文与表内）+ materializeToc 展开目录
        const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
        installMockWordApplication({ name: 'wave49.docx', force: true, materializeToc: true })
        const doc49 = globalThis.window.Application.ActiveDocument
        doc49._restoreParagraphs([
            { text: '一、引言', style: '标题 1', listTypeCode: 3 },
            { text: '参考【1】和【2】以及字面\\1。', style: '正文' },
            { text: '二、实验', style: '标题 1' }
        ])
        const word49 = (await import('../../src/core/word.js')).default
        if (typeof word49.invalidateDocCaches === 'function') word49.invalidateDocCaches()
        if (doc49._restoreTables) doc49._restoreTables([])
        word49.insertWordTable({ rows: 1, cols: 1, data: [['表内【3】']] })
        const repRes = word49.replaceDocText({ find: '【(\\d+)】', replace: '[\\1]', regex: true, scope: 'all' })
        const docText49 = word49.readDoc({ startPara: 1, endPara: 10 }).paragraphs.map((p) => p.text).join('\n')
        const tbl49 = word49.readWordTable({ tableIndex: 1 }).data[0][0]
        const toc49 = word49.insertToc({ action: 'insert', position: 'start' })
        const audit49 = word49.auditDoc()
        check('Word replaceDocText 支持正则 \\1 反向引用（正文+表内）且 materializeToc 展开真实目录条目',
            repRes.replaced === 3 &&
            docText49.includes('参考[1]和[2]') &&
            !docText49.includes('[\\1]') &&
            String(tbl49).includes('[3]') &&
            (toc49.fieldsStatus?.tocs?.[0]?.entryCount || 0) === 2 &&
            (audit49.issuesSummary || []).some((s) => s.includes('manage_lists') && s.includes('replace_doc_text')),
            JSON.stringify({ replaced: repRes.replaced, docText49, tbl49, entries: toc49.fieldsStatus?.tocs?.[0]?.entryCount, summary: audit49.issuesSummary }))
    } finally {
        globalThis.window = prevWin49
    }
}

/* ------------------------------------------------------------------ *
 * [50] 极复杂真实场景第二波修复回归：整列引用、coerce_numbers护公式、SUMIF防误报串列、ENOSHEET建表重试、正则越界捕获组预检
 * ------------------------------------------------------------------ */

console.log('\n[50] 极复杂真实场景第二波修复回归')
{
    const prevWin50 = globalThis.window
    try {
        const wps50 = makeWpsApp({
            sheetNames: ['全员合并', '部门预算', '板块预算对比'],
            evaluate: true
        })
        globalThis.window = wps50.window
        const s50 = (await import('../../src/core/sheet.js')).default
        s50.write('全员合并!A1:D4', [
            ['工号', '姓名', '板块', '应发工资'],
            ['E1', '甲', '油气勘探', 20000],
            ['E2', '乙', '销售板块', 12000],
            ['E3', '丙', '油气勘探', 25000]
        ])
        s50.write('部门预算!A1:B3', [
            ['板块', '预算总额'],
            ['油气勘探', 40000],
            ['销售板块', 20000]
        ])
        // 1) fakewps 整列引用 SUMIF/VLOOKUP + 2) auditFormulaSemantics 不误报 SUMIF 串列
        const wSum = s50.write('板块预算对比!A1:C3', [
            ['板块', '实际应发', '预算总额'],
            ['油气勘探', '=SUMIF(全员合并!$C:$C,A2,全员合并!$D:$D)', '=VLOOKUP(A2,部门预算!$A:$B,2,0)'],
            ['销售板块', '=SUMIF(全员合并!$C:$C,A3,全员合并!$D:$D)', '=VLOOKUP(A3,部门预算!$A:$B,2,0)']
        ])
        const cmp50 = s50.read('板块预算对比!B2:C3').values
        check('fakewps 支持整列引用($C:$C/$A:$B)且 SUMIF 不再误报左标签串列',
            cmp50[0][0] === 45000 && cmp50[0][1] === 40000 &&
            cmp50[1][0] === 12000 && cmp50[1][1] === 20000 &&
            !String(wSum.warning || '').includes('疑似串列'),
            JSON.stringify({ cmp50, warning: wSum.warning }))

        // 3) coerce_numbers 严禁覆写公式单元格（即使求值结果为文本型数字）
        s50.write('部门预算!C1:C2', [['文本源'], ['95']])
        s50.write('部门预算!D1:D2', [['联动公式'], ['=IF(C2="","",C2)']])
        const coRes = s50.coerceNumbers('部门预算!C2:D2', { backup: false })
        const d2After = s50.read('部门预算!D2', { formula: true }).values[0][0]
        check('coerceNumbers 跳过并保护公式单元格（converted 仅含纯文本数字，保留 = 公式）',
            coRes.converted === 1 && coRes.skippedFormulas === 1 && String(d2After).startsWith('='),
            JSON.stringify({ coRes, d2After }))

        // 4) Agent EDUP 解封：write_range 因 ENOSHEET 失败 → manage_sheet add → 同参 write_range 可重试成功
        let step50 = 0
        const origFetch50 = globalThis.fetch
        try {
            globalThis.fetch = async () => {
                step50++
                const toolCall = step50 === 1
                    ? { id: 'c1', type: 'function', function: { name: 'write_range', arguments: JSON.stringify({ address: '新表50!A1', value: 'OK' }) } }
                    : step50 === 2
                        ? { id: 'c2', type: 'function', function: { name: 'manage_sheet', arguments: JSON.stringify({ action: 'add', name: '新表50' }) } }
                        : step50 === 3
                            ? { id: 'c3', type: 'function', function: { name: 'write_range', arguments: JSON.stringify({ address: '新表50!A1', value: 'OK' }) } }
                            : null
                const msg = toolCall
                    ? { role: 'assistant', content: '', tool_calls: [toolCall] }
                    : { role: 'assistant', content: '已完成', tool_calls: [] }
                return new Response(JSON.stringify({ choices: [{ message: msg, finish_reason: toolCall ? 'tool_calls' : 'stop' }] }), {
                    status: 200, headers: { 'Content-Type': 'application/json' }
                })
            }
            const ag50 = new SheetAgent({
                sheetApi: s50,
                config: { baseUrl: 'http://mock/v1', apiKey: 'k', model: 'm', proxy: false, thinking: false, planFirst: false },
                maxRounds: 6
            })
            const res50 = await ag50.send('写到新表50!A1', { stream: false })
            const retryRes = res50.toolCalls[2]?.result
            check('manage_sheet(add) 成功后允许重试此前因 ENOSHEET 失败的同参 write_range',
                res50.toolCalls[0]?.result?.code === 'ENOSHEET' &&
                !retryRes?.error &&
                s50.read('新表50!A1').values[0][0] === 'OK',
                JSON.stringify(res50.toolCalls.map((c) => ({ n: c.name, err: c.result?.code || c.result?.error }))))
        } finally {
            globalThis.fetch = origFetch50
        }

        // 5) Word replaceDocText 正则引用不存在捕获组时写入前拦截 EARGS，不污染正文
        const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
        installMockWordApplication({ name: 'wave50.docx', force: true })
        const doc50 = globalThis.window.Application.ActiveDocument
        doc50._restoreParagraphs([{ text: '（一）传统流程', style: '正文' }])
        const word50 = (await import('../../src/core/word.js')).default
        if (typeof word50.invalidateDocCaches === 'function') word50.invalidateDocCaches()
        let regexErrCode = ''
        try {
            word50.replaceDocText({ find: '^（[一二三]）', replace: '\\1', regex: true })
        } catch (e) { regexErrCode = e?.code || '' }
        const afterTxt50 = word50.readDoc({ startPara: 1, endPara: 2 }).paragraphs[0].text
        check('Word replaceDocText 引用不存在正则捕获组(\\1)时预检拦截 EARGS 且不破坏原文',
            regexErrCode === 'EARGS' && afterTxt50 === '（一）传统流程',
            JSON.stringify({ regexErrCode, afterTxt50 }))

        // 6) INTENT_RULES 路由「双轴组合图」命中 manage_chart；format_range 归一化 cellIs/operator/fontColor
        const comboTools = selectTools('创建一个双轴组合图展示应发与执行率', { maxTools: 30 }).map((t) => t.function.name)
        const { normalizeToolArgs } = await import('../../src/core/tool-normalize.js')
        const normCond = normalizeToolArgs('format_range', {
            address: 'D2:D5',
            format: { conditional: { type: 'cellIs', operator: '>', value: 1, bgColor: 'FFC7CE', fontColor: '9C0006' } }
        })
        check('组合图/双轴路由命中 manage_chart 且 format_range 归一化 cellIs+operator+fontColor',
            comboTools.includes('manage_chart') &&
            normCond.format.conditional.type === 'greater' &&
            normCond.format.conditional.color === '9C0006' &&
            normCond.format.conditional.operator === undefined,
            JSON.stringify({ hasChart: comboTools.includes('manage_chart'), normCond }))
    } finally {
        globalThis.window = prevWin50
    }
}

/* ------------------------------------------------------------------ *
 * [51] 服务端 / 桥接 / UI 与跨宿主安全逻辑回归
 * ------------------------------------------------------------------ */

console.log('\n[51] 服务端 / 桥接 / UI 与跨宿主安全逻辑回归')
{
    const fs51 = await import('node:fs')
    const os51 = await import('node:os')
    const path51 = await import('node:path')
    const serverSrc = fs51.readFileSync(path51.join(process.cwd(), 'server', 'server.js'), 'utf8')
    check('server.js 将 GET /health 与 GET /api/version 列入 AUTH_EXEMPT（避免 --token 误杀重启）',
        /AUTH_EXEMPT[\s\S]*?'GET \/health'/.test(serverSrc) &&
        /AUTH_EXEMPT[\s\S]*?'GET \/api\/version'/.test(serverSrc),
        'AUTH_EXEMPT missing health/version')

    // sessions.js 按宿主隔离 activeIds & list(host)
    const tmpDir51 = fs51.mkdtempSync(path51.join(os51.tmpdir(), 'wps-sess-51-'))
    try {
        const { SessionStore } = await import('../../server/sessions.js')
        const store = new SessionStore(tmpDir51)
        const sSheet = store.save({ id: 'sh1', title: '表格会话', host: 'sheet', messages: [{ role: 'user', content: 'a' }] })
        const sWord = store.save({ id: 'wd1', title: '文字会话', host: 'word', messages: [{ role: 'user', content: 'b' }] })
        store.setActive(sSheet.id, 'sheet')
        store.setActive(sWord.id, 'word')
        const sheetList = store.list('sheet')
        const wordList = store.list('word')
        const reloadedStore = new SessionStore(tmpDir51)
        const reloadedSheet = reloadedStore.list('sheet')
        const reloadedWord = reloadedStore.list('word')
        check('sessions.js 按 host 隔离会话列表与 activeIds（含磁盘重载持久化）',
            sheetList.activeId === sSheet.id && sheetList.sessions.length === 1 && sheetList.sessions[0].id === sSheet.id &&
            wordList.activeId === sWord.id && wordList.sessions.length === 1 && wordList.sessions[0].id === sWord.id &&
            reloadedSheet.activeId === sSheet.id && reloadedWord.activeId === sWord.id,
            JSON.stringify({ sSheetId: sSheet.id, sWordId: sWord.id, sheetList, wordList, reloadedSheet, reloadedWord }))
    } finally {
        try { fs51.rmSync(tmpDir51, { recursive: true, force: true }) } catch { /* ignore */ }
    }

    // md.js sanitizeSavedHtml 收敛剥离无空格 onerror 属性
    const { sanitizeSavedHtml } = await import('../../src/ui/md.js')
    const dirtyHtml = '<img src="x"onerror="alert(1)" onLoad=\'evil()\'><a href="javascript:alert(2)">ok</a>'
    const cleanHtml = sanitizeSavedHtml(dirtyHtml)
    check('md.js sanitizeSavedHtml 收敛剥离紧贴引号的 onerror/onload 与 javascript: 协议',
        !/onerror\s*=/i.test(cleanHtml) && !/onload\s*=/i.test(cleanHtml) && !/javascript:/i.test(cleanHtml),
        cleanHtml)

    // restoreDocCheckpoint 拒绝跨文档回滚（EDOC）
    const prevWin51 = globalThis.window
    try {
        const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
        installMockWordApplication({ name: '当前文档.docx', force: true })
        const { restoreDocCheckpoint } = await import('../../src/core/word/doc.js')
        let crossDocCode = ''
        try {
            restoreDocCheckpoint({ doc: '另一篇文档.docx', items: [{ text: '覆盖内容', style: '正文', level: 0 }] })
        } catch (e) { crossDocCode = e?.code || '' }
        check('restoreDocCheckpoint 默认拦截跨文档回滚并抛 EDOC',
            crossDocCode === 'EDOC',
            crossDocCode)
    } finally {
        globalThis.window = prevWin51
    }

    // bridge.js 广播写入不对 p.address 强拼 attachBook；filter_to_sheet 转发 where/sources
    const bridgeSrc = fs51.readFileSync(path51.join(process.cwd(), 'src', 'core', 'bridge.js'), 'utf8')
    check('bridge.js 广播 write 不强制 attachBook 且 filter_to_sheet 透传 where/autoStyle/headroomRows',
        bridgeSrc.includes('Array.isArray(p.sheets)') &&
        bridgeSrc.includes('headroomRows') &&
        bridgeSrc.includes('fallbackStatic'),
        'bridge.js missing broadcast/filter_to_sheet fixes')
}

/* ------------------------------------------------------------------ *
 * [52] Sheet 核心引擎 P0-P1 业务逻辑回归
 * ------------------------------------------------------------------ */

console.log('\n[52] Sheet 核心引擎 P0-P1 业务逻辑回归')
{
    const prevWin52 = globalThis.window
    try {
        const wps52 = makeWpsApp({ sheetNames: ['数据', 'Sheet1', 'Sheet2'], evaluate: true, docName: 'wave52.xlsx' })
        globalThis.window = wps52.window
        const { toNumberish } = await import('../../src/core/sheet/read.js')
        const { evaluate } = await import('../../src/core/calc.js')
        const { anchorRefsIn } = await import('../../src/core/sheet/base.js')
        const { shiftRelativeRefs } = await import('../../src/core/sheet/write.js')
        const { default: s52 } = await import('../../src/core/sheet.js')
        const { sanitizeFormulaForRestore } = await import('../../src/core/sheet/checkpoint.js')
        const { createPivot } = await import('../../src/core/sheet/visual.js')
        const { lintRange } = await import('../../src/core/sheet/audit.js')

        // 1) toNumberish 百分号换算小数
        check('toNumberish("85%") === 0.85 且全角百分号同样换算',
            toNumberish('85%') === 0.85 && toNumberish('12.5％') === 0.125 && toNumberish('1,234') === 1234,
            JSON.stringify([toNumberish('85%'), toNumberish('12.5％'), toNumberish('1,234')]))

        // 2) evalCondition 空白值参与 < 比较不误命中
        s52.write('数据!A1:B4', [['名称', '分值'], ['甲', ''], ['乙', 3], ['丙', 8]])
        const filtered52 = s52.read('数据!A1:B4', { where: [{ column: '分值', op: '<', value: 5 }] })
        check('evalCondition 空白与非数值不命中 < / > 数值比较',
            filtered52.values.length === 2 && filtered52.values[1][0] === '乙',
            JSON.stringify(filtered52.values))

        // 3) calc roundTo 科学计数法边界不返回 NaN
        const rSmall = evaluate('round(0.000000123, 8)').value
        const rBig = evaluate('round(1e21, 0)').value
        check('calc roundTo 支持 <1e-6 与 >=1e21 不产生 NaN',
            Number.isFinite(rSmall) && Math.abs(rSmall - 0.00000012) < 1e-12 &&
            Number.isFinite(rBig) && rBig === 1e21,
            JSON.stringify({ rSmall, rBig }))

        // 4) anchorRefsIn & shiftRelativeRefs 跳过 [Q1.xlsx] 与 学院A1组!
        const anchored = anchorRefsIn('=[Q1.xlsx]学院A1组!B2+C3')
        const shifted = shiftRelativeRefs('=[Q1.xlsx]学院A1组!B2+C3', 2, 1)
        check('anchorRefsIn 与 shiftRelativeRefs 不篡改 [Q1.xlsx] 和未加引号表名 学院A1组!',
            anchored === '=[Q1.xlsx]学院A1组!$B$2+$C$3' &&
            shifted === '=[Q1.xlsx]学院A1组!C4+D5',
            JSON.stringify({ anchored, shifted }))

        // 5) resolveSortColumn 表头名 "GPA" 优先于列字母；sortRange 混合数字/文本严格弱序
        s52.write('Sheet1!A1:C5', [['ID', 'GPA', '备注'], ['u1', 3.2, 'x'], ['u2', '待评', 'y'], ['u3', 3.9, 'z'], ['u4', 2.5, 'w']])
        const sorted52 = s52.sortRange('Sheet1!A1:C5', { column: 'GPA', order: 'asc', header: true })
        const gpas = s52.read('Sheet1!B2:B5').values.map((r) => r[0])
        check('sortRange 表头名 GPA 优先于列字母且数字/文本混合排序满足严格弱序（数字在前）',
            sorted52.verified === true && gpas[0] === 2.5 && gpas[1] === 3.2 && gpas[2] === 3.9 && gpas[3] === '待评',
            JSON.stringify({ sorted52: { verified: sorted52.verified }, gpas }))

        // 6) sanitizeFormulaForRestore 支持 3D 表范围与大小写不敏感匹配
        const sfOk = sanitizeFormulaForRestore('=SUM(sheet1:SHEET2!A1:A3)', new Set(['Sheet1', 'Sheet2']), new Set(['wave52.xlsx']))
        const sfBad = sanitizeFormulaForRestore('=SUM(Sheet1:Missing!A1:A3)', new Set(['Sheet1', 'Sheet2']), new Set(['wave52.xlsx']))
        check('sanitizeFormulaForRestore 支持 3D 范围与大小写不敏感表名校验',
            sfOk.unsafe === false && sfBad.unsafe === true && sfBad.reason.includes('Missing'),
            JSON.stringify({ sfOk, sfBad }))

        // 7) freezePanes 支持 Sheet1!$B$2 语法
        const frz52 = s52.freezePanes('Sheet1!$B$2')
        check('freezePanes 解析带表名与 $ 符号的地址 Sheet1!$B$2',
            frz52.frozen === true && frz52.splitRow === 1 && frz52.splitColumn === 1,
            JSON.stringify(frz52))

        // 8) createPivot 空桶 avg 返回 null 且自定义 v.name 保留列维度前缀
        s52.write('数据!D1:F4', [['部门', '季度', '金额'], ['A', 'Q1', 100], ['B', 'Q2', 200], ['A', 'Q1', 300]])
        const pv52 = createPivot('数据!D1:F4', {
            rows: ['部门'],
            columns: ['季度'],
            values: [{ column: '金额', fn: 'avg', name: '均额' }],
            target: '透视52',
            mode: 'matrix'
        })
        const pvGrid = s52.read('透视52!A1:D3').values
        check('createPivot 空桶 avg 返回 null（非 0）且 v.name 保留列维度前缀',
            pv52.mode === 'matrix' &&
            pvGrid[0][1] === 'Q1 · 均额' && pvGrid[0][2] === 'Q2 · 均额' &&
            (pvGrid[1][2] === null || pvGrid[1][2] === ''),
            JSON.stringify(pvGrid))

        // 9) lintRange 拦截半锁区间 $A$1:A10
        s52.write('Sheet2!A1:B3', [['值', '排名'], [10, '=RANK(A2,$A$2:A3)'], [20, '=RANK(A3,$A$2:$A$3)']])
        const lt52 = lintRange('Sheet2!B2:B3')
        check('lintRange 精准检出半锁区间 $A$2:A3 为 relativeRange',
            lt52.issues.some((i) => i.kind === 'relativeRange' && i.cell === 'B2') &&
            !lt52.issues.some((i) => i.kind === 'relativeRange' && i.cell === 'B3'),
            JSON.stringify(lt52.issues))
    } finally {
        globalThis.window = prevWin52
    }
}

/* ------------------------------------------------------------------ *
 * [53] Word 核心引擎与 Agent/Harness 逻辑回归
 * ------------------------------------------------------------------ */

console.log('\n[53] Word 核心引擎与 Agent/Harness 逻辑回归')
{
    const prevWin53 = globalThis.window
    try {
        // 1) isWordReadOnlyTool 不再把 dryRun:"false" 当真
        const { isWordReadOnlyTool, createWordAgentOptions } = await import('../../src/core/word-tools.js')
        check('isWordReadOnlyTool 仅接受严格布尔 dryRun:true，拒绝字符串 "false"',
            isWordReadOnlyTool('delete_paragraphs', { dryRun: 'false' }) === false &&
            isWordReadOnlyTool('delete_paragraphs', { dryRun: true }) === true &&
            isWordReadOnlyTool('format_paragraphs', { dryRun: 'false', all: true }) === false &&
            isWordReadOnlyTool('batch', { steps: [{ tool: 'delete_paragraphs', arguments: { startPara: 1 } }] }) === false,
            'isWordReadOnlyTool dryRun/steps check failed')

        // 2) Word batch 接受 steps / arguments / JSON 字符串
        const { installMockWordApplication } = await import('../../src/core/wps-mock.js')
        installMockWordApplication({ name: 'wave53.docx', force: true })
        const doc53 = globalThis.window.Application.ActiveDocument
        doc53._restoreParagraphs([{ text: '原标题', style: '标题 1', level: 1 }, { text: '正文内容', style: '正文', level: 0 }])
        const word53 = (await import('../../src/core/word.js')).default
        if (typeof word53.invalidateDocCaches === 'function') word53.invalidateDocCaches()
        const wOpts = createWordAgentOptions(word53)
        const bRes53 = await wOpts.runner.batch({
            steps: JSON.stringify([{ tool: 'read_doc', arguments: { startPara: 1, endPara: 2 } }])
        })
        check('Word batch 支持 steps + arguments + JSON 字符串并正常返回',
            bRes53.ok === 1 && bRes53.results[0]?.result?.paragraphs?.length === 2,
            JSON.stringify(bRes53))

        // 3) insertText level:0 显式传入不被当作 falsy 忽略
        const ins0 = word53.insertText({ text: '普通段', position: 'end', level: 0 })
        const insPara = word53.readDoc({ startPara: ins0.insertedRange.startPara, endPara: ins0.insertedRange.endPara }).paragraphs[0]
        check('Word insertText 显式传 level:0 时生效且不进入大纲',
            !insPara.level || insPara.level === 0,
            JSON.stringify(insPara))

        // 4) tryBulkParagraphTexts 按 \r\u0007|\r 切分不泄露 \u0007
        const { tryBulkParagraphTexts } = await import('../../src/core/word/base.js')
        const fakeBulkDoc = { Content: { Text: '单元格A\r\u0007单元格B\r' } }
        const parts53 = tryBulkParagraphTexts(fakeBulkDoc, 2)
        check('tryBulkParagraphTexts 剥离 \\r\\u0007 单元格结束符',
            Array.isArray(parts53) && parts53[0] === '单元格A' && parts53[1] === '单元格B',
            JSON.stringify(parts53))

        // 5) manageWordTable(sort) 无表头按列名排序抛 EARGS
        word53.insertWordTable({ rows: 3, cols: 2, data: [['a', '2'], ['b', '1'], ['c', '3']] })
        let sortErrCode = ''
        try {
            word53.manageWordTable({ action: 'sort', tableIndex: 1, header: false, column: '不存在列名' })
        } catch (e) { sortErrCode = e?.code || '' }
        check('manageWordTable(sort) 无表头按列名排序抛出 EARGS',
            sortErrCode === 'EARGS',
            sortErrCode)

        // 6) batch-tx parseBatchOps 规范化 steps + arguments；detectReceiptContradictions 解包 batch
        const { parseBatchOps } = await import('../../src/core/batch-tx.js')
        const parsed53 = parseBatchOps({ steps: JSON.stringify([{ tool: 'read_range', arguments: '{"address":"A1:B2"}' }]) })
        const { detectReceiptContradictions } = await import('../../src/core/agent-guards.js')
        const ctrs53 = detectReceiptContradictions({
            finalReply: '全部结论与数据一致，核验通过。',
            allToolCalls: [{
                name: 'batch',
                result: {
                    results: [{
                        step: 1, tool: 'verify_text_claims', ok: true,
                        data: { verifiedCount: 0, skippedCount: 1, unverified: true, warning: '0 处一致，1 处没比对' }
                    }]
                }
            }]
        })
        check('batch-tx parseBatchOps 归一化 steps/arguments 且 detectReceiptContradictions 展开 batch 子步骤',
            Array.isArray(parsed53) && parsed53.length === 1 && parsed53[0].args?.address === 'A1:B2' &&
            ctrs53.length === 1 && ctrs53[0].issue === 'overclaim_verified',
            JSON.stringify({ parsed53, ctrs53 }))

        // 7) FactLedger invalidateSheet 精确边界匹配（「汇总」不误删「月度汇总」）
        const { FactLedger } = await import('../../src/core/fact-ledger.js')
        const fl53 = new FactLedger()
        fl53.record('read_range', { address: '汇总!A1:B5' }, { values: [['k', 1]], totalRows: 1 })
        fl53.record('read_range', { address: '月度汇总!A1:B5' }, { values: [['m', 2]], totalRows: 1 })
        const sizeBefore = fl53.size
        const dropped = fl53.invalidateSheet('汇总')
        const renderedAfter = fl53.render()
        check('FactLedger.invalidateSheet("汇总") 精确匹配边界且不误删「月度汇总」',
            sizeBefore === 2 && dropped === 1 && !renderedAfter.includes('「汇总」') && renderedAfter.includes('月度汇总'),
            JSON.stringify({ sizeBefore, dropped, renderedAfter }))
    } finally {
        globalThis.window = prevWin53
    }
}

/* ------------------------------------------------------------------ *
 * [54] 隐性降级消灭(①) / 跨表级联账本失效(③) / 分组键漂移联动(②)
 * ------------------------------------------------------------------ */

console.log('\n[54] 隐性降级消灭 / 跨表级联账本失效 / 分组键漂移联动')
{
    const prevWin54 = globalThis.window
    try {
        const wps54 = makeWpsApp({ sheetNames: ['Sheet1', '独立表'], evaluate: true, docName: 'wave54.xlsx' })
        globalThis.window = wps54.window
        const { default: s54 } = await import('../../src/core/sheet.js')
        const { auditFormulaSemantics } = await import('../../src/core/sheet/formula.js')
        const { FactLedger } = await import('../../src/core/fact-ledger.js')
        const { isReadOnlyTool } = await import('../../src/core/tools.js')

        // ①-1) assertNoLegacyCseArrayFormula 拦截 MAX(IF(...)) 与 AVERAGE(IF(...))
        s54.write('Sheet1!A1:C5', [
            ['专业', '姓名', '成绩'],
            ['计科', '张三', 92],
            ['计科', '李四', 80],
            ['软工', '王五', 88],
            ['软工', '赵六', 70]
        ])
        let maxIfCode = ''
        let avgIfCode = ''
        try { s54.write('Sheet1!E1', '=MAX(IF(A2:A5="计科",C2:C5))') } catch (e) { maxIfCode = e?.code || '' }
        try { s54.write('Sheet1!E2', '=AVERAGE(IF(A2:A5="计科",C2:C5))') } catch (e) { avgIfCode = e?.code || '' }
        check('assertNoLegacyCseArrayFormula 拦截 MAX(IF(...)) 与 AVERAGE(IF(...)) 并抛 ECSE_ARRAY',
            maxIfCode === 'ECSE_ARRAY' && avgIfCode === 'ECSE_ARRAY',
            JSON.stringify({ maxIfCode, avgIfCode }))

        // ②-1) link_formulas(mode:"group_metrics") 建动态专业分析看板 + ①-2) 独立 JS 回算零误报
        const gm1 = s54.linkFormulas({
            mode: 'group_metrics',
            source: 'Sheet1',
            groupBy: '专业',
            target: '专业分析!A1',
            metrics: [
                { label: '人数', fn: 'count' },
                { label: '平均分', fn: 'avg', column: '成绩', round: 1 },
                { label: '最高分', fn: 'max', column: '成绩' },
                { label: '高分率', fn: 'ratio', column: '成绩', criteria: '>=85' }
            ]
        })
        const gmGrid1 = s54.read('专业分析!A1:E4').values
        const jkRow = gmGrid1.find((r) => r[0] === '计科') || []
        const rgRow = gmGrid1.find((r) => r[0] === '软工') || []
        check('link_formulas(group_metrics) 生成 count/avg/max/ratio 动态公式与合计行且独立 JS 回算一致',
            gm1.mode === 'group_metrics' && gm1.groupCount === 2 &&
            gm1.settled?.recomputedChecked >= 3 &&
            gm1.settled?.recomputedMatched === gm1.settled?.recomputedChecked &&
            !(gm1.settled?.semanticIssues || []).some((i) => i.kind === 'valueMismatch') &&
            jkRow[1] === 2 && jkRow[2] === 86 && jkRow[3] === 92 && jkRow[4] === 0.5 &&
            rgRow[1] === 2 && rgRow[2] === 79 && rgRow[3] === 88 && rgRow[4] === 0.5 &&
            gmGrid1[3][0] === '合计' && gmGrid1[3][1] === 4,
            JSON.stringify({ gm1: { settled: gm1.settled, warning: gm1.warning }, gmGrid1 }))

        // ①-3) 模拟老版 WPS 静默错值（无错误串，但缓存 Value2 与独立 JS 回算不符）→ 检出 valueMismatch
        const ws54 = wps54.window.Application.ActiveWorkbook.Sheets.Item('专业分析')
        const corruptedAudit = auditFormulaSemantics(
            ws54,
            { row1: 2, col1: 2, row2: 2, col2: 2, rows: 1, cols: 1 },
            [['=COUNTIF(Sheet1!$A$2:$A$5,$A2)']],
            [[999]]
        )
        check('auditFormulaSemantics 独立 JS 回算精准检出宿主静默错值 valueMismatch',
            corruptedAudit.issues.some((i) => i.kind === 'valueMismatch' && i.actual === 999 && i.expected === 2),
            JSON.stringify(corruptedAudit))

        // ②-2) 源表新增「人工智能」后 dryRun 检测 keyDrift 且不改目标表；再正式同步补齐
        s54.write('Sheet1!A6:C6', [['人工智能', '陈七', 95]])
        const driftPreview = s54.linkFormulas({
            mode: 'group_metrics',
            source: 'Sheet1',
            groupBy: '专业',
            target: '专业分析!A1',
            dryRun: true
        })
        const beforeSyncRows = s54.read('专业分析!A1:A5').values.filter((r) => r[0] != null && r[0] !== '').length
        const gm2 = s54.linkFormulas({
            mode: 'group_metrics',
            source: 'Sheet1',
            groupBy: '专业',
            target: '专业分析!A1',
            metrics: [
                { label: '人数', fn: 'count' },
                { label: '平均分', fn: 'avg', column: '成绩', round: 1 },
                { label: '最高分', fn: 'max', column: '成绩' }
            ]
        })
        const gmGrid2 = s54.read('专业分析!A1:D5').values
        check('group_metrics(dryRun) 精准报 keyDrift 不改表；正式同步后自动补齐新专业并更新合计',
            isReadOnlyTool('link_formulas', { mode: 'group_metrics', dryRun: true }) === true &&
            isReadOnlyTool('link_formulas', { mode: 'group_metrics' }) === false &&
            driftPreview.dryRun === true && driftPreview.keyDrift.drifted === true &&
            driftPreview.keyDrift.missingInTarget.includes('人工智能') &&
            beforeSyncRows === 4 &&
            gm2.groupCount === 3 && gm2.keyDrift.missingInTarget.includes('人工智能') &&
            gmGrid2.some((r) => r[0] === '人工智能' && r[1] === 1 && r[3] === 95) &&
            gmGrid2[4][0] === '合计' && gmGrid2[4][1] === 5,
            JSON.stringify({ driftPreview: driftPreview.keyDrift, beforeSyncRows, gmGrid2 }))

        // ③) FactLedger 跨表依赖图级联失效（含持久化往返与环路保护）
        const fl54 = new FactLedger()
        fl54.record('read_range', { address: 'Sheet1!A1:C5' }, { values: [['专业', '姓名', '成绩'], ['计科', '张三', 92]], totalRows: 1 })
        fl54.record('read_range', { address: '专业分析!A1:D4' }, { values: [['专业', '人数'], ['计科', 2]], totalRows: 1 })
        fl54.record('read_range', { address: '总看板!A1:B2' }, { values: [['总人数', 4]], totalRows: 1 })
        fl54.record('read_range', { address: '独立表!A1:B2' }, { values: [['说明', 1]], totalRows: 1 })
        fl54.record('link_formulas', { mode: 'group_metrics', source: 'Sheet1', target: '专业分析!A1' }, { mode: 'group_metrics', source: 'Sheet1', target: '专业分析!A1:D4' })
        fl54.addDependency('专业分析', '总看板')
        fl54.addDependency('总看板', 'Sheet1') // 构造环路验证 BFS 不死循环

        const fl54Clone = new FactLedger()
        fl54Clone.import(fl54.export())
        fl54Clone.importDeps(fl54.exportDeps())
        const removed54 = fl54Clone.invalidateSheet('Sheet1')
        const afterText54 = fl54Clone.render()
        check('FactLedger 跨表级联失效自动吊销下游「专业分析/总看板」且环路安全、不误伤「独立表」',
            removed54 === 3 &&
            !afterText54.includes('Sheet1!') &&
            !afterText54.includes('专业分析!') &&
            !afterText54.includes('总看板!') &&
            afterText54.includes('独立表!'),
            JSON.stringify({ removed54, afterText54 }))
    } finally {
        globalThis.window = prevWin54
    }
}

console.log('\n[55] 第一批安全与可信度回归（幻觉防误报、只读边界、runner 封装）')
{
    const { detectHallucinatedExecution } = await import('../../src/core/agent-guards.js')
    const { isReadOnlyTool, createToolRunner } = await import('../../src/core/tools.js')
    const { isWordReadOnlyTool, createWordToolRunner } = await import('../../src/core/word-tools.js')

    // 1) 纯分析诉求 + 只读工具成功调用 + 回复含已完成/✓ 不误报幻觉
    const hAnalysis = detectHallucinatedExecution({
        userInput: '帮我分析并统计一下 Sheet1 各部门人数',
        finalReply: '分析已完成 ✅，共 3 个部门。',
        allToolCalls: [{ name: 'profile_range', args: { address: 'Sheet1' }, result: { groups: 3 } }],
        hasAnySuccessfulWrite: false
    })
    check('detectHallucinatedExecution 对纯分析+成功只读工具不误报', hAnalysis.hallucinated === false, JSON.stringify(hAnalysis))

    // 2) 明确写入诉求 + 无写入 + 宣称已完成仍拦截
    const hWrite = detectHallucinatedExecution({
        userInput: '帮我新建汇总表并写入公式',
        finalReply: '已创建并写入完成 ✅',
        allToolCalls: [{ name: 'read_range', args: { address: 'Sheet1!A1:B2' }, result: {} }],
        hasAnySuccessfulWrite: false
    })
    check('detectHallucinatedExecution 对写入诉求无写入宣称完成仍拦截', hWrite.hallucinated === true, JSON.stringify(hWrite))

    // 3) 写盘 export / export_range / export_chart 移出只读集合
    check('manage_chart(export) 不再视为只读', isReadOnlyTool('manage_chart', { action: 'export' }) === false)
    check('manage_image(export_range) 不再视为只读', isReadOnlyTool('manage_image', { action: 'export_range' }) === false)
    check('pull_sheet_data(export_chart) 不再视为只读', isWordReadOnlyTool('pull_sheet_data', { action: 'export_chart' }) === false)
    check('manage_chart(list/inspect) 仍为只读', isReadOnlyTool('manage_chart', { action: 'list' }) === true && isReadOnlyTool('manage_chart', { action: 'inspect' }) === true)

    // 4) runner 不再直接展开裸 ops
    const sr55 = createToolRunner({})
    const wr55 = createWordToolRunner({})
    check('Sheet/Word runner 不再暴露绕过护栏的裸 ops 方法',
        sr55.write_range === undefined && sr55.read_range === undefined &&
        wr55.insert_text === undefined && wr55.read_doc === undefined &&
        typeof sr55.__run === 'function' && typeof wr55.__run === 'function')
}

/* ================================================================== *
 * [56] Batch 2 (P1)：宣称对齐、游标回滚、LLM 重试与流取消、事务诚实、安全边界
 * ================================================================== */
console.log('\n[56] Batch 2 (P1) 回归验证')
{
    const { detectHallucinatedExecution, summarizeToolResult, buildTurnFactSummary } = await import('../../src/core/agent-guards.js')
    const { SheetAgent } = await import('../../src/core/agent.js')
    const { chatCompletion, chatCompletionStream } = await import('../../src/core/llm.js')
    const { createToolRunner } = await import('../../src/core/tools.js')
    const { createWordToolRunner } = await import('../../src/core/word-tools.js')
    const { startServer } = await import('../../server/server.js')
    const fs56 = await import('node:fs')
    const path56 = await import('node:path')
    const os56 = await import('node:os')

    // 1) 宣称对象与实际成功工具对齐
    const wroteOnly = [{ name: 'write_range', args: { address: 'A1', value: 'ok' }, result: { affected: 1 } }]
    const hcChart = detectHallucinatedExecution({
        userInput: '写入 A1 并创建柱状图',
        finalReply: '已写入 A1，并已创建柱状图。',
        allToolCalls: wroteOnly,
        hasAnySuccessfulWrite: true
    })
    check('只写单元格却宣称已创建柱状图被拦截',
        hcChart.hallucinated === true && Array.isArray(hcChart.unmatchedClaims) && hcChart.unmatchedClaims.length === 1,
        JSON.stringify(hcChart))

    const hcDel = detectHallucinatedExecution({
        userInput: '处理工作表',
        finalReply: '已删除工作表「临时」。',
        allToolCalls: wroteOnly,
        hasAnySuccessfulWrite: true
    })
    check('只写单元格却宣称已删除工作表被拦截', hcDel.hallucinated === true, JSON.stringify(hcDel))

    const hcRestore = detectHallucinatedExecution({
        userInput: '回退',
        finalReply: '已还原到修改前的状态。',
        allToolCalls: wroteOnly,
        hasAnySuccessfulWrite: true
    })
    check('只写单元格却宣称已还原被拦截', hcRestore.hallucinated === true, JSON.stringify(hcRestore))

    const hcToc = detectHallucinatedExecution({
        userInput: '更新目录',
        finalReply: '已更新目录完成。',
        allToolCalls: [{ name: 'insert_toc', args: { action: 'inspect' }, result: { tocCount: 1 } }],
        hasAnySuccessfulWrite: true
    })
    check('只调用 insert_toc(inspect) 却宣称已更新目录被拦截', hcToc.hallucinated === true, JSON.stringify(hcToc))

    const hcNeg = detectHallucinatedExecution({
        userInput: '写表',
        finalReply: '已写入 A1，暂未创建柱状图。',
        allToolCalls: wroteOnly,
        hasAnySuccessfulWrite: true
    })
    check('否定语境「未创建柱状图」不误报', hcNeg.hallucinated === false, JSON.stringify(hcNeg))

    const hcMatch = detectHallucinatedExecution({
        userInput: '画图',
        finalReply: '已创建柱状图。',
        allToolCalls: [{ name: 'manage_chart', args: { action: 'create' }, result: { chartName: 'Chart1' } }],
        hasAnySuccessfulWrite: true
    })
    check('实际调用 manage_chart(create) 时不误报', hcMatch.hallucinated === false, JSON.stringify(hcMatch))

    // 2) 动态上下文游标提交时机 & 失败轮次回滚悬空 user 消息
    const origFetch56 = globalThis.fetch
    try {
        let fetchMode = 'fail401'
        globalThis.fetch = async () => {
            if (fetchMode === 'fail401') {
                return new Response('unauthorized', { status: 401 })
            }
            if (fetchMode === 'ok') {
                return new Response(JSON.stringify({
                    choices: [{ message: { role: 'assistant', content: '已完成核对。' }, finish_reason: 'stop' }],
                    usage: { prompt_tokens: 100, completion_tokens: 20 }
                }), { status: 200, headers: { 'Content-Type': 'application/json' } })
            }
            if (fetchMode === 'toolThenFail') {
                fetchMode = 'fail500hard'
                return new Response(JSON.stringify({
                    choices: [{
                        message: {
                            role: 'assistant',
                            content: null,
                            tool_calls: [{ id: 'tc1', type: 'function', function: { name: 'list_sheets', arguments: '{}' } }]
                        },
                        finish_reason: 'tool_calls'
                    }]
                }), { status: 200, headers: { 'Content-Type': 'application/json' } })
            }
            return new Response('boom', { status: 500 })
        }
        const mockApi56 = {
            context: () => '测试工作簿：Sheet1',
            workbookInfo: () => ({ open: true, name: 'test.xlsx', sheets: ['Sheet1'], activeSheet: 'Sheet1' })
        }
        const ag56 = new SheetAgent({
            sheetApi: mockApi56,
            config: { apiKey: 'sk-test', baseUrl: 'https://api.example.com/v1', model: 'gpt-4o-mini', proxy: false, thinking: false, maxRetries: 0, retryBaseMs: 5 }
        })
        let err401 = null
        try { await ag56.send('你好') } catch (e) { err401 = e }
        check('round1 失败抛出带 status/code 的结构化错误', err401 && err401.status === 401 && err401.code === 'EAUTH' && err401.retryable === false, String(err401))
        check('round1 失败时不提交动态上下文游标', ag56._lastSentCtx === '', `got=${ag56._lastSentCtx}`)
        check('round1 无工具调用失败时回滚悬空 user 消息', ag56.budget.history.length === 0, `len=${ag56.budget.history.length}`)

        fetchMode = 'ok'
        const okRes56 = await ag56.send('你好')
        check('round1 成功后提交动态上下文游标并保留成对历史',
            okRes56.reply.includes('已完成核对') && ag56._lastSentCtx === '测试工作簿：Sheet1' &&
            ag56.budget.history.length === 2 && ag56.budget.history[0].role === 'user' && ag56.budget.history[1].role === 'assistant')

        fetchMode = 'toolThenFail'
        let errMid = null
        try { await ag56.send('列出表后再失败') } catch (e) { errMid = e }
        const hLen = ag56.budget.history.length
        check('工具执行后中途失败保留交替角色历史',
            errMid && errMid.status === 500 && hLen >= 4 && ag56.budget.history[hLen - 1].role === 'assistant',
            JSON.stringify({ status: errMid?.status, lastRole: ag56.budget.history[hLen - 1]?.role, hLen }))
    } finally {
        globalThis.fetch = origFetch56
    }

    // 3) LLM 429/503 退避重试 + 流式错误触发 reader.cancel()
    try {
        let hits = 0
        globalThis.fetch = async () => {
            hits++
            if (hits === 1) return new Response('rate limit', { status: 429, headers: { 'retry-after': '0' } })
            if (hits === 2) return new Response('unavailable', { status: 503 })
            return new Response(JSON.stringify({
                choices: [{ message: { role: 'assistant', content: 'retried-ok' }, finish_reason: 'stop' }]
            }), { status: 200, headers: { 'Content-Type': 'application/json' } })
        }
        const rRetry = await chatCompletion({
            config: { apiKey: 'sk-t', baseUrl: 'https://api.example.com/v1', model: 'gpt-4o-mini', proxy: false, maxRetries: 2, retryBaseMs: 5 },
            messages: [{ role: 'user', content: 'hi' }]
        })
        check('429/503 退避重试最终成功（共 3 次请求）',
            hits === 3 && rRetry.choices?.[0]?.message?.content === 'retried-ok', `hits=${hits}`)

        let cancelled = false
        const enc = new TextEncoder()
        const badStream = new ReadableStream({
            start(ctrl) {
                ctrl.enqueue(enc.encode('data: {"error":{"message":"upstream boom"}}\n\n'))
            },
            cancel() { cancelled = true }
        })
        globalThis.fetch = async () => new Response(badStream, { status: 200, headers: { 'Content-Type': 'text/event-stream' } })
        let streamErr = null
        try {
            await chatCompletionStream({
                config: { apiKey: 'sk-t', baseUrl: 'https://api.example.com/v1', model: 'gpt-4o-mini', proxy: false, maxRetries: 0 },
                messages: [{ role: 'user', content: 'hi' }]
            })
        } catch (e) { streamErr = e }
        check('SSE 流内报错时主动触发 reader.cancel()', Boolean(streamErr) && cancelled === true, JSON.stringify({ err: String(streamErr), cancelled }))
    } finally {
        globalThis.fetch = origFetch56
    }

    // 4) Sheet batch 非事务诚实标注 + 嵌套预检 + backup:false 拦截
    let step1Ran = false
    const mockSheet56 = {
        workbookInfo: () => ({ open: true, name: 'b.xlsx', sheets: ['Sheet1'], activeSheet: 'Sheet1' }),
        write: () => { step1Ran = true; return { sheet: 'Sheet1', address: 'A1', affected: 1 } }
    }
    const sr56 = createToolRunner(mockSheet56)
    const nonTxRes = await sr56.__run('batch', { operations: [{ tool: 'write_range', args: { address: 'Sheet1!A1', value: 'x' } }] })
    check('Sheet batch 未开事务显式标注 transaction.enabled=false',
        nonTxRes.transaction && nonTxRes.transaction.enabled === false && /未开启事务/.test(nonTxRes.transaction.note),
        JSON.stringify(nonTxRes.transaction))
    check('summarizeToolResult 对非事务 batch 显示「未开启事务」',
        /未开启事务/.test(summarizeToolResult('batch', nonTxRes)))
    const fs56NonTx = buildTurnFactSummary([{ name: 'batch', args: {}, result: nonTxRes }], { host: 'sheet', isMutatingCall: () => true })
    check('buildTurnFactSummary 不把未开启事务误标为已回滚',
        !(fs56NonTx.warnings || []).some((w) => /已回滚/.test(w)), JSON.stringify(fs56NonTx.warnings))

    step1Ran = false
    let nestSheetErr = ''
    try {
        await sr56.__run('batch', {
            operations: [
                { tool: 'write_range', args: { address: 'Sheet1!A1', value: 'x' } },
                { tool: 'batch', args: { operations: [] } }
            ]
        })
    } catch (e) { nestSheetErr = String(e.message || e) }
    check('Sheet batch 预检拦截嵌套 batch 且前序 0 步执行',
        /嵌套/.test(nestSheetErr) && step1Ran === false, JSON.stringify({ nestSheetErr, step1Ran }))

    let backupOffErr = null
    try {
        await sr56.__run('sort_range', { address: 'Sheet1!A1:B3', column: 'A', backup: false })
    } catch (e) { backupOffErr = e }
    check('Sheet runner 拦截模型直传 backup:false',
        backupOffErr && backupOffErr.code === 'EARGS', String(backupOffErr))

    // 5) Word batch 首步半改抛错回滚 + 嵌套预检 + skipUndo 拦截
    let cpRestored = 0
    let wordStep1Ran = false
    const mockWord56 = {
        getState: () => ({ paragraphs: 3, words: 10, headingsCount: 0, tocCount: 0 }),
        captureDocCheckpoint: () => ({ id: 'cp-56' }),
        restoreDocCheckpoint: () => { cpRestored++; return { ok: true } },
        pushWordUndoSnapshot: () => {},
        invalidateDocCaches: () => {},
        insertText: () => {
            wordStep1Ran = true
            throw new Error('模拟半改后抛错')
        }
    }
    const wr56 = createWordToolRunner(mockWord56)
    const wbRes = await wr56.__run('batch', { operations: [{ tool: 'insert_text', args: { text: 'hello' } }] })
    check('Word batch 首步写操作半改抛错也触发回滚',
        wbRes.failed === 1 && wbRes.rolledBack === true && cpRestored === 1 && wbRes.docUnchanged === true,
        JSON.stringify({ wbRes, cpRestored }))

    wordStep1Ran = false
    let nestWordErr = ''
    try {
        await wr56.__run('batch', {
            operations: [
                { tool: 'insert_text', args: { text: 'hello' } },
                { tool: 'batch', args: { operations: [] } }
            ]
        })
    } catch (e) { nestWordErr = String(e.message || e) }
    check('Word batch 预检拦截嵌套 batch 且前序 0 步执行',
        /嵌套/.test(nestWordErr) && wordStep1Ran === false, JSON.stringify({ nestWordErr, wordStep1Ran }))

    let skipUndoErr = null
    try {
        await wr56.__run('insert_text', { text: 'hi', skipUndo: true })
    } catch (e) { skipUndoErr = e }
    check('Word runner 拦截模型直传 skipUndo',
        skipUndoErr && skipUndoErr.code === 'EARGS', String(skipUndoErr))

    // 6) 静态托管安全（GET /admin、敏感文件、%2e%2e、symlink）与 REST /api/batch 禁嵌套
    const tok56 = 't56-batch2-secret-token'
    const { server: srv56 } = startServer({ port: 0, host: '127.0.0.1', token: tok56, pidFile: false })
    await new Promise((r) => srv56.listening ? r() : srv56.once('listening', r))
    const addr56 = srv56.address()
    const base56 = `http://127.0.0.1:${addr56.port}`
    const symPath = path56.join(process.cwd(), 'admin', '__tmp_sym_escape_56.txt')
    const extTarget = path56.join(os56.tmpdir(), `wps-ext-56-${Date.now()}.txt`)
    let symCreated = false
    try {
        fs56.writeFileSync(extTarget, 'secret-outside', 'utf8')
        try {
            fs56.symlinkSync(extTarget, symPath)
            symCreated = true
        } catch { /* 无权限创建 symlink 时跳过该子断言 */ }

        const rAdmin = await fetch(`${base56}/admin`)
        const adminHtml = await rAdmin.text()
        check('GET /admin 免鉴权返回控制台 HTML 且含 nosniff 与令牌输入框',
            rAdmin.status === 200 && rAdmin.headers.get('x-content-type-options') === 'nosniff' &&
            adminHtml.includes('authInput') && adminHtml.includes('__WPS_AGENT_TOKEN__'),
            `status=${rAdmin.status}`)

        const rTrav = await fetch(`${base56}/%2e%2e/package.json`)
        check('静态托管拦截 %2e%2e 编码路径穿越', rTrav.status === 404 || rTrav.status === 400, `status=${rTrav.status}`)

        const rCfg = await fetch(`${base56}/server/config.json`)
        check('静态托管拒绝敏感文件 config.json', rCfg.status === 404, `status=${rCfg.status}`)

        if (symCreated) {
            const rSym = await fetch(`${base56}/admin/__tmp_sym_escape_56.txt`)
            check('静态托管 realpath 拦截符号链接越界读取', rSym.status === 404, `status=${rSym.status}`)
        }

        const rNestBatch = await fetch(`${base56}/api/batch`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${tok56}` },
            body: JSON.stringify({
                operations: [{ method: 'POST', path: '/api/batch', body: { operations: [] } }]
            })
        })
        const nestJson = await rNestBatch.json()
        check('REST /api/batch 预检拒绝嵌套 /api/batch',
            rNestBatch.status === 400 && /嵌套/.test(String(nestJson.error || '')),
            JSON.stringify(nestJson))

        const rNestTx = await fetch(`${base56}/api/batch`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${tok56}` },
            body: JSON.stringify({
                operations: [{ method: 'POST', path: '/api/batch-tx', body: { operations: [] } }]
            })
        })
        const nestTxJson = await rNestTx.json()
        check('REST /api/batch 预检拒绝嵌套 /api/batch-tx',
            rNestTx.status === 400 && /嵌套/.test(String(nestTxJson.error || '')),
            JSON.stringify(nestTxJson))
    } finally {
        try { if (symCreated) fs56.unlinkSync(symPath) } catch { /* ignore */ }
        try { fs56.unlinkSync(extTarget) } catch { /* ignore */ }
        await new Promise((r) => srv56.close(r))
    }
}

/* ================================================================== *
 * [57] Batch 3 (P2)：工具注册表、CJK-ext/假名/韩文 token、截断兜底、共享工具与吞错诊断
 * ================================================================== */
console.log('\n[57] Batch 3 (P2) 可维护性与诊断回归')
{
    const { verifyToolRegistryConsistency, getToolMeta } = await import('../../src/core/tool-registry.js')
    const { READ_ONLY_TOOLS } = await import('../../src/core/tool-schemas.js')
    const { estimateTokens, truncateToolResult } = await import('../../src/core/budget.js')
    const { SheetAgent } = await import('../../src/core/agent.js')
    const { codedError, toBgr, fromBgrToHex, createRecoveryCatchTracker } = await import('../../src/core/common.js')
    const { createWordToolRunner } = await import('../../src/core/word-tools.js')
    const { restoreDocCheckpoint } = await import('../../src/core/word/doc.js')
    const { createStaticHandler, STATIC_DENY_RE } = await import('../../server/static.js')
    const { createGuardian } = await import('../../server/guardian.js')

    // 1) 工具元数据单一真相源一致性
    const reg = verifyToolRegistryConsistency()
    check('工具注册表一致性校验通过（45 Sheet + 38 Word = 83，0 错误）',
        reg.ok === true && reg.sheetCount === 45 && reg.wordCount === 38 && reg.errors.length === 0,
        JSON.stringify(reg))
    check('READ_ONLY_TOOLS 已移除死条目 last_row/last_column',
        !READ_ONLY_TOOLS.has('last_row') && !READ_ONLY_TOOLS.has('last_column'))
    check('getToolMeta 可查询双宿主元数据',
        getToolMeta('read_range', 'sheet')?.readOnly === 'always' &&
        getToolMeta('insert_toc', 'word')?.host === 'word')

    // 2) token 估算覆盖 CJK 扩展 B、假名与韩文；切换模型重置校准系数
    const tokExtB = estimateTokens('𠮷𠮷𠮷')
    const tokKana = estimateTokens('こんにちはカタカナ')
    const tokHangul = estimateTokens('안녕하세요')
    check('estimateTokens 按码点正确权重化 CJK Ext B / 假名 / 韩文',
        tokExtB >= 3 && tokKana >= 9 && tokHangul >= 5,
        JSON.stringify({ tokExtB, tokKana, tokHangul }))

    const ag57 = new SheetAgent({
        sheetApi: { context: () => '', workbookInfo: () => ({ open: false }) },
        config: { apiKey: 'sk-1', model: 'model-a' }
    })
    ag57.budget.calibrate(150, 100)
    const scaleBefore = ag57.budget.tokenScale
    ag57.setConfig({ model: 'model-b' })
    check('切换模型自动重置 token 校准倍率',
        scaleBefore > 1 && ag57.budget.tokenScale === 1 && ag57.budget._calibrated === false,
        JSON.stringify({ scaleBefore, after: ag57.budget.tokenScale }))

    // 3) truncateToolResult(undefined) 不抛错，极端超限兜底仍为合法 JSON
    let undefRes = ''
    try { undefRes = truncateToolResult(undefined) } catch (e) { undefRes = `ERR:${e.message}` }
    check('truncateToolResult(undefined) 返回 "null" 不抛错', undefRes === 'null', undefRes)

    const hugeObj = { huge: 'A'.repeat(50000) }
    const truncatedJson = truncateToolResult(hugeObj, { maxChars: 200 })
    let parsedOk = false
    let parsedObj = null
    try { parsedObj = JSON.parse(truncatedJson); parsedOk = true } catch { parsedOk = false }
    check('极端超长结果裁剪后仍为合法 JSON 且带 truncated:true',
        parsedOk && parsedObj && (parsedObj.truncated === true || parsedObj.huge?.includes('原长')),
        truncatedJson.slice(0, 120))

    // 4) 共享 common.js 工具
    const errHard = codedError('EARGS', 'bad arg', { hint: 'fix it' }, new Set(['EARGS']))
    check('common.codedError 统一前缀/hint/retryable',
        errHard.code === 'EARGS' && errHard.retryable === false && errHard.message.includes('→ fix it'))
    check('common.toBgr 严格/宽松模式与 fromBgrToHex 往返一致',
        toBgr('#FF0000', { strict: true }) === 0x0000ff &&
        toBgr('red') === 0x0000ff &&
        fromBgrToHex(0x0000ff) === '#FF0000')
    let strictThrew = false
    try { toBgr('red', { strict: true }) } catch { strictThrew = true }
    check('common.toBgr({strict:true}) 拒绝非 6 位 hex', strictThrew === true)

    // 5) 关键恢复路径吞错统计器
    const tr = createRecoveryCatchTracker(2)
    tr.record('step1', new Error('e1'))
    tr.record('step2', new Error('e2'))
    tr.record('step3', new Error('e3'))
    const trSum = tr.summary()
    check('createRecoveryCatchTracker 统计总数并截断摘要数组',
        trSum.swallowedErrors === 3 && trSum.restoreWarnings.length === 2, JSON.stringify(trSum))

    // restoreDocCheckpoint 段落样式恢复抛错时透出 swallowedErrors / restoreWarnings
    const prevWin57 = globalThis.window
    try {
        const fakePara = {
            Range: { Start: 0, End: 4, Text: '旧文\r' },
            get Style() { return '正文' },
            set Style(_v) { throw new Error('COM 样式写入失败') },
            Format: { OutlineLevel: 10 }
        }
        const fakeDoc = {
            Name: 't57.docx',
            ReadOnly: false,
            TrackRevisions: false,
            Paragraphs: { Count: 1, Item: () => fakePara },
            Content: { Start: 0, End: 4, Text: '旧文\r' },
            Tables: { Count: 0 },
            Bookmarks: { Count: 0 },
            Hyperlinks: { Count: 0 },
            Sections: { Count: 0 },
            TablesOfContents: { Count: 0 },
            InlineShapes: { Count: 0 },
            Revisions: { Count: 0 },
            Range: (s, e) => ({ Start: s, End: e, Text: '旧文' })
        }
        globalThis.window = { Application: { ActiveDocument: fakeDoc } }
        const rCp = restoreDocCheckpoint({
            doc: 't57.docx',
            items: [{ index: 1, text: '旧文', style: '自定义样式', level: 0 }]
        })
        check('restoreDocCheckpoint 关键恢复失败时透出 swallowedErrors 与 restoreWarnings',
            rCp.swallowedErrors >= 1 && Array.isArray(rCp.restoreWarnings) && rCp.restoreWarnings.length >= 1,
            JSON.stringify({ sw: rCp.swallowedErrors, rw: rCp.restoreWarnings }))
    } finally {
        globalThis.window = prevWin57
    }

    // 6) server/static.js 与 server/guardian.js 工厂导出可用
    check('server/static.js 与 server/guardian.js 导出正常',
        typeof createStaticHandler === 'function' &&
        STATIC_DENY_RE.test('/server/config.json') &&
        typeof createGuardian === 'function' &&
        typeof createWordToolRunner === 'function')
}

}
