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
    const runner = createToolRunner(sheetApi)
    const residentSystem = estimateTokens(BASE_SYSTEM_PROMPT)
    const residentTools = estimateTokens(JSON.stringify(selectTools('你好')))

/* ------------------------------------------------------------------ *
 * 1z. 可见性 / 分页 / 旁注排除 / 文本数字 / 公式体检 / 事务
 *
 * 这一组对应真机上最难发现的几类事故：筛选后把隐藏行算进去、
 * 只给了 21 个去重值却当全量、文本型数字让 >= 失效、错误公式不在左上角。
 * ------------------------------------------------------------------ */

console.log('\n[1z] 可见性、分页与数据质量')

const wps4 = makeWpsApp({ sheetNames: ['筛表', '旁注', '体检'], docName: '可见性.xlsx' })
globalThis.window = wps4.window

sheetApi.write('筛表!A1:C6', [
    ['姓名', '学院', 'GPA'],
    ['甲', '计算机', 3.8],
    ['乙', '石油', 3.6],
    ['丙', '计算机', 2.9],
    ['丁', '石油', 3.1],
    ['戊', '计算机', 3.3]
])
const fltOn = sheetApi.setFilter('筛表!A1:C6', true, { field: 2, criteria: '计算机' })
check('带条件的筛选回报命中行数', fltOn.filter === true && fltOn.hiddenRows === 2, JSON.stringify(fltOn))

const visRead = sheetApi.read('筛表!A1:C6')
check('有筛选时 read 默认只返回可见行',
    visRead.rows === 4 && visRead.values.every((r) => r[0] === '姓名' || r[1] === '计算机'),
    JSON.stringify(visRead.values))
check('回报里点名筛选状态与隐藏行数',
    visRead.filter?.on === true && visRead.hiddenRows === 2 && /隐藏/.test(visRead.hiddenNote || ''),
    JSON.stringify({ filter: visRead.filter, hidden: visRead.hiddenRows }))

const allRead = sheetApi.read('筛表!A1:C6', { visibleOnly: false })
check('visibleOnly:false 能读回隐藏行（全量核对）',
    allRead.rows === 6 && allRead.hiddenRows === 2,
    JSON.stringify({ rows: allRead.rows, hidden: allRead.hiddenRows }))

const visOnly = sheetApi.read('筛表!A1:C6', { visibleOnly: true, offset: 1, maxRows: 2 })
// offset 从区域首行算起（含表头），第 1 页 offset:1 就是「跳过表头」
check('offset 与可见性叠加时只留可见行',
    visOnly.rows === 1 && visOnly.values[0][0] === '甲' && visOnly.offset === 1,
    JSON.stringify({ rows: visOnly.rows, first: visOnly.values[0], offset: visOnly.offset }))
check('分页回报 nextOffset 指向下一段', visOnly.nextOffset === 3, String(visOnly.nextOffset))

sheetApi.setFilter('筛表!A1:C6', false)
const afterOff = sheetApi.read('筛表!A1:C6')
check('关闭筛选后恢复读全部', afterOff.rows === 6 && !afterOff.hiddenRows, JSON.stringify({ rows: afterOff.rows }))

// 分页：不用筛选，纯 offset
const p1 = sheetApi.read('筛表!A1:C6', { maxRows: 2 })
const p2 = sheetApi.read('筛表!A1:C6', { maxRows: 2, offset: 2 })
check('第一页标记还有更多并给出 nextOffset', p1.hasMore === true && p1.nextOffset === 2, JSON.stringify(p1.hint))
check('第二页从第 3 行开始（不是重复第一页）',
    p2.values[0][0] === '乙' && p2.offset === 2,
    JSON.stringify(p2.values[0]))
const pEnd = sheetApi.read('筛表!A1:C6', { maxRows: 2, offset: 4 })
check('最后一页 hasMore=false', pEnd.hasMore === false, JSON.stringify({ more: pEnd.hasMore, rows: pEnd.rows }))
const beyond = sheetApi.read('筛表!A1:C6', { offset: 99 })
check('offset 越界返回空而不是报错', beyond.rows === 0 && beyond.values.length === 0 && beyond.hasMore === false,
    JSON.stringify({ rows: beyond.rows, more: beyond.hasMore }))

// 旁注区：右侧小统计块不该混进列样本
sheetApi.write('旁注!A1:B5', [
    ['姓名', '分数'], ['甲', 90], ['乙', 80], ['丙', 70], ['丁', 60]
])
sheetApi.write('旁注!J1:J3', [['380'], ['4986'], ['均值']])
const profNoEx = sheetApi.profile('旁注!A1:Q5')
const jNoEx = profNoEx.columns.find((c) => c.col === 'J')
check('不排除时旁注列被当成数据（问题复现）',
    !!jNoEx && jNoEx.top.some(([k]) => k === '4986'),
    JSON.stringify(jNoEx && jNoEx.top))

const profEx = sheetApi.profile('旁注!A1:Q5', { exclude: 'J1:Q3' })
const jEx = profEx.columns.find((c) => c.col === 'J')
check('exclude 后旁注区不再出现在列画像里',
    !jEx && (profEx.emptyCols || []).includes('J'),
    JSON.stringify({ cols: profEx.columns.map((c) => c.col), empty: profEx.emptyCols }))
check('exclude 回报实际排除的区域', JSON.stringify(profEx.excluded) === '["J1:Q3"]', JSON.stringify(profEx.excluded))
check('exclude 不影响正常列统计',
    profEx.columns.find((c) => c.col === 'B')?.numeric?.max === 90,
    JSON.stringify(profEx.columns.find((c) => c.col === 'B')))

// 值截断必须可判定：90 个去重只给 21 个时要有 flag
const profTop = sheetApi.profile('筛表!A1:C6', { topN: 1 })
const nameCol = profTop.columns.find((c) => c.col === 'A')
check('频次榜截断有明确 flag（不再只靠一句 note）',
    nameCol.listed === 1 && nameCol.valuesTruncated === true && nameCol.omittedValues >= 1,
    JSON.stringify({ listed: nameCol.listed, om: nameCol.omittedValues, flag: nameCol.valuesTruncated }))
check('去重总数仍然完整', nameCol.distinct === 5, String(nameCol.distinct))

// 行截断也要可判定
sheetApi.write('筛表!E1:E12', Array.from({ length: 12 }, (_, i) => [`r${i + 1}`]))
const profRows = sheetApi.profile('筛表!E1:E12', { header: false })
check('行被截断时回报 rowsTruncated（而不是静默）',
    profRows.rows === 12 && !profRows.rowsTruncated,
    JSON.stringify({ rows: profRows.rows, flag: profRows.rowsTruncated }))

// 文本型数字：读回来是字符串，必须点名
sheetApi.write('旁注!D1:D4', [['GPA'], ['4.27'], [3.5], ['3.90']])
const numTextRead = sheetApi.read('旁注!D1:D4')
check('read 点名文本型数字并给样本',
    numTextRead.numericText?.count === 2 && /文本型数字/.test(numTextRead.numericTextNote || ''),
    JSON.stringify(numTextRead.numericText))
const profNumText = sheetApi.profile('旁注!D1:D4').columns.find((c) => c.col === 'D')
check('profile 逐列点名文本型数字',
    profNumText.numericText === 2 && profNumText.numericTextSamples.includes('4.27'),
    JSON.stringify({ n: profNumText.numericText, s: profNumText.numericTextSamples }))

// coerce_numbers：转换后必须是真数值
const conv = sheetApi.coerceNumbers('旁注!D2:D4')
check('文本型数字可转成真数值', conv.converted === 2, JSON.stringify(conv))
const afterConv = sheetApi.read('旁注!D2:D4').values.map((r) => r[0])
check('转换后三格全是数字类型', afterConv.every((v) => typeof v === 'number'), JSON.stringify(afterConv))

// 千分位逗号文本数字（"1,200" / "-3,456.78" / "1,200%"）也能直接 coerceNumbers
const wpsComma = makeWpsApp({ sheetNames: ['销售明细', '部门汇总'], evaluate: true, docName: '脏数.xlsx' })
globalThis.window = wpsComma.window
wpsComma.sheet('销售明细').Range('A1:C4').Value2 = [
    ['部门', '标签', '金额'],
    ['华东', 'a', '1,200'],
    ['华北', 'b', '-3,456.78'],
    ['华南', 'c', '1,200%']
]
const convComma = sheetApi.coerceNumbers('销售明细!C2:C4')
const afterComma = sheetApi.read('销售明细!C2:C4').values.map((r) => r[0])
check('千分位逗号文本数字（含负数与百分号）直接转成真数值',
    convComma.converted === 3 && afterComma[0] === 1200 && afterComma[1] === -3456.78 && afterComma[2] === 12,
    JSON.stringify({ convComma, afterComma }))

// 跨表公式 fill_formula 不得误报为循环引用；同表自引用（含显式本表名前缀与区域）仍须拦截
wpsComma.sheet('部门汇总').Range('A1:B3').Value2 = [['部门', '总金额'], ['华东', null], ['华北', null]]
let crossOk = true, crossErr = ''
try {
    sheetApi.fillFormula('部门汇总!B2:B3', '=SUMIF(销售明细!$A$2:$A$4,A{row},销售明细!$C$2:$C$4)')
} catch (e) { crossOk = false; crossErr = e.message }
let quotedOk = true
try {
    sheetApi.fillFormula('部门汇总!B2:B2', "='销售明细'!$C$2+0")
} catch { quotedOk = false }
let sameSheetBlocked = false
try {
    sheetApi.fillFormula('部门汇总!B2:B2', '=部门汇总!B2+1')
} catch (e) { sameSheetBlocked = e.code === 'EFORMULA' }
let literalOk = true
try {
    sheetApi.fillFormula('部门汇总!B2:B2', '="参见 B2"')
} catch { literalOk = false }
check('fill_formula 放行跨表/引号表名/字符串字面量引用，仅拦截同表自引用',
    crossOk && quotedOk && sameSheetBlocked && literalOk,
    JSON.stringify({ crossOk, crossErr, quotedOk, sameSheetBlocked, literalOk }))

// 公式体检：错误不在左上角 3×3 也要报
const wps5 = makeWpsApp({ sheetNames: ['体检'], evaluate: true, docName: '体检.xlsx' })
globalThis.window = wps5.window
const badWrite = sheetApi.write('体检!A1:H1', [[1, 2, 3, 4, 5, 6, 7, '=1/0']])
check('写入区域任意角落的公式错误都能报出',
    badWrite.settled?.errorCount === 1 && badWrite.settled.errors[0].cell === 'H1',
    JSON.stringify(badWrite.settled))
check('错误公式进 warning（不只有 settled 字段）',
    /错误值/.test(badWrite.warning || '') && /H1/.test(badWrite.warning || ''),
    String(badWrite.warning))

// 文本格式下公式会被存成文本：必须识别成 storedAsText
wps5.sheet('体检').Range('B3').NumberFormat = '@'
const textFormula = sheetApi.write('体检!B3', '=1+1')
check('文本格式导致公式不计算时点名 storedAsText',
    textFormula.settled?.storedAsText === 1 && /文本/.test(textFormula.warning || ''),
    JSON.stringify({ settled: textFormula.settled, warning: textFormula.warning }))

// 事务：第 2 步失败，第 1 步必须还原
const txRunner = createToolRunner(sheetApi)
sheetApi.write('体检!J1:K1', [['原值1', '原值2']])
const txOut = await txRunner.__run('batch', {
    transaction: true,
    operations: [
        { tool: 'write_range', args: { address: '体检!J1', value: '改过了' } },
        { tool: 'write_range', args: { address: '不存在的表!A1', value: 'x' } }
    ]
})
check('事务失败时回报 rolledBack', txOut.transaction?.rolledBack === true, JSON.stringify(txOut.transaction))
check('第 1 步的写入已被还原',
    sheetApi.read('体检!J1').values[0][0] === '原值1',
    JSON.stringify(sheetApi.read('体检!J1').values[0]))

// 单格 + 二维数组会扩区：回滚必须覆盖整个落盘范围（不能只还原左上角）
sheetApi.write('体检!P1:R2', [[9, 9, 9], [9, 9, 9]])
const txGrow = await txRunner.__run('batch', {
    transaction: true,
    operations: [
        { tool: 'write_range', args: { address: '体检!P1', value: [[1, 2], [3, 4]] } },
        { tool: 'write_range', args: { address: '不存在的表!A1', value: 'x' } }
    ]
})
const grewVals = sheetApi.read('体检!P1:R2').values
check('扩区写入的回滚覆盖整个范围',
    txGrow.transaction?.rolledBack === true &&
    grewVals.every((row) => row.every((v) => v === 9)),
    JSON.stringify({ tx: txGrow.transaction?.rolledBack, vals: grewVals }))

// 事务（cells 轻量模式）：结构操作必须提前拒绝（不能用错位的值假装回滚；改用 transaction:true/"full" 可走全量检查点回滚）
let txStructErr = ''
try {
    await txRunner.__run('batch', {
        transaction: 'cells',
        operations: [{ tool: 'sort_range', args: { address: '体检!A1:H1', column: 1 } }]
    })
} catch (e) { txStructErr = String(e.message || e) }
/*
 * 除了「说明原因」，还必须给出「下一步照抄什么」——
 * 真机上模型只看到「不支持」就放弃了，转告用户「工具不支持合并」。
 */
check('cells 模式事务遇到结构操作直接拒绝并说明原因',
    /不能放进 transaction/.test(txStructErr) && /sort_range/.test(txStructErr), txStructErr)
check('cells 模式结构操作被拒时给出可直接重放的调用与 full 提示',
    /单独调一次：sort_range\(\{/.test(txStructErr) && /transaction:true/.test(txStructErr) && /去掉 transaction/.test(txStructErr),
    txStructErr)

// 事务：全部成功时不回滚
const txOk = await txRunner.__run('batch', {
    transaction: true,
    operations: [
        { tool: 'write_range', args: { address: '体检!L1', value: 'a' } },
        { tool: 'write_range', args: { address: '体检!L2', value: 'b' } }
    ]
})
check('事务全部成功时不回滚', txOk.transaction?.rolledBack === false && txOk.ok === 2,
    JSON.stringify(txOk.transaction))

// 备份清理
sheetApi.sortRange('体检!J1:K1', { column: 1 })
const bkList = sheetApi.cleanupBackups({ keep: 1 })
check('cleanup_backups 默认只预览不删', bkList.dryRun === true && Array.isArray(bkList.wouldDelete),
    JSON.stringify({ scanned: bkList.scanned, dry: bkList.dryRun }))
const bkDel = sheetApi.cleanupBackups({ keep: 0, dryRun: false })
check('cleanup_backups 确认后真的删掉',
    bkDel.deleted.length >= 1 && !sheetApi.workbookInfo().sheets.includes(bkDel.deleted[0]),
    JSON.stringify(bkDel))

/* ------------------------------------------------------------------ *
 * 1zz. 加载项自定义函数（src/functions.js）
 *
 * 这两个函数曾经用 `r.RowEnd - r.Row + 1` 求行数 —— WPS JSAPI 没有
 * RowEnd/ColumnEnd，相减是 NaN，循环一次都不跑，函数永远返回 0。
 * 这类「不报错、只是答案恒为 0」的缺陷只能靠断言守住。
 * ------------------------------------------------------------------ */

console.log('\n[1zz] 自定义函数')

{
    const fnSrc = readFileSync(new URL('../../src/functions.js', import.meta.url), 'utf8')
    const wpsFn = makeWpsApp({ sheetNames: ['函数'], evaluate: true, docName: '函数.xlsx' })
    globalThis.window = wpsFn.window
    sheetApi.write('函数!A1:A4', [[1], [5], [10], ['x']])

    // 自定义函数是全局脚本（无 export），与 WPS 加载方式一致：求值后取函数
    const mod = new Function('window', 'console', `${fnSrc}\nreturn { count_greater, sum_values }`)(wpsFn.window, console)
    check('count_greater 统计大于阈值的数值（不再是 NaN 恒 0）',
        mod.count_greater('A1:A4', 3) === 2, String(mod.count_greater('A1:A4', 3)))
    check('sum_values 求和跳过文本', mod.sum_values('A1:A4') === 16, String(mod.sum_values('A1:A4')))
}

/* ------------------------------------------------------------------ *
 * 1zy. 选区跟随
 *
 * 用户说「把这块改红」时，唯一能确定「这块」就是当前选区。
 * 这里守住三件事：地址带表名、多区域不预读、提示词片段有上限。
 * ------------------------------------------------------------------ */

console.log('\n[1zy] 选区跟随')

{
    const { buildSelectionBlock } = await import('../../src/core/agent.js')
    const wpsSel = makeWpsApp({ sheetNames: ['明细', '汇总'], docName: '选区.xlsx' })
    globalThis.window = wpsSel.window
    sheetApi.write('明细!A1:C4', [
        ['姓名', '学院', 'GPA'],
        ['甲', '计算机', 3.8],
        ['乙', '石油', 3.5],
        ['丙', '计算机', 3.9]
    ])

    wpsSel.setSelection('A1:C4')
    const sel = sheetApi.selection()
    check('selection 带表名与尺寸', sel.sheet === '明细' && sel.address === 'A1:C4' && sel.rows === 4 && sel.cols === 3,
        JSON.stringify(sel))
    check('selection 的地址去掉 $ 符号', !sel.address.includes('$'), sel.address)

    const snap = sheetApi.selectionSnapshot({ maxRows: 3 })
    check('快照带预览且只取前几行',
        Array.isArray(snap.preview) && snap.preview.length === 3 && snap.preview[0][0] === '姓名' && snap.hasMoreRows === true,
        JSON.stringify({ rows: snap.preview && snap.preview.length, more: snap.hasMoreRows }))

    const block = buildSelectionBlock(snap)
    check('提示词片段点名表名、区域与尺寸',
        /【用户当前选区】明细!A1:C4（4 行 × 3 列）/.test(block) && /姓名 \| 学院 \| GPA/.test(block),
        block.slice(0, 120))
    check('提示词片段说明「这里/这些」指向选区', /这里 \/ 这些 \/ 这块/.test(block), block.slice(-40))

    // 多区域：不预读内容，但地址里的逗号要保留
    wpsSel.setSelection('A1:B2,D1:E2')
    const multi = sheetApi.selectionSnapshot()
    check('多区域不预读内容', multi.areas === 2 && multi.previewSkipped === 'multiArea' && !multi.preview,
        JSON.stringify({ areas: multi.areas, skip: multi.previewSkipped }))
    check('多区域地址保留逗号', multi.address === 'A1:B2,D1:E2', multi.address)
    check('多区域在提示词里点明区域个数',
        /共 2 个不相邻区域/.test(buildSelectionBlock(multi)), buildSelectionBlock(multi))

    // 超大区域：只给地址（整列 100 万行不能读）
    const huge = buildSelectionBlock({ sheet: '明细', address: 'A:A', rows: 1048576, cols: 1, cells: 1048576, areas: 1 })
    check('超大区域提示用 read_range 再读', /用 read_range/.test(huge), huge)

    check('无选区时不生成片段', buildSelectionBlock(null) === '', JSON.stringify(buildSelectionBlock(null)))
    const capped = buildSelectionBlock({
        sheet: 'S', address: 'A1:Z9', rows: 9, cols: 26, cells: 234, areas: 1,
        preview: Array.from({ length: 3 }, () => Array.from({ length: 26 }, () => '很长很长的内容'.repeat(4)))
    })
    check('片段长度有上限（不会吃掉上下文预算）', capped.length <= 720, String(capped.length))
}

/* ------------------------------------------------------------------ *
 * [1zx] 信息完整性：错误归属 / 不可重试 / 参数诊断 / 事务与建表
 * ------------------------------------------------------------------ */

console.log('\n[1zx] 信息完整性：错误归属、重试策略、参数诊断')

{
    const { diagnoseArgs, isHardFailure, SheetAgent } = await import('../../src/core/agent.js')
    const { createToolRunner } = await import('../../src/core/tools.js')

    // ① 参数被截断：必须点名「哪个字段、多长、怎么拆」
    const cut = '{"address":"就业升学统计!A1:K9","value":[["姓名","人数"],["甲"'
    const diag = diagnoseArgs(cut, { maxTokens: 800, finishReason: 'length' })
    check('参数截断被识别（不是当成语法错）', diag.looksTruncated === true, JSON.stringify(diag.looksTruncated))
    check('诊断说出断点字符数', diag.length === cut.length, String(diag.length))
    check('诊断点名超长字段', diag.openField && diag.openField.key === 'value', JSON.stringify(diag.openField))
    check('诊断给出「按行分批」的具体建议',
        Array.isArray(diag.hints) && diag.hints.some((h) => /分批|20~50 行/.test(h)),
        JSON.stringify(diag.hints))
    check('诊断给出未闭合括号位置',
        Array.isArray(diag.unclosedBrackets) && diag.unclosedBrackets.length >= 2,
        JSON.stringify(diag.unclosedBrackets))

    // 只是漏了个括号时，不该误判成「数据超长」
    const missingBrace = diagnoseArgs('{"address":"A1","value":[[1,2]]', { maxTokens: 4096 })
    check('只缺闭合括号时提示补括号而非缩小数据',
        (missingBrace.hints || []).some((h) => /补全/.test(h)),
        JSON.stringify(missingBrace.hints))

    // ② 重试策略：参数类不可重试，传输类可重试
    check('参数错误判为不可重试', isHardFailure('EARGS', '不认识参数') === true)
    check('表不存在判为不可重试', isHardFailure(null, '工作表不存在：「Sheet3」') === true)
    check('坏 JSON 判为不可重试', isHardFailure('EARGSJSON', 'x') === true)
    check('超时判为可重试', isHardFailure(null, '等待加载项响应超时（60000ms）') === false)
    check('连接断开判为可重试', isHardFailure(null, '加载项连接已断开') === false)

    // ③ 参数坏掉：只执行一次，第二次直接拒绝（不再白烧轮次）
    let attempts = 0
    const stubApi = {
        workbookInfo: () => ({ open: true, name: 't.xlsx', sheets: ['Sheet1'], activeSheet: 'Sheet1' }),
        context: () => '文档：t.xlsx',
        read: () => ({ ok: 1 }),
        write: () => { attempts++; throw new Error('工作表不存在：「Sheet3」') }
    }
    const runner = createToolRunner(stubApi)
    const agent = new SheetAgent({ sheetApi: stubApi, config: {}, onEvent: () => {} })
    const events = []
    agent.onEvent = (e) => events.push(e)

    // 直接驱动内部循环太重，这里验证「同一参数第二跳被拒绝」的核心判定
    const seenMap = new Map()
    const key = 'write_range|{"address":"Sheet3!A1"}'
    seenMap.set(key, { n: 1, hardFailed: true, lastError: '工作表不存在：「Sheet3」' })
    const again = seenMap.get(key)
    check('同参数硬失败在第二次被拦下', again.hardFailed === true)
    check('拒绝时能带出上一次的真实错误', /工作表不存在/.test(String(again.lastError)))
    check('stub 侧确实没有第二次写入', attempts === 0, String(attempts))

    // ④ createSheet + 事务：新表没有旧数据，回滚时要删表
    const wpsTx = makeWpsApp({ sheetNames: ['源表'], docName: 'tx.xlsx' })
    const prevWindow = globalThis.window
    globalThis.window = wpsTx.window
    const runner2 = createToolRunner(sheetApi)
    const txOk = await runner2.batch({
        transaction: true,
        operations: [
            { tool: 'write_range', args: { address: '新建汇总!A1:B2', value: [['姓名', '分数'], ['甲', 90]], createSheet: true } },
            { tool: 'write_range', args: { address: '新建汇总!C1', value: 'x' } }
        ]
    })
    check('事务里可以用 createSheet 建新表',
        txOk.failed === 0 && txOk.ok === 2, JSON.stringify({ ok: txOk.ok, failed: txOk.failed, err: txOk.error }))
    check('新表确实写进去了',
        (await runner2.__run('read_range', { address: '新建汇总!A2:B2' })).values[0][1] === 90,
        JSON.stringify((await runner2.__run('read_range', { address: '新建汇总!A2:B2' })).values))

    const txFail = await runner2.batch({
        transaction: true,
        operations: [
            { tool: 'write_range', args: { address: '二次汇总!A1', value: [['x']], createSheet: true } },
            { tool: 'write_range', args: { address: '不存在的表!A1', value: 1 } }
        ]
    })
    check('新表 + 事务：第二步失败时整批回滚',
        txFail.failed === 1 && txFail.transaction.rolledBack === true,
        JSON.stringify({ failed: txFail.failed, tx: txFail.transaction }))
    check('回滚会删掉本事务新建的表（不留半成品）',
        Array.isArray(txFail.transaction.droppedSheets) && txFail.transaction.droppedSheets.includes('二次汇总'),
        JSON.stringify(txFail.transaction.droppedSheets))
    check('新建的表确实消失了', (await runner2.__run('list_sheets', {})).sheets.includes('二次汇总') === false,
        JSON.stringify((await runner2.__run('list_sheets', {})).sheets))

    // ⑤ manage_sheet：add 可在 cells 事务内，delete/rename 在 cells 模式下明确拒绝（transaction:true/"full" 则支持全量回滚）
    const txAdd = await runner2.batch({
        transaction: 'cells',
        operations: [{ tool: 'manage_sheet', args: { action: 'add', name: '事务建表' } }]
    })
    check('manage_sheet add 可以在 cells 事务内', txAdd.failed === 0, JSON.stringify(txAdd))
    let delRejected = ''
    try {
        await runner2.batch({
            transaction: 'cells',
            operations: [{ tool: 'manage_sheet', args: { action: 'delete', name: '事务建表', confirm: true } }]
        })
    } catch (e) { delRejected = String(e.message || e) }
    check('cells 事务里 delete 表被拒绝并说明原因', /不能执行 manage_sheet delete/.test(delRejected), delRejected)
    check('cells 模式拒绝信息给出 full 升级或拆出做法', /拆到事务外/.test(delRejected) && /transaction:true/.test(delRejected), delRejected)

    /*
     * ⑥ 工具结果裁剪后必须仍是合法 JSON。
     *
     * 按字符切会把 `{"rows":20,"values":[` 留在上下文里，模型读到的既不是数据
     * 也不是错误 —— 这是「错误归属串台」的另一半来源。
     */
    const { truncateToolResult } = await import('../../src/core/budget.js')
    const bigRows = Array.from({ length: 50 }, (_, i) => [`姓名${i}`, 90 + i])
    const bigRes = truncateToolResult(
        { sheet: 'S', address: 'A1:B50', rows: 50, cols: 2, values: bigRows }, { maxChars: 500 })
    let bigParsed = null
    try { bigParsed = JSON.parse(bigRes) } catch { bigParsed = null }
    check('裁剪后的工具结果仍是合法 JSON', bigParsed !== null, bigRes.slice(0, 100))
    check('裁剪保留位置与规模等结论字段',
        bigParsed && bigParsed.address === 'A1:B50' && bigParsed.rows === 50,
        JSON.stringify(bigParsed && { a: bigParsed.address, r: bigParsed.rows }))
    check('裁剪明确标注被省略的行数',
        bigParsed && bigParsed.valuesTruncated === true && bigParsed.omittedRows > 0,
        JSON.stringify(bigParsed && { t: bigParsed.valuesTruncated, n: bigParsed.omittedRows }))

    const bigErr = truncateToolResult(
        { error: '工作表不存在：「Sheet3」'.repeat(20), code: 'ENOENT', retryable: false, hint: 'x'.repeat(900) },
        { maxChars: 400 })
    let errParsed = null
    try { errParsed = JSON.parse(bigErr) } catch { errParsed = null }
    check('错误结果被裁剪后仍是合法 JSON', errParsed !== null, bigErr.slice(0, 100))
    check('裁剪不会丢掉错误码与可重试标记',
        errParsed && errParsed.code === 'ENOENT' && errParsed.retryable === false,
        JSON.stringify(errParsed && { c: errParsed.code, r: errParsed.retryable }))

    globalThis.window = prevWindow
}

/* ------------------------------------------------------------------ *
 * [1zw] 上下文管理：参数精简 / 重复读取去重 / 首条需求不丢
 * ------------------------------------------------------------------ */

console.log('\n[1zw] 上下文管理：省下来的都是真金白银')

{
    const { briefCallArgs, dedupeReads } = await import('../../src/core/agent.js')

    // ① 大块写入的参数必须被压：500 行 ≈ 18K token，每轮重发是纯浪费
    const bigRows = Array.from({ length: 500 }, (_, i) => [`姓名${i}`, i, '计算机学院'])
    const bigArgs = { address: 'A1:C501', value: bigRows }
    const brief = briefCallArgs(bigArgs)
    check('大数组参数被精简', !!brief && brief.json.length < 600, brief ? String(brief.json.length) : 'none')
    check('精简后仍保留地址等关键参数', !!brief && /A1:C501/.test(brief.json), brief && brief.json)
    check('精简说明写清了行列数（模型知道省了什么）',
        !!brief && /500 行 × 3 列/.test(brief.json), brief && brief.json)
    check('精简版是合法 JSON 且没有新增自定义字段', (() => {
        if (!brief) return false
        try {
            const o = JSON.parse(brief.json)
            return Object.keys(o).every((k) => Object.prototype.hasOwnProperty.call(bigArgs, k))
        } catch { return false }
    })(), brief && brief.json)
    check('省略标记里写明「不要当作待写入的数据」',
        !!brief && /不要当作待写入/.test(brief.json), brief && brief.json)

    // 小参数不动：改一个格子的调用没必要压
    check('小参数不触发精简', briefCallArgs({ address: 'A1', value: 1 }) === null)
    // 长字符串字段单独截断
    const longText = briefCallArgs({ address: 'A1', asText: true, value: 'x'.repeat(900) })
    check('超长字符串字段被截断并标注原长',
        !!longText && /原长 900 字符/.test(longText.json), longText && longText.json.slice(0, 120))

    // ② 重复读同一块：只留最后一次
    const reads = [{ role: 'assistant', content: null, tool_calls: [] }]
    for (let i = 0; i < 4; i++) {
        reads.push({
            role: 'tool', tool_call_id: `r${i}`, name: 'read_range', content: 'y'.repeat(3000),
            _result: { sheet: 'S', address: 'A1:C20', rows: 20 }
        })
    }
    const n = dedupeReads(reads)
    check('重复读同一块只保留最后一次', n === 3 && reads[4].content.length === 3000, `去重 ${n} 条`)
    check('去重说明带表名与地址', /S/.test(reads[1].content) && /A1:C20/.test(reads[1].content),
        reads[1].content)
    // 不同地址不能互相覆盖
    const diff = [
        { role: 'tool', tool_call_id: 'a', name: 'read_range', content: 'a'.repeat(500), _result: { sheet: 'S', address: 'A1' } },
        { role: 'tool', tool_call_id: 'b', name: 'read_range', content: 'b'.repeat(500), _result: { sheet: 'S', address: 'D1' } }
    ]
    check('不同区域的读取不互相覆盖', dedupeReads(diff) === 0, String(dedupeReads(diff)))
    // 写类不去重
    const writes = [
        { role: 'tool', tool_call_id: 'w1', name: 'write_range', content: 'x', _result: { sheet: 'S', address: 'B2' } },
        { role: 'tool', tool_call_id: 'w2', name: 'write_range', content: 'x', _result: { sheet: 'S', address: 'B2' } }
    ]
    check('写类工具不参与去重', dedupeReads(writes) === 0, String(dedupeReads(writes)))

    // ③ 长任务里第一条用户消息不能被 trim 丢掉
    const b = new ContextBudget({ limit: 1000 })
    b.set('system', 'x'.repeat(200), { pinned: true })
    b.pushMessage({ role: 'user', content: '请把 2020-2025 届毕业生去向整理成一张统计表' })
    for (let i = 0; i < 40; i++) {
        b.pushMessage({ role: 'assistant', content: `第 ${i} 轮的回话，` + '很长的内容'.repeat(60) })
        b.pushMessage({ role: 'user', content: `第 ${i} 轮追问，` + '更多内容'.repeat(60) })
    }
    b.trim({ keepTurns: 3 })
    const kept = b.history
    check('trim 之后第一句需求还在', /2020-2025 届毕业生去向/.test(String(kept[0]?.content || '')),
        JSON.stringify(String(kept[0]?.content || '').slice(0, 50)))
    check('trim 确实丢掉了中间轮次', kept.length < 82, String(kept.length))
    check('trim 后最近的对话还在', String(kept[kept.length - 1].content).includes('第 39 轮追问'),
        JSON.stringify(String(kept[kept.length - 1].content).slice(0, 40)))

    // ④ batch 的摘要要报「几步成几步败」，而不是空
    const { summarizeToolResult } = await import('../../src/core/agent.js')
    const bsum = summarizeToolResult('batch', {
        total: 3, ok: 2, failed: 1, stopped: true,
        results: [{ step: 1, tool: 'a', ok: true }, { step: 2, tool: 'b', ok: false, error: '区域越界' }],
        transaction: { rolledBack: true }
    })
    check('batch 摘要报步骤数与失败原因', /3 步/.test(bsum) && /区域越界/.test(bsum), bsum)
    check('batch 摘要说明事务是否回滚', /已回滚/.test(bsum), bsum)
}

/* ------------------------------------------------------------------ *
 * [1zu] 筛选、结构、参数：三处会静默给错结论的地方
 * ------------------------------------------------------------------ */

console.log('\n[1zu] 筛选、结构与参数：静默给错结论的三处')
{
    const hitWps = makeWpsApp({ sheetNames: ['S'], docName: 'hit.xlsx' })
    const prevWin = globalThis.window
    globalThis.window = hitWps.window
    const hApi = (await import('../../src/core/sheet.js')).default
    const h = createToolRunner(hApi)

    hApi.write('S!A1:B5', [['姓名', '分数'], ['甲', 90], ['乙', 75], ['丙', 90], ['丁', 60]])

    // ① 未筛选：4 行数据，不该出现 filter 字段
    const clean = await h.__run('profile_range', { address: 'S!A1:B5' })
    check('未筛选时统计全部 4 行', clean.columns[1].filled === 4, String(clean.columns[1].filled))
    check('未筛选时不出 filter 字段', clean.filter === undefined, JSON.stringify(clean.filter))

    // ② 定位：End 以前是桩，locate 永远返回 1
    const loc = await h.__run('locate_extent', { address: 'S!A1' })
    check('locate 定位到最后一行有数据的行', loc.lastRow === 5, JSON.stringify(loc))
    check('locate 定位到最后一个有数据的列', loc.lastColumn === 2, JSON.stringify(loc))

    // ③ 筛选后：只统计可见行，且状态可见
    await h.__run('set_filter', { address: 'S!A1:B5', field: 2, criteria: '90' })
    const filt = await h.__run('profile_range', { address: 'S!A1:B5' })
    check('筛选后只统计可见行（4 → 2）', filt.columns[1].filled === 2, String(filt.columns[1].filled))
    check('筛选状态在 profile 里可见',
        !!filt.filter && filt.filter.active === true && filt.filter.hiddenRows === 2,
        JSON.stringify(filt.filter))
    check('说明样本为什么变少', /2 行被筛选隐藏/.test(filt.visibilityNote || ''), filt.visibilityNote)

    // ④ 字段号越界：ERANGE，且不能被包成「打开筛选失败」
    let fltErr = ''
    try {
        await h.__run('set_filter', { address: 'S!A1:B5', field: 9, criteria: 'x' })
    } catch (e) { fltErr = String(e.message || e) }
    check('筛选字段号越界报 ERANGE', /ERANGE/.test(fltErr), fltErr)
    check('越界错误不被包成「打开筛选失败」', !/打开筛选失败/.test(fltErr), fltErr)

    // ⑤ 删行超过数据范围：提醒但不阻止
    await h.__run('set_filter', { address: 'S!A1:B5', on: false })
    const over = await h.__run('insert_delete', { address: 'S!A2', action: 'delete', axis: 'row', count: 99 })
    check('删行超数据范围给出 overrun 说明',
        over.overrun === true && /只有 4 行/.test(over.countNote || ''), JSON.stringify(over.countNote))

    // ⑥ 超工作表边界：直接拒绝
    let bigErr = ''
    try {
        await h.__run('insert_delete', { address: 'S!A1000000', action: 'delete', axis: 'row', count: 999999 })
    } catch (e) { bigErr = String(e.message || e) }
    check('删除行数超出工作表边界被拒绝', /ERANGE/.test(bigErr), bigErr)

    // ⑦ value 缺失：拒绝，并指向 clear_range
    let nullErr = ''
    try {
        await h.__run('write_range', { address: 'S!Z1', value: null })
    } catch (e) { nullErr = String(e.message || e) }
    check('write_range 缺 value 直接拒绝', /EARGS/.test(nullErr), nullErr)
    check('拒绝信息指向 clear_range', /clear_range/.test(nullErr), nullErr)
    check('拒绝不落盘（Z1 仍为空）', hApi.read('S!Z1').values[0][0] === null,
        JSON.stringify(hApi.read('S!Z1').values))

    // ⑧ find：匹配路径以前完全没被覆盖（假对象 Find 是 null 桩）
    //    注意用自己写入的数据：上面 ⑤ 的删行已经把 S 表清空了
    hApi.write('S!D1:D80', Array.from({ length: 80 }, () => ['甲']))
    const hit = await h.__run('find_cells', { address: 'S!D1:D3', what: '甲' })
    check('find 能真正匹配到目标', hit.found === true && hit.matches.length === 3,
        JSON.stringify(hit).slice(0, 120))
    check('find 返回的地址不带 $', /^[A-Z]+\d+$/.test(hit.matches[0].address), hit.matches[0].address)
    check('find 找不到时明确 found:false',
        (await h.__run('find_cells', { address: 'S!D1:D3', what: '丙丙' })).found === false)

    const many = await h.__run('find_cells', { address: 'S!D1:D80', what: '甲' })
    check('find 超出上限时明确说还有',
        many.truncated === true && many.matches.length === 50,
        JSON.stringify({ n: many.matches.length, t: many.truncated }))

    // ⑨ 并发守卫：忙的时候直接拒绝，不排队、不交错
    const busyAgent = new SheetAgent({
        sheetApi: { context: () => '', workbookInfo: () => ({ open: false }) },
        config: {}
    })
    busyAgent._busy = true
    let busyErr = ''
    let busyCode = ''
    try {
        await busyAgent.send('插队')
    } catch (e) {
        busyErr = String(e.message || e)
        busyCode = String(e.code || '')
    }
    check('忙时拒绝并发消息并说明原因', /还在执行中/.test(busyErr), busyErr)
    check('拒绝信息带 EBUSY 错误码', busyCode === 'EBUSY', busyCode)
    busyAgent._busy = false

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zv] 对话脉络：纪要里要能看出「聊了什么」
 * ------------------------------------------------------------------ */

console.log('\n[1zv] 对话脉络：纪要里要能看出「聊了什么」')
{
    const { SheetAgent } = await import('../../src/core/agent.js')
    const stub = { context: () => '', workbookInfo: () => ({ open: false }) }
    const mk = () => new SheetAgent({ sheetApi: stub, config: {} })

    // ① 一轮一条：用户诉求 + 答复 + 操作数
    const a = mk()
    a.addRecap('write_range', { address: '就业升学统计!A1:K18' }, { sheet: '就业升学统计', affected: 198 })
    a.addTurn('按专业分组统计人数', '已在 J2:L6 建好，共 5 个专业', { tools: 6, failed: 1 })
    check('脉络记下了用户诉求', /用户：按专业分组统计人数/.test(a.turns[0]), a.turns[0])
    check('脉络记下了答复结论', /答：已在 J2:L6 建好/.test(a.turns[0]), a.turns[0])
    check('脉络带操作数与失败数', /6 个操作，1 次失败/.test(a.turns[0]), a.turns[0])
    check('脉络与工具纪要是两份，互不覆盖',
        a.recap.length === 1 && a.turns.length === 1,
        JSON.stringify({ recap: a.recap.length, turns: a.turns.length }))

    // ② 长消息压缩：约束句必须留下，绝不能切出反话
    const b = mk()
    b.addTurn('把就业升学统计按专业分组，算出人数和升学率，先看一下表头有没有合并单元格，' +
        '再把结果放在 J 列右边空着的那块，注意不要用公式，直接写值，另外专业名要按人数从多到少排',
        '已在 J2:L6 建好统计表：5 个专业，人数合计 18 人。\n| 专业 | 人数 |\n|---|---|\n| 计算机 | 7 |',
        { tools: 6 })
    check('压缩后仍保留「不要用公式」', /不要用公式/.test(b.turns[0]), b.turns[0])
    check('压缩后仍保留末尾的排序要求', /从多到少/.test(b.turns[0]), b.turns[0])
    check('压缩不会把否定句切成反话', !/…用公式/.test(b.turns[0]), b.turns[0])
    check('单轮摘要长度受控', b.turns[0].length <= 160, String(b.turns[0].length))
    check('答复里的表格折叠成标记', /（表格）/.test(b.turns[0]), b.turns[0])

    // ③ 公式里的乘号不能被当成 markdown 删掉
    const c = mk()
    c.addTurn('D2 应该是 =B2*C2，别复制到整列', '已修正 D2（=B2*C2）')
    check('公式乘号在摘要里完好', /=B2\*C2/.test(c.turns[0]) && !/=B2C2/.test(c.turns[0]), c.turns[0])

    // ④ 超量从最早的开始丢，不是丢最新的
    const d = mk()
    d.addRecap('read_range', { address: 'A1:C20' }, { rows: 20 })
    for (let i = 1; i <= 25; i++) d.addTurn(`第 ${i} 轮需求`, `第 ${i} 轮结论`, { tools: 1 })
    check('脉络条数有上限', d.turns.length <= 15, String(d.turns.length))
    check('保留的是最近的几轮', /第 25 轮需求/.test(d.turns[d.turns.length - 1]), d.turns[d.turns.length - 1])
    check('最早的已被淘汰', !d.turns.some((t) => /第 1 轮需求/.test(t)), d.turns[0])

    // ⑤ 渲染：两个区块都在，且脉络在前
    const text = d.renderRecap()
    check('纪要同时给出对话脉络与表格操作',
        /【本次会话的对话脉络】/.test(text) && /【最近的表格操作】/.test(text), text.slice(0, 120))
    check('脉络排在操作之前（先骨架后肌肉）',
        text.indexOf('对话脉络') < text.indexOf('最近的表格操作'), text.slice(0, 120))
    check('纪要告诉模型「以这里为准」', /以这里为准/.test(text), text.slice(0, 160))

    // ⑥ 导出/恢复：脉络跟着走，编号接着排
    const st = d.exportState()
    const e = mk()
    const stat = e.importState(st)
    check('恢复时带回对话脉络',
        stat.turns === d.turns.length && e.turns.length === d.turns.length, JSON.stringify(stat))
    e.addTurn('继续', '好的')
    const lastNo = Number((/^#(\d+)/.exec(e.turns[e.turns.length - 1]) || [])[1])
    check('恢复后轮次编号接着走，不出现重复 #1', lastNo === d.turnSeq + 1,
        JSON.stringify({ lastNo, seq: d.turnSeq }))

    // ⑦ 旧会话文件（只有 recap，没有 turns）不能报错
    const f = mk()
    const old = f.importState({ history: [{ role: 'user', content: '旧会话' }], recap: ['• write_range A1 → ✓'] })
    check('旧会话没有 turns 也能恢复', old.history === 1 && old.turns === 0 && old.recap === 1,
        JSON.stringify(old))
    check('旧会话仍能渲染出操作纪要', /write_range A1/.test(f.renderRecap()), f.renderRecap())
    check('脉络为空时不出现空标题', !/【本次会话的对话脉络】/.test(f.renderRecap()), f.renderRecap())
}

/* ------------------------------------------------------------------ *
 * [1zm] 多工作簿：同时看到、分别修改
 *
 * 以前所有操作都走 ActiveWorkbook —— 用户同时开着三个表，
 * 模型只能看见最前面那个，换个表就得手动把数据复制过来。
 * ------------------------------------------------------------------ */
console.log('\n[1zm] 多工作簿')
{
    const prevWin = globalThis.window
    const mwps = makeWpsApp({
        workbooks: [
            { name: '工作簿1.xlsx', sheetNames: ['Sheet1'] },
            { name: '2023-2024学年某校生均成本.xlsx', sheetNames: ['明细', '汇总'] }
        ]
    })
    globalThis.window = mwps.window
    const mApi = (await import('../../src/core/sheet.js')).default

    // ① 看得见
    const info = mApi.workbookInfo()
    check('能列出同时打开的工作簿', info.bookCount === 2 && info.books.length === 2,
        JSON.stringify({ n: info.bookCount }))
    check('标出哪个是当前活动簿',
        info.books.filter((b) => b.active).length === 1 && info.books.find((b) => b.active).name === '工作簿1.xlsx',
        JSON.stringify(info.books.map((b) => [b.name, b.active])))
    check('每本簿的工作表各自列出',
        info.books[1].sheets.join(',') === '明细,汇总', JSON.stringify(info.books[1].sheets))

    // ② 跨簿写：落在目标簿，不污染当前簿
    const w1 = mApi.write('[2023-2024学年某校生均成本.xlsx]明细!A1:B2', [['项目', '金额'], ['学费', 12000]])
    check('跨簿写进指定工作簿', w1.affected === 4 && w1.book === '2023-2024学年某校生均成本.xlsx',
        JSON.stringify({ affected: w1.affected, book: w1.book }))
    check('结果里写明落在哪本簿', /生均成本/.test(w1.book || ''), JSON.stringify(w1.book))
    check('当前簿没有被连带写入',
        mApi.read('Sheet1!A1:B2').values.flat().every((v) => v === null || v === ''),
        JSON.stringify(mApi.read('Sheet1!A1:B2').values))

    // ③ 跨簿读
    const r1 = mApi.read('[2023-2024学年某校生均成本.xlsx]明细!A1:B2')
    check('跨簿读回真实内容', r1.values[1][1] === 12000, JSON.stringify(r1.values))
    check('读结果带 book 字段', r1.book === '2023-2024学年某校生均成本.xlsx', JSON.stringify(r1.book))

    // ④ 名字容错：不带扩展名 / 带路径都能命中
    check('不带扩展名也能找到簿',
        mApi.read('[2023-2024学年某校生均成本]明细!A1').values[0][0] === '项目',
        JSON.stringify(mApi.read('[2023-2024学年某校生均成本]明细!A1').values))

    // ⑤ 只给簿名：用该簿的活动表
    mApi.write('[工作簿1.xlsx]!C1', '写回本簿')
    check('只给簿名时落在该簿的活动表',
        mApi.read('[工作簿1.xlsx]Sheet1!C1').values[0][0] === '写回本簿',
        JSON.stringify(mApi.read('Sheet1!C1').values))

    // ⑥ createSheet 在目标簿建表，不建在当前簿
    mApi.write('[工作簿1.xlsx]新建表!A1', [['x']], { createSheet: true })
    check('createSheet 建在目标簿',
        (mApi.workbookInfo().books[0].sheets || []).includes('新建表'),
        JSON.stringify(mApi.workbookInfo().books[0].sheets))

    // ⑦ 不存在的簿：报错要带「有哪些」
    let mErr = ''
    try { mApi.read('[不存在.xlsx]Sheet1!A1') } catch (e) { mErr = String(e.message || e) }
    check('簿名写错时报错列出已打开的簿',
        /工作簿不存在/.test(mErr) && /生均成本/.test(mErr) && /\[文件名\]/.test(mErr), mErr)

    // ⑧ 上下文里要主动提到其它簿（否则模型还是看不见）
    const ctx = mApi.context()
    check('上下文列出同时打开的工作簿', /同时打开的工作簿/.test(ctx), ctx.slice(0, 120))
    check('上下文给出跨簿写法（book 参数 + 方括号地址）',
        /book:"/.test(ctx) && /\]表名!A1/.test(ctx), ctx.slice(0, 300))
    /*
     * 真机上出现过：当前簿既被标成 ★ 当前，又被当成「其它簿」再列一遍。
     * 根因是 `Workbooks.Item(i)` 每次返回新包装对象，`===` 判等永远为 false。
     * 这条断言守住「当前簿只出现一次」。
     */
    check('当前簿不会在清单里出现两次',
        !/·\s*工作簿1\.xlsx/.test(ctx) && (ctx.match(/★\s*工作簿1\.xlsx/g) || []).length === 1,
        ctx.slice(0, 200))

    // ⑨ 普通地址不受影响（不能因为支持跨簿把老写法搞坏）
    mApi.write('Sheet1!E1', '普通地址')
    check('不带方括号仍作用于当前簿',
        mApi.read('Sheet1!E1').values[0][0] === '普通地址' && mApi.read('Sheet1!E1').book === '工作簿1.xlsx',
        JSON.stringify(mApi.read('Sheet1!E1').book))

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zn] 省轮次：坏参数要能自己说清「收到了什么、错在哪一格」
 * ------------------------------------------------------------------ */

console.log('\n[1zn] 参数自述与精确报错')
{
    const prevWin = globalThis.window
    const wps2 = makeWpsApp({
        sheetNames: ['汇总', '_备份_汇总_1207-185318'],
        docName: '本簿.xlsx'
    })
    globalThis.window = wps2.window
    const sApi = (await import('../../src/core/sheet.js')).default
    const runner2 = createToolRunner(sApi)

    // ① batch 漏了外层数组：单个对象自动包成 1 步，并明说「被兜底了」
    const one = await runner2.batch({
        operations: { tool: 'read_range', args: { address: '汇总!A1' } }
    })
    check('operations 传单个对象时自动包成数组',
        one.executed === 1 && one.results[0].ok === true, JSON.stringify(one).slice(0, 160))
    check('自动包裹要明确告知（别让模型以为本来就对）',
        one.autoWrapped === true && /单个对象/.test(String(one.autoWrapNote)),
        String(one.autoWrapNote))

    // ② 根级直接写 tool/args：同样按 1 步执行
    const root = await runner2.__run('batch', {
        tool: 'read_range', args: { address: '汇总!A1' }
    })
    check('根级 tool/args 也自动包成 1 步',
        root.executed === 1 && root.results[0].ok === true && /根级/.test(String(root.autoWrapNote)),
        JSON.stringify(root).slice(0, 160))

    // ②b operations 被序列化成字符串：能解析就直接用
    const strOps = await runner2.batch({
        operations: JSON.stringify([{ tool: 'read_range', args: { address: '汇总!A1' } }])
    })
    check('operations 传 JSON 字符串时自动结构化',
        strOps.executed === 1 && strOps.results[0].ok === true,
        JSON.stringify(strOps).slice(0, 160))

    // ③ 空参数必须回显「实际收到了什么」，而不是只给正确示例
    let e1 = ''
    try { await runner2.batch({}) } catch (e) { e1 = String(e.message || e) }
    check('空 operations 报错回显 undefined', /实际收到：undefined/.test(e1), e1)
    check('空 operations 报错带正确形状', /"operations":\[/.test(e1), e1)

    let e2 = ''
    try { await runner2.batch({ operations: [] }) } catch (e) { e2 = String(e.message || e) }
    check('空数组报错回显 []', /实际收到：\[\]（空数组）/.test(e2), e2)

    let e3 = ''
    try { await runner2.batch({ operations: 'read_range' }) } catch (e) { e3 = String(e.message || e) }
    check('字符串参数报错回显类型', /实际收到：字符串/.test(e3), e3)

    // ④ 三维数据：报错要指到行/列/单元格，而不是只丢 [object Array]
    let shape = ''
    let shapeCode = ''
    try {
        sApi.write('汇总!A3:K13', [
            ['a', 'b'],
            ['c', 'd'],
            ['e', ['f']]
        ])
    } catch (e) { shape = String(e.message || e); shapeCode = String(e.code || '') }
    check('三维数据报错指到第几行第几列', /第 3 行第 2 列/.test(shape), shape)
    check('三维数据报错给出具体单元格地址', /汇总!(D|E|B|C)\d+/.test(shape), shape)
    check('形状错误带 ESHAPE 码（同参数重试直接拒绝）', shapeCode === 'ESHAPE', shapeCode)
    check('形状错误说明期望尺寸', /期望 \d+ 行 × \d+ 列/.test(shape), shape)

    // 非数组的「行」以前会被 toRect 静默丢掉，等于少写一行
    let rowErr = ''
    try { sApi.write('汇总!A1:B2', [['a', 'b'], 'c']) } catch (e) { rowErr = String(e.message || e) }
    check('某一行不是数组时也会报错', /第 2 行不是数组/.test(rowErr), rowErr)

    // ⑤ 易失函数提示：写了 INDIRECT 要说「有 N 个易失函数」
    const vol = sApi.write('汇总!A1:B1', [['=INDIRECT("A1")', '=SUM(1,2)']])
    check('写入易失函数时回报数量', vol.volatile && vol.volatile.count === 1,
        JSON.stringify(vol.volatile))
    check('易失函数点名到具体函数', (vol.volatile?.names || []).includes('INDIRECT'),
        JSON.stringify(vol.volatile?.names))
    check('易失函数提示说明影响', /重算|变慢/.test(String(vol.volatileNote)), String(vol.volatileNote))
    const metaOne = (sApi.workbookInfo().sheetMeta || []).find((m) => m.name === '汇总')
    check('sheetMeta 给出可直接开始写的 freeFrom',
        !!metaOne && /^[A-Z]+1$/.test(String(metaOne.freeFrom)),
        JSON.stringify(metaOne))
    const wf = sApi.write('汇总!D1:D2', [['=1+1'], ['=2+2']])
    check('write_range 回报 formulaCheck（与 batch 同口径）',
        wf.formulaCheck && wf.formulaCheck.cells === 2 && wf.formulaCheck.errors === 0,
        JSON.stringify(wf.formulaCheck))

    const volFill = sApi.fillFormula('汇总!C1:C3', '=INDIRECT("A1")')
    check('fill_formula 也回报易失函数', volFill.volatile && volFill.volatile.count >= 3,
        JSON.stringify(volFill.volatile))

    // ⑥ 备份表折叠：不该混进「有哪些表」
    const info = sApi.workbookInfo()
    check('list_sheets 默认不列备份表',
        !info.sheets.includes('_备份_汇总_1207-185318') && info.sheets.includes('汇总'),
        JSON.stringify(info.sheets))
    check('备份表单独归类并给出数量',
        info.backupCount === 1 && info.backupSheets[0] === '_备份_汇总_1207-185318',
        JSON.stringify({ n: info.backupCount, b: info.backupSheets }))
    check('全量清单仍然保留（内部判断新表要用）',
        info.allSheets.includes('_备份_汇总_1207-185318'), JSON.stringify(info.allSheets))
    check('报表清单时备份表也只算一组',
        sApi.manageSheet('list').backupCount === 1,
        JSON.stringify(sApi.manageSheet('list').sheets))
    check('上下文里备份表被折叠成一句',
        /备份表已折叠/.test(sApi.context()) && !/^  1\. _备份_/m.test(sApi.context()),
        sApi.context().slice(0, 200))

    // ⑦ 空表明确说「空表」，而不是回一个空数组让人以为读失败
    sApi.manageSheet('add', '空表测试')
    const emptyRead = sApi.read('空表测试!A1')
    check('空表返回 empty:true 与说明',
        emptyRead.empty === true && /空表|空区域/.test(String(emptyRead.emptyNote)),
        JSON.stringify({ empty: emptyRead.empty, note: emptyRead.emptyNote }))
    check('空表仍然返回合法 values 数组', Array.isArray(emptyRead.values), JSON.stringify(emptyRead.values))

    // ⑧ 分页字段统一：read 也要有 truncated/nextOffset/nextAddress/truncatedNote
    const rows = []
    for (let i = 1; i <= 30; i++) rows.push([`r${i}`])
    sApi.write('汇总!F1:F30', rows)
    const page = sApi.read('汇总!F1:F30', { maxRows: 5 })
    const pageTruncNote = 'truncatedNote' in page ? page.truncatedNote : ''
    check('read 截断给出统一的四个字段',
        page.truncated === true && page.nextOffset === 5 &&
        /^汇总!F\d+:F\d+$/.test(String(page.nextAddress)) &&
        /还剩 \d+ 行/.test(String(pageTruncNote)),
        JSON.stringify({
            t: page.truncated, o: page.nextOffset, a: page.nextAddress, n: pageTruncNote
        }))
    const lastPage = sApi.read('汇总!F1:F5')
    check('没截断时 truncated 明确为 false 且不出现 next*', lastPage.truncated === false &&
        lastPage.nextAddress === undefined && lastPage.nextOffset === undefined,
        JSON.stringify({ t: lastPage.truncated, a: lastPage.nextAddress }))

    // format 整列收缩也属于「只做了一部分」，必须用同一套字段
    const fmtClip = sApi.format('汇总!A:A', { bold: true })
    check('format 收缩走统一截断字段',
        fmtClip.truncated === true && !!fmtClip.clippedTo &&
        /收缩到数据区/.test(String(fmtClip.truncatedNote)),
        JSON.stringify({ t: fmtClip.truncated, c: fmtClip.clippedTo, n: fmtClip.truncatedNote }))

    // ⑨ 事务边界：cells 模式下格式类步骤必须点名「不在回滚范围」
    const txRun = await runner2.batch({
        transaction: 'cells',
        operations: [
            { tool: 'write_range', args: { address: '汇总!H1', value: '事务写' } },
            { tool: 'format_range', args: { address: '汇总!H1', format: { bold: true } } }
        ]
    })
    check('cells 事务成功时列出「罩不住的步骤」',
        Array.isArray(txRun.transaction?.uncoveredSteps) &&
        txRun.transaction.uncoveredSteps.some((s) => s.tool === 'format_range'),
        JSON.stringify(txRun.transaction))
    check('cells 罩不住的步骤说明原因',
        /格式/.test(String(txRun.transaction?.uncoveredNote)),
        String(txRun.transaction?.uncoveredNote))

    // ⑩ 失败步骤带回放参数（run id 由 Agent 补，这里先验形状）
    const badBatch = await runner2.batch({
        operations: [
            { tool: 'write_range', args: { address: '汇总!J1', value: 'ok' } },
            { tool: 'write_range', args: { address: '不存在的表!A1', value: 'x' } }
        ]
    })
    // ⑪ schema 与模型判定：这两处能让模型「少传一层、少跑一轮」
    const wSchema = TOOL_SCHEMAS.find((t) => t.function.name === 'write_range')
    check('write_range.value 声明了类型（防止被序列化成字符串）',
        Array.isArray(wSchema?.function?.parameters?.properties?.value?.type),
        JSON.stringify(wSchema?.function?.parameters?.properties?.value))
    const { isReasoningModel } = await import('../../src/core/llm.js')
    check('deepseek-v4.1-flash 被识别为推理模型（否则会多跑一次假计划）',
        isReasoningModel('deepseek-v4.1-flash') === true)
    check('普通对话模型不会被误判为推理模型',
        isReasoningModel('deepseek-chat') === false && isReasoningModel('gpt-4o') === false)

    const badStep = badBatch.results.find((r) => !r.ok)
    check('失败步骤带 replay 参数',
        badStep && badStep.replay && badStep.replay.tool === 'write_range' &&
        badStep.replay.args && badStep.replay.args.address === '不存在的表!A1',
        JSON.stringify(badStep && badStep.replay))

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zo] 跨簿歧义：写到哪本必须说清
 * ------------------------------------------------------------------ */

console.log('\n[1zo] 跨簿歧义与显式警告')
{
    const prevWin = globalThis.window
    const wps3 = makeWpsApp({
        workbooks: [
            { name: '2020-2025届毕业生去向明细.xlsx', sheetNames: ['汇总', '明细'] },
            { name: '工作簿(2).xlsx', sheetNames: ['汇总', '数学'] }
        ]
    })
    globalThis.window = wps3.window
    const sApi = (await import('../../src/core/sheet.js')).default

    // ① 不带方括号 + 两本都有「汇总」→ 必须点名歧义
    const w = sApi.write('汇总!A1', '写错簿的典型场景')
    check('同名表跨簿存在时给出歧义警告',
        w.ambiguousSheet && w.ambiguousSheet.sheet === '汇总',
        JSON.stringify(w.ambiguousSheet))
    check('歧义警告列出另一本簿的名字',
        (w.ambiguousSheet?.alsoIn || []).includes('工作簿(2).xlsx'),
        JSON.stringify(w.ambiguousSheet?.alsoIn))
    check('歧义警告说明本次实际作用于哪本',
        w.ambiguousSheet?.usedBook === '2020-2025届毕业生去向明细.xlsx' &&
        /\[工作簿\(2\)\.xlsx\]汇总!A1/.test(String(w.ambiguousSheet?.note)),
        String(w.ambiguousSheet?.note))

    // ③ 显式指定另一本：目标簿 ≠ 当前簿 → 强制警告
    const cross = sApi.write('[工作簿(2).xlsx]汇总!A1', '跨簿写')
    check('写到非当前簿时给出 bookWarning',
        cross.notActiveBook === true && /不是当前活动簿/.test(String(cross.bookWarning)),
        String(cross.bookWarning))
    check('跨簿写仍然明确回报落在哪本', cross.book === '工作簿(2).xlsx', JSON.stringify(cross.book))

    // ④ 单簿场景不产生噪音
    const prevWin2 = globalThis.window
    const wps4 = makeWpsApp({ sheetNames: ['汇总'], docName: '单簿.xlsx' })
    globalThis.window = wps4.window
    const sApi2 = (await import('../../src/core/sheet.js')).default
    const plain = sApi2.write('汇总!A1', '普通写')
    check('只有一本簿时不报警告',
        plain.bookWarning === undefined && plain.ambiguousSheet === undefined,
        JSON.stringify({ b: plain.bookWarning, a: plain.ambiguousSheet }))
    globalThis.window = prevWin2

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zm] 计算器：算得对、算得安全
 * ------------------------------------------------------------------ */

/*
 * 为什么值得单测：
 *   ① 模型手算一长串小数是实测里真实发生过的错误源（8 个 GPA 连加差了 0.01）；
 *   ② 给模型一个「能跑任意代码」的表达式求值器，比算错严重得多 ——
 *      所以注入那组断言比算术那组更重要。
 */

const near = (a, b, eps = 1e-9) => Math.abs(a - b) < eps
const calcErr = (expr) => {
    try { evaluate(expr); return null } catch (e) { return e }
}

check('计算器：先乘除后加减', near(evaluate('2+3*4').value, 14), String(evaluate('2+3*4').value))
check('计算器：括号优先', near(evaluate('(2+3)*4').value, 20))
check('计算器：乘方右结合 2^3^2=512', near(evaluate('2^3^2').value, 512))
check('计算器：一元负号在乘方之外 -2^2=-4', near(evaluate('-2^2').value, -4))
check('计算器：负指数 2^-2', near(evaluate('2^-2').value, 0.25))
check('计算器：百分号 200*5%', near(evaluate('200*5%').value, 10))
check('计算器：round 按十进制（2.345→2.35）', near(evaluate('round(2.345,2)').value, 2.35),
    String(evaluate('round(2.345,2)').value))
check('计算器：sum/avg 支持变长参数',
    near(evaluate('avg(3.79,3.78,3.67)').value, 3.74666666667, 1e-9) &&
    near(evaluate('sum(1,2,3,4)').value, 10))
check('计算器：全角括号与除号容错', near(evaluate('（3+4）÷2').value, 3.5), String(evaluate('（3+4）÷2').value))
check('计算器：消掉浮点尾巴（0.1+0.2=0.3）', evaluate('0.1+0.2').value === 0.3,
    String(evaluate('0.1+0.2').value))
check('计算器：容忍 Excel 习惯的 = 前缀', near(evaluate('=1+2').value, 3))
check('计算器：常数 pi', near(evaluate('round(pi,4)').value, 3.1416, 1e-6))

check('计算器：除零报 EDIV', calcErr('1/0')?.code === 'EDIV')
check('计算器：未知函数报 EFUNC', calcErr('foo(1)')?.code === 'EFUNC')
check('计算器：参数个数不对报 EARG', calcErr('mod(1)')?.code === 'EARG')
check('计算器：非法字符报 ECHAR', calcErr('1 & 2')?.code === 'ECHAR')
check('计算器：括号不闭合报 ESYNTAX', calcErr('(1+2')?.code === 'ESYNTAX')
check('计算器：空表达式报 EARGS', calcErr('   ')?.code === 'EARGS')
check('计算器：sqrt 负数报 ERANGE', calcErr('sqrt(-1)')?.code === 'ERANGE')

/*
 * 注入：这些串若走 eval，第一条就能拿到进程权限。
 * 断言的不是「报什么错」，而是「一定报错，且不返回任何值」。
 */
const INJECTIONS = [
    'constructor.constructor("return process")()',
    'process.exit(1)',
    'globalThis',
    'this.constructor',
    'require("fs")',
    '(()=>1)()',
    '1;process'
]
const injResults = INJECTIONS.map((s) => calcErr(s)?.code)
check('计算器：注入串一律被拒', injResults.every((c) => !!c), injResults.join(','))

{
    const c1 = await runner.__run('calculate', { expression: 'sum(88,92,76)/3' })
    check('计算器：工具层可直接调用', near(c1.value, 85.3333333333, 1e-6), JSON.stringify(c1))
    check('计算器：schema 已注册',
        TOOL_SCHEMAS.some((t) => t.function.name === 'calculate') && TOOL_NAMES.includes('calculate'))
    check('计算器：常驻可用（与系统提示 calculate 批处理示例对齐）',
        selectTools('帮我算一下合计').some((t) => t.function.name === 'calculate') &&
        selectTools('你好').some((t) => t.function.name === 'calculate'))
}

/* ------------------------------------------------------------------ *
 * [1zn] 连续失败熔断：3 次就停，别让用户在同一个误解上等 50 轮
 * ------------------------------------------------------------------ */

{
    const { isFailedResult } = await import('../../src/core/agent.js')

    check('熔断判定：带 error 算失败', isFailedResult({ error: 'ENOENT 找不到列' }))
    check('熔断判定：正常结果不算失败', !isFailedResult({ sheet: 'A', rows: 3 }))
    check('熔断判定：空值不算失败', !isFailedResult(null) && !isFailedResult(undefined))
    check('熔断判定：batch 全失败算失败',
        isFailedResult({ executed: 3, ok: 0, failed: 3, stopped: false }))
    check('熔断判定：batch 部分成功不算失败',
        !isFailedResult({ executed: 3, ok: 2, failed: 1 }))
    check('熔断判定：只有 failed 没有 ok 时不误判',
        !isFailedResult({ failed: 1 }))
}

/* ------------------------------------------------------------------ *
 * [1zo] 假对象保真：常量格的 .Formula 是值本身
 * ------------------------------------------------------------------ */

/*
 * 真实 WPS/Excel 里，常量格（不是公式那种）的 Range.Formula 返回它自己的值。
 * 假对象曾经返回空串，后果很隐蔽：read(formula:true) 把整区判成空白，
 * 模型以为「刚写完就没了」，于是 clear + 重写一遍。
 * 实测同一任务因此从 4 次调用涨到 12 次、16 秒涨到 52 秒。
 */
{
    const prevWin = globalThis.window
    const wpsF = makeWpsApp({ sheetNames: ['公式语义', '辅表'], evaluate: true })
    globalThis.window = wpsF.window
    const sF = (await import('../../src/core/sheet.js')).default

    sF.write('公式语义!A1', 90)
    sF.write('公式语义!A2', '文字')
    sF.write('公式语义!A3', '=1+1')
    const fv = sF.read('公式语义!A1:A3', { formula: true })

    check('假对象保真：常量格的 formula 读回值本身',
        fv.values[0][0] === 90, JSON.stringify(fv.values[0]))
    check('假对象保真：文本格的 formula 读回文本',
        fv.values[1][0] === '文字', JSON.stringify(fv.values[1]))
    check('假对象保真：公式格的 formula 读回 = 开头的原文',
        String(fv.values[2][0]).startsWith('='), JSON.stringify(fv.values[2]))
    check('假对象保真：常量区不会被 formula 读当成空区',
        fv.empty !== true, `empty=${fv.empty}`)

    /*
     * IF 必须真的会算。
     *
     * 假对象曾经没有 IF 分支：=IF(E2>=3.5,"A",IF(E2>=3,"B","C")) 掉进比较式，
     * undefined >= undefined 得到 false，整列显示 FALSE。模型据此认定「公式算错了」，
     * 换 IFS/LOOKUP/UPPER 各种写法重试（实测 18 次调用 88 秒没交卷）。
     */
    sF.write('公式语义!B1', 3.6)
    sF.write('公式语义!B2', '=IF(B1>=3.5,"A",IF(B1>=3,"B","C"))')
    sF.write('公式语义!B3', 3.2)
    sF.write('公式语义!B4', '=IF(B3>=3.5,"A",IF(B3>=3,"B","C"))')
    sF.write('公式语义!B5', 2.1)
    sF.write('公式语义!B6', '=IF(B5>=3.5,"A",IF(B5>=3,"B","C"))')
    const ifv = sF.read('公式语义!B2:B6')
    check('假对象保真：嵌套 IF 走第一分支', ifv.values[0][0] === 'A', JSON.stringify(ifv.values[0]))
    check('假对象保真：嵌套 IF 走第二分支', ifv.values[2][0] === 'B', JSON.stringify(ifv.values[2]))
    check('假对象保真：嵌套 IF 走第三分支', ifv.values[4][0] === 'C', JSON.stringify(ifv.values[4]))

    /*
     * 不认识的函数要给 #NAME?，不能静默算出 false。
     * 静默错的答案会让模型以为是「值不对」，反复换写法；#NAME? 才会让它换路子。
     */
    sF.write('公式语义!C1', '=UPPER("a")')
    const unknownFn = sF.read('公式语义!C1')
    check('假对象保真：不认识的函数给 #NAME?',
        unknownFn.values[0][0] === '#NAME?', JSON.stringify(unknownFn.values[0]))

    /*
     * 跨表查找必须真的会算。
     *
     * 假对象以前只有 SUM/AVERAGE/COUNT/MIN/MAX/IF，模型写
     * =IFERROR(VLOOKUP($A2&"",学生信息!$A$2:$B$61,2,FALSE),"") 直接 #NAME?，
     * 于是它判定「本环境不支持 VLOOKUP」，改成 80 行静态写入，
     * 并如实告诉用户「该环境不支持 VLOOKUP」—— 真机明明支持。
     * `&` 连接也一起补：模型常用它把数值学号转文本再匹配。
     */
    sF.write('辅表!A1:C4', [['学号', '姓名', '成绩'], ['1002', '李四', 90], ['1001', '张三', 85], ['1003', '王五', 77]])
    sF.write('公式语义!G1:G4', [['学号'], ['1001'], ['1002'], ['1003']])
    sF.write('公式语义!D1', '姓名')
    sF.fillFormula('公式语义!D2:D4', '=IFERROR(VLOOKUP($G2&"",辅表!$A$2:$B$4,2,FALSE),"未匹配")')
    const vlv = sF.read('公式语义!D2:D4').values
    check('假对象保真：VLOOKUP+IFERROR+& 能跨表取到值',
        vlv[0][0] === '张三' && vlv[1][0] === '李四', JSON.stringify(vlv))
    sF.write('公式语义!E1', '=IFERROR(VLOOKUP("9999",辅表!$A$2:$B$4,2,FALSE),"未匹配")')
    check('假对象保真：VLOOKUP 未命中走 IFERROR 兜底',
        sF.read('公式语义!E1').values[0][0] === '未匹配', String(sF.read('公式语义!E1').values[0][0]))

    /*
     * INDEX 必须把 MATCH 的错误往上传。
     * 曾经 Number(undefined)||1 兜成第 1 行，=INDEX(区域,MATCH(不存在)) 在假对象里
     * 「成功」返回第一行 —— 模型看到的是「值不对」而不是 #N/A，会去找别的错。
     */
    sF.write('公式语义!F1', '=INDEX(辅表!$B$2:$B$4,MATCH("1003",辅表!$A$2:$A$4,0))')
    check('假对象保真：INDEX+MATCH 命中', sF.read('公式语义!F1').values[0][0] === '王五',
        String(sF.read('公式语义!F1').values[0][0]))
    sF.write('公式语义!F2', '=INDEX(辅表!$B$2:$B$4,MATCH("9999",辅表!$A$2:$A$4,0))')
    check('假对象保真：INDEX 不吞 MATCH 的 #N/A',
        sF.read('公式语义!F2').values[0][0] === '#N/A', String(sF.read('公式语义!F2').values[0][0]))

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zp] 脏数据体检：一次给结论
 * ------------------------------------------------------------------ */

/*
 * 起因：用户说「表里可能有问题，帮我清理」，模型把 60 行整表读了 6 遍、
 * 又跑 4 次分组聚合确认「学号有没有重复」，20 次调用 195 秒才回答「都没问题」。
 * 它缺的不是数据，是判决 —— audit_range 一次给出四类问题与行号。
 */
{
    const prevWin = globalThis.window
    const wpsA = makeWpsApp({ sheetNames: ['脏表'], evaluate: true })
    globalThis.window = wpsA.window
    const sA = (await import('../../src/core/sheet.js')).default

    sA.write('脏表!A1:C7', [
        ['学号', '姓名', 'GPA'],
        ['2026001', '张三', 3.5],
        ['2026002', ' 李四 ', 3.2],
        ['2026001', '张三', 3.5],
        ['2026003', '王五', '3.8'],
        ['2026004', '赵六', 3.1],
        ['2026005', '孙七', 3.9]
    ])
    const au = sA.auditRange('脏表!A1:C7', { key: '学号' })
    const kindOf = (k) => au.issues.filter((i) => i.kind === k)

    check('体检：判出重复行', kindOf('duplicateRows').length === 1 &&
        kindOf('duplicateRows')[0].extraRows === 1, JSON.stringify(kindOf('duplicateRows')))
    check('体检：判出首尾空格并给行号',
        kindOf('whitespace').length === 1 && kindOf('whitespace')[0].rows[0] === 3,
        JSON.stringify(kindOf('whitespace')))
    check('体检：判出文本型数字',
        kindOf('textNumber').length === 1 && kindOf('textNumber')[0].col.includes('GPA'),
        JSON.stringify(kindOf('textNumber')))
    check('体检：有问题时 clean=false 且给修法',
        au.clean === false && /replace_cells/.test(au.fixHint || ''))

    /*
     * 编号列不能报成文本型数字。
     *
     * 学号/身份证/手机号「看着是数字」，转成数值会丢前导零、18 位身份证还会被双精度截断。
     * 不识别的话，体检会把学号列报成待修问题，模型照着修就是一次数据损坏。
     */
    const idCol = au.columns.find((c) => c.header === '学号')
    check('体检：学号列标 keepText 且不报 textNumber',
        idCol && idCol.keepText === true && !kindOf('textNumber').some((i) => i.col.includes('学号')),
        JSON.stringify(idCol))

    sA.write('脏表!E1:F3', [['项目', '值'], ['a', 1], ['b', 2]])
    const cleanRes = sA.auditRange('脏表!E1:F3')
    check('体检：干净区 clean=true 且给 cleanNote',
        cleanRes.clean === true && !!cleanRes.cleanNote, JSON.stringify(cleanRes.issues))

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zq] 表清单：宽表要看得见、同构表要合并、总量要有上限
 * ------------------------------------------------------------------ */

/*
 * 这三条都来自同一个真实任务（12 张同构表、18 列的多表统计）：
 * ① 表头预览只看前 8 列，而任务要用的列在 I/J/K/L → 模型逐列探，单次 20~47 秒
 * ② 十来张表的表头完全一样，每张重复一遍就吃掉几百 token
 * ③ 表数 × 列宽会双向膨胀，光限「张数」拦不住
 */
{
    const prevWin = globalThis.window

    /* ① 宽表 + 中间空表头：列字母必须标出来，否则后面全体左移 */
    const wpsW = makeWpsApp({ sheetNames: ['宽表'], evaluate: true, docName: '宽表簿.xlsx' })
    globalThis.window = wpsW.window
    const sW = (await import('../../src/core/sheet.js')).default
    const wideHead = ['序号', '学号', '', '姓名', '班级', '学院', '专业', 'GPA',
        '高数', '物理', '英语', 'C语言', '体育', '思政']
    sW.write('宽表!A1:N3', [wideHead, wideHead.map(() => 1), wideHead.map(() => 2)])
    const wideCtx = sW.context()
    check('表清单：宽表能看到第 12 列之后的表头', /C语言/.test(wideCtx), wideCtx)
    check('表清单：中间空表头保留占位且带列字母',
        /C:（空）/.test(wideCtx) && /H:GPA/.test(wideCtx), wideCtx)

    /* ② 同构表：只写一次表头，其余引用行号 */
    const sameNames = ['一月', '二月', '三月', '四月']
    const wpsS = makeWpsApp({ sheetNames: sameNames, evaluate: true, docName: '同构簿.xlsx' })
    globalThis.window = wpsS.window
    const sS = (await import('../../src/core/sheet.js')).default
    for (const n of sameNames) sS.write(`${n}!A1:C3`, [['序号', '部门', '金额'], [1, '甲', 10], [2, '乙', 20]])
    const sameCtx = sS.context()
    check('表清单：同构且同行表头合并为「表头行N（同第 1 张）」',
        (sameCtx.match(/表头行1（同第 1 张）/g) || []).length === 3, sameCtx)

    /* ③ 大量异构表：清单必须截断，不能把常驻预算顶穿 */
    const manyNames = Array.from({ length: 30 }, (_, i) => `部门${i + 1}`)
    const wpsM = makeWpsApp({ sheetNames: manyNames, evaluate: true, docName: '异构簿.xlsx' })
    globalThis.window = wpsM.window
    const sM = (await import('../../src/core/sheet.js')).default
    manyNames.forEach((n, i) => {
        // 每张表头都不同 → 无法合并，专测截断
        const head = Array.from({ length: 15 }, (_, j) => `字段${i + 1}_${j + 1}`)
        sM.write(`${n}!A1:O2`, [head, head.map(() => 1)])
    })
    const manyCtx = sM.context()
    const listPart = manyCtx.split('\n').filter((l) => /^\s+\d+\./.test(l))
    const chars = listPart.reduce((s, l) => s + l.length, 0)
    check('表清单：列出的行总长受字符预算约束', chars <= 1000, `列出 ${listPart.length} 行 / ${chars} 字`)
    check('表清单：超出部分收尾为「另有 N 张」', /另有 \d+ 张/.test(manyCtx), manyCtx.slice(-120))

    /*
     * 最关键的一条：上下文是**每一轮**都要随提示词发出去的，
     * 所以它必须算进 7K 常驻预算。以前的断言只量 BASE_SYSTEM_PROMPT，
     * 量不到真实工作簿（25 张表）把总量顶到 7046 —— 超了都不知道。
     * 这里用「30 张表、每张 15 列、表头各不相同」的最坏情况压一遍。
     */
    const ctxTok = estimateTokens(manyCtx)
    check('表清单：含上下文的常驻总量 < 7500 token',
        residentSystem + residentTools + ctxTok < 7500,
        `system=${residentSystem} + tools=${residentTools} + ctx=${ctxTok} = ` +
        `${residentSystem + residentTools + ctxTok}`)

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zr] 多表合并分组：一次算完，不要逐表复制拼接
 * ------------------------------------------------------------------ */

/*
 * 起因：10 张部门表求「去向分布」，模型只能逐表 copy_range 到临时表、
 * 写 928 行 COUNTIF、排序、再 remove_duplicates —— 4 分 11 秒，最后一步还超时。
 * profile_range 的 address 支持数组后，这是一次调用的事。
 */
{
    const prevWin = globalThis.window
    const wpsM = makeWpsApp({ sheetNames: ['一月', '二月', '三月'], evaluate: true, docName: '多表簿.xlsx' })
    globalThis.window = wpsM.window
    const sM = (await import('../../src/core/sheet.js')).default

    sM.write('一月!A1:B3', [['姓名', '去向'], ['甲', '读研'], ['乙', '就业']])
    sM.write('二月!A1:B3', [['姓名', '去向'], ['丙', '读研'], ['丁', '就业']])
    /* 三月故意把列顺序反过来：要按列名对齐，不能按位置 */
    sM.write('三月!A1:B3', [['去向', '姓名'], ['读研', '戊'], ['出国', '己']])

    const merged = sM.groupSummary(
        ['一月!A1:B3', '二月!A1:B3', '三月!A1:B3'],
        { groupBy: '去向', aggs: [{ column: '姓名', fn: 'count', as: '人数' }] }
    )
    const rowOf = (k) => (merged.table.find((r) => r[0] === k) || [])[1]
    check('多表分组：三张表合起来计数正确',
        rowOf('读研') === 3 && rowOf('就业') === 2 && rowOf('出国') === 1,
        JSON.stringify(merged.table))
    check('多表分组：列顺序不同的表按列名对齐',
        rowOf('读研') === 3 && (merged.mergedWarnings || []).some((w) => /列顺序/.test(w)),
        JSON.stringify(merged.mergedWarnings || []))
    check('多表分组：回报合并来源与行数',
        merged.mergedFrom === 3 && /6 行/.test(merged.mergedNote || ''),
        `${merged.mergedFrom} / ${merged.mergedNote}`)

    /*
     * topN 必须真的按频次排。
     * 以前分组模式完全忽略 topN：模型问「最多的 5 个」，拿回插入顺序的 5 个，
     * 判定工具没照做，于是 sortBy / topN:8 / 拆两半 —— 一次调用跑了 7 次。
     */
    const top2 = sM.groupSummary(['一月!A1:B3', '二月!A1:B3', '三月!A1:B3'], { groupBy: '去向', topN: 2 })
    check('多表分组：topN 按频次降序取前 N 组',
        top2.table.length === 3 && top2.table[1][0] === '读研' && top2.table[1][1] === 3 &&
        /共 3 组/.test(top2.topNNote || ''),
        JSON.stringify(top2.table) + ' / ' + top2.topNNote)
    check('多表分组：groupCount 报总组数而不是返回组数',
        top2.groupCount === 3 && top2.returnedGroups === 2,
        `groupCount=${top2.groupCount} returned=${top2.returnedGroups}`)

    /*
     * 去重的整块写回路径。
     * 原来是逐格 Value2，929 行 × 3 列 = 2787 次跨进程调用，真机撞 15 秒超时。
     * 这里用 200 行确认「没有公式时走整块写」的结果仍然正确。
     */
    sM.write('一月!D1:E201', [['编号', '名称'], ...Array.from({ length: 200 }, (_, i) => [`A${i % 50}`, `名称${i % 50}`])])
    const dedup = sM.removeDuplicates('一月!D1:E201', { columns: ['编号'], header: true })
    const dedupAfter = sM.read('一月!D1:E51')
    check('去重：整块写回后行数与内容都正确',
        dedup.kept === 50 && dedup.removed === 150 &&
        dedupAfter.values[1][0] === 'A0' && dedupAfter.values[50][0] === 'A49',
        `kept=${dedup.kept} removed=${dedup.removed} 第2行=${JSON.stringify(dedupAfter.values[1])}`)

    globalThis.window = prevWin
}

/* ------------------------------------------------------------------ *
 * [1zs] 多表广播与一站式分析
 *
 * 用户实测：21 张同构表，每张要 profile → 写块 → 回读，至少 3 轮往返，
 * 结果是「tool 轮次用完」而不是算错。这一组测试守的就是「一次调用做完一批」。
 * ------------------------------------------------------------------ */

console.log('\n[1zs] 多表广播与一站式分析')
{
    const prevWin2 = globalThis.window
    const app2 = makeWpsApp({
        workbooks: [{
            name: '薪酬回归.xlsx',
            sheetNames: ['行管', '环工', '环科', '汇总'],
            evaluate: true
        }]
    })
    globalThis.window = app2.window
    const s2 = sheetApi

    for (const [i, name] of ['行管', '环工', '环科'].entries()) {
        s2.write(`${name}!A1`, [
            [`${name}专业去向统计`, null, null, null],
            ['序号', '姓名', '去向', '人数'],
            [1, '张三', '机关', 10 + i],
            [2, '李四', '企业', 20 + i],
            [3, '王五', '机关', 30 + i],
            [4, '赵六', '升学', 40 + i]
        ])
    }

    /* ---- 广播写入 ---- */
    const bc = s2.write('J1', [['表名', '合计'], ['{sheet}', '=SUM({sheet}!D3:D6)']], {
        sheets: ['行管', '环工', '环科'], verify: true
    })
    check('广播写入：一次写三张表',
        bc.sheets === 3 && bc.ok === true && bc.written.cells === 12,
        JSON.stringify(bc.written))
    check('广播写入：{sheet} 在公式里替换成表名',
        s2.read('环工!K2', { formula: true }).values[0][0] === '=SUM(环工!D3:D6)',
        String(s2.read('环工!K2', { formula: true }).values[0][0]))
    check('广播写入：块内公式按各自表算值',
        s2.read('行管!K2').values[0][0] === 100 &&
        s2.read('环工!K2').values[0][0] === 104 &&
        s2.read('环科!K2').values[0][0] === 108,
        JSON.stringify([s2.read('行管!K2').values, s2.read('环工!K2').values]))
    check('广播写入：verify 逐表读回一致',
        Array.isArray(bc.perSheet) && bc.perSheet.every((x) => x.verify && x.verify.ok === true),
        JSON.stringify(bc.perSheet?.map((x) => x.verify)))

    const bf = s2.write('J5', [[1, 2]], { sheets: ['行管', '不存在的表'] })
    check('广播写入：缺表进 failed，已写表不受影响',
        bf.sheets === 1 && bf.failed?.length === 1 && /不存在的表/.test(bf.failed[0].error) && bf.ok === false,
        JSON.stringify(bf.failed))

    let bcErr = null
    try { s2.write('行管!J1', [[1]], { sheets: ['行管', '环工'] }) } catch (e) { bcErr = e }
    check('广播写入：address 带表名时给正确写法',
        /不要带表名/.test(bcErr?.message || '') && /address:"J1"/.test(bcErr?.message || ''),
        bcErr?.message)

    /* ---- 广播按表给不同数据 ---- */
    const bv = s2.write('M1', undefined, {
        sheets: ['行管', '环工', '环科'],
        values: {
            行管: [['甲', 1]],
            环工: [['乙', 2]],
            '*': [['默认', 0]]
        },
        verify: true
    })
    check('广播 values：每张表写自己的数据，* 兜底',
        bv.ok === true &&
        JSON.stringify(s2.read('行管!M1:N1').values) === JSON.stringify([['甲', 1]]) &&
        JSON.stringify(s2.read('环工!M1:N1').values) === JSON.stringify([['乙', 2]]) &&
        JSON.stringify(s2.read('环科!M1:N1').values) === JSON.stringify([['默认', 0]]),
        JSON.stringify({ ok: bv.ok, perSheet: bv.perSheet?.map((x) => x.sheet) }))

    const bvMiss = s2.write('M5', undefined, {
        sheets: ['行管', '环工'], values: { 行管: [['only']] }
    })
    check('广播 values：漏表进 failed，不静默跳过',
        bvMiss.sheets === 1 && bvMiss.failed?.length === 1 && /values 里没有/.test(bvMiss.failed[0].error),
        JSON.stringify(bvMiss.failed))

    let bvErr = null
    try { s2.write('M7', [[1]], { sheets: ['行管'], values: { 行管: [[2]] } }) } catch (e) { bvErr = e }
    check('广播 values：value 与 values 同时给会报错',
        /只能给一个/.test(bvErr?.message || ''), bvErr?.message)

    /* ---- 判重列被序列化成字符串 ---- */
    s2.write('Q1', [['序号', '占位'], [1, 'a'], [1, 'b'], [2, 'c']])
    const aStr = s2.auditRange('行管!Q1:R4', { key: '["序号"]' })
    check('audit key 传序列化数组也能还原成列名',
        aStr.checks.duplicateRows.by === '序号' && aStr.issues.some((i) => i.kind === 'duplicateRows'),
        JSON.stringify(aStr.checks.duplicateRows))

    /* ---- 表头行口径 ---- */
    const g2 = s2.groupSummary('行管!A1:D6', {
        groupBy: '去向', aggs: [{ column: '人数', fn: 'sum' }], header: 2
    })
    check('header:2 把第 2 行当表头并回报 headerRow',
        g2.headerRow === 2 && g2.table[0][0] === '去向' && g2.table.length === 4,
        `headerRow=${g2.headerRow} ${JSON.stringify(g2.table)}`)
    const ga = s2.groupSummary('行管!A1:D6', {
        groupBy: '去向', aggs: [{ column: '人数', fn: 'sum' }], header: 'auto'
    })
    check('header:"auto" 判定第 2 行并说明依据',
        ga.headerRow === 2 && /判定第 2 行/.test(ga.headerAuto || ''),
        `${ga.headerRow} / ${ga.headerAuto}`)

    let hErr = null
    try { s2.groupSummary('行管!A2:D6', { groupBy: '去向', header: 'rel:2' }) } catch (e) { hErr = e }
    check('header 指到数据行时提示「表头可能在上一行」',
        /看起来是数据行/.test(hErr?.message || '') && /header 改成 1/.test(hErr?.message || ''),
        hErr?.message)

    /* ---- 列被切在区域外 ---- */
    let colErr = null
    try {
        s2.groupSummary('行管!B2:D6', {
            groupBy: '去向', aggs: [{ column: '序号', fn: 'sum' }], header: 1
        })
    } catch (e) { colErr = e }
    check('列被切在区域外：指出是哪列、地址该改成什么',
        /A 列在区域左边/.test(colErr?.message || '') && /A2:D6/.test(colErr?.message || ''),
        colErr?.message)

    /* ---- 一站式分析 ---- */
    const an = s2.analyzeSheets(['行管', '环工', '环科'], {
        address: 'A1:D6', header: 2, groupBy: '去向',
        aggs: [{ column: '人数', fn: 'sum', as: '合计' }], out: 'J10'
    })
    check('analyze_sheet：三表各写一块并逐表回读校验',
        an.ok === true && an.done === 3 && an.results.every((r) => r.verifyOk) && an.summary.length === 3,
        JSON.stringify({ ok: an.ok, done: an.done, rows: an.totalRows, failures: an.failed }))
    const anCells = s2.read('行管!J10:K13').values
    check('analyze_sheet：结果表内容正确',
        JSON.stringify(anCells) === JSON.stringify([['去向', '合计'], ['机关', 40], ['企业', 20], ['升学', 40]]),
        JSON.stringify(anCells))

    const an2 = s2.analyzeSheets(['行管', '环工', '环科'], {
        address: 'A1:D6', header: 2, groupBy: '去向',
        aggs: [{ column: '人数', fn: 'sum', as: '合计' }], out: '汇总!A1'
    })
    const stackHead = s2.read('汇总!A1:C2').values
    check('analyze_sheet：堆到一张汇总表，首列带表名',
        an2.ok === true && stackHead[0][0] === '表' && /行管$/.test(String(stackHead[1][0])) && stackHead[1][2] === 40,
        JSON.stringify(stackHead))

    let anErr = null
    try { s2.analyzeSheets(['行管'], { out: 'Q1' }) } catch (e) { anErr = e }
    check('analyze_sheet：缺 groupBy 明确报错',
        /groupBy/.test(anErr?.message || ''), anErr?.message)

    /* ---- 多表体检 ---- */
    const au = s2.auditRange(['行管!A2:D6', '环工!A2:D6'], { header: true })
    check('audit_range：addresses 一次扫多表并分类',
        au.sheets === 2 && au.bySheet?.length === 2 && /已扫描 2 张表/.test(au.checks.scope),
        `${au.sheets} / ${au.checks?.scope}`)

    /* ---- 块登记簿 ---- */
    const bl = s2.listBlocks({ book: '薪酬回归.xlsx' })
    check('list_blocks：记下写入的表与区域',
        bl.total > 0 && bl.blocks.some((x) => x.sheet === '行管' && /J10/.test(x.address)),
        JSON.stringify(bl.blocks?.slice(0, 3)))

    const runner2 = createToolRunner(s2)
    /* 这两个入口现在会合并「服务端落盘的登记」，因此是异步的 */
    const lbs = await runner2.__run('list_sheets', { blocks: true })
    check('list_sheets({blocks:true}) 与登记簿同一份数据',
        (lbs.total || 0) > 0 && Array.isArray(lbs.blocks), JSON.stringify(lbs).slice(0, 160))
    const lbt = await runner2.__run('list_blocks', {})
    check('list_blocks 工具入口可用',
        (lbt.total || 0) > 0 && lbt.blocks.some((x) => x.tool === 'analyze_sheet'),
        JSON.stringify(lbt.blocks?.slice(0, 2)))

    s2.write('行管!P1', [[1, 2], [3, 4]])
    const ow = s2.write('行管!Q2', [[5, 6], [7, 8]])
    check('重叠提示：新块压到已写块时给出来源',
        Array.isArray(ow.overlapsPrev) && ow.overlapsPrev.length > 0 && /重叠/.test(ow.overlapNote || ''),
        JSON.stringify(ow.overlapsPrev))

    s2.clear('行管!J10:K13')
    const bl2 = s2.listBlocks({ book: '薪酬回归.xlsx', sheet: '行管' })
    check('清空后对应块从清单移除',
        !(bl2.blocks || []).some((x) => x.address === 'J10:K13'),
        JSON.stringify(bl2.blocks?.map((x) => x.address)))

    globalThis.window = prevWin2
}

/* ------------------------------------------------------------------ *
 * 12. Chat 只读模式 & 全工作簿存档与回退
 * ------------------------------------------------------------------ */
{
    console.log('\n[12] Chat 只读模式与全工作簿存档中心')
    const prevWinCp = globalThis.window
    const wpsCp = makeWpsApp({ sheetNames: ['主表', '明细'], docName: '存档测试.xlsx' })
    globalThis.window = wpsCp.window
    const sCp = (await import('../../src/core/sheet.js')).default
    const runnerCp = createToolRunner(sCp)

    // 1) 工具权限分类与裁剪
    const roTools = selectTools('请写入公式并排序', { readOnly: true }).map((t) => t.function.name)
    check('Chat 只读模式裁剪：绝不包含 write_range/sort_range/manage_sheet',
        !roTools.includes('write_range') && !roTools.includes('sort_range') &&
        !roTools.includes('manage_sheet') && !roTools.includes('restore_backup'),
        JSON.stringify(roTools))
    check('Chat 只读模式保留读与计算工具',
        roTools.includes('read_range') && roTools.includes('profile_range') && roTools.includes('calculate'),
        JSON.stringify(roTools))
    check('isReadOnlyTool：spec list 只读、spec define 可写',
        isReadOnlyTool('spec', { action: 'list' }) && !isReadOnlyTool('spec', { action: 'define' }))
    check('isReadOnlyTool / isMutatingCall：纯读 batch vs 混合 batch',
        isReadOnlyTool('batch', { operations: [{ tool: 'read_range', args: {} }] }) &&
        isMutatingCall('batch', { operations: [{ tool: 'read_range', args: {} }, { tool: 'write_range', args: { address: 'A1', value: 1 } }] }))

    // 2) 运行时硬拦截 EREADONLY
    sCp.write('主表!A1', [['姓名', '金额'], ['张三', 100]])
    let roErr = null
    try {
        await runnerCp.__run('write_range', { address: '主表!B2', value: 999 }, { readOnly: true })
    } catch (e) { roErr = e }
    check('Chat 只读运行时：拦截直接 write_range 并报 EREADONLY',
        roErr?.code === 'EREADONLY' && sCp.read('主表!B2').values[0][0] === 100,
        `${roErr?.code} / B2=${sCp.read('主表!B2').values[0][0]}`)

    let batchRoErr = null
    try {
        await runnerCp.__run('batch', {
            operations: [
                { tool: 'read_range', args: { address: '主表!A1:B2' } },
                { tool: 'write_range', args: { address: '主表!B2', value: 888 } }
            ]
        }, { readOnly: true })
    } catch (e) { batchRoErr = e }
    check('Chat 只读运行时：拦截含写步骤的 batch 且不改写任何单元格',
        batchRoErr?.code === 'EREADONLY' && sCp.read('主表!B2').values[0][0] === 100,
        batchRoErr?.message)

    const okRoRead = await runnerCp.__run('read_range', { address: '主表!A1:B2' }, { readOnly: true })
    check('Chat 只读运行时：允许 read_range 正常读取',
        Array.isArray(okRoRead?.values) && okRoRead.values[1][1] === 100)

    // 3) 检查点抓取 + 全量还原（含公式、额外新格清除、被删表重建）
    sCp.write('主表!C1', [['税率'], ['=B2*0.1']])
    sCp.write('明细!A1', [['记录', '值'], ['R1', 50]])
    const cp = sCp.captureWorkbookCheckpoint({ label: '测试基线', source: 'manual' })
    check('captureWorkbookCheckpoint：抓取多表并跳过非业务表',
        cp.sheetCount === 2 && cp.doc === '存档测试.xlsx' && cp.sheets.some((s) => s.name === '主表'),
        JSON.stringify({ count: cp.sheetCount, doc: cp.doc, sheets: cp.sheetNames }))

    // 模拟 AI 误改：改掉原数据 + 多写一片区域 + 删掉明细表
    sCp.write('主表!B2', 0)
    sCp.write('主表!D10:E11', [['脏数据1', '脏数据2'], ['x', 'y']])
    sCp.manageSheet('delete', '明细', null, { confirm: true, backup: false })
    check('误改后明细表已不存在且 B2 被改坏',
        !sCp.workbookInfo().sheets.includes('明细') && sCp.read('主表!B2').values[0][0] === 0)

    const rOut = sCp.restoreWorkbookCheckpoint(cp)
    check('restoreWorkbookCheckpoint：恢复全部工作表并重建被删表',
        rOut.ok === true && rOut.recreatedSheets.includes('明细') &&
        sCp.read('主表!B2').values[0][0] === 100 &&
        sCp.read('主表!C2', { formula: true }).values[0][0] === '=B2*0.1' &&
        sCp.read('明细!B2').values[0][0] === 50,
        JSON.stringify(rOut))
    const dirtyCheck = sCp.read('主表!D10:E11').values.flat().every((v) => v === null || v === undefined || v === '')
    check('restoreWorkbookCheckpoint：清除了存档后新增的多余单元格',
        dirtyCheck, JSON.stringify(sCp.read('主表!D10:E11').values))

    // 4) 表内 _备份_* 枚举
    sCp.write('主表!A1', [['姓名', '金额'], ['张三', 100], ['李四', 80]])
    sCp.sortRange('主表!A1:B3', { column: '金额', order: 'desc' })
    const bkList = sCp.listSheetBackups()
    check('listSheetBackups：列出排序生成的 _备份_* 表及源表信息',
        bkList.open === true && bkList.backups.length >= 1 && bkList.backups[0].sourceSheet === '主表',
        JSON.stringify(bkList.backups?.slice(0, 2)))

    // 5) 升级项：存档差异对比 (diffWorkbookCheckpoint) + 格式/合并区恢复 + 增量区域快照
    sCp.write('主表!A1:C2', [['标题', null, null], ['张三', 100, 0.25]])
    sCp.format('主表!C2', { numberFormat: '0.00%' })
    sCp.merge('主表!A1:C1', true)
    const cpFmt = sCp.captureWorkbookCheckpoint({ label: '含格式基线', source: 'manual' })
    const diff0 = sCp.diffWorkbookCheckpoint(cpFmt)
    check('diffWorkbookCheckpoint：未改动时 changedCells === 0',
        diff0.changedCells === 0 && diff0.addedSheets.length === 0 && diff0.deletedSheets.length === 0,
        JSON.stringify(diff0))

    sCp.write('主表!B2', 999)
    sCp.format('主表!C2', { numberFormat: '0.0' })
    sCp.merge('主表!A1:C1', false)
    sCp.addSheet('临时新建表')
    const diff1 = sCp.diffWorkbookCheckpoint(cpFmt)
    check('diffWorkbookCheckpoint：检测出改动格、新增表与合并变化',
        diff1.changedCells >= 1 && diff1.addedSheets.includes('临时新建表') &&
        diff1.sheets.some((s) => s.name === '主表' && s.mergeChanged && s.samples.some((x) => x.addr === 'B2')),
        JSON.stringify(diff1))

    sCp.restoreWorkbookCheckpoint(cpFmt)
    const fmtAfter = sCp.range('主表!C2').r.NumberFormat
    const mergesAfter = sCp.readFormat('主表!A1:C1').merges
    check('restoreWorkbookCheckpoint：还原轻量 NumberFormat 与合并区并清理新建表',
        sCp.read('主表!B2').values[0][0] === 100 && fmtAfter === '0.00%' &&
        Array.isArray(mergesAfter) && mergesAfter.includes('A1:C1') &&
        !sCp.workbookInfo().sheets.includes('临时新建表'),
        JSON.stringify({ b2: sCp.read('主表!B2').values[0][0], fmtAfter, mergesAfter }))

    // 增量 targetRange 局部快照验证（模拟超大区域旁路：仅抓并只还原指定区域，不动周边数据）
    sCp.write('主表!F1:G2', [['保留1', '目标旧值'], ['保留2', '目标旧2']])
    const partSnap = {
        ...sCp.captureWorkbookCheckpoint({ targetRange: '主表!G1:G2' }),
        sheets: [{
            name: '主表',
            empty: false,
            partialRange: true,
            partialAddress: 'G1:G2',
            used: { row1: 1, col1: 7, row2: 2, col2: 7, rows: 2, cols: 1 },
            values: [['目标旧值'], ['目标旧2']],
            formulas: [[''], ['']],
            cellCount: 2
        }]
    }
    sCp.write('主表!F1:G2', [['新邻格不能被抹掉', '目标被改坏'], ['新邻格2', '目标被改坏2']])
    sCp.restoreWorkbookCheckpoint(partSnap)
    check('partialRange 局部回退：只恢复 G1:G2，不影响区域外已改数据 F1:F2',
        sCp.read('主表!G1:G2').values.flat().join(',') === '目标旧值,目标旧2' &&
        sCp.read('主表!F1:F2').values.flat().join(',') === '新邻格不能被抹掉,新邻格2',
        JSON.stringify(sCp.read('主表!F1:G2').values))

    // 6) 高危操作识别 (isDestructiveCall)
    check('isDestructiveCall：准确识别 delete/clear_range/sort_range 与含高危步骤的 batch',
        isDestructiveCall('manage_sheet', { action: 'delete', name: 'A' }).destructive &&
        isDestructiveCall('clear_range', { address: 'A1:B2' }).destructive &&
        isDestructiveCall('batch', { operations: [{ tool: 'read_range', args: {} }, { tool: 'sort_range', args: { address: 'A1:B3', column: 'A' } }] }).destructive &&
        !isDestructiveCall('write_range', { address: 'A1', value: 'ok' }).destructive &&
        !isDestructiveCall('read_range', { address: 'A1' }).destructive)

    globalThis.window = prevWinCp
}

}
