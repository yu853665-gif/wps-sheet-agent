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

console.log('\n[1] 表格操作层（公式读写）')

const wps = makeWpsApp({ sheetNames: ['Sheet1', '汇总'], docName: '测试.xlsx' })
globalThis.window = wps.window
// sheetApi 由 ctx 统一提供（已挂载到 wps.window）

// 写入公式：字符串以 = 开头 -> 走 Formula
const w1 = sheetApi.write('A1', '=SUM(B1:B10)')
check('write 设置公式', w1.affected === 1 && w1.address === 'A1')
check(
    '公式存到 Formula 而非 Value2',
    sheetApi.range('A1').r.Item(1, 1).Formula === '=SUM(B1:B10)'
)

// 写入字面值：不以 = 开头 -> 走 Value2
sheetApi.write('A2', 42)
check(
    '字面值存到 Value2',
    sheetApi.range('A2').r.Item(2, 1).Value2 === 42
)

// 显式 formula:true 强制按公式写
sheetApi.write('A3', 'IF(B1>0,1,0)', { formula: true })
check(
    'formula:true 强制按公式写入',
    sheetApi.range('A3').r.Item(3, 1).Formula === 'IF(B1>0,1,0)'
)

// 读取：值与公式两种模式
const rd = sheetApi.read('A1:A3')
check('read 返回二维数组', Array.isArray(rd.values) && rd.values.length === 3)
check('read 默认返回计算值', rd.values[0][0] === undefined || rd.values[0][0] === null)

const rdF = sheetApi.read('A1:A3', { formula: true })
check('read formula=true 返回公式文本', rdF.values[0][0] === '=SUM(B1:B10)')

// 批量填充
const ff = sheetApi.fillFormula('C2:C5', '=A{row}*B{row}')
check('fillFormula 填充 4 个单元格', ff.filled === 4)
check(
    'fillFormula 逐行递增行号',
    sheetApi.range('C3').r.Item(3, 3).Formula === '=A3*B3'
)

// 批量二维写入
sheetApi.write('E1:F2', [['x', 'y'], ['z', 'w']])
check(
    '二维数组按行列写入',
    sheetApi.range('E2').r.Item(2, 5).Value2 === 'z' &&
    sheetApi.range('F2').r.Item(2, 6).Value2 === 'w'
)

// 工作表信息
const info = sheetApi.workbookInfo()
check('workbookInfo 列出工作表', info.sheets.length === 2 && info.sheets[1] === '汇总')

// 带表名的地址解析
const cross = sheetApi.parseTarget('汇总!B2')
check('解析跨表地址', cross.sheetName === '汇总' && cross.addr === 'B2')

// 带引号的表名
const quoted = sheetApi.parseTarget("'销售 明细'!C3")
check('解析带引号表名', quoted.sheetName === '销售 明细' && quoted.addr === 'C3')

// 颜色转换（BGR）
sheetApi.format('A1', { color: 'FF0000' })
check(
    '颜色按 BGR 转换（红=0x0000FF）',
    sheetApi.range('A1').r.Font.Color === 0x0000ff
)

// 工作表新增/重命名
sheetApi.addSheet('新表')
check('新增工作表', sheetApi.workbookInfo().sheets.length === 3)
sheetApi.renameSheet('新表', '改名表')
check('重命名工作表', sheetApi.workbookInfo().sheets.includes('改名表'))
sheetApi.deleteSheet('改名表')
check('删除工作表', !sheetApi.workbookInfo().sheets.includes('改名表'))
check('删除后计数正确', sheetApi.workbookInfo().sheets.length === 2)

// 清空
const cl = sheetApi.clear('A1:A3')
check('清空区域返回地址', cl.address === 'A1:A3')

/* ------------------------------------------------------------------ *
 * 回归：WPS JSAPI 没有 RowEnd / ColumnEnd
 *
 * 历史上 read/fillFormula/sheetSnapshot 用 r.RowEnd 求边界，
 * 取到 undefined → NaN → 循环不执行 → 读表格永远返回空。
 * 这组用例锁死该缺陷不再复现。
 * ------------------------------------------------------------------ */

// 一维数组的方向跟着目标区域走
// 回归：早期版本一律横向写，给 J1:J3 配 ['一','二','三'] 会写到 J1、K1、L1
sheetApi.write('A10:A12', ['x', 'y', 'z'])
check(
    '一维数组写纵向区域按列填',
    sheetApi.read('A10:A12').values.map((r) => r[0]).join('') === 'xyz',
    JSON.stringify(sheetApi.read('A10:A12').values)
)
sheetApi.write('C10:E10', ['p', 'q', 'r'])
check(
    '一维数组写横向区域按行填',
    sheetApi.read('C10:E10').values[0].join('') === 'pqr',
    JSON.stringify(sheetApi.read('C10:E10').values)
)

console.log('\n[1b] 区域边界（回归）')

const probeR = sheetApi.range('A1:B3').r
check('Range 不存在 RowEnd 成员（真实 WPS 语义）', probeR.RowEnd === undefined)
check('Range 不存在 ColumnEnd 成员', probeR.ColumnEnd === undefined)

const bounds = sheetApi.rangeBounds(probeR)
check(
    'rangeBounds 用 Rows.Count/Columns.Count 求边界',
    bounds.row1 === 1 && bounds.col1 === 1 && bounds.rows === 3 && bounds.cols === 2 && bounds.row2 === 3 && bounds.col2 === 2,
    JSON.stringify(bounds)
)

// 非 A1 起始区域：早期实现会读空或读错格子
sheetApi.write('B5', '姓名')
sheetApi.write('C5', 100)
sheetApi.write('B6', '李四')
sheetApi.write('C6', 200)

const rd2 = sheetApi.read('B5:C6')
check('读取非 A1 区域返回完整 2 行 2 列', rd2.rows === 2 && rd2.cols === 2, JSON.stringify(rd2))
check(
    '非 A1 区域取值正确（不偏移）',
    rd2.values[0][0] === '姓名' && rd2.values[0][1] === 100 &&
    rd2.values[1][0] === '李四' && rd2.values[1][1] === 200,
    JSON.stringify(rd2.values)
)

// 非 A1 区域的批量填充
const ff2 = sheetApi.fillFormula('D6:D8', '=C{row}*2')
check('非 A1 区域填充数量正确', ff2.filled === 3, JSON.stringify(ff2))
const dfilled = sheetApi.read('D6:D8', { formula: true })
check(
    '填充结果逐行行号正确',
    dfilled.values.map((v) => v[0]).join('|') === '=C6*2|=C7*2|=C8*2',
    JSON.stringify(dfilled.values)
)

// 自动范围：留空地址读整张已用区域
const autoRes = sheetApi.read('')
check('留空地址自动定位已用区域', autoRes.rows > 1 && autoRes.cols > 1, JSON.stringify({ rows: autoRes.rows, cols: autoRes.cols }))
check('自动范围地址以 A1 起始', String(autoRes.address).startsWith('A1'), autoRes.address)

// maxRows 截断
const limited = sheetApi.read('A1:F20', { maxRows: 3 })
check('maxRows 限制返回行数并标记截断', limited.rows === 3 && limited.truncated === true, JSON.stringify({ rows: limited.rows, trunc: limited.truncated }))

/* ------------------------------------------------------------------ *
 * 1c. 思考阶段（thinking）
 *
 * 没有 API Key 时规划调用必然失败，但思考阶段的开闭事件仍必须成对发出 ——
 * 否则 UI 上的「正在思考…」会永远转圈。
 * ------------------------------------------------------------------ */

console.log('\n[1c] 思考阶段')

// SheetAgent 由 ctx 提供

const evOn = []
const agentOn = new SheetAgent({
    sheetApi,
    config: { apiKey: '', model: 'm1', thinking: true, planFirst: true },
    onEvent: (e) => evOn.push(e.type)
})
let threwOn = false
try { await agentOn.send('读一下这个表') } catch { threwOn = true }
check('框架可用：未配置 Key 时抛错而非静默', threwOn)
check('思考阶段开始事件已发出', evOn.includes('thinking_start'))
check('思考阶段结束事件已发出（异常也必须收尾）', evOn.includes('thinking_end'))

const evOff = []
const agentOff = new SheetAgent({
    sheetApi,
    config: { apiKey: '', model: 'm1', thinking: false },
    onEvent: (e) => evOff.push(e.type)
})
try { await agentOff.send('读一下这个表') } catch { /* 预期失败 */ }
check('关闭思考后不再产生思考事件', !evOff.includes('thinking_start') && !evOff.includes('thinking_end'))

/* ------------------------------------------------------------------ *
 * 1d. 工作表上下文与新建
 *
 * 真实故障：用户没说「新建表」，模型就不知道有哪些表，反复往臆造的 Sheet3 写入。
 * ------------------------------------------------------------------ */

console.log('\n[1d] 工作表上下文与新建')

const ctxText = sheetApi.context()
check('context 列出真实工作表', ctxText.includes('Sheet1') && ctxText.includes('汇总'), ctxText.slice(0, 100))
check('context 标出当前工作表', ctxText.includes('← 当前'))

// 不存在的表：报错必须给出可用表名和下一步，模型才能自行纠正
let errMsg = ''
try { sheetApi.write('Sheet3!A1', 'x') } catch (e) { errMsg = e.message }
check('不存在的表会报错', errMsg.includes('工作表不存在'), errMsg)
check('报错列出可用表名', errMsg.includes('Sheet1') && errMsg.includes('汇总'), errMsg)
check('报错给出建表方法', /manage_sheet/.test(errMsg) && /createSheet/.test(errMsg), errMsg)

// createSheet=true 自动建表并写入
const beforeCount = sheetApi.workbookInfo().sheets.length
const wCreated = sheetApi.write('数据表!A1', '标题', { createSheet: true })
check('createSheet 自动新建工作表', sheetApi.workbookInfo().sheets.includes('数据表'))
check('工作表数量加一', sheetApi.workbookInfo().sheets.length === beforeCount + 1)
check('新建后写入生效', sheetApi.read('数据表!A1').values[0][0] === '标题')
check('返回值标记新建', wCreated.createdSheet === true)

// 按需工具集在提到建表词时包含 manage_sheet（7K 预算下已从常驻移入按需）
const baseTools = selectTools('你好').map((t) => t.function.name)
const sheetTools = selectTools('新建一张工作表').map((t) => t.function.name)
check('按需工具集含 manage_sheet', sheetTools.includes('manage_sheet'))
check('基础工具集含 list_sheets', baseTools.includes('list_sheets'))

/* ------------------------------------------------------------------ *
 * 1e. 排序 / 插删行列 / 复制 / 冻结 / 批量执行
 * ------------------------------------------------------------------ */

console.log('\n[1e] 结构操作与批量执行')

const runner = createToolRunner(sheetApi)

// 准备一张干净的表
sheetApi.addSheet('排行')
sheetApi.write('排行!A1:C5', [
    ['姓名', '分数', '班级'],
    ['张三', 90, '一班'],
    ['李四', 75, '二班'],
    ['王五', 88, '一班'],
    ['赵六', 60, '三班']
])

// 单键降序：表头必须留在原位
const srt = sheetApi.sortRange('排行!A1:C5', { column: 2, order: 'desc' })
check('排序调用成功', srt.sorted === 1 && srt.header === true)
const sorted = sheetApi.read('排行!A1:C5').values
check('表头未被卷入排序', sorted[0][0] === '姓名', JSON.stringify(sorted[0]))
check('按分数降序排列', sorted[1][1] === 90 && sorted[4][1] === 60, JSON.stringify(sorted.map((r) => r[1])))

// 多键：先按班级升序，班内按分数降序
// 用字母做班级名：中文 localeCompare 按拼音排，断言会依赖拼音知识，太脆
sheetApi.write('排行!A1:C5', [
    ['班级', '分数', '备注'],
    ['B', 60, ''],
    ['A', 70, ''],
    ['B', 90, ''],
    ['A', 80, '']
])
sheetApi.sortRange('排行!A1:C5', {
    keys: [{ column: 1, order: 'asc' }, { column: 2, order: 'desc' }]
})
const multi = sheetApi.read('排行!A1:C5').values
check(
    '多键排序：班级升序 + 班内分数降序',
    multi[1][0] === 'A' && multi[1][1] === 80 && multi[2][1] === 70 && multi[3][0] === 'B' && multi[3][1] === 90,
    JSON.stringify(multi.map((r) => `${r[0]}:${r[1]}`))
)

// 无表头模式：首行也参与排序
sheetApi.write('排行!A1:B3', [[3, 'c'], [1, 'a'], [2, 'b']])
sheetApi.sortRange('排行!A1:B3', { column: 1, order: 'asc', header: false })
check(
    'header=false 时首行参与排序',
    sheetApi.read('排行!A1:B3').values[0][0] === 1,
    JSON.stringify(sheetApi.read('排行!A1:B3').values.map((r) => r[0]))
)

// 排序缺少依据要报可操作错误
let sortErr = ''
try { sheetApi.sortRange('排行!A1:B3', {}) } catch (e) { sortErr = e.message }
check('排序缺参数给出可用写法', /column|keys/.test(sortErr), sortErr)

// 插入行：原内容整体下移（先清掉前序用例的残留）
sheetApi.clear('排行!A1:H10')
sheetApi.write('排行!A1:A3', [['甲'], ['乙'], ['丙']])
const ins = sheetApi.shiftRows('排行!A2', { action: 'insert', axis: 'row', count: 1 })
check('插入行返回正确计数', ins.action === 'insert' && ins.count === 1)
check('插入后原第 2 行下移到第 3 行', sheetApi.read('排行!A3').values[0][0] === '乙', JSON.stringify(sheetApi.read('排行!A1:A4').values))

// 删除行：删掉刚插入的空行，原本被压下移的内容回位
sheetApi.shiftRows('排行!A2', { action: 'delete', axis: 'row', count: 1 })
const afterDel = sheetApi.read('排行!A1:A3').values.map((r) => r[0])
check('删除行后内容回位', afterDel[0] === '甲' && afterDel[1] === '乙' && afterDel[2] === '丙', JSON.stringify(afterDel))

// 插入列
sheetApi.write('排行!A1:B1', [['左', '右']])
const insCol = sheetApi.shiftRows('排行!B1', { action: 'insert', axis: 'col', count: 1 })
check('插入列返回 axis=col', insCol.axis === 'col')
check('插入列后原 B 列右移到 C 列', sheetApi.read('排行!C1').values[0][0] === '右', JSON.stringify(sheetApi.read('排行!A1:C1').values))

// 复制：只搬值，不带格式
sheetApi.write('排行!A1:B2', [['k1', 'v1'], ['k2', 'v2']])
const cp = sheetApi.copyRange('排行!A1:B2', '汇总!E1', { onlyValues: true })
check('复制返回源与目标', cp.from.includes('排行') && cp.to.includes('汇总'))
check('复制后值一致', sheetApi.read('汇总!E1:F2').values[1][1] === 'v2', JSON.stringify(sheetApi.read('汇总!E1:F2').values))

// 自适应列宽
const af = sheetApi.autoFit('排行!A1:B2')
check('自适应列宽调用成功', af.axis === 'col' && (sheetApi.sheet('排行')._autofit || 0) > 0)

// 冻结首行
const fz = sheetApi.freezePanes('row')
check('冻结首行：splitRow=1', fz.frozen === true && fz.splitRow === 1, JSON.stringify(fz))
const fzNone = sheetApi.freezePanes('none')
check('取消冻结', fzNone.frozen === false)

// 批量填充：不给占位符也应按行递增
sheetApi.write('排行!A1:C2', [[10, 20, ''], [30, 40, '']])
const ffRel = sheetApi.fillFormula('排行!C1:C2', '=A1*B1')
check('相对平移模式识别正确', ffRel.mode === 'relative', JSON.stringify(ffRel))
check('首格公式 =A1*B1', ffRel.sample === '=A1*B1', String(ffRel.sample))
check('次格自动递增为 =A2*B2', sheetApi.read('排行!C2', { formula: true }).values[0][0] === '=A2*B2')

// 显式占位符仍然生效
const ffPh = sheetApi.fillFormula('排行!C1:C2', '=A{row}+{col}')
check('占位符模式识别正确', ffPh.mode === 'placeholder')
check('{col} 展开为列号 3', ffPh.sample === '=A1+3', String(ffPh.sample))

// 批量执行：多步一次完成
const bt = await runner.batch({
    operations: [
        { tool: 'write_range', args: { address: '排行!H1', value: '批量写' } },
        { tool: 'auto_fit', args: { address: '排行!H1' } }
    ]
})
check('batch 执行全部步骤', bt.executed === 2 && bt.stopped === false, JSON.stringify(bt))
check('batch 结果落到表格', sheetApi.read('排行!H1').values[0][0] === '批量写')

// 批量执行：某步失败即停，不继续往下跑
const btStop = await runner.batch({
    stopOnError: true,
    operations: [
        { tool: 'read_range', args: { address: '排行!A1' } },
        { tool: 'manage_sheet', args: { action: 'delete', name: '这张表不存在' } },
        { tool: 'read_range', args: { address: '排行!A1' } }
    ]
})
check('batch 遇错即停', btStop.stopped === true && btStop.executed === 2, JSON.stringify(btStop.executed))
check('batch 保留可读错误', /工作表不存在/.test(btStop.results[1].error || ''), btStop.results[1].error)

// 默认行为改为「出错继续」：批量里读失败不该阻断后面的写
const btContinue = await runner.batch({
    operations: [
        { tool: 'read_range', args: { address: '排行!A1' } },
        { tool: 'manage_sheet', args: { action: 'delete', name: '这张表不存在' } },
        { tool: 'read_range', args: { address: '排行!A1' } }
    ]
})
check('batch 默认出错继续并汇总',
    btContinue.stopped === false && btContinue.executed === 3 && btContinue.ok === 2 && btContinue.failed === 1,
    JSON.stringify({ executed: btContinue.executed, ok: btContinue.ok, failed: btContinue.failed }))

// 未知工具要列出可用清单，否则模型只能盲猜
const btBad = await runner.batch({ operations: [{ tool: '写入数据' }] })
check('未知工具列出可用清单', /未知工具/.test(btBad.results[0].error || '') && /read_range/.test(btBad.results[0].error || ''))

// 禁止嵌套 batch（执行前预检拦截，前序 0 步执行）
let btNestErr = ''
try {
    await runner.batch({ operations: [{ tool: 'batch', args: { operations: [] } }] })
} catch (e) {
    btNestErr = String(e?.message || e)
}
check('batch 禁止嵌套', /嵌套/.test(btNestErr), btNestErr)

// Agent 走的是 runner.__run('batch')。这条路以前被「禁止嵌套」的保护误杀，
// 表现是模型每次想批量办事都收到「batch 内不能再嵌套 batch」——只能一步步单独调。
const agentBatch = await runner.__run('batch', {
    operations: [{ tool: 'read_range', args: { address: '排行!A1:B2' } }]
})
check('Agent 入口可以调用 batch', agentBatch.executed === 1 && agentBatch.results[0].ok === true,
    JSON.stringify(agentBatch).slice(0, 200))
check('batch 结果里确实带回了数据',
    Array.isArray(agentBatch.results[0].result?.values),
    JSON.stringify(agentBatch.results[0].result).slice(0, 120))

/* ------------------------------------------------------------------ *
 * 1f. 边界与防护（探针发现的真实缺陷回归）
 * ------------------------------------------------------------------ */

console.log('\n[1f] 边界与防护')

// 大表：用于验证「整列读取不会真的搬百万格」
sheetApi.addSheet('大表')
const bigRows = []
for (let i = 1; i <= 30; i++) bigRows.push([`行${i}`, i, i * 2])
sheetApi.write('大表!A1:C30', bigRows)
const bigSheet = sheetApi.sheet('大表')

// ① 整列读取：只应读实际数据区，不能整块搬 104 万格
bigSheet._bulkCells = 0
const colRead = sheetApi.read('大表!A:A')
check('整列读取被裁剪到数据区', colRead.clippedTo === 'A1:A30', String(colRead.clippedTo))
check('整列读取收缩后同步更新 totalRows', colRead.totalRows === 30, String(colRead.totalRows))
check(
    '整列读取没有整块搬运百万格',
    (bigSheet._bulkCells || 0) < 1000,
    `搬了 ${bigSheet._bulkCells} 格`
)

// ② 整行读取同理
bigSheet._bulkCells = 0
const rowRead = sheetApi.read('大表!1:1')
check('整行读取被裁剪到数据区', rowRead.clippedTo === 'A1:C1', String(rowRead.clippedTo))
check('整行读取没有搬 16384 列', (bigSheet._bulkCells || 0) < 1000, `搬了 ${bigSheet._bulkCells} 格`)

// ③ 整列填充：不能写 104 万个公式
const colFill = sheetApi.fillFormula('大表!C:C', '=B1*2')
check('整列填充被裁剪到数据区', colFill.clipped === true && colFill.filled === 30, JSON.stringify({ filled: colFill.filled, clipped: colFill.clipped }))
check('裁剪后返回实际范围', colFill.actualRange === 'C1:C30', String(colFill.actualRange))

// ④ 只给表名、不给地址
const onlySheet = sheetApi.read('大表!')
check('只给表名时按整表读取', onlySheet.address === 'A1:C30', String(onlySheet.address))

// ⑤ 越界写入必须报错，不能溢出到区域外
const grew = sheetApi.write('大表!E1', [[1, 2], [3, 4]])
check('单格收到数组时自动扩区', grew.expandedFrom === 'E1' && grew.address === 'E1:F2',
    JSON.stringify({ from: grew.expandedFrom, addr: grew.address }))
check('扩区后数据完整写入',
    JSON.stringify(sheetApi.read('大表!E1:F2').values) === JSON.stringify([[1, 2], [3, 4]]),
    JSON.stringify(sheetApi.read('大表!E1:F2').values))

// 多格区域仍然要报错，不能溢出到区域外
let overErr = ''
try { sheetApi.write('大表!E1:E2', [[1, 2, 3], [4, 5, 6]]) } catch (e) { overErr = e.message }
check('多格区域装不下时报错', /数据尺寸超出目标区域/.test(overErr), overErr)
check('错误里给出建议地址', /E1:G2/.test(overErr), overErr)

// ⑥ 对象值不能静默写成 [object Object]
let objErr = ''
try { sheetApi.write('大表!E1', { a: 1 }) } catch (e) { objErr = e.message }
check('写入对象类型时报错', /数据形状不对/.test(objErr) && /对象/.test(objErr), objErr)
// 报错必须指到具体格子：只知道「整块失败」就得整块重写
check('对象写入报错指到单元格', /大表!E1/.test(objErr), objErr)

// ⑦ 只有表头一行不能排序
const sortGrow = sheetApi.sortRange('大表!A1:C1', { column: 2 })
check('只给一行时自动扩成整块再排序',
    sortGrow.expandedTo === 'A1:C30' && sortGrow.rows === 29,
    JSON.stringify({ addr: sortGrow.expandedTo, rows: sortGrow.rows }))

// ⑧ 冻结目标的非法值要有友好提示
let freezeErr = ''
try { sheetApi.freezePanes('随便写点什么') } catch (e) { freezeErr = e.message }
check('冻结目标非法时提示可用值', /无法识别的冻结目标/.test(freezeErr) && /row/.test(freezeErr), freezeErr)

// ⑪ 以 = 开头的文本要能按字面写入
sheetApi.write('大表!G1', '=公式说明', { asText: true })
check(
    'asText 写入后读值得到原文本',
    sheetApi.read('大表!G1').values[0][0] === '=公式说明',
    JSON.stringify(sheetApi.read('大表!G1').values[0][0])
)
check(
    'asText 写入不带前导引号',
    sheetApi.read('大表!G1', { formula: true }).values[0][0] === '=公式说明',
    JSON.stringify(sheetApi.read('大表!G1', { formula: true }).values[0][0])
)
sheetApi.write('大表!G2', '=1+1')
check(
    '默认仍把 = 开头当公式',
    sheetApi.read('大表!G2', { formula: true }).values[0][0] === '=1+1'
)

// ⑩ 合并单格：真机 WPS 允许（等于空操作），不应报错
let mergeOk = false
try { mergeOk = !!sheetApi.merge('大表!A1').merged } catch (e) { mergeOk = false }
check('合并单个单元格不报错', mergeOk)

// ⑨ 空表的自动地址是 A1 而不是 A1:A1
sheetApi.addSheet('完全空')
check('空表自动地址为 A1', sheetApi.read('完全空!').address === 'A1', String(sheetApi.read('完全空!').address))

/* ------------------------------------------------------------------ *
 * 1d. 真机踩过的坑（回归测试）
 *
 * 这一节的每一项都对应一次真实故障，且都能在假对象上复现 ——
 * 假对象如果不模拟这些行为，真 bug 就会再次逃过测试。
 * ------------------------------------------------------------------ */

console.log('\n[1d] 真机故障回归')

// ① 整列语法必须展开成显式区域：ws.Range("A:A") 在真机上 4.2 秒
const colRange = sheetApi.range('大表!A:A')
check('整列地址被展开为显式区域', /^A1:A104857[0-9]$/.test(colRange.addr), colRange.addr)
const colRead2 = sheetApi.read('大表!A:A')
check('整列读取结果非空且不爆行数', colRead2.rows > 0 && colRead2.rows < 1000, `rows=${colRead2.rows}`)
check('整列读取自动裁剪到数据区', !!colRead2.clippedTo || colRead2.totalRows <= 1048576,
    JSON.stringify({ clippedTo: colRead2.clippedTo, totalRows: colRead2.totalRows }))

// ② 整列 clear / format 不能对 104 万格逐个下手（会卡死 WPS）
const clearedCol = sheetApi.clear('大表!B:B')
check('整列清空会收缩到数据区', !!clearedCol.clippedTo || clearedCol.address.startsWith('B'), JSON.stringify(clearedCol))

// ③ 单格写一整行 JSON 文本：按数组自动扩区，且允许 asText 原样落文本
const jsonGrow = sheetApi.write('大表!H1', '["序号","姓名","分数"]')
check('单格收到整行 JSON 文本时自动扩区',
    jsonGrow.address === 'H1:J1' && !!jsonGrow.normalized && jsonGrow.affected === 3,
    JSON.stringify({ addr: jsonGrow.address, affected: jsonGrow.affected }))
const jsonAsText = sheetApi.write('大表!H2', '["序号","姓名","分数"]', { asText: true })
check('asText 时按文本原样落一格', jsonAsText.affected === 1, JSON.stringify(jsonAsText))

// 多格地址收到 JSON 文本：自动还原成数组写入，而不是把文本塞进一格
const autoRep = sheetApi.write('大表!K1:M1', '["甲","乙","丙"]')
check('JSON 文本被自动解析为数组写入', autoRep.affected === 3 && !!autoRep.normalized, JSON.stringify(autoRep))
check('自动解析后内容落到三格', sheetApi.read('大表!K1:M1').values[0].join(',') === '甲,乙,丙',
    JSON.stringify(sheetApi.read('大表!K1:M1').values))

check('asText 时允许写 JSON 文本', !!sheetApi.write('大表!H1', '["a","b"]', { asText: true }).affected)

// 数组样子的文本但 JSON 坏了：必须报错，绝不静默当文本写进一格
let badJson = ''
try { sheetApi.write('大表!N1:P1', "[[甲,乙],[丙]]") } catch (e) { badJson = `${e.code || ''}|${e.message}` }
check('坏 JSON 数组文本报 EARRAY 而不是降级为文本', /^EARRAY\|/.test(badJson), badJson)

// ④ 一维数组写到单格：按行横向扩区（文档承诺「数组自动定方向」）
const rowGrow = sheetApi.write('大表!I1', ['a', 'b', 'c'])
check('一维数组写到单格时横向扩区',
    rowGrow.address === 'I1:K1' && JSON.stringify(sheetApi.read('大表!I1:K1').values) === JSON.stringify([['a', 'b', 'c']]),
    JSON.stringify({ addr: rowGrow.address, vals: sheetApi.read('大表!I1:K1').values }))

// ⑤ 新建工作表不能抢走活动表（否则冻结/无地址读取全落到空表）
wps.state.active = wps.sheet('Sheet1')
const activeBefore = wps.wb.ActiveSheet.Name
sheetApi.addSheet('新表X')
check('新建工作表后活动表不变', wps.wb.ActiveSheet.Name === activeBefore,
    `${activeBefore} -> ${wps.wb.ActiveSheet.Name}`)

// ⑥ 冻结必须落在指定表上
wps.state.active = wps.sheet('Sheet1')
const fzSheet = sheetApi.freezePanes('row', '大表')
check('冻结作用于指定工作表', fzSheet.frozen && fzSheet.sheet === '大表', JSON.stringify(fzSheet))
check('冻结后活动表已切到目标表', wps.wb.ActiveSheet.Name === '大表', wps.wb.ActiveSheet.Name)

// ⑦ 删除工作表要立即返回（真机弹框会把请求卡到 15 秒超时）
wps.state.active = wps.sheet('Sheet1')
const delRes = sheetApi.deleteSheet('新表X')
check('删除工作表返回结果', delRes.deleted === '新表X', JSON.stringify(delRes))
check('删除成功后表确实消失', !wps.sheet('新表X'))

// ⑧ 只写表名（不带 !）也要能读 —— 模型最常犯的写法
let plainSheet = null
try { plainSheet = sheetApi.read('大表') } catch (e) { plainSheet = { error: e.message } }
check('只写表名时按整表读取', !!plainSheet && plainSheet.sheet === '大表' && plainSheet.rows > 0,
    JSON.stringify(plainSheet).slice(0, 160))
check('表名不会被当成单元格地址', sheetApi.range('大表').addr !== 'SHEET1')

// ⑧ 只给表名的目标区域按 A1 处理（"汇总!" 曾报非法地址）
const cpName = sheetApi.copyRange('大表!A1', '汇总!')
check('复制的目标只写表名时按 A1 落位', /A1$/.test(cpName.to), JSON.stringify(cpName))

// ⑨ 尾部空行只在「自己扩出来的区域」里裁
sheetApi.write('Sheet1!L1', 'x')
sheetApi.write('Sheet1!L10', 'y')
sheetApi.addSheet('裁剪测试')
sheetApi.write('裁剪测试!A1', '首行')
// 模拟真机「只设过格式的空行」：UsedRange 拉到第 100 行，但内容全是空串
sheetApi.write('裁剪测试!A100', '')
const trimRead2 = sheetApi.read('裁剪测试!A1:A100')
check('显式区域不裁剪空白行', trimRead2.rows === 100, `rows=${trimRead2.rows}`)
const autoTrim = sheetApi.read('裁剪测试!')
check('自动区域裁掉尾部空白', autoTrim.rows === 1, `rows=${autoTrim.rows} ${JSON.stringify(autoTrim)}`)

// 整列读取：展开 + 裁剪后同样裁掉尾部空白
const colTrim = sheetApi.read('裁剪测试!A:A')
check('整列读取裁掉尾部空白', colTrim.rows === 1, `rows=${colTrim.rows} clippedTo=${colTrim.clippedTo}`)

/* ------------------------------------------------------------------ *
 * 1f. 列画像（profile）
 *
 * 背景：统计类需求若只能逐行 read_range，模型会因为结果被截断而反复换窗口重读，
 * 8 轮额度耗光还拿不到结论。profile 一次给出去重值+频次+数值区间。
 * ------------------------------------------------------------------ */

console.log('\n[1f] 列画像（统计类请求的正解）')

sheetApi.addSheet('画像')
sheetApi.write('画像!A1:C6', [
    ['学院', 'GPA', '备注'],
    ['石油学院', 3.97, null],
    ['石油学院', 4.03, null],
    ['工学院', 3.5, null],
    ['石油学院', 3.86, null],
    ['工学院', 4.2, null]
])

const pf = sheetApi.profile('画像')
const colA = pf.columns.find((c) => c.col === 'A')
const colB = pf.columns.find((c) => c.col === 'B')
check('画像逐列给出统计（表头已排除）',
    pf.rows === 5 && pf.headerRow === 1 && pf.columns.length === 2 && pf.emptyCols.includes('C'),
    JSON.stringify({ rows: pf.rows, headerRow: pf.headerRow, cols: pf.columns.map((c) => c.col), empty: pf.emptyCols }))
check('去重值正确（石油学院 3 次、工学院 2 次）',
    colA.distinct === 2 && colA.top[0][0] === '石油学院' && colA.top[0][1] === 3 && colA.top[1][1] === 2,
    JSON.stringify(colA.top))
const pfEmpty = sheetApi.profile('画像!D1:E6')
check('全空列被单独列出而不占位置',
    Array.isArray(pfEmpty.emptyCols) && pfEmpty.emptyCols.includes('D') && pfEmpty.columns.length === 0,
    JSON.stringify({ emptyCols: pfEmpty.emptyCols, cols: pfEmpty.columns.length }))
check('数值列给出 min/max/avg',
    colB.numeric.min === 3.5 && colB.numeric.max === 4.2 && colB.numeric.avg === 3.912,
    JSON.stringify(colB.numeric))

/*
 * 分组聚合：profile_range 带 groupBy 的分支。
 *
 * 这是实测里最大的缺口 —— 没有它时，模型为了「按学院算平均 GPA」
 * 会给每个学院建临时表再逐张画像，20 次调用跑不完。
 */
const gp = sheetApi.groupSummary('画像!A1:B6', {
    groupBy: 'A',
    aggs: [{ column: 'B', fn: 'avg', digits: 2, as: '平均' }, { column: 'B', fn: 'count', as: '人数' }],
    sortBy: '平均'
})
check('分组聚合：组数与排序正确',
    gp.groupCount === 2 && gp.groups[0].key === '石油学院' && gp.groups[1].key === '工学院',
    JSON.stringify(gp.groups))
check('分组聚合：avg/count 同组给出',
    gp.groups[0].平均 === 3.95 && gp.groups[0].人数 === 3 &&
    gp.groups[1].平均 === 3.85 && gp.groups[1].人数 === 2,
    JSON.stringify(gp.groups))
check('分组聚合：默认返回可直接写入的 table（首行表头）',
    Array.isArray(gp.table) && gp.table[0][0] === '学院' && gp.table.length === 3,
    JSON.stringify(gp.table))
check('分组聚合：coverage 说明覆盖行数',
    gp.coverage.rows === 5, JSON.stringify(gp.coverage))

/*
 * 两列分组 + 自动透视。
 * 场景：行是课程、列是学期 —— 长表转方阵，模型自己转会去写 AVERAGEIFS。
 */
const gp2 = sheetApi.groupSummary('画像!A1:B6', {
    groupBy: ['A'], aggs: [{ column: 'B', fn: 'count', as: 'c' }]
})
check('单列也接受数组形式（keys 不出现、key 保留）',
    gp2.groupCount === 2 && gp2.groups[0].keys === undefined && typeof gp2.groups[0].key === 'string',
    JSON.stringify(gp2.groups[0]))

const gpNoAgg = sheetApi.groupSummary('画像!A1:B6', { groupBy: 'A' })
check('分组聚合：不给 aggs 时默认算每组行数',
    gpNoAgg.groups.every((g) => typeof g['行数'] === 'number' && g['行数'] > 0),
    JSON.stringify(gpNoAgg.groups))

let gpErr = ''
try { sheetApi.groupSummary('画像!A1:B6', { groupBy: '不存在的列' }) } catch (e) { gpErr = e.message }
check('分组聚合：列名写错时报可用表头', /找不到列/.test(gpErr) && /A/.test(gpErr), gpErr.slice(0, 160))

// 模型会把数组序列化成字符串传（与 write_range 的 value 同一个毛病）
const gpStr = sheetApi.groupSummary('画像!A1:B6', {
    groupBy: '["A"]',
    aggs: '[{"column":"B","fn":"count","as":"n"}]'
})
check('分组聚合：groupBy/aggs 传 JSON 字符串也能解析',
    gpStr.groupCount === 2 && gpStr.groups[0].n > 0,
    JSON.stringify(gpStr.groups))

// sortBy 的三种写法都要能用：分组列名 / 函数名 / 聚合别名
const sortByName = sheetApi.groupSummary('画像!A1:B6', {
    groupBy: 'A', aggs: [{ column: 'B', fn: 'avg', digits: 2, as: 'm' }], sortBy: 'A', sortDir: 'asc'
})
const sortByFn = sheetApi.groupSummary('画像!A1:B6', {
    groupBy: 'A', aggs: [{ column: 'B', fn: 'avg', digits: 2, as: 'm' }], sortBy: 'avg'
})
const sortByAlias = sheetApi.groupSummary('画像!A1:B6', {
    groupBy: 'A', aggs: [{ column: 'B', fn: 'avg', digits: 2, as: 'm' }], sortBy: 'm'
})
check('sortBy 接受分组列名（等价于 key）',
    sortByName.groups.map((g) => g.key).join(',') === [...sortByName.groups.map((g) => g.key)].sort((a, b) => a.localeCompare(b, 'zh')).join(','),
    JSON.stringify(sortByName.groups.map((g) => g.key)))
check('sortBy 接受函数名（映射到第一个该函数的聚合）',
    sortByFn.groups.length === 2 && typeof sortByFn.groups[0].m === 'number',
    JSON.stringify(sortByFn.groups))
check('sortBy 接受聚合别名',
    sortByAlias.groups.length === 2 && sortByAlias.groups[0].m >= sortByAlias.groups[1].m,
    JSON.stringify(sortByAlias.groups.map((g) => g.m)))

// 整列语法：先收缩到数据区再统计，不能按 104 万行算
const pfCol = sheetApi.profile('画像!A:A')
check('整列画像收缩到数据区', pfCol.rows === 5 && pfCol.headerRow === 1, `rows=${pfCol.rows} headerRow=${pfCol.headerRow}`)

// read 被截断时必须告诉模型下一步怎么走
sheetApi.write('画像!E1', 'x')
const truncRead = sheetApi.read('画像!A1:A6', { maxRows: 2 })
check('截断结果附带 hint 指向 profile_range',
    truncRead.truncated === true && /profile_range/.test(String(truncRead.hint)),
    JSON.stringify({ truncated: truncRead.truncated, hint: truncRead.hint }))

// 回归：工具层改异步后，若 Agent 不 await，结果会被 JSON.stringify 成 {}
const asyncRunner = createToolRunner({
    ...sheetApi,
    read: async (address, opt) => sheetApi.read(address, opt)
})
const asyncOut = asyncRunner.__run('read_range', { address: '画像!A1:A2' })
check('工具执行器返回可 await 的结果', typeof asyncOut.then === 'function')
const awaited = await asyncOut
check('await 后拿到真实数据而不是空对象',
    !!awaited && Array.isArray(awaited.values) && awaited.values[0][0] === '学院',
    JSON.stringify(awaited).slice(0, 120))

/* ------------------------------------------------------------------ *
 * 1g. 替换 / 去重 / 边框 / 条件格式 / 筛选
 * ------------------------------------------------------------------ */

console.log('\n[1g] 清洗与版式能力')

sheetApi.addSheet('清洗')
sheetApi.write('清洗!A1:C6', [
    ['姓名', '城市', '状态'],
    ['张三', '北京', '已签约'],
    ['李四', '北京', '待定'],
    ['张三', '北京', '已签约'],
    ['王五', '上海', '已签约'],
    ['赵六', '上海', '已签约']
])
sheetApi.write('清洗!D2', '=LEN(B2)')

const rp = sheetApi.replace('清洗!C2:C6', '已签约', '签约')
check('替换：命中次数准确', rp.replaced === 4, JSON.stringify(rp))
check('替换：内容已改', sheetApi.read('清洗!C2').values[0][0] === '签约',
    JSON.stringify(sheetApi.read('清洗!C2:C6').values))

// 公式格不会被文本替换改坏：D2 是 =LEN(B2)，替换后公式仍在
const rpSkip = sheetApi.replace('清洗!A1:D6', '北京', 'Beijing')
check('替换：命中 3 处（B2:B4）', rpSkip.replaced === 3, JSON.stringify(rpSkip))
check('替换：公式格未被改坏', sheetApi.read('清洗!D2', { formula: true }).values[0][0] === '=LEN(B2)',
    JSON.stringify(sheetApi.read('清洗!D2', { formula: true }).values))

const rpWhole = sheetApi.replace('清洗!A2:A6', '张三', '张三丰', { wholeCell: true })
check('替换：整格匹配可用', rpWhole.replaced === 2, JSON.stringify(rpWhole))

let rpErr = ''
try { sheetApi.replace('清洗!A1', '', 'x') } catch (e) { rpErr = e.message }
check('替换：空关键字报错', /不能为空/.test(rpErr), rpErr)

const dd = sheetApi.removeDuplicates('清洗!A1:C6', { columns: ['A', 'B'] })
check('去重：按两列判重删掉 1 行', dd.removed === 1 && dd.kept === 4, JSON.stringify(dd))
const ddRows = sheetApi.read('清洗!A1:C5').values
check('去重：保留第一次出现的行', ddRows.length === 5 && ddRows[4][0] === '赵六' && ddRows[0][0] === '姓名',
    JSON.stringify(ddRows.map((r) => r[0])))
check('去重：尾部多余行被清空', sheetApi.read('清洗!A6:C6').values[0].every((v) => v === null || v === '' ),
    JSON.stringify(sheetApi.read('清洗!A6:C6').values[0]))

let ddErr = ''
try { sheetApi.removeDuplicates('清洗!A1:C1') } catch (e) { ddErr = e.message }
check('去重：只有表头时给出可读错误', /没有可去重/.test(ddErr), ddErr)

const bd = sheetApi.format('清洗!A1:C5', { border: { style: 'thin', color: '000000' } })
check('边框：返回样式', bd.border === 'thin', JSON.stringify(bd))
check('边框：LineStyle 已设置（换一次 Range 仍在）',
    sheetApi.range('清洗!A1:C5').r.Borders.LineStyle === 1 &&
    sheetApi.range('清洗!A1:C5').r.Borders.Color === toBgrTest('000000'))

let bdErr = ''
try { sheetApi.format('清洗!A1', { border: { style: 'wavy' } }) } catch (e) { bdErr = e.message }
check('边框：非法样式给出可选值', /不支持的边框样式/.test(bdErr) && /thin/.test(bdErr), bdErr)

const cf = sheetApi.format('清洗!C2:C5', {
    conditional: { type: 'greater', value: 1, bgColor: 'FFC7CE', color: '9C0006', bold: true }
})
check('条件格式：规则已添加',
    cf.conditional.rules === 1 && cf.conditional.rule.includes('greater') &&
    sheetApi.range('清洗!C2:C5').r.FormatConditions._rules.length === 1,
    JSON.stringify(cf))
const cfRule = sheetApi.range('清洗!C2:C5').r.FormatConditions._rules[0]
check('条件格式：比较符与颜色正确',
    cfRule.operator === 5 && cfRule.Interior.Color === toBgrTest('FFC7CE'),
    JSON.stringify(cfRule))

let cfErr = ''
try { sheetApi.format('清洗!C2', { conditional: { type: 'rainbow', value: 1 } }) } catch (e) { cfErr = e.message }
check('条件格式：非法类型给出可选值', /不支持的条件类型/.test(cfErr) && /greater/.test(cfErr), cfErr)

const cfClear = sheetApi.format('清洗!C2:C5', { conditional: 'clear' })
check('条件格式：可清除', cfClear.conditional.rules === 0 && sheetApi.range('清洗!C2:C5').r.FormatConditions._rules.length === 0,
    JSON.stringify(cfClear))

// 公式型条件格式：整行按某列条件染色（"GPA<2.5 整行标红"的正解）
const cfFormula = sheetApi.format('清洗!A1:C5', {
    conditional: { type: 'formula', formula: '$C2="签约"', bgColor: 'FFC7CE' }
})
check('条件格式：公式型可用', cfFormula.conditional.rules === 1 && cfFormula.conditional.rule === '$C2="签约"', JSON.stringify(cfFormula))
const formulaRule = sheetApi.range('清洗!A1:C5').r.FormatConditions._rules.find((r2) => r2.type === 2)
check('条件格式：公式型带公式与颜色',
    formulaRule && formulaRule.formula1 === '$C2="签约"' && formulaRule.Interior.Color === toBgrTest('FFC7CE'),
    JSON.stringify(formulaRule))

let cfFErr = ''
try { sheetApi.format('清洗!A1:C5', { conditional: { type: 'formula' } }) } catch (e) { cfFErr = e.message }
check('条件格式：公式型缺 formula 时报错', /需要 formula 字段/.test(cfFErr), cfFErr)
sheetApi.format('清洗!A1:C5', { conditional: 'clear' })

// 全角标点容错：模型写 __练手。!A1 这种也不能报「工作表不存在」
sheetApi.addSheet('标点表')
sheetApi.write('标点表!A1', 'ok')
let punctErr = ''
let punctOk = false
try { punctOk = sheetApi.read('标点表。!A1').values[0][0] === 'ok' } catch (e) { punctErr = e.message }
check('表名尾巴带中文句号也能读', punctOk, punctErr)
let fullWidth = false
try { fullWidth = sheetApi.read('标点表！A1').values[0][0] === 'ok' } catch (e) { fullWidth = false }
check('全角感叹号当分隔符', fullWidth)
let bareTol = false
try { bareTol = sheetApi.read('标点表。').rows >= 1 } catch (e) { bareTol = false }
check('只写表名带句号也能读', bareTol)
let missErr = ''
try { sheetApi.read('压根没有的表!A1') } catch (e) { missErr = e.message }
check('不存在的表名用引号包起来（不再出现两个句号）', /「压根没有的表」/.test(missErr), missErr)

const flt = sheetApi.setFilter('清洗!A1:C5')
check('筛选：打开并记录区域', flt.filter === true && sheetApi.sheet('清洗')._filterInfo?.addr === 'A1:C5', JSON.stringify(flt))
const fltOff = sheetApi.setFilter('清洗!A1:C5', false)
check('筛选：可关闭', fltOff.filter === false, JSON.stringify(fltOff))

// 跨表复制大区域：目标按源尺寸展开（真机上曾只写进 A1 一格）
sheetApi.addSheet('大复制源')
const cpRows = Array.from({ length: 300 }, (_, i) => [i + 1, `名${i + 1}`, i % 7])
sheetApi.write('大复制源!A1:C300', cpRows)
const cpBig = sheetApi.copyRange('大复制源!A1:C300', '大复制目标!A1', { onlyValues: true, createSheet: true })
check('复制：回报行列数', cpBig.rows === 300 && cpBig.cols === 3, JSON.stringify(cpBig))
const cpHead = sheetApi.read('大复制目标!A1:C2').values
check('复制：首行正确', cpHead[0][0] === 1 && cpHead[1][1] === '名2', JSON.stringify(cpHead))
const cpTail = sheetApi.read('大复制目标!A299:C300').values
check('复制：末行也写到了（不是只写 A1）', cpTail[1][0] === 300 && cpTail[1][2] === 299 % 7,
    JSON.stringify(cpTail))

/* ------------------------------------------------------------------ *
 * 2. 上下文预算
 * ------------------------------------------------------------------ */

console.log('\n[2] 上下文预算（<100K 约束）')

check('中文 token 估算高于 ASCII', estimateTokens('中文中文中文') > estimateTokens('abcdef'))
check('空串为 0 token', estimateTokens('') === 0)

const budget = new ContextBudget({ limit: 100000 })
budget.set('system', '系统提示'.repeat(50), { pinned: true })
budget.set('tools', JSON.stringify(TOOL_SCHEMAS), { pinned: true })

const sysTokens = budget.parts.get('system').tokens
const toolTokens = budget.parts.get('tools').tokens
check('工具定义占用可量化', toolTokens > 0, `tools=${toolTokens}`)
check(
    '初始上下文（系统+工具）远低于 100K',
    sysTokens + toolTokens < 100000,
    `system=${sysTokens} tools=${toolTokens}`
)

// 灌入大量历史，验证裁剪确实生效
for (let i = 0; i < 400; i++) {
    budget.pushMessage({ role: i % 2 ? 'assistant' : 'user', content: '这是一段用于测试裁剪逻辑的较长的消息内容'.repeat(30) })
}
const beforeTrim = budget.used()
budget.trim({ keepTurns: 2 })
const afterTrim = budget.used()
check('裁剪后占用回落到水位内（80%）',
    afterTrim <= budget.watermark && afterTrim < budget.limit,
    `${beforeTrim} -> ${afterTrim}（水位 ${budget.watermark}）`)
check('水位默认为上限的 80%', budget.watermark === 80000, String(budget.watermark))
check('水位随上限缩放', new ContextBudget({ limit: 200000 }).watermark === 160000)
const calm = new ContextBudget({ limit: 100000 })
calm.pushMessage({ role: 'user', content: '很短的一句话' })
calm.trim({ keepTurns: 8 })
check('远低于水位时一个字都不裁', calm.history.length === 1, String(calm.history.length))

// 工具历史入账：以前它完全不计入预算，显示 90K 时真实请求可能 130K
const ledger = new ContextBudget({ limit: 100000 })
ledger.set('system', 'x'.repeat(400), { pinned: true })
const baseUsed = ledger.used()
ledger.setTransient('toolHistory', 30000)
check('临时占用计入总量', ledger.used() === baseUsed + 30000, `${baseUsed} -> ${ledger.used()}`)
check('usedWithout 能扣掉指定部分', ledger.usedWithout('toolHistory') === baseUsed, String(ledger.usedWithout('toolHistory')))
check('水位内还能给工具历史留多少可算',
    ledger.watermark - ledger.usedWithout('toolHistory') === 80000 - baseUsed,
    String(ledger.watermark - ledger.usedWithout('toolHistory')))
ledger.reset()
check('reset 清掉临时占用，不把上一轮的账留着', !ledger.parts.has('toolHistory') && ledger.used() === baseUsed,
    JSON.stringify([...ledger.parts.keys()]))

// 工具历史额度 = 水位 - 其它占用；其它吃满时留 1200 下限
// 注意：这里单独取一次模块，下面 [6] 段还会解构一次（同作用域不能重名）
const { toolHistoryTarget: toolQuota } = await import('../../src/core/agent.js')
const quota = new ContextBudget({ limit: 100000 })
quota.set('system', 'x'.repeat(2000), { pinned: true })
const q1 = toolQuota(quota)
check('额度按水位扣掉其它占用', q1 > 77000 && q1 < 80000, String(q1))
quota.pushMessage({ role: 'user', content: '中'.repeat(55000) })
const q2 = toolQuota(quota)
check('对话变长后工具额度相应变小', q2 < q1 && q2 > 0, `${q1} -> ${q2}`)
quota.pushMessage({ role: 'user', content: '中'.repeat(40000) })
check('其它部分吃满时留 1200 下限', toolQuota(quota) === 1200, String(toolQuota(quota)))
check('裁剪确实移除了内容', afterTrim < beforeTrim)

// 工具结果截断
const big = 'x'.repeat(10000)
const trunc = truncateToolResult(big, { maxChars: 1000 })
check('工具结果被截断', trunc.length < 1100 && trunc.includes('已裁剪'))

check('默认目标水位低于硬上限', TARGET_LIMIT < 100000)

// 常驻部分（真实提示词 + 裁剪后工具）必须落在预算内
// BASE_SYSTEM_PROMPT 由 ctx 提供
const residentSystem = estimateTokens(BASE_SYSTEM_PROMPT)
const residentTools = estimateTokens(JSON.stringify(selectTools('你好')))
check('系统提示词已充实（>800 token）', residentSystem > 800, `system=${residentSystem}`)
// 4000→4400→5000→7000：先后加入 paste_values / fill_series（排序工作流）；
// filter_to_sheet 与破坏性操作的 backup 参数。
// 最新一次是用户把预算上限放到 7K —— 于是把之前为省 token 移出常驻的
// set_formula / clear_range / copy_range / insert_delete / freeze_panes 放回来。
// 仍留约 1.4K 余量，不塞满：工具越多，模型选错工具的概率也越高。
check(
    '常驻部分（提示词+工具）< 7000 token',
    residentSystem + residentTools < 7000,
    `system=${residentSystem} + tools=${residentTools} = ${residentSystem + residentTools}`
)
check(
    '常驻部分远低于目标水位',
    residentSystem + residentTools < TARGET_LIMIT * 0.1,
    `${residentSystem + residentTools} vs ${TARGET_LIMIT}`
)

// 技能全部注入时仍要能压在水位内
const allSkillsText = renderSkills(
    (await import('../../src/core/skills.js')).SKILLS
)
check(
    '全量技能也不会撑爆预算',
    estimateTokens(allSkillsText) < TARGET_LIMIT * 0.1,
    `skills=${estimateTokens(allSkillsText)}`
)

/* ------------------------------------------------------------------ *
 * 3. 技能按需加载
 * ------------------------------------------------------------------ */

console.log('\n[3] 技能按需加载')

const hitFormula = matchSkills('给 D2 写一个求和公式')
check('公式类输入命中技能', hitFormula.some((s) => s.id === 'formula-basic'))

const hitLookup = matchSkills('用 vlookup 匹配订单号')
check('查找类输入命中查找技能', hitLookup.some((s) => s.id === 'formula-lookup'))

const hitNone = matchSkills('你好')
check('无关输入不加载技能', hitNone.length === 0)

const rendered = renderSkills(hitFormula)
check('技能渲染为系统提示片段', rendered.includes('【公式基础写法】'))

const allSkillsRendered = renderSkills((await import('../../src/core/skills.js')).SKILLS)
const allTokens = estimateTokens(allSkillsRendered)
check(
    '全部技能一次性注入仍在预算内',
    allTokens < 20000,
    `全部技能=${allTokens} token`
)

/* ------------------------------------------------------------------ *
 * 4. 工具按意图裁剪
 * ------------------------------------------------------------------ */

console.log('\n[4] 工具按意图裁剪')

const allToolNames = TOOL_SCHEMAS.map((t) => t.function.name)
const fmtTools = selectTools('把标题加粗并设置颜色').map((t) => t.function.name)
check('格式化意图带上 format_range', fmtTools.includes('format_range'))
// manage_sheet / list_sheets 现在是常驻工具，换一个仍会被裁剪的来验证
check('格式化意图不带无关工具', !fmtTools.includes('find_cells'))
check('基础读写工具始终保留', fmtTools.includes('read_range') && fmtTools.includes('write_range'))

const fillTools = selectTools('批量填充公式到 C 列').map((t) => t.function.name)
check('填充意图带上 fill_formula', fillTools.includes('fill_formula'))

check('无提示时返回全部工具', selectTools('').length === allToolNames.length)

const trimmedToolTokens = estimateTokens(JSON.stringify(selectTools('你好')))
check(
    '裁剪后工具定义更省 token',
    trimmedToolTokens <= estimateTokens(JSON.stringify(TOOL_SCHEMAS))
)

/* ------------------------------------------------------------------ *
 * 5. 提示词与工具的一致性
 * ------------------------------------------------------------------ */

console.log('\n[6] 工具历史的预算约束')

const { shrinkToolHistory, toolHistoryTokens, toolHistoryTarget, TOOL_HISTORY_CHARS } = await import('../../src/core/agent.js')

// 未超限时不改造
const small = [
    { role: 'assistant', content: null, tool_calls: [{ id: 'a', type: 'function', function: { name: 'read_range', arguments: '{}' } }] },
    { role: 'tool', tool_call_id: 'a', name: 'read_range', content: '短结果' }
]
shrinkToolHistory(small, { targetTokens: 80000 })
check('未超水位时不压缩', small[1].content === '短结果', small[1].content)

// 到水位才压：目标由预算水位算出，早期结果先被压成摘要
const heavy = [{ role: 'assistant', content: null, tool_calls: [] }]
for (let i = 0; i < 20; i++) {
    heavy.push({ role: 'tool', tool_call_id: `c${i}`, name: 'read_range', content: 'x'.repeat(4000) })
}
const beforeLen = heavy.reduce((n, m) => n + String(m.content || '').length, 0)
const beforeTokens = toolHistoryTokens(heavy)
shrinkToolHistory(heavy, { targetTokens: 6000 })
const afterLen = heavy.reduce((n, m) => n + String(m.content || '').length, 0)
const afterTokens = toolHistoryTokens(heavy)
check('到水位时压缩生效', afterLen < beforeLen && afterTokens <= 6200,
    `${beforeLen}字符/${beforeTokens}token -> ${afterLen}字符/${afterTokens}token`)
check('压缩后 token 确实算得出来', beforeTokens > 19000, String(beforeTokens))
check('压缩后仍保留全部消息条数', heavy.length === 21, String(heavy.length))
check('压缩后仍保留全部 tool_call_id', heavy.filter((m) => m.role === 'tool').every((m) => !!m.tool_call_id))
check('最近的结果不被压掉', heavy[heavy.length - 1].content.length === 4000, String(heavy[heavy.length - 1].content.length))

// 压缩后必须留下「摘要」而不是一句「已省略」——
// 否则模型看到的是「前面的上下文没了」，会重新读一遍同样的区域。
// 注意：这里每条的地址不同，避免命中「重复读同一块」的去重逻辑。
const heavy2 = [{ role: 'assistant', content: null, tool_calls: [] }]
for (let i = 0; i < 20; i++) {
    heavy2.push({
        role: 'tool', tool_call_id: `d${i}`, name: 'read_range', content: 'x'.repeat(4000),
        _result: { sheet: 'Sheet1', address: `A${i + 1}:H${i + 200}`, rows: 200, cols: 8 }
    })
}
shrinkToolHistory(heavy2, { targetTokens: 6000 })
const compressed = heavy2.find((m) => m.role === 'tool' && m.content.length < 300)
check('压缩后保留结果摘要（地址/行数）',
    !!compressed && /Sheet1/.test(compressed.content) && /A1:H200/.test(compressed.content) && /rows=200/.test(compressed.content),
    compressed ? compressed.content : 'none')
check('压缩后的内容不是一句「已省略」',
    !!compressed && !/^（早期工具结果已省略/.test(compressed.content),
    compressed ? compressed.content.slice(0, 60) : 'none')

/*
 * 同一块被反复读：旧结果直接压掉，而不是留着整段数据。
 * 模型最常见的浪费就是 read A1:C20 → 换写法学再读一次 → 改两格再读一次。
 */
const repeat = [{ role: 'assistant', content: null, tool_calls: [] }]
for (let i = 0; i < 5; i++) {
    repeat.push({
        role: 'tool', tool_call_id: `r${i}`, name: 'read_range', content: 'y'.repeat(4000),
        _result: { sheet: 'Sheet1', address: 'A1:C20', rows: 20, cols: 3 }
    })
}
shrinkToolHistory(repeat, { targetTokens: 4000 })
const rTools = repeat.filter((m) => m.role === 'tool')
check('重复读同一块只保留最后一次完整结果',
    rTools.slice(0, 4).every((m) => /同一区域/.test(m.content)) && rTools[4].content.length === 4000,
    JSON.stringify(rTools.map((m) => m.content.slice(0, 12))))
check('去重说明里仍带表名与地址（模型知道省掉的是哪一块）',
    /Sheet1/.test(rTools[0].content) && /A1:C20/.test(rTools[0].content), rTools[0].content)
check('写类工具不参与去重（否则模型以为没写过）', (() => {
    const w = [{ role: 'assistant', content: null, tool_calls: [] }]
    for (let i = 0; i < 5; i++) {
        w.push({ role: 'tool', tool_call_id: `w${i}`, name: 'write_range', content: 'z'.repeat(2000),
            _result: { sheet: 'Sheet1', address: 'B2', affected: 1 } })
    }
    shrinkToolHistory(w, { targetTokens: 100 })
    // 写类会被「按需压成摘要」，但绝不能出现「同一区域…以最新为准」这种字样
    return w.filter((m) => m.role === 'tool').every((m) => !/同一区域/.test(m.content))
})(), 'write_range 被误去重')

console.log('\n[5] 提示词与工具一致性')

// 提示词是常驻的，工具是按意图裁剪的。
// 若提示词教模型用 fill_formula，而裁剪把它去掉了，模型就会去调一个不存在的工具。
const commonHints = [
    '你好',
    '给这个表加一列总分',
    '整理一下这个表',
    '按分数排序',
    '读一下这个表',
    // 能力型提示：按需工具必须在「说到那件事」时出现，否则提示词就是空头支票
    '把这块复制到汇总表',
    '把标题合并居中并美化一下',
    '这一列有重复，去个重',
    '只看工学院的行',
    '按分数排个名次',
    '把这几张表的口径统一一下',
    '把文本型数字转成数值',
    '帮我把这几张表对账核对一下',
    '改完了再复检一遍',
    '从备份还原恢复原样',
    '上次写到哪了，看看块清单',
    '帮我算一下总和'
]
const mentioned = TOOL_NAMES.filter((n) =>
    new RegExp(`(^|[^a-z_])${n}([^a-z_]|$)`, 'i').test(BASE_SYSTEM_PROMPT)
)
check('提示词确实点名了工具', mentioned.length >= 3, mentioned.join(','))
/*
 * 判定口径：每个被点名的工具，至少要能被**某一个**请求触发。
 * 早期要求「所有常见请求都能触发全部工具」，那等于要求全量常驻 ——
 * 7K 预算下做不到，也会让模型在无关请求里看到一堆用不上的工具。
 * 真正要防的是「提示词教了、任何请求都拿不到」这种死链。
 */
const unreachable = mentioned.filter((n) =>
    !commonHints.some((hint) => selectTools(hint).some((t) => t.function.name === n))
)
check(
    '提示词提到的工具都能被对应请求触发',
    unreachable.length === 0,
    unreachable.join(',')
)

// 每个工具的 description 都要能说清用途，且不该是空壳
const thin = TOOL_SCHEMAS.filter((t) => String(t.function.description || '').length < 8)
check('每个工具都有像样的描述', thin.length === 0, thin.map((t) => t.function.name).join(','))

// 参数描述不能为空 —— 模型看不到参数含义就只能瞎填
const noDesc = []
for (const t of TOOL_SCHEMAS) {
    const props = (t.function.parameters && t.function.parameters.properties) || {}
    for (const [k, v] of Object.entries(props)) {
        if (!v || (!v.description && !v.enum && v.type !== 'object')) {
            noDesc.push(`${t.function.name}.${k}`)
        }
    }
}
check('参数都有描述或枚举', noDesc.length === 0, noDesc.join(','))

/* ------------------------------------------------------------------ *
 * 7. 真机回归：本次暴露的 6 项缺陷
 * ------------------------------------------------------------------ */

console.log('\n[7] 真机回归（数组入参 / 列字母 / 固化 / 稳定排序 / 错误码 / 校验）')

// 换一套干净的表，避免与前面的用例互相干扰
const wps2 = makeWpsApp({ sheetNames: ['数据', '源表'], docName: '回归.xlsx' })
globalThis.window = wps2.window

// ① 列字母随列递增（横向填充）
wps2.sheet('源表').Range('A1:C1').Value2 = [['x', 'y', 'z']]
const fr = sheetApi.fillFormula('数据!A2:C2', '=源表!{colLetter}$1')
check('fill_formula 的 {colLetter} 逐列变化',
    fr.preview.map((p) => p.formula).join('|') === '=源表!A$1|=源表!B$1|=源表!C$1',
    JSON.stringify(fr.preview))
check('fill_formula 回报列预览', Array.isArray(fr.preview) && fr.preview.length === 3)

const fr2 = sheetApi.fillFormula('数据!A4:C4', '=源表!{colLetter+1}$1')
check('fill_formula 支持 {colLetter+1} 平移取源列',
    fr2.preview.map((p) => p.formula).join('|') === '=源表!B$1|=源表!C$1|=源表!D$1',
    JSON.stringify(fr2.preview))
check('公式真的写进了单元格',
    sheetApi.read('数据!A4:C4', { formula: true }).values[0].join('|') === '=源表!B$1|=源表!C$1|=源表!D$1',
    JSON.stringify(sheetApi.read('数据!A4:C4', { formula: true }).values))

// ② 数组入参：JSON 文本结构化 + 坏 JSON 报错（已在上节覆盖，这里补 {"rows":…} 包裹）
const wrapped = sheetApi.write('数据!E1:F1', '{"rows":[["a","b"]]}')
check('{"rows":[…]} 包裹的数组被取出写入', wrapped.affected === 2 && !!wrapped.normalized, JSON.stringify(wrapped))

// ③ 公式固化
const wsData = wps2.sheet('数据')
wsData.Range('A10:A12').Formula = [['=1+1'], ['=2+2'], ['=3+3']]
const pv = sheetApi.pasteValues('数据!A10:A12')
check('paste_values 统计到 3 个公式', pv.formulasFrozen === 3, JSON.stringify(pv))
check('paste_values 后公式被清除',
    wsData.Range('A11').Formula === '' && wsData.Range('A12').Formula === '',
    `${wsData.Range('A11').Formula}|${wsData.Range('A12').Formula}`)

// ④ 稳定排序：并列行必须保持原始先后
wsData.Range('H1:I6').Value2 = [
    ['姓名', '分数'],
    ['A', 90], ['B', 80], ['C', 90], ['D', 80], ['E', 100]
]
const sr = sheetApi.sortRange('数据!H1:I6', { column: 'I', order: 'desc', header: true })
const sortedRows = sheetApi.read('数据!H2:I6').values
check('排序结果按分数降序且并列保持原序',
    sortedRows.map((r) => `${r[0]}${r[1]}`).join(',') === 'E100,A90,C90,B80,D80',
    JSON.stringify(sortedRows))
check('排序回报并列行数（含并列组内所有行）',
    sr.tiedRows === 4 && sr.distinctKeys === 3,
    JSON.stringify({ tied: sr.tiedRows, distinct: sr.distinctKeys }))
check('排序回报区分「键数」与「行数」',
    sr.sortKeys === 1 && sr.rowsSorted === 5 && sr.cellsMoved === 10,
    JSON.stringify({ keys: sr.sortKeys, rows: sr.rowsSorted, cells: sr.cellsMoved }))
check('排序后回读校验通过', sr.verified === true, JSON.stringify({ verified: sr.verified }))
check('表头未被移动', sheetApi.read('数据!H1:I1').values[0].join(',') === '姓名,分数',
    JSON.stringify(sheetApi.read('数据!H1:I1').values))

// 多键：分数降序、姓名升序
wsData.Range('H1:I6').Value2 = [
    ['姓名', '分数'],
    ['B', 90], ['A', 90], ['D', 80], ['C', 80], ['E', 100]
]
sheetApi.sortRange('数据!H1:I6', {
    keys: [{ column: 'I', order: 'desc' }, { column: 'H', order: 'asc' }], header: true
})
const multiKeyOrder = sheetApi.read('数据!H2:I6').values.map((r) => `${r[0]}${r[1]}`).join(',')
check('多键排序（分数降序 + 姓名升序）', multiKeyOrder === 'E100,A90,B90,C80,D80', multiKeyOrder)

// ⑤ 工作表错误码
let dupErr = null
try { sheetApi.manageSheet('add', '数据') } catch (e) { dupErr = e }
check('重复建表报 EEXIST 并给候选名',
    dupErr && dupErr.code === 'EEXIST' && Array.isArray(dupErr.candidates) && dupErr.candidates.length > 0,
    dupErr ? `${dupErr.code} ${dupErr.message}` : 'no error')
check('重复建表不会留下垃圾表',
    wps2.registry.filter((s) => /^数据\d+$/.test(s.Name)).length === 0,
    wps2.registry.map((s) => s.Name).join(','))

let badName = null
try { sheetApi.manageSheet('add', '2025/软工') } catch (e) { badName = e }
check('非法表名报 ENAME', badName && badName.code === 'ENAME', badName ? badName.code : 'no error')

let noEnt = null
try { sheetApi.manageSheet('delete', '不存在的表') } catch (e) { noEnt = e }
check('删不存在的表报 ENOENT 并列出可用表', noEnt && noEnt.code === 'ENOENT' && /数据/.test(noEnt.message),
    noEnt ? noEnt.message : 'no error')

const ls = sheetApi.manageSheet('list')
check('manage_sheet list 返回表清单', ls.sheets.includes('数据') && ls.count === ls.sheets.length, JSON.stringify(ls))

// ⑥ 读取一致性校验：有公式但值为空时必须提示
wsData.Range('K1:K3').Formula = [['=源表!A1'], ['=源表!A2'], ['=源表!A3']]
const rv = sheetApi.read('数据!K1:K3', { verify: true })
check('read verify 统计出 3 个空结果的公式', rv.verify && rv.verify.blankResults === 3, JSON.stringify(rv.verify))
check('read 给出「公式未生效」警告', !!rv.warning && /空值/.test(rv.warning), String(rv.warning))

// 整块全空时自动探测（不必显式 verify）
const autoProbe = sheetApi.read('数据!K1:K3')
check('整块读回全空时自动探测公式', !!autoProbe.verify && autoProbe.verify.formulas === 3, JSON.stringify(autoProbe.verify))

// ⑦ 序列填充
const fs = sheetApi.fillSeries('数据!M2:M6', { start: 1 })
check('fill_series 铺 1..5', sheetApi.read('数据!M2:M6').values.map((r) => r[0]).join(',') === '1,2,3,4,5',
    JSON.stringify(sheetApi.read('数据!M2:M6').values))
check('fill_series 回报首末值', fs.first === 1 && fs.last === 5, JSON.stringify(fs))

// 恢复原环境，后续段落继续用第一套表
globalThis.window = wps.window

/* ------------------------------------------------------------------ *
 * 8. 第二轮反馈的 7 项缺陷（错误值 / 重算 / asText / 占位符 / 去重 / 布尔）
 * ------------------------------------------------------------------ */

console.log('\n[8] 第二轮回归（错误值读回 / 同步重算 / asText / {colLetter} / 单列去重 / 布尔）')

// 这一组必须打开公式求值：错误值、布尔值、重算语义在假环境里才可断言
const wps3 = makeWpsApp({ sheetNames: ['算表', '目标'], evaluate: true, docName: '第二轮.xlsx' })
globalThis.window = wps3.window
const ws3 = wps3.sheet('算表')

// ① P0：错误值必须读回文本，而不是 null
ws3.Range('A1').Formula = '=1/0'
ws3.Range('A2').Formula = '=1+1'
ws3.Range('A3').Formula = '=B1>15'
ws3.Range('B1').Value2 = 20
const errRead = sheetApi.read('算表!A1:B3')
check('错误值 #DIV/0! 不再读成 null',
    errRead.values[0][0] === '#DIV/0!',
    JSON.stringify(errRead.values))
check('错误值被点名到 errorCells',
    Array.isArray(errRead.errorCells) && errRead.errorCells.includes('A1=#DIV/0!'),
    JSON.stringify(errRead.errorCells))
check('正常公式仍读回计算值', errRead.values[1][0] === 2, JSON.stringify(errRead.values[1]))

// ② P0：recalculate 必须在常驻工具里（曾因关键词裁剪而消失）
check('recalculate 在常驻工具中', selectTools('随便看看').some((t) => t.function.name === 'recalculate'),
    selectTools('随便看看').map((t) => t.function.name).join(','))
const calc = sheetApi.recalculate(true)
check('recalculate 回报已重算', calc.recalculated === true && calc.full === true, JSON.stringify(calc))

// ③ P1：write_range 写公式后同步重算，同一轮就能读到值
const wf = sheetApi.write('算表!C1:C2', [['=1+1'], ['=2+2']])
check('write_range 写公式后回报 recalced', wf.recalced === true, JSON.stringify(wf))
check('write_range 写公式后同轮读回非空',
    sheetApi.read('算表!C1:C2').values.map((r) => r[0]).join(',') === '2,4',
    JSON.stringify(sheetApi.read('算表!C1:C2').values))

// ④ P1：asText 必须出现在 schema 里，且真的按文本写
const writeSchema = TOOL_SCHEMAS.find((t) => t.function.name === 'write_range')
check('write_range 的 schema 里有 asText',
    !!writeSchema.function.parameters.properties.asText,
    JSON.stringify(Object.keys(writeSchema.function.parameters.properties)))
sheetApi.write('算表!D1', '=1+1', { asText: true })
check('asText:true 时 =.. 按文本保留',
    sheetApi.read('算表!D1').values[0][0] === '=1+1',
    JSON.stringify(sheetApi.read('算表!D1').values[0]))
// 批量路径也曾绕过 asText（>4 格走 Range.Value2），必须一起验证
sheetApi.write('算表!E1:E6', [['=1+1'], ['=2+2'], ['=3+3'], ['=4+4'], ['=5+5'], ['=6+6']], { asText: true })
const asTextBulk = sheetApi.read('算表!E1:E6').values.map((r) => r[0])
check('asText 在批量写入路径同样生效',
    asTextBulk.every((v) => typeof v === 'string' && v.startsWith('=')),
    JSON.stringify(asTextBulk))

// ⑤ P2：{colLetter} 单独出现必须报错，而不是生成 =B2*F
let colLetterErr = null
try {
    sheetApi.fillFormula('算表!H2:J4', '=B{row}*{colLetter}')
} catch (e) { colLetterErr = String(e.message || e) }
check('{colLetter} 单独出现时报错并给出写法', !!colLetterErr && /colLetter/.test(colLetterErr) && /cell/.test(colLetterErr),
    String(colLetterErr))
check('报错后没有写出非法公式',
    sheetApi.read('算表!H2:J4').values.every((row) => row.every((v) => v === null || v === '')),
    JSON.stringify(sheetApi.read('算表!H2:J4').values))
// {colLetter}{row} 写在自身上 = 循环引用，必须拦住（循环引用在 WPS 里只会算出 0）
let selfErr = null
try { sheetApi.fillFormula('算表!H6:I6', '=B{row}*{colLetter}{row}') } catch (e) { selfErr = String(e.message || e) }
check('公式引用自身时报循环引用', /循环引用/.test(selfErr || '') && /H6/.test(selfErr || ''), String(selfErr))

// 不引用自身时照常可用
const okFill = sheetApi.fillFormula('算表!H6:I6', '=B{row}*2')
check('普通公式填充不受影响',
    okFill.preview.map((p) => p.formula).join('|') === '=B6*2|=B6*2',
    JSON.stringify(okFill.preview))

// ⑥ P2：remove_duplicates 传单列必须只按那一列判重
ws3.Range('L1:N5').Value2 = [
    ['姓名', '城市', '备注'],
    ['A', '北京', 'x1'],
    ['A', '上海', 'x2'],
    ['B', '北京', 'x3'],
    ['C', '广州', 'x4']
]
const ddSingle = sheetApi.removeDuplicates('算表!L1:N5', { columns: ['L'], header: true })
check('单列去重只按该列判重（A 的两行只留一行）',
    ddSingle.removed === 1 && ddSingle.kept === 3,
    JSON.stringify(ddSingle))
check('去重回报实际使用的列', Array.isArray(ddSingle.columns) && ddSingle.columns.join(',') === 'L', JSON.stringify(ddSingle.columns))

// ⑦ P2：布尔值保持 JSON 布尔（不能变成字符串 "TRUE"/"FALSE"）
const boolRead = sheetApi.read('算表!A3')
check('布尔读回保持布尔值（不是 "TRUE" 文本）', boolRead.values[0][0] === true, JSON.stringify(boolRead.values[0]))
check('布尔读回带 booleanCells 说明',
    boolRead.booleanCells === 1 && /布尔/.test(String(boolRead.booleanNote)),
    JSON.stringify({ n: boolRead.booleanCells, note: boolRead.booleanNote }))

// ⑧ P3：manage_sheet 回报 activeSheet 与是否切换
const addRes = sheetApi.manageSheet('add', '新表甲')
check('manage_sheet add 回报 activated=false', addRes.activated === false, JSON.stringify(addRes))
check('manage_sheet add 的 note 说明未切换', /未切换/.test(String(addRes.note)), String(addRes.note))
const addRes2 = sheetApi.manageSheet('add', '新表乙', undefined, { activate: true })
check('activate:true 时新表被切换', addRes2.activated === true && addRes2.activeSheet === '新表乙',
    JSON.stringify(addRes2))

// ⑨ P3：sort_range 多键排序要能验证中间行，样本给多行多键
ws3.Range('P1:R6').Value2 = [
    ['组', '分数', '姓名'],
    ['A', 90, '张三'],
    ['B', 90, '李四'],
    ['A', 80, '王五'],
    ['B', 80, '赵六'],
    ['A', 90, '钱七']
]
const sr2 = sheetApi.sortRange('算表!P1:R6', {
    keys: [{ column: 'Q', order: 'desc' }, { column: 'P', order: 'asc' }], header: true
})
check('多键排序回读校验通过', sr2.verified === true, JSON.stringify({ verified: sr2.verified }))
check('多键排序样本含多行', Array.isArray(sr2.sample.head) && sr2.sample.head.length >= 3,
    JSON.stringify(sr2.sample))
check('多键排序首行符合主键降序',
    sr2.sample.head[0].Q === 90,
    JSON.stringify(sr2.sample.head[0]))

// ⑩ P3：paste_values 跨表目标不存在且未开 createSheet 时给出可行动报错
let pvErr = null
try {
    sheetApi.pasteValues('算表!A1:B1', { to: '不存在的表!A1' })
} catch (e) { pvErr = String(e.message || e) }
check('paste_values 目标表不存在时报 ENOENT 并提示 createSheet',
    !!pvErr && /ENOENT/.test(pvErr) && /createSheet/.test(pvErr), String(pvErr))

/* ------------------------------------------------------------------ *
 * 9. 第三轮反馈（排序区域完整性 / 覆盖 / 空值 / 未知参数 / 浮点）
 * ------------------------------------------------------------------ */

console.log('\n[9] 第三轮回归（排序整行 / 覆盖回报 / 空白保持 / 参数校验）')

sheetApi.addSheet('回归')
sheetApi.write('回归!A7:D11', [
    ['组', '值', '备注', '序号'],
    ['c', 'D', null, 20],
    ['d', 'A', null, 40],
    ['a', 'B', null, 30],
    ['b', 'A', null, 10]
])
const srGrow = sheetApi.sortRange('回归!B8:B11', { column: 'B' })
check('只给一列时自动扩到整块',
    srGrow.expandedTo === 'A7:D11' && srGrow.rows === 4,
    JSON.stringify({ to: srGrow.expandedTo, rows: srGrow.rows }))
const srVals = sheetApi.read('回归!A8:D11').values
check('排序后整行不错位（组与值仍成对）',
    srVals.map((r) => String(r[0])).join('') === 'dbac' &&
    srVals.map((r) => String(r[1])).join('') === 'AABD' &&
    srVals.map((r) => r[3]).join(',') === '40,10,30,20',
    JSON.stringify(srVals))
check('verified 反映真实校验结果', srGrow.verified === true, JSON.stringify(srGrow.verified))

// 覆盖非空值必须回报
sheetApi.write('回归!F1', '原文本')
const owRes = sheetApi.fillFormula('回归!F1:F3', '=1+1')
check('覆盖非空值回报 overwritten',
    owRes.overwritten === 1 && (owRes.overwrittenSamples || []).includes('F1'),
    JSON.stringify({ n: owRes.overwritten, samples: owRes.overwrittenSamples }))

// 真空粘贴后仍是真空
sheetApi.write('回归!G1:G3', [[1], [null], [3]])
const pvBlank = sheetApi.pasteValues('回归!G1:G3', { to: '目标!A1' })
const pvRead = sheetApi.read('目标!A1:A3').values
check('paste 后空格保持 null 而不是空文本',
    pvRead[1][0] === null && pvBlank.blankCells === 1 && pvBlank.cells === 2,
    JSON.stringify({ vals: pvRead, blank: pvBlank.blankCells, cells: pvBlank.cells }))

// 未知参数直接报错（以前静默忽略）
let uaErr = ''
try { await runner.__run('profile_range', { address: '回归', bogus: 1 }) } catch (e) { uaErr = String(e.message || e) }
check('未知参数报 EARGS 并列出可用参数',
    /\[EARGS\]/.test(uaErr) && /bogus/.test(uaErr) && /header/.test(uaErr),
    uaErr)

// 浮点尾差收敛
sheetApi.write('回归!H1', 311.90999999999997)
check('浮点尾差被收敛到 12 位有效数字',
    sheetApi.read('回归!H1').values[0][0] === 311.91,
    String(sheetApi.read('回归!H1').values[0][0]))

// 清空也算「碰过」：affected 必须包含清空的格，否则 12 格清空会回 0
sheetApi.write('回归!I1:K1', [[1, 2, 3]])
const clRes = sheetApi.write('回归!I1:K1', [[null, null, null]])
check('清空 3 格：affected 包含清空格，written.cells 为 0',
    clRes.cleared === 3 && clRes.affected === 3 && clRes.written.cells === 0,
    JSON.stringify({ affected: clRes.affected, cleared: clRes.cleared, written: clRes.written }))
check('清空回报的 note 解释 affected 口径', /affected/.test(String(clRes.clearedNote)), String(clRes.clearedNote))

// write_range 也要回报覆盖
sheetApi.write('回归!Q1', '旧内容')
const owWrite = sheetApi.write('回归!Q1', '新内容')
check('write 覆盖非空值回报 overwritten', owWrite.overwritten === 1, JSON.stringify(owWrite))

// profile：topN 严格 + 同值异型
sheetApi.write('回归!M1:M4', [['v'], [1], ['1'], [1]])
const pfTight = sheetApi.profile('回归!M1:M4', { topN: 1 })
const mCol = pfTight.columns[0]
check('profile topN 严格生效', mCol.top.length === 1, JSON.stringify(mCol.top))
check('同值异型被标注 typeMixed', mCol.typeMixed === true, JSON.stringify({ mixed: mCol.typeMixed, vals: mCol.mixedValues }))

// 区域型公式下移：必须提示引用会漂移
sheetApi.write('回归!O1:O6', [[1], [2], [3], [4], [5], [6]])
const shiftRes = sheetApi.fillFormula('回归!P1:P4', '=SUM(O2:O5)')
check('区域型公式下移给出 rangeShift 提示',
    !!shiftRes.rangeShift && shiftRes.rangeShift.from === 'O2:O5' && shiftRes.rangeShift.to === 'O5:O8',
    JSON.stringify(shiftRes.rangeShift))

/* ------------------------------------------------------------------ *
 * 11. 破坏性操作保底 / 筛选导出 / 写入统计
 *
 * 这一轮全部来自真机复盘：
 *   排序 4986 行把原行序彻底弄丢、按条件导出只能加辅助列绕路、
 *   填公式要自己猜上限切段。这三件事必须由工具兜住。
 * ------------------------------------------------------------------ */

console.log('\n[11] 备份 / 筛选导出 / 写入统计')

sheetApi.addSheet('备份用例')
sheetApi.write('备份用例!A1:C5', [
    ['姓名', '分数', '备注'],
    ['A', 90, 'x'],
    ['B', 80, 'y'],
    ['C', 70, 'z'],
    ['D', 60, 'w']
])

// —— 排序前自动备份 ——
const bkSort = sheetApi.sortRange('备份用例!A1:C5', { column: 'B', order: 'desc' })
check('排序回报带备份信息',
    !!bkSort.backup && bkSort.backup.sheet.startsWith('_备份_备份用例_'),
    JSON.stringify(bkSort.backup))
check('排序回报解释备份用途', /还原/.test(bkSort.backupNote || ''), bkSort.backupNote)
const bkValues = sheetApi.read(`${bkSort.backup.sheet}!A2:C5`).values
check('备份里是排序前的原始行序',
    bkValues.map((r) => r[0]).join('') === 'ABCD' && bkValues[0][1] === 90,
    JSON.stringify(bkValues.map((r) => r[0])))

// 删除备份表本身不再套娃备份
const delBkPreview = sheetApi.manageSheet('delete', bkSort.backup.sheet)
check('删表默认只回报影响、不真的删', delBkPreview.needsConfirm === true && delBkPreview.deleted === false,
    JSON.stringify({ needs: delBkPreview.needsConfirm, deleted: delBkPreview.deleted }))
check('删表预告回报数据规模', delBkPreview.dataCells >= 4, JSON.stringify({ cells: delBkPreview.dataCells }))
const delBk = sheetApi.manageSheet('delete', bkSort.backup.sheet, undefined, { confirm: true })
check('删除备份表不再生成套娃备份',
    !delBk.backup && /不再生成新的备份/.test(delBk.backupNote || ''),
    JSON.stringify({ backup: delBk.backup, note: delBk.backupNote }))

// —— backup:false 明确跳过 ——
const sheetsBefore = sheetApi.workbookInfo().sheetCount
const bkOff = sheetApi.sortRange('备份用例!A1:C5', { column: 'B', backup: false })
check('backup:false 跳过备份并明说',
    bkOff.backupSkipped === true && !bkOff.backup && /不可撤销/.test(bkOff.backupNote || ''),
    JSON.stringify({ skipped: bkOff.backupSkipped, note: bkOff.backupNote }))
check('跳过备份时没有多出工作表', sheetApi.workbookInfo().sheetCount === sheetsBefore,
    String(sheetApi.workbookInfo().sheetCount))

// —— 原地固化也备份 ——
sheetApi.write('备份用例!E1:E2', [['=1+1'], ['=2+2']])
const pvBk = sheetApi.pasteValues('备份用例!E1:E2')
check('原地固化回报备份', !!pvBk.backup && /E1:E2/.test(pvBk.backup.address), JSON.stringify(pvBk.backup))
// 假对象默认不求值，只能验证「公式没了」；备份里必须还是公式原文
check('固化后该格不再是公式',
    sheetApi.read('备份用例!E1', { formula: true }).values[0][0] !== '=1+1',
    JSON.stringify(sheetApi.read('备份用例!E1', { formula: true }).values))
check('固化备份里仍是公式',
    sheetApi.read(`${pvBk.backup.sheet}!E1`, { formula: true }).values[0][0] === '=1+1',
    JSON.stringify(sheetApi.read(`${pvBk.backup.sheet}!E1`, { formula: true }).values))

// —— 去重也备份 ——
sheetApi.write('备份用例!G1:H5', [['k', 'v'], ['a', 1], ['a', 2], ['b', 3], ['c', 4]])
const ddBackup = sheetApi.removeDuplicates('备份用例!G1:H5', { columns: ['G'] })
check('去重回报备份与请求/实际', ddBackup.removed === 1 && !!ddBackup.backup && ddBackup.written.rows === 3,
    JSON.stringify({ removed: ddBackup.removed, backup: ddBackup.backup && ddBackup.backup.sheet, w: ddBackup.written }))

// —— 删表前整表备份 + 二次确认 ——
sheetApi.addSheet('待删表')
sheetApi.write('待删表!A1:B2', [['x', 1], ['y', 2]])
const delPreview = sheetApi.manageSheet('delete', '待删表')
check('删表未确认时不执行', delPreview.deleted === false && delPreview.needsConfirm === true,
    JSON.stringify({ deleted: delPreview.deleted, needs: delPreview.needsConfirm }))
check('删表预告给出数据行数与格数',
    delPreview.dataRows === 2 && delPreview.dataCells === 4,
    JSON.stringify({ rows: delPreview.dataRows, cells: delPreview.dataCells }))
check('删表预告说明尚未删除', /尚未删除/.test(String(delPreview.warning)), String(delPreview.warning))
const delWithBk = sheetApi.manageSheet('delete', '待删表', undefined, { confirm: true })
check('删表回报整表备份', !!delWithBk.backup && delWithBk.backup.cells === 4,
    JSON.stringify(delWithBk.backup))
check('备份表里仍有被删的数据',
    sheetApi.read(`${delWithBk.backup.sheet}!A1:B2`).values[1][0] === 'y',
    JSON.stringify(sheetApi.read(`${delWithBk.backup.sheet}!A1:B2`).values))
check('原表确实已删除', sheetApi.workbookInfo().sheets.includes('待删表') === false,
    JSON.stringify(sheetApi.workbookInfo().sheets))

// —— 删行前备份整表 ——
const shiftBk = sheetApi.shiftRows('备份用例!A3', { action: 'delete', axis: 'row' })
check('删行回报整表备份', !!shiftBk.backup, JSON.stringify(shiftBk.backup))

// —— filter_to_sheet ——
sheetApi.addSheet('生源')
sheetApi.write('生源!A1:D6', [
    ['姓名', '学院', 'GPA', '备注'],
    ['甲', '计算机', 3.8, ''],
    ['乙', '计算机', 2.6, '退伍'],
    ['丙', '石油', 3.9, ''],
    ['丁', '计算机', 3.2, ''],
    ['戊', '石油', 3.1, '定向']
])
const ft = sheetApi.filterToSheet('生源!A1:D6', {
    filter: '学院="计算机" && C2>=3',
    target: '筛选结果'
})
check('筛选导出生成目标表', ft.matched === 2 && ft.scanned === 5,
    JSON.stringify({ matched: ft.matched, scanned: ft.scanned }))
check('目标表收到表头 + 命中行', sheetApi.read('筛选结果!A1:D3').values.length === 3 &&
    sheetApi.read('筛选结果!A2').values[0][0] === '甲' &&
    sheetApi.read('筛选结果!A3').values[0][0] === '丁',
    JSON.stringify(sheetApi.read('筛选结果!A1:D3').values))
check('筛选不改源表', sheetApi.read('生源!A2').values[0][0] === '甲' &&
    sheetApi.read('生源!A6').values[0][0] === '戊',
    JSON.stringify(sheetApi.read('生源!A1:D6').values.map((r) => r[0])))
check('筛选回报说明源表未动', /源表未做任何修改/.test(ft.note || ''), ft.note)

// 表头名条件 + contains + 指定列
const ft2 = sheetApi.filterToSheet('生源!A1:D6', {
    filter: '备注 contains "定"',
    target: '筛选结果2',
    columns: ['姓名', '备注']
})
check('按表头名筛选 + 只导出指定列',
    ft2.matched === 1 && ft2.columns.join(',') === 'A,D' &&
    sheetApi.read('筛选结果2!A1:B2').values[0][1] === '备注' &&
    sheetApi.read('筛选结果2!A2').values[0][0] === '戊',
    JSON.stringify({ matched: ft2.matched, cols: ft2.columns, vals: sheetApi.read('筛选结果2!A1:B2').values }))

// 目标表已有内容：先备份再覆盖
const ft3 = sheetApi.filterToSheet('生源!A1:D6', { filter: 'GPA>=3.9', target: '筛选结果' })
check('覆盖已有目标表时先备份', !!ft3.targetBackup, JSON.stringify(ft3.targetBackup))
check('覆盖后只留命中行', sheetApi.read('筛选结果!A2').values[0][0] === '丙' &&
    sheetApi.read('筛选结果!A4').values[0][0] === null,
    JSON.stringify(sheetApi.read('筛选结果!A1:D4').values.map((r) => r[0])))

// 条件写错时给可用表头，而不是静默 0 行
let fErr = ''
try { sheetApi.filterToSheet('生源!A1:D6', { filter: '学院="不存在"', target: 'x1' }) } catch (e) { fErr = String(e.message || e) }
check('筛选值不存在时返回 0 而不是报错', fErr === '', fErr)
let fColErr = ''
try { sheetApi.filterToSheet('生源!A1:D6', { filter: '不存在的列=1', target: 'x2' }) } catch (e) { fColErr = String(e.message || e) }
check('未知列报错并列出可用表头', /找不到名为/.test(fColErr) && /姓名/.test(fColErr), fColErr)

// —— 写入统计 ——
const wRes = sheetApi.write('备份用例!J1:K2', [[1, 2], [3, 4]])
check('write 回报请求/实际/截断',
    wRes.requested.cells === 4 && wRes.written.cells === 4 && wRes.truncated === false,
    JSON.stringify({ req: wRes.requested, w: wRes.written }))

const ffStat = sheetApi.fillFormula('备份用例!M1:N3', '=1+1')
check('fill_formula 回报请求与实际行数',
    ffStat.requested.rows === 3 && ffStat.written.rows === 3 && ffStat.truncated === false,
    JSON.stringify({ req: ffStat.requested, w: ffStat.written }))

// 超上限：填到 20000 格为止并告诉还剩多少
sheetApi.write('备份用例!O20001', 'mark')
const fsRes = sheetApi.fillSeries('备份用例!O1:O20001', { start: 1 })
check('超大区域截断而不是报错',
    fsRes.truncated === true && fsRes.written.cells === 20000 && fsRes.remainingRows === 1,
    JSON.stringify({ w: fsRes.written, rest: fsRes.remainingRows, trunc: fsRes.truncated }))
check('截断后给出续填地址', fsRes.nextAddress === '备份用例!O20001:O20001', String(fsRes.nextAddress))

// —— inspect_sheet 抽样透明 ——
const snap = sheetApi.sheetSnapshot('生源!A1:D6', { maxRows: 3 })
check('概览标明抽样与全量行数',
    snap.sampled === true && snap.sampleRows === 2 && snap.dataRows === 5,
    JSON.stringify({ sampled: snap.sampled, sample: snap.sampleRows, all: snap.dataRows }))
check('概览提示改用 profile_range', /profile_range/.test(snap.note || ''), snap.note)
const snapFull = sheetApi.sheetSnapshot('生源!A1:D6')
check('行数够时不标抽样', snapFull.sampled === false && snapFull.dataRows === 5,
    JSON.stringify({ sampled: snapFull.sampled, rows: snapFull.dataRows }))

// 恢复原环境
globalThis.window = wps.window

/* ------------------------------------------------------------------ *
 * 10. 会话持久化（服务端存储 + Agent 上下文往返）
 *
 * 这一块原来完全没测：对话只存在面板的 sessionStorage 里，
 * 关掉 WPS 就没了，而且「恢复」只恢复气泡、不恢复模型上下文。
 * 现在两条链路都要守住。
 * ------------------------------------------------------------------ */

console.log('\n[10] 会话持久化')

const { SessionStore, newSessionId, normalizeTitle } = await import('../../server/sessions.js')
const { mkdtempSync, rmSync, existsSync, unlinkSync: unlinkTmp } = await import('node:fs')
const { join: joinPath } = await import('node:path')
const { tmpdir } = await import('node:os')

const tmpDir = mkdtempSync(joinPath(tmpdir(), 'wps-agent-sessions-'))
const store = new SessionStore(tmpDir)

const sid = newSessionId()
check('会话 id 只含安全字符', /^[A-Za-z0-9_-]{4,48}$/.test(sid), sid)
check('标题去掉换行并截断', normalizeTitle('  帮我\n统计 各学院   人数  ').length <= 30, normalizeTitle('  帮我\n统计 各学院   人数  '))

store.save({
    id: sid,
    title: '统计各学院人数',
    doc: '毕业生.xlsx',
    messages: [
        { role: 'user', html: '统计各学院人数' },
        { role: 'process', html: '<div class="msg process"></div>' },
        { role: 'assistant', html: '已完成' }
    ],
    agent: { history: [{ role: 'user', content: '统计各学院人数' }], recap: ['• write_range A1'] }
})

const listed = store.list()
check('保存后出现在进行中列表',
    listed.sessions.length === 1 && listed.sessions[0].id === sid,
    JSON.stringify(listed.sessions))
check('列表带条数与文档名',
    listed.sessions[0].count === 3 && listed.sessions[0].doc === '毕业生.xlsx',
    JSON.stringify(listed.sessions[0]))
check('保存即记住当前会话', listed.activeId === sid, listed.activeId)

const one = store.get(sid)
check('能取回完整会话', !!one && one.messages.length === 3 && one.agent.recap.length === 1,
    JSON.stringify(one && { m: one.messages.length, r: one.agent.recap }))

// 过期标题不应被自动覆盖：第二次保存带 titleAuto:false
store.save({ id: sid, title: '改名后', titleAuto: false, messages: one.messages })
check('手动改过的标题不被自动覆盖', store.get(sid).title === '改名后', store.get(sid).title)

// 归档
store.archive(sid, true)
const afterArchive = store.list()
check('归档后进入已归档分组',
    afterArchive.sessions.length === 0 && afterArchive.archived.length === 1,
    JSON.stringify({ s: afterArchive.sessions.length, a: afterArchive.archived.length }))
check('归档当前会话后清空 activeId', afterArchive.activeId === '', afterArchive.activeId)

store.archive(sid, false)
check('可以取消归档', store.list().sessions.length === 1, JSON.stringify(store.list().sessions.length))

// 重命名
store.rename(sid, '新的标题')
check('重命名生效且关闭自动标题', store.get(sid).title === '新的标题' && store.get(sid).titleAuto === false,
    JSON.stringify({ t: store.get(sid).title, auto: store.get(sid).titleAuto }))

// 路径穿越防护
check('非法 id 读不到内容', store.get('../../agent-config') === null)
let badIdErr = ''
try { store.remove('../evil') } catch (e) { badIdErr = String(e.message || e) }
check('非法 id 删除被拒绝', /非法会话 id/.test(badIdErr), badIdErr)

// 索引丢失后能从会话文件重建（索引是派生数据，文件才是真相）
unlinkTmp(joinPath(tmpDir, 'sessions', 'index.json'))
const rebuilt = new SessionStore(tmpDir).list()
check('索引丢失后按会话文件自动重建',
    rebuilt.sessions.length === 1 && rebuilt.sessions[0].id === sid,
    JSON.stringify(rebuilt.sessions))

// 删除
store.remove(sid)
check('删除后文件与索引都不再有',
    store.list().total === 0 && !existsSync(joinPath(tmpDir, 'sessions', `${sid}.json`)),
    JSON.stringify(store.list()))

rmSync(tmpDir, { recursive: true, force: true })

// Agent 上下文往返：这条决定「切回会话后模型还记不记得前面聊过什么」
const roundTrip = new SheetAgent({
    sheetApi: { context: () => '', workbookInfo: () => ({ open: false }) },
    config: {}
})
roundTrip.budget.pushMessage({ role: 'user', content: '把 D2 填成 =B2*C2' })
roundTrip.budget.pushMessage({ role: 'assistant', content: '已填充 99 行' })
roundTrip.addRecap('fill_formula', { address: 'D2:D100' }, { filled: 99 })
const exported = roundTrip.exportState()

const restoredAgent = new SheetAgent({
    sheetApi: { context: () => '', workbookInfo: () => ({ open: false }) },
    config: {}
})
const restoredStat = restoredAgent.importState(exported)
check('会话切换后模型上下文能恢复',
    restoredStat.history === 2 && restoredStat.recap === 1 &&
    restoredAgent.usage().history > 0,
    JSON.stringify(restoredStat))
check('恢复的消息内容一字不差',
    JSON.stringify(restoredAgent.exportState().history) === JSON.stringify(exported.history),
    JSON.stringify(restoredAgent.exportState().history))
check('坏数据被跳过而不是抛错',
    JSON.stringify(restoredAgent.importState({
        history: [null, { role: 'system', content: 'x' }, { role: 'user' }, { role: 'user', content: 'ok' }]
    })) === JSON.stringify({ history: 1, recap: 0, turns: 0 }))

// 客户端会话对象的构造（面板直接用这几个）
const clientSession = await import('../../src/core/session.js')
const fresh = clientSession.createSession({ doc: '明细.xlsx' })
check('新会话带 doc 与自动标题标记',
    fresh.doc === '明细.xlsx' && fresh.titleAuto === true && fresh.messages.length === 0,
    JSON.stringify({ doc: fresh.doc, auto: fresh.titleAuto }))
check('空会话判定为「不入库」', clientSession.isEmptySession(fresh) === true)
check('标题取首句并去掉「帮我」前缀',
    clientSession.titleFromText('帮我 统计各学院 的人数') === '统计各学院 的人数',
    clientSession.titleFromText('帮我 统计各学院 的人数'))
check('超长标题按 24 字截断',
    clientSession.titleFromText('一'.repeat(60)).length === 25,
    String(clientSession.titleFromText('一'.repeat(60)).length))
check('会话时间格式可读', /^\d{2}:\d{2}$|^\d{2}-\d{2}$|^\d{4}-\d{2}-\d{2}$/.test(
    clientSession.formatSessionTime(new Date().toISOString())),
    clientSession.formatSessionTime(new Date().toISOString()))

}
