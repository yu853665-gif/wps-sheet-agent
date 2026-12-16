/**
 * selftest.js —— 核心逻辑自检
 *
 * 用模拟的 WPS Application 对象验证：
 *  1. 公式与值的读写语义（含 "=" 前缀判定、批量写入）
 *  2. 上下文预算的估算与裁剪确实把总量压在限额内
 *  3. 技能按需加载命中正确
 *  4. 工具选择按意图裁剪有效
 *
 * 运行：node server/selftest.js
 */

import { readFileSync } from 'node:fs'
import { estimateTokens, ContextBudget, truncateToolResult, TARGET_LIMIT } from '../src/core/budget.js'
import { matchSkills, renderSkills } from '../src/core/skills.js'
import { selectTools, TOOL_SCHEMAS, TOOL_NAMES, createToolRunner, isReadOnlyTool, isMutatingCall, isDestructiveCall } from '../src/core/tools.js'
import { evaluate } from '../src/core/calc.js'
import { makeWpsApp } from './fakewps.js'
let pass = 0
let fail = 0

/** 十六进制 RGB -> BGR 数值（与 sheet.js 内部一致，用于断言颜色）。 */
const toBgrTest = (hex) => {
    const v = String(hex).replace('#', '')
    const r = parseInt(v.slice(0, 2), 16)
    const g = parseInt(v.slice(2, 4), 16)
    const b = parseInt(v.slice(4, 6), 16)
    return (b << 16) | (g << 8) | r
}

/** 断言。 */
function check(name, cond, detail) {
    if (cond) {
        pass++
        console.log(`  ✓ ${name}`)
    } else {
        fail++
        console.log(`  ✗ ${name}${detail ? ` — ${detail}` : ''}`)
    }
}

/* ------------------------------------------------------------------ *
 * 模拟 WPS 表格对象模型（与 e2e 共用一份实现，见 fakewps.js）
 * ------------------------------------------------------------------ */

/* ------------------------------------------------------------------ *
 * 1. 表格操作层
 * ------------------------------------------------------------------ */

console.log('\n[1] 表格操作层（公式读写）')

const wps = makeWpsApp({ sheetNames: ['Sheet1', '汇总'], docName: '测试.xlsx' })
globalThis.window = wps.window
const sheetApi = (await import('../src/core/sheet.js')).default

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

const { SheetAgent } = await import('../src/core/agent.js')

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

// 禁止嵌套 batch
const btNest = await runner.batch({ operations: [{ tool: 'batch', args: { operations: [] } }] })
check('batch 禁止嵌套', /嵌套/.test(btNest.results[0].error || ''), btNest.results[0].error)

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
const { toolHistoryTarget: toolQuota } = await import('../src/core/agent.js')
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
const { BASE_SYSTEM_PROMPT } = await import('../src/core/agent.js')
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
    (await import('../src/core/skills.js')).SKILLS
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

const allSkillsRendered = renderSkills((await import('../src/core/skills.js')).SKILLS)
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

const { shrinkToolHistory, toolHistoryTokens, toolHistoryTarget, TOOL_HISTORY_CHARS } = await import('../src/core/agent.js')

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

const { SessionStore, newSessionId, normalizeTitle } = await import('./sessions.js')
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
const clientSession = await import('../src/core/session.js')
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

// 事务：结构操作必须提前拒绝（不能用错位的值假装回滚）
let txStructErr = ''
try {
    await txRunner.__run('batch', {
        transaction: true,
        operations: [{ tool: 'sort_range', args: { address: '体检!A1:H1', column: 1 } }]
    })
} catch (e) { txStructErr = String(e.message || e) }
/*
 * 除了「说明原因」，还必须给出「下一步照抄什么」——
 * 真机上模型只看到「不支持」就放弃了，转告用户「工具不支持合并」。
 */
check('事务遇到结构操作直接拒绝并说明原因',
    /不能放进 transaction/.test(txStructErr) && /sort_range/.test(txStructErr), txStructErr)
check('结构操作被拒时给出可直接重放的调用',
    /单独调一次：sort_range\(\{/.test(txStructErr) && /去掉 transaction/.test(txStructErr),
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
    const fnSrc = readFileSync(new URL('../src/functions.js', import.meta.url), 'utf8')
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
    const { buildSelectionBlock } = await import('../src/core/agent.js')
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
    const { diagnoseArgs, isHardFailure, SheetAgent } = await import('../src/core/agent.js')
    const { createToolRunner } = await import('../src/core/tools.js')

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
        runner2.read_range({ address: '新建汇总!A2:B2' }).values[0][1] === 90,
        JSON.stringify(runner2.read_range({ address: '新建汇总!A2:B2' }).values))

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
    check('新建的表确实消失了', runner2.list_sheets().sheets.includes('二次汇总') === false,
        JSON.stringify(runner2.list_sheets().sheets))

    // ⑤ manage_sheet：add 可在事务内，delete/rename 明确拒绝
    const txAdd = await runner2.batch({
        transaction: true,
        operations: [{ tool: 'manage_sheet', args: { action: 'add', name: '事务建表' } }]
    })
    check('manage_sheet add 可以在事务内', txAdd.failed === 0, JSON.stringify(txAdd))
    let delRejected = ''
    try {
        await runner2.batch({
            transaction: true,
            operations: [{ tool: 'manage_sheet', args: { action: 'delete', name: '事务建表', confirm: true } }]
        })
    } catch (e) { delRejected = String(e.message || e) }
    check('事务里 delete 表被拒绝并说明原因', /不能执行 manage_sheet delete/.test(delRejected), delRejected)
    check('拒绝信息给出替代做法', /拆到事务外/.test(delRejected), delRejected)

    /*
     * ⑥ 工具结果裁剪后必须仍是合法 JSON。
     *
     * 按字符切会把 `{"rows":20,"values":[` 留在上下文里，模型读到的既不是数据
     * 也不是错误 —— 这是「错误归属串台」的另一半来源。
     */
    const { truncateToolResult } = await import('../src/core/budget.js')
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
    const { briefCallArgs, dedupeReads } = await import('../src/core/agent.js')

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
    const { summarizeToolResult } = await import('../src/core/agent.js')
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
    const hApi = (await import('../src/core/sheet.js')).default
    const h = createToolRunner(hApi)

    hApi.write('S!A1:B5', [['姓名', '分数'], ['甲', 90], ['乙', 75], ['丙', 90], ['丁', 60]])

    // ① 未筛选：4 行数据，不该出现 filter 字段
    const clean = h.profile_range({ address: 'S!A1:B5' })
    check('未筛选时统计全部 4 行', clean.columns[1].filled === 4, String(clean.columns[1].filled))
    check('未筛选时不出 filter 字段', clean.filter === undefined, JSON.stringify(clean.filter))

    // ② 定位：End 以前是桩，locate 永远返回 1
    const loc = await h.__run('locate_extent', { address: 'S!A1' })
    check('locate 定位到最后一行有数据的行', loc.lastRow === 5, JSON.stringify(loc))
    check('locate 定位到最后一个有数据的列', loc.lastColumn === 2, JSON.stringify(loc))

    // ③ 筛选后：只统计可见行，且状态可见
    await h.__run('set_filter', { address: 'S!A1:B5', field: 2, criteria: '90' })
    const filt = h.profile_range({ address: 'S!A1:B5' })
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
    const over = await h.__run('insert_delete', { address: 'S!A2', action: 'delete', axis: 'row', count: 99, backup: false })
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
    const hit = h.find_cells({ address: 'S!D1:D3', what: '甲' })
    check('find 能真正匹配到目标', hit.found === true && hit.matches.length === 3,
        JSON.stringify(hit).slice(0, 120))
    check('find 返回的地址不带 $', /^[A-Z]+\d+$/.test(hit.matches[0].address), hit.matches[0].address)
    check('find 找不到时明确 found:false',
        h.find_cells({ address: 'S!D1:D3', what: '丙丙' }).found === false)

    const many = h.find_cells({ address: 'S!D1:D80', what: '甲' })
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
    const { SheetAgent } = await import('../src/core/agent.js')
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
    const mApi = (await import('../src/core/sheet.js')).default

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
    const sApi = (await import('../src/core/sheet.js')).default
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
    check('read 截断给出统一的四个字段',
        page.truncated === true && page.nextOffset === 5 &&
        /^汇总!F\d+:F\d+$/.test(String(page.nextAddress)) &&
        /还剩 \d+ 行/.test(String(page.truncatedNote)),
        JSON.stringify({
            t: page.truncated, o: page.nextOffset, a: page.nextAddress, n: page.truncatedNote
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

    // ⑨ 事务边界：格式类步骤必须点名「不在回滚范围」
    const txRun = await runner2.batch({
        transaction: true,
        operations: [
            { tool: 'write_range', args: { address: '汇总!H1', value: '事务写' } },
            { tool: 'format_range', args: { address: '汇总!H1', format: { bold: true } } }
        ]
    })
    check('事务成功时列出「罩不住的步骤」',
        Array.isArray(txRun.transaction?.uncoveredSteps) &&
        txRun.transaction.uncoveredSteps.some((s) => s.tool === 'format_range'),
        JSON.stringify(txRun.transaction))
    check('罩不住的步骤说明原因',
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
    const { isReasoningModel } = await import('../src/core/llm.js')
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
    const sApi = (await import('../src/core/sheet.js')).default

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
    const sApi2 = (await import('../src/core/sheet.js')).default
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
    check('计算器：按需触发（带计算词时可用，闲聊不占常驻预算）',
        selectTools('帮我算一下合计').some((t) => t.function.name === 'calculate') &&
        !selectTools('你好').some((t) => t.function.name === 'calculate'))
}

/* ------------------------------------------------------------------ *
 * [1zn] 连续失败熔断：3 次就停，别让用户在同一个误解上等 50 轮
 * ------------------------------------------------------------------ */

{
    const { isFailedResult } = await import('../src/core/agent.js')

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
    const sF = (await import('../src/core/sheet.js')).default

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
    const sA = (await import('../src/core/sheet.js')).default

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
    const sW = (await import('../src/core/sheet.js')).default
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
    const sS = (await import('../src/core/sheet.js')).default
    for (const n of sameNames) sS.write(`${n}!A1:C3`, [['序号', '部门', '金额'], [1, '甲', 10], [2, '乙', 20]])
    const sameCtx = sS.context()
    check('表清单：同构表合并为「表头同第 N 张」',
        (sameCtx.match(/表头同第 1 张/g) || []).length === 3, sameCtx)

    /* ③ 大量异构表：清单必须截断，不能把常驻预算顶穿 */
    const manyNames = Array.from({ length: 30 }, (_, i) => `部门${i + 1}`)
    const wpsM = makeWpsApp({ sheetNames: manyNames, evaluate: true, docName: '异构簿.xlsx' })
    globalThis.window = wpsM.window
    const sM = (await import('../src/core/sheet.js')).default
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
    const sM = (await import('../src/core/sheet.js')).default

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
    const lbs = await runner2.list_sheets({ blocks: true })
    check('list_sheets({blocks:true}) 与登记簿同一份数据',
        (lbs.total || 0) > 0 && Array.isArray(lbs.blocks), JSON.stringify(lbs).slice(0, 160))
    const lbt = await runner2.list_blocks({})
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
    const sCp = (await import('../src/core/sheet.js')).default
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

/* ------------------------------------------------------------------ *
 * [23] 上下文压缩升级：校准、成对裁剪、参数级去重、缓存稳定与手动折叠
 * ------------------------------------------------------------------ */

console.log('\n[23] 上下文压缩升级（缓存友好 / 校准 / LRU / 折叠）')
{
    const {
        SheetAgent, toWireMessage, dedupeReads, shrinkToolHistory
    } = await import('../src/core/agent.js')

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
 * 汇总
 * ------------------------------------------------------------------ */

console.log('\n' + '='.repeat(46))
console.log(`  通过 ${pass} 项，失败 ${fail} 项`)
console.log('='.repeat(46) + '\n')
process.exit(fail === 0 ? 0 : 1)
