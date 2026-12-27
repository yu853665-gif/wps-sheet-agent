/**
 * e2e.mjs —— 端到端链路验证
 * HTTP API -> WebSocket 桥接 -> 表格操作层
 */
import http from 'node:http'
import { tmpdir } from 'node:os'
import { mkdtempSync, existsSync } from 'node:fs'
import { join } from 'node:path'
import { WebSocket } from 'ws'
import sheetApi from '../src/core/sheet.js'
import { chatCompletionStream, isReasoningModel } from '../src/core/llm.js'

// ---- 假 WPS 环境（与 selftest 共用一份实现，避免两套假对象漂移）----
import { makeWpsApp } from '../server/fakewps.js'

const wps = makeWpsApp({ sheetNames: ['Sheet1'], docName: 'e2e.xlsx' })
const ws1 = wps.first
globalThis.window = wps.window

// ---- 启动服务端 ----
// 先把配置目录指到临时目录，避免测试污染真实用户配置
process.env.WPS_AGENT_DATA_DIR = mkdtempSync(join(tmpdir(), 'wps-agent-e2e-'))
const { startServer } = await import('../server/server.js')

const PORT=8899
// pidFile:false —— 测试实例不占生产 pid 槽位，否则退出后会留下死 pid
const {server}=startServer({port:PORT,host:'127.0.0.1',pidFile:false})
await new Promise(r=>server.once('listening',r))

// ---- 模拟加载项连接 ----
const { BridgeClient } = await import('../src/core/bridge.js')
const bridge = new BridgeClient({url:`ws://127.0.0.1:${PORT}/bridge`})
bridge.registerSheetOps()
bridge.connect()
await new Promise(r=>setTimeout(r,400))

// ---- HTTP 调用 ----
async function api(path, body){
  const res = await fetch(`http://127.0.0.1:${PORT}${path}`,{
    method: body?'POST':'GET',
    headers:{'Content-Type':'application/json'},
    body: body?JSON.stringify(body):undefined})
  return await res.json()
}
let pass=0,fail=0
const ck=(n,c,d)=>{c?(pass++,console.log('  ✓ '+n)):(fail++,console.log('  ✗ '+n+(d?' — '+d:'')))}

console.log('\n[e2e] HTTP API -> 桥接 -> 表格')
const h = await api('/health')
ck('health 正常', h.ok===true && h.clients===1, JSON.stringify(h))

const f = await api('/api/formula',{address:'B2',formula:'=SUM(C2:C9)'})
ck('写公式接口生效', f.ok===true, JSON.stringify(f))
ck('公式确实落到表格', ws1.cells.get('2,2')?.formula==='=SUM(C2:C9)', JSON.stringify([...ws1.cells]))

const r = await api('/api/read',{address:'B2',formula:true})
ck('读公式接口生效', r.ok===true && r.result.values[0][0]==='=SUM(C2:C9)', JSON.stringify(r))

const w = await api('/api/write',{address:'C3',value:123})
ck('写值接口生效', w.ok===true && ws1.cells.get('3,3')?.value===123)

const fl = await api('/api/fill-formula',{address:'D2:D4',template:'=B{row}*2'})
ck('批量填充接口生效', fl.ok===true && fl.result.filled===3 && ws1.cells.get('3,4')?.formula==='=B3*2')

const sh = await api('/api/sheets')
ck('列工作表接口生效', sh.ok===true && sh.result.sheets[0]==='Sheet1')

const bad = await api('/api/formula',{address:'B2'})
ck('缺参数返回错误而非崩溃', bad.ok===false && !!bad.error)

console.log('\n[e2e] 结构操作接口（排序/插删/复制/冻结/批量）')

// 排序：表头必须留在原位
await api('/api/write',{address:'G1:H4',value:[
  ['姓名','分数'],['甲',70],['乙',90],['丙',80]
]})
const srt = await api('/api/sort',{address:'G1:H4',column:'2',order:'desc'})
ck('排序接口生效', srt.ok===true && srt.result.sorted===1, JSON.stringify(srt))
const sortedVals = (await api('/api/read',{address:'G1:H4'})).result.values
ck('排序后表头未动', sortedVals[0][0]==='姓名', JSON.stringify(sortedVals[0]))
ck('排序后按分数降序', sortedVals[1][1]===90 && sortedVals[3][1]===70, JSON.stringify(sortedVals.map(v=>v[1])))
ck('排序默认自动备份', srt.ok===true && !!srt.result.backup && /^_备份_/.test(srt.result.backup.sheet),
  JSON.stringify(srt.result.backup))
const bkRead = await api('/api/read',{address:`${srt.result.backup.sheet}!G2:H4`})
ck('备份内容是排序前的顺序', bkRead.result.values[0][0]==='甲' && bkRead.result.values[2][0]==='丙',
  JSON.stringify(bkRead.result.values))

// 筛选导出：不动源表，一次生成静态副本
await api('/api/sheet',{action:'add',name:'生源数据'})
await api('/api/write',{address:'生源数据!A1:C5',value:[
  ['姓名','学院','GPA'],['甲','计算机',3.8],['乙','石油',3.6],['丙','计算机',2.9],['丁','计算机',3.1]
]})
const fts = await api('/api/filter-to-sheet',{source:'生源数据!A1:C5',filter:'学院="计算机" && C2>=3',target:'筛选副本'})
ck('筛选导出接口生效', fts.ok===true && fts.result.matched===2, JSON.stringify(fts))
const ftVals = (await api('/api/read',{address:'筛选副本!A1:C3'})).result.values
ck('导出内容为命中的静态值', ftVals.length===3 && ftVals[1][0]==='甲' && ftVals[2][0]==='丁',
  JSON.stringify(ftVals))
const srcAfter = (await api('/api/read',{address:'生源数据!A1:C5'})).result.values
ck('筛选后源表原样保留', srcAfter.length===5 && srcAfter[2][1]==='石油', JSON.stringify(srcAfter))
const ftBad = await api('/api/filter-to-sheet',{source:'生源数据!A1:C5',filter:'',target:'x'})
ck('筛选缺条件返回可读错误', ftBad.ok===false && /filter/.test(ftBad.error||''), JSON.stringify(ftBad))

// 插入行
await api('/api/write',{address:'J1:J3',value:['一','二','三']})
const ins = await api('/api/insert-delete',{address:'J2',action:'insert',axis:'row',count:1})
ck('插入行接口生效', ins.ok===true && ins.result.count===1, JSON.stringify(ins))
ck('插入后原第二行下移', (await api('/api/read',{address:'J3'})).result.values[0][0]==='二')

// 删除行
const del = await api('/api/insert-delete',{address:'J2',action:'delete',axis:'row',count:1})
ck('删除行接口生效', del.ok===true && del.result.action==='delete', JSON.stringify(del))
ck('删除后内容回位', (await api('/api/read',{address:'J2'})).result.values[0][0]==='二')

// 跨表复制（只搬值）
await api('/api/sheet',{action:'add',name:'搬运目标'})
const cp = await api('/api/copy',{from:'G1:H2',to:'搬运目标!A1',onlyValues:true})
ck('复制接口生效', cp.ok===true && cp.result.to.includes('搬运目标'), JSON.stringify(cp))
ck('复制到新表的值正确', (await api('/api/read',{address:'搬运目标!A1:B2'})).result.values[0][0]==='姓名')

// 自适应列宽
const af = await api('/api/autofit',{address:'G1:H4'})
ck('自适应列宽接口生效', af.ok===true && af.result.axis==='col', JSON.stringify(af))

// 冻结窗格
const fz = await api('/api/freeze',{target:'row'})
ck('冻结首行接口生效', fz.ok===true && fz.result.splitRow===1, JSON.stringify(fz))
const fzOff = await api('/api/freeze',{target:'none'})
ck('取消冻结接口生效', fzOff.ok===true && fzOff.result.frozen===false)

// 批量：一次调用跑多步
const bt = await api('/api/batch',{operations:[
  {method:'POST',path:'/api/write',body:{address:'L1',value:'批量A'}},
  {method:'POST',path:'/api/format',body:{address:'L1',format:{bold:true}}},
  {method:'POST',path:'/api/autofit',body:{address:'L1'}}
]})
ck('批量接口执行全部步骤', bt.ok===true && bt.result.executed===3 && bt.result.stopped===false, JSON.stringify(bt))
ck('批量写入落到表格', (await api('/api/read',{address:'L1'})).result.values[0][0]==='批量A')

// 批量：某步失败即停
const btStop = await api('/api/batch',{operations:[
  {method:'POST',path:'/api/read',body:{address:'L1'}},
  {method:'POST',path:'/api/sheet',body:{action:'delete',name:'没有这张表'}},
  {method:'POST',path:'/api/read',body:{address:'L1'}}
]})
ck('批量接口遇错即停', btStop.ok===true && btStop.result.stopped===true && btStop.result.executed===2, JSON.stringify(btStop))
ck('批量接口保留错误信息', /工作表不存在/.test(JSON.stringify(btStop.result.results[1])))

const badSort = await api('/api/sort',{address:'G1:H4'})
ck('排序缺参数返回错误', badSort.ok===false && /column|keys/.test(badSort.error||''), JSON.stringify(badSort))

console.log('\n[e2e] 选区：面板与外部调用共用同一份口径')

// 选区属于「活动表」，所以数据写当前活动表 Sheet1（写别的表不会把它变成活动表）
await api('/api/write',{address:'Sheet1!A1:C3',value:[
  ['姓名','学院','GPA'],['甲','计算机',3.8],['乙','石油',3.5]
]})
wps.setSelection('A1:C3')
const selRes = await api('/api/selection',{})
ck('REST 能读到当前选区（含表名与尺寸）',
  selRes.ok===true && selRes.result.sheet==='Sheet1' && selRes.result.address==='A1:C3' &&
  selRes.result.rows===3 && selRes.result.cols===3,
  JSON.stringify(selRes.result))

const selPrev = await api('/api/selection',{preview:true,maxRows:2})
ck('preview:true 才读内容，且只读前几行',
  selPrev.ok===true && Array.isArray(selPrev.result.preview) && selPrev.result.preview.length===2 &&
  selPrev.result.preview[0][0]==='姓名',
  JSON.stringify(selPrev.result && selPrev.result.preview))

wps.setSelection('A1:B1,D1:E1')
const selMulti = await api('/api/selection',{preview:true})
ck('多区域不预读内容但保留逗号地址',
  selMulti.ok===true && selMulti.result.areas===2 && !selMulti.result.preview && selMulti.result.address.includes(','),
  JSON.stringify(selMulti.result))

wps.setSelection('A1')

console.log('\n[e2e] 筛选可见性 / 分页 / 文本数字 / 备份清理')

await api('/api/sheet',{action:'add',name:'可见'})
await api('/api/write',{address:'可见!A1:B5',value:[
  ['姓名','组'],['甲','A'],['乙','B'],['丙','A'],['丁','B']
]})
const fOn = await api('/api/filter',{address:'可见!A1:B5',field:2,criteria:'A'})
ck('按条件筛选经 REST 生效并回报隐藏行数', fOn.ok===true && fOn.result.hiddenRows===2, JSON.stringify(fOn))

const visRead = await api('/api/read',{address:'可见!A1:B5'})
ck('筛选后 read 默认只返回可见行',
  visRead.ok===true && visRead.result.rows===3 && visRead.result.filter?.on===true &&
  visRead.result.values.every((r)=>r[1]==='A'||r[1]==='组'),
  JSON.stringify({rows:visRead.result?.rows, filter:visRead.result?.filter}))

const allReadE = await api('/api/read',{address:'可见!A1:B5',visibleOnly:false})
ck('visibleOnly:false 能读回隐藏行',
  allReadE.ok===true && allReadE.result.rows===5 && allReadE.result.hiddenRows===2,
  JSON.stringify({rows:allReadE.result?.rows, hidden:allReadE.result?.hiddenRows}))

const page2 = await api('/api/read',{address:'可见!A1:B5',offset:2,maxRows:2})
ck('REST 也支持 offset 分页并给出 nextOffset',
  page2.ok===true && page2.result.offset===2 && page2.result.nextOffset===4 && page2.result.values[0][0]==='丙',
  JSON.stringify({o:page2.result?.offset, n:page2.result?.nextOffset, v:page2.result?.values?.[0]}))

await api('/api/filter',{address:'可见!A1:B5',on:false})
const offRead = await api('/api/read',{address:'可见!A1:B5'})
ck('关闭筛选后恢复读全部', offRead.ok===true && offRead.result.rows===5, JSON.stringify(offRead.result?.rows))

// 文本型数字：写字符串数字 → 读回报 numericText → 转换后变数字
await api('/api/write',{address:'可见!D1:D3',value:[['4.27'],['4.28'],['4.29']]})
const ntRead = await api('/api/read',{address:'可见!D1:D3'})
ck('REST 读取也会点名文本型数字', ntRead.ok===true && ntRead.result.numericText?.count===3, JSON.stringify(ntRead.result?.numericText))
const ntFix = await api('/api/coerce-numbers',{address:'可见!D1:D3'})
ck('coerce-numbers 转成真数值', ntFix.ok===true && ntFix.result.converted===3, JSON.stringify(ntFix.result))
const ntAfter = await api('/api/read',{address:'可见!D1:D3'})
ck('转换后读回数字', ntAfter.ok===true && ntAfter.result.values.every((r)=>typeof r[0]==='number'), JSON.stringify(ntAfter.result?.values))

// 旁注排除：profile 的 exclude
await api('/api/write',{address:'可见!J1:J2',value:[['380'],['4986']]})
const pNo = await api('/api/profile',{address:'可见!A1:Q5'})
ck('不排除时旁注值混进列画像', JSON.stringify(pNo.result).includes('4986'), JSON.stringify(pNo.result).slice(0,160))
const pEx = await api('/api/profile',{address:'可见!A1:Q5',exclude:'J1:Q3'})
ck('exclude 后旁注区被排除', pEx.ok===true && JSON.stringify(pEx.result.excluded)==='["J1:Q3"]' &&
  !pEx.result.columns.some((c)=>c.col==='J' && c.top?.some(([k])=>k==='4986')),
  JSON.stringify({ex:pEx.result?.excluded, cols:pEx.result?.columns?.map(c=>c.col)}))

const bkDry = await api('/api/cleanup-backups',{keep:0})
ck('备份清理默认为预览', bkDry.ok===true && bkDry.result.dryRun===true, JSON.stringify(bkDry.result))

console.log('\n[e2e] 参数可省略与错误上报')

// address 省略 = 读整张已用区域（与 Agent 侧一致）
await api('/api/write',{address:'N1:P3',value:[
  ['a','b','c'],['d','e','f'],['g','h','i']
]})
const noAddr = await api('/api/read',{})
ck('read 省略 address 可读整表', noAddr.ok===true && Array.isArray(noAddr.result.values), JSON.stringify(noAddr).slice(0,150))

const noAddrInspect = await api('/api/inspect',{})
ck('inspect 省略 address 可读整表', noAddrInspect.ok===true && noAddrInspect.result.rows>0, JSON.stringify(noAddrInspect).slice(0,150))

// 错误上报：面板里的异常要靠它才能进日志
const rep = await api('/log',{level:'error',source:'e2e-test',message:'这是一条上报测试',detail:{args:{address:'A1'}}})
ck('log 接口可用', rep.ok===true && rep.result.logged===true, JSON.stringify(rep))

const repNoMsg = await api('/log',{source:'x'})
ck('log 缺 message 返回错误', repNoMsg.ok===false, JSON.stringify(repNoMsg))

// 单格收到数组：自动扩区（不再是错误），REST 要如实回报扩到哪
const grewWrite = await api('/api/write',{address:'R1',value:[[1,2],[3,4]]})
ck('单格写数组经 REST 自动扩区',
  grewWrite.ok===true && grewWrite.result.address==='R1:S2' && grewWrite.result.expandedFrom==='R1',
  JSON.stringify(grewWrite))

// 多格装不下仍然要报可读错误
const over = await api('/api/write',{address:'R1:R2',value:[[1,2,3],[4,5,6]]})
ck('越界写入经 REST 返回可读错误', over.ok===false && /数据尺寸超出目标区域/.test(over.error||''), JSON.stringify(over))

console.log('\n[e2e] 无加载项时的行为')
bridge.disconnect()
await new Promise(r=>setTimeout(r,300))
const h2 = await api('/health')
ck('断开后 clients 归零', h2.clients===0)
const noCli = await api('/api/read',{address:'A1'})
ck('无加载项时返回明确错误', noCli.ok===false && /没有已连接的/.test(noCli.error), JSON.stringify(noCli))

console.log('\n[e2e] 加载项静态资源托管（与 API 同源）')
const idx = await fetch(`http://127.0.0.1:${PORT}/`)
const idxText = await idx.text()
ck('根路径返回加载项首页', idx.status===200 && idxText.includes('main.js'))
const rib = await fetch(`http://127.0.0.1:${PORT}/ribbon.xml`)
ck('ribbon.xml 可从服务读取', rib.status===200)
const fnj = await fetch(`http://127.0.0.1:${PORT}/functions.json`)
const fnJson = await fnj.json()
ck('functions.json 可读取且结构正确', fnj.status===200 && Array.isArray(fnJson.functions))
const tp = await fetch(`http://127.0.0.1:${PORT}/src/ui/taskpane.html`)
ck('任务窗格页面可访问', tp.status===200)
const agent = await fetch(`http://127.0.0.1:${PORT}/src/core/agent.js`)
ck('ES 模块可访问（file:// 下会被 CORS 拦截，这里是 http）', agent.status===200)

// 404 时应回落到 JSON 错误而不是静默
const nf = await api('/api/nonexistent')
ck('未知 API 返回 JSON 错误', nf.ok===false || nf.error!==undefined)

/* ------------------------------------------------------------------ *
 * 配置持久化：重开 WPS / 换文档都不该丢
 * ------------------------------------------------------------------ */
console.log('\n[e2e] 配置持久化')

const cfgInit = await api('/config')
ck('初始配置可读（服务未崩）', cfgInit.ok===true && typeof cfgInit.result==='object', JSON.stringify(cfgInit))

const cfgSave = await api('/config',{
  llm:{ baseUrl:'https://api.deepseek.com/v1', apiKey:'sk-test-key', model:'deepseek-chat' },
  api:{ url:'', token:'' },
  contextLimit: 80000
})
ck('保存配置返回成功', cfgSave.ok===true && cfgSave.result.saved===true, JSON.stringify(cfgSave))

const cfgBack = await api('/config')
ck('读回配置已脱敏（不含明文 Key，返回 hasApiKey 与 apiKeyMasked）',
  cfgBack.result?.llm?.model==='deepseek-chat' &&
  cfgBack.result?.llm?.apiKey==='' &&
  cfgBack.result?.llm?.hasApiKey===true &&
  cfgBack.result?.llm?.apiKeyMasked==='sk-t****-key',
  JSON.stringify(cfgBack.result))
ck('读回配置含上下文上限', cfgBack.result?.contextLimit===80000, String(cfgBack.result?.contextLimit))
ck('配置文件确实落盘',
  existsSync(join(process.env.WPS_AGENT_DATA_DIR,'agent-config.json')))

// 空 apiKey 保存其他字段：必须保留磁盘上的旧 Key
const cfgKeep = await api('/config', {
  llm:{ baseUrl:'https://api.deepseek.com/v1', apiKey:'', model:'deepseek-reasoner' },
  contextLimit: 90000
})
ck('空 Key 保存时保留已有密钥',
  cfgKeep.ok===true && cfgKeep.result?.hasApiKey===true && cfgKeep.result?.apiKeyMasked==='sk-t****-key',
  JSON.stringify(cfgKeep.result))

// clearApiKey: true 显式清空
const cfgClr = await api('/config', {
  llm:{ baseUrl:'https://api.deepseek.com/v1', apiKey:'', clearApiKey:true, model:'deepseek-chat' },
  contextLimit: 80000
})
ck('clearApiKey 显式清空密钥',
  cfgClr.ok===true && cfgClr.result?.hasApiKey===false && cfgClr.result?.apiKeyMasked==='',
  JSON.stringify(cfgClr.result))

/* ------------------------------------------------------------------ *
 * LLM 代理：回归「变量遮蔽导致恒返回 400」
 * ------------------------------------------------------------------ */
console.log('\n[e2e] LLM 代理')

const MOCK_PORT = 8898
let multiRoundHits = 0
/** 「参数坏掉」模型被调用的次数：验证第二次就被拒绝 */
let badJsonHits = 0
/** 最近一次上游请求收到的会话头（OpenCode 网关缺它会回 400 MissingSessionID）。 */
let lastSessionHeader = null
/** 最近一次上游请求收到的 Authorization 头（验证 useSavedKey 真实注入托管密钥）。 */
let lastAuthHeader = null
/** 规划调用的原始请求体（用来验证流式与 max_tokens 上限）。 */
let lastPlanReq = null
const mock = http.createServer(async (req,res)=>{
  lastSessionHeader = req.headers['x-opencode-session'] || null
  lastAuthHeader = req.headers['authorization'] || null
  let raw=''
  for await (const chunk of req) raw+=chunk
  let body={}
  try { body=JSON.parse(raw||'{}') } catch { /* ignore */ }
  if (body.stream) {
    res.writeHead(200,{'Content-Type':'text/event-stream; charset=utf-8'})

    // 用模型名切换几种真实遇到过的上游行为
    if (body.model === 'crlf-stream') {
      // 某些网关用 CRLF 分隔事件 —— 只找 '\n\n' 会一个事件都切不出来
      res.write('data: {"choices":[{"delta":{"content":"CRLF"}}]}\r\n\r\n')
      res.write('data: {"choices":[{"delta":{"content":"也能解析"}}]}\r\n\r\n')
      res.write('data: [DONE]\r\n\r\n')
      res.end()
      return
    }

    if (body.model === 'dup-name') {
      // 有些兼容实现每块都重复带完整函数名，盲目拼接会变成 write_rangewrite_range
      res.write('data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_1","function":{"name":"write_range","arguments":"{\\"addr"}}]}}]}\n\n')
      res.write('data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"name":"write_range","arguments":"ess\\":\\"A1\\",\\"value\\":1}"}}]}}]}\n\n')
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'no-trailing-blank') {
      // 流末尾没有空行：最后一个事件不能丢
      res.write('data: {"choices":[{"delta":{"content":"最后一句"}}]}\n\n')
      res.write('data: {"choices":[{"delta":{"content":"不能丢"}}]}')
      res.end()
      return
    }

    if (body.model === 'truncate-once' || body.model === 'always-truncate') {
      // 长度截断：先给半句 finish_reason=length，续写时再把后半句补上
      const msgs = Array.isArray(body.messages) ? body.messages : []
      const askedMore = msgs.some((m) => m.role === 'assistant' && String(m.content || '').includes('Sheet3 里这'))
      if (body.model === 'truncate-once' && askedMore) {
        res.write('data: {"choices":[{"delta":{"content":"些数据后，结论是 42。"},"finish_reason":"stop"}]}\n\n')
      } else {
        res.write('data: {"choices":[{"delta":{"content":"看完 Sheet3 里这"},"finish_reason":"length"}]}\n\n')
      }
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'think-heavy') {
      /*
       * 复现「思考太长把输出预算吃光」：
       * reasoning 占掉绝大部分 max_tokens，正文只剩一句，finish_reason=length。
       * 这种截断续写救不回来（下一次还得从头想），必须明确说清原因。
       */
      const msgs = Array.isArray(body.messages) ? body.messages : []
      const already = msgs.filter((m) => m.role === 'user' && /从断点接着写/.test(String(m.content || ''))).length
      const think = '我需要先看看这张表有几列、每列是什么类型、有没有合并单元格、数据是否规范。'
      // 续写也照样被思考吃光 —— 这正是「续写救不了」的真实情形
      for (let i = 0; i < 60; i++) {
        res.write(`data: ${JSON.stringify({ choices: [{ delta: { reasoning_content: think } }] })}\n\n`)
      }
      res.write(`data: ${JSON.stringify({ choices: [{ delta: { content: already === 0 ? '我先读表。' : '继续分析。' } }] })}\n\n`)
      res.write('data: {"choices":[{"delta":{},"finish_reason":"length"}]}\n\n')
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'blank-think' || body.model === 'blank-always') {
      /*
       * 复现「思考过长 → 未产生文字回复」。
       *
       * 模型把输出预算全花在 reasoning 上，正文是空字符串，也没有工具调用。
       * 这种轮次以前被当成正常结束，面板只剩一句「未产生文字回复」——
       * 用户看到一整屏思考，方案其实已经想好了。
       * blank-think：被要求重做后能给出正文；blank-always：重做后依然只思考。
       */
      const msgs = Array.isArray(body.messages) ? body.messages : []
      const askedRedo = msgs.some((m) =>
        m.role === 'user' && /只输出了思考过程/.test(String(m.content || '')))
      const think = '我要先把表头设计好，再决定列宽和数字格式，还要考虑要不要合并单元格。'
      for (let i = 0; i < 40; i++) {
        res.write(`data: ${JSON.stringify({ choices: [{ delta: { reasoning_content: think } }] })}\n\n`)
      }
      if (body.model === 'blank-think' && askedRedo) {
        res.write('data: {"choices":[{"delta":{"content":"表已建好：A1:G20。"},"finish_reason":"stop"}]}\n\n')
      } else {
        // 一个字都不写，直接以 length 收尾
        res.write('data: {"choices":[{"delta":{},"finish_reason":"length"}]}\n\n')
      }
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'plan-empty') {
      // 规划调用：正文为空、只有内心独白。以前会把几万字独白当计划刷上屏。
      const isPlan = String(body.messages?.[0]?.content || '').includes('计划者')
      if (isPlan) {
        res.write(`data: ${JSON.stringify({ choices: [{ delta: { reasoning_content: '嗯，这里要不要先读表？'.repeat(400) } }] })}\n\n`)
        res.write('data: {"choices":[{"delta":{},"finish_reason":"length"}]}\n\n')
      } else {
        res.write('data: {"choices":[{"delta":{"content":"计划已确认，共 18 行。"},"finish_reason":"stop"}]}\n\n')
      }
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'cut-args') {
      /*
       * 复现「参数被 max_tokens 截断」：
       * finish_reason=length，同时 tool_calls 里的 arguments 是半截 JSON。
       * harness 必须识别成截断（不是语法错），并且不执行这个工具。
       */
      res.write('data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_cut","function":{"name":"write_range","arguments":"{\\"address\\":\\"就业升学统计!A1:K9\\",\\"value\\":[["}}]}}]}\n\n')
      res.write('data: {"choices":[{"delta":{},"finish_reason":"length"}]}\n\n')
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'bad-json') {
      // 参数语法坏掉（不是截断）：只能重试一次，第二次必须被拒绝
      badJsonHits++
      res.write('data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_bad","function":{"name":"write_range","arguments":"{\\"address\\":\\"A1\\""}}]}}]}\n\n')
      res.write('data: {"choices":[{"delta":{},"finish_reason":"stop"}]}\n\n')
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'truncate-thrice') {
      // 一直撞长度上限：验证最多续写 2 次，然后明确告知「还没写完」
      const msgs = Array.isArray(body.messages) ? body.messages : []
      const rounds = msgs.filter((m) => m.role === 'user' && /从断点接着写|断点接着写/.test(String(m.content || ''))).length
      res.write(`data: {"choices":[{"delta":{"content":"第${rounds + 1}段"},"finish_reason":"length"}]}\n\n`)
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'plan-stream') {
      // 规划阶段：先吐一段内心独白，再分块吐计划。
      // 独白必须留在缓存里，不能跟着计划一起上屏（否则思考块长度翻倍）。
      lastPlanReq = body
      res.write('data: {"choices":[{"delta":{"reasoning_content":"内心独白不要上屏"}}]}\n\n')
      res.write('data: {"choices":[{"delta":{"content":"1. 读 A1:C20 看列结构\\n"}}]}\n\n')
      res.write('data: {"choices":[{"delta":{"content":"2. 按学院 COUNTIF 汇总\\n"}}]}\n\n')
      res.write('data: {"choices":[{"delta":{"content":"3. 写汇总表 B2"}}]}\n\n')
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    if (body.model === 'think-then-text') {
      const msgs = Array.isArray(body.messages) ? body.messages : []
      const hasTool = msgs.some((m) => m.role === 'tool')
      if (!hasTool) {
        // 第一轮：先思考 -> 再给一段多块叙述（过程反馈）-> 再调工具
        res.write('data: {"choices":[{"delta":{"reasoning_content":"先查表结构再决定写哪里"}}]}\n\n')
        res.write('data: {"choices":[{"delta":{"content":"有"}}]}\n\n')
        res.write('data: {"choices":[{"delta":{"content":"三张明细表需要先核对一下。"}}]}\n\n')
        res.write('data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_ttt","function":{"name":"read_range","arguments":"{\\"address\\":\\"Sheet1!A1:B2\\"}"}}]}}]}\n\n')
        res.write('data: {"choices":[{"delta":{},"finish_reason":"tool_calls"}]}\n\n')
      } else {
        // 终轮：先思考 -> 再吐正文（验证 thinking_end 必须在首个 text 之前发出）
        res.write('data: {"choices":[{"delta":{"reasoning_content":"数据核对完毕，准备总结结论"}}]}\n\n')
        res.write('data: {"choices":[{"delta":{"content":"已核对完成，共有三处需要注意。"}}]}\n\n')
        res.write('data: {"choices":[{"delta":{},"finish_reason":"stop"}]}\n\n')
      }
      res.write('data: [DONE]\n\n')
      res.end()
      return
    }

    // 模拟推理模型：先吐思考，再吐正文
    res.write('data: {"choices":[{"delta":{"reasoning_content":"先读表再写公式"}}]}\n\n')
    res.write('data: {"choices":[{"delta":{"content":"你好"}}]}\n\n')
    res.write('data: [DONE]\n\n')
    res.end()
    return
  }
  // 多轮行为：第一次返回工具调用，第二次返回最终结论
  // 用来验证「每一轮都有独立的思考块」「纪要记住了用过的公式」
  if (body.model === 'bad-json') {
    // 非流式路径同样要能复现「参数坏掉」：只能重试一次
    badJsonHits++
    res.writeHead(200,{'Content-Type':'application/json'})
    res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content:'',
      tool_calls:[{ id:'call_bad', type:'function',
        function:{ name:'write_range', arguments:'{"address":"ZZ1"' } }] } }] }))
    return
  }

  if (body.model === 'cut-args') {
    // 非流式路径：finish_reason=length + 半截参数 = 被输出上限截断
    res.writeHead(200,{'Content-Type':'application/json'})
    res.end(JSON.stringify({ choices:[{ finish_reason:'length', message:{ role:'assistant', content:'',
      tool_calls:[{ id:'call_cut', type:'function',
        function:{ name:'write_range', arguments:'{"address":"就业升学统计!A1:K9","value":[["姓名","人数"],["甲"' } }] } }] }))
    return
  }

  if (body.model === 'truncate-thrice') {
    // 非流式路径也要能一直截断：验证续写次数有上限
    const msgs = Array.isArray(body.messages) ? body.messages : []
    const rounds = msgs.filter((m) => m.role === 'user' && /断点接着写/.test(String(m.content || ''))).length
    res.writeHead(200,{'Content-Type':'application/json'})
    res.end(JSON.stringify({ choices:[{ finish_reason:'length', message:{ role:'assistant', content:`第${rounds + 1}段` } }] }))
    return
  }

  if (body.model === 'multi-round') {
    multiRoundHits++
    res.writeHead(200,{'Content-Type':'application/json'})
    if (multiRoundHits === 1) {
      res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content:'先写公式',
        tool_calls:[{ id:'call_mr1', type:'function',
          function:{ name:'set_formula', arguments:'{"address":"Sheet1!I2","formula":"=H2+2"}' } }] } }] }))
      return
    }
    res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content:'公式已写好' } }] }))
    return
  }

  /*
   * 上游「收下请求但永不响应」。
   *
   * 这是真机上「按回车没反应」的源头：以前 fetch 没有超时，
   * 这个 Promise 永远不 settle，面板的 streaming 与 agent 的 _busy 一起卡死。
   * 4 秒后主动销毁，免得测试收尾时被挂起的连接拖住。
   */
  if (body.model === 'hang') {
    setTimeout(() => { try { res.destroy() } catch { /* ignore */ } }, 4000)
    return
  }

  // 验证「每轮对话都记账」：原样回显最后一条用户消息
  if (body.model === 'turn-echo') {    res.writeHead(200,{'Content-Type':'application/json'})
    const msgs = Array.isArray(body.messages) ? body.messages : []
    const lastUser = [...msgs].reverse().find((m) => m.role === 'user')
    const said = String(lastUser && lastUser.content || '').replace(/\s+/g, ' ').slice(0, 40)
    res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content:`收到：${said}` } }] }))
    return
  }

  // 规划验证用模型：计划已经吐完，主流程一轮收尾，不必再演工具调用
  if (body.model === 'plan-stream') {
    res.writeHead(200,{'Content-Type':'application/json'})
    res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content:'计划已确认' } }] }))
    return
  }

  // 验证 Chat 只读模式拦截：先强行发起一次 write_range，再收尾；同时把收到的 tools 列表记在回复里核对
  if (body.model === 'chat-try-write') {
    res.writeHead(200,{'Content-Type':'application/json'})
    const msgs = Array.isArray(body.messages) ? body.messages : []
    const toolNames = (body.tools || []).map((t) => t.function?.name)
    const sawBlocked = msgs.some((m) => m.role === 'tool' && /EREADONLY/.test(String(m.content || '')))
    if (!sawBlocked) {
      res.end(JSON.stringify({
        choices:[{ message:{ role:'assistant', content: null,
          tool_calls:[{ id:'call_ro_write', type:'function',
            function:{ name:'write_range', arguments:'{"address":"Sheet1!Z99","value":"BAD"}' } }] } }]
      }))
      return
    }
    res.end(JSON.stringify({
      choices:[{ message:{ role:'assistant', content:`已按只读模式拦截。收到写工具数=${toolNames.filter((n) => n === 'write_range').length}` } }]
    }))
    return
  }

  // 验证 Agent 模式首次写操作前懒触发 onBeforeWrite：第一轮 read_range（不存档），第二轮 write_range（触发一次存档），第三轮收尾
  if (body.model === 'agent-write-once') {
    res.writeHead(200,{'Content-Type':'application/json'})
    const msgs = Array.isArray(body.messages) ? body.messages : []
    const toolMsgs = msgs.filter((m) => m.role === 'tool')
    if (toolMsgs.length === 0) {
      res.end(JSON.stringify({
        choices:[{ message:{ role:'assistant', content: null,
          tool_calls:[{ id:'call_aw_r', type:'function',
            function:{ name:'read_range', arguments:'{"address":"Sheet1!A1:B2"}' } }] } }]
      }))
      return
    }
    if (toolMsgs.length === 1) {
      res.end(JSON.stringify({
        choices:[{ message:{ role:'assistant', content: null,
          tool_calls:[{ id:'call_aw_w1', type:'function',
            function:{ name:'write_range', arguments:'{"address":"Sheet1!D1","value":"V1"}' } }] } }]
      }))
      return
    }
    res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content:'已完成写入' } }] }))
    return
  }

  // 验证高危操作二次确认：发起 clear_range 清空 Sheet1!D1
  if (body.model === 'destructive-clear') {
    res.writeHead(200,{'Content-Type':'application/json'})
    const msgs = Array.isArray(body.messages) ? body.messages : []
    const toolMsgs = msgs.filter((m) => m.role === 'tool')
    if (toolMsgs.length === 0) {
      res.end(JSON.stringify({
        choices:[{ message:{ role:'assistant', content: null,
          tool_calls:[{ id:'call_dc1', type:'function',
            function:{ name:'clear_range', arguments:'{"address":"Sheet1!D1"}' } }] } }]
      }))
      return
    }
    const denied = /EUSERDENIED/.test(String(toolMsgs[0]?.content || ''))
    res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content: denied ? '用户已取消清空' : '已完成清空' } }] }))
    return
  }

  // 带工具定义时固定返回同一个工具调用 —— 复现「模型反复失败重试」的场景
  if (Array.isArray(body.tools) && body.tools.length) {
    res.writeHead(200,{'Content-Type':'application/json'})
    res.end(JSON.stringify({ choices:[{ message:{ role:'assistant', content:'',
      tool_calls:[{ id:'call_fixed', type:'function',
        function:{ name:'write_range', arguments:'{"address":"Sheet3!A1","value":"x"}' } }] } }] }))
    return
  }
  res.writeHead(200,{'Content-Type':'application/json'})
  res.end(JSON.stringify({ model: body.model, choices:[{ message:{ role:'assistant', content:'ok' } }] }))
})
await new Promise(r=>mock.listen(MOCK_PORT,'127.0.0.1',r))

const llmBase = `http://127.0.0.1:${MOCK_PORT}/v1`

const nr = await fetch(`http://127.0.0.1:${PORT}/llm/chat`,{
  method:'POST', headers:{'Content-Type':'application/json'},
  body: JSON.stringify({ baseUrl:llmBase, apiKey:'sk-x', model:'m1',
    messages:[{role:'user',content:'hi'}], stream:false })
})
const nrText = await nr.text()
let nrJson=null
try { nrJson=JSON.parse(nrText) } catch { /* ignore */ }
ck('非流式代理返回上游 JSON', nr.status===200 && nrJson?.choices?.[0]?.message?.content==='ok',
  `HTTP ${nr.status} ${nrText.slice(0,120)}`)

// OpenCode 网关：不带 x-opencode-session 直接 400 MissingSessionID，与密钥无关
const ses = await fetch(`http://127.0.0.1:${PORT}/llm/chat`,{
  method:'POST', headers:{'Content-Type':'application/json'},
  body: JSON.stringify({ baseUrl:llmBase, apiKey:'sk-x', model:'m1', session:'sess-e2e-1',
    messages:[{role:'user',content:'hi'}], stream:false })
})
await ses.text()
ck('session 参数作为 x-opencode-session 透传上游',
  ses.status===200 && lastSessionHeader==='sess-e2e-1',
  `HTTP ${ses.status} header=${lastSessionHeader}`)

const sr = await fetch(`http://127.0.0.1:${PORT}/llm/chat`,{
  method:'POST', headers:{'Content-Type':'application/json'},
  body: JSON.stringify({ baseUrl:llmBase, apiKey:'sk-x', model:'m1',
    messages:[{role:'user',content:'hi'}], stream:true })
})
const srText = await sr.text()
ck('流式代理返回 SSE（曾因变量遮蔽恒为 400）',
  sr.status===200 && srText.includes('data:'),
  `HTTP ${sr.status} ${srText.slice(0,160)}`)
ck('流式代理透传上游内容', srText.includes('你好'))

const badKey = await fetch(`http://127.0.0.1:${PORT}/llm/chat`,{
  method:'POST', headers:{'Content-Type':'application/json'},
  body: JSON.stringify({ baseUrl:llmBase, messages:[{role:'user',content:'hi'}] })
})
ck('缺 apiKey 返回明确错误', badKey.status===400)

// 托管密钥 useSavedKey：同源放行并注入 Bearer，跨源拒绝防窃取
await api('/config', {
  llm:{ baseUrl:llmBase, apiKey:'sk-saved-e2e-9999', model:'m1' },
  api:{ url:'', token:'' },
  contextLimit: 80000
})
const savedOk = await fetch(`http://127.0.0.1:${PORT}/llm/chat`,{
  method:'POST', headers:{'Content-Type':'application/json'},
  body: JSON.stringify({ baseUrl:llmBase, useSavedKey:true, model:'m1',
    messages:[{role:'user',content:'hi'}], stream:false })
})
await savedOk.text()
ck('useSavedKey 同源代理注入已保存密钥',
  savedOk.status===200 && lastAuthHeader==='Bearer sk-saved-e2e-9999',
  `HTTP ${savedOk.status} auth=${lastAuthHeader}`)

const savedCross = await fetch(`http://127.0.0.1:${PORT}/llm/chat`,{
  method:'POST', headers:{'Content-Type':'application/json'},
  body: JSON.stringify({ baseUrl:'https://evil.example.com/v1', useSavedKey:true, model:'m1',
    messages:[{role:'user',content:'hi'}], stream:false })
})
const savedCrossTxt = await savedCross.text()
ck('useSavedKey 跨源请求被 400 拒绝',
  savedCross.status===400 && /同源/.test(savedCrossTxt),
  `HTTP ${savedCross.status} ${savedCrossTxt.slice(0,120)}`)

// 第一批安全回归：SSRF 防护、POST /config schema 校验、WS Origin 校验
const { assertSafeLlmUrl, validateUserConfigPayload } = await import('../server/server.js')
const throwsErr = (fn) => { try { fn(); return false } catch { return true } }
ck('SSRF 硬拦截云元数据 169.254.169.254', throwsErr(() => assertSafeLlmUrl('http://169.254.169.254/latest/meta-data', PORT)))
ck('SSRF 默认拦截私网 10.0.0.1', throwsErr(() => assertSafeLlmUrl('http://10.0.0.1:8080/v1/chat/completions', PORT)))
ck('SSRF 拦截自递归访问本服务端口', throwsErr(() => assertSafeLlmUrl(`http://127.0.0.1:${PORT}/v1/chat/completions`, PORT)))
ck('SSRF 放行本地回环其他端口（Ollama/vLLM）', (() => { try { assertSafeLlmUrl('http://127.0.0.1:11434/v1/chat/completions', PORT); return true } catch { return false } })())
ck('SSRF 放行公网 HTTPS', (() => { try { assertSafeLlmUrl('https://api.deepseek.com/v1/chat/completions', PORT); return true } catch { return false } })())
ck('POST /config schema 拦截未知顶层字段', throwsErr(() => validateUserConfigPayload({ rogue: 1 })))
ck('POST /config schema 拦截非法 baseUrl 协议', throwsErr(() => validateUserConfigPayload({ llm: { baseUrl: 'file:///etc/passwd' } })))

const badWsOk = await new Promise((resolve) => {
  const bws = new WebSocket(`ws://127.0.0.1:${PORT}/bridge`, { headers: { Origin: 'https://evil.example.com' } })
  bws.on('open', () => { bws.close(); resolve(true) })
  bws.on('error', () => resolve(false))
})
ck('WebSocket /bridge 拒绝跨站恶意 Origin 握手', badWsOk === false)

/* ------------------------------------------------------------------ *
 * 思考过程：推理模型的 reasoning_content 必须被解析出来
 * ------------------------------------------------------------------ */
console.log('\n[e2e] 思考过程解析')

const thinkDeltas = []
const contentDeltas = []
const sr2 = await chatCompletionStream({
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'm1' },
  messages: [{ role: 'user', content: 'hi' }],
  onText: (t) => contentDeltas.push(t),
  onReasoning: (t) => thinkDeltas.push(t)
})
ck('思考增量被逐块回调', thinkDeltas.join('') === '先读表再写公式', JSON.stringify(thinkDeltas))
ck('返回值带 reasoning', sr2.reasoning === '先读表再写公式', JSON.stringify(sr2.reasoning))
ck('正文与思考分离', sr2.content === '你好' && contentDeltas.join('') === '你好', JSON.stringify(sr2.content))
ck('正文里不混入思考内容', !String(sr2.content).includes('先读表'))

ck('识别自带推理的模型名',
  isReasoningModel('deepseek-reasoner') === true && isReasoningModel('deepseek-chat') === false)

/* ------------------------------------------------------------------ *
 * 重复工具调用保护：模型不该用同样参数把轮次耗尽
 * ------------------------------------------------------------------ */
console.log('\n[e2e] 流式解析的边界情况')

const streamWith = async (model) => {
  let text = ''
  let toolCalls = []
  const out = await chatCompletionStream({
    config: { baseUrl: llmBase, apiKey: 'sk-x', model },
    messages: [{ role: 'user', content: 'go' }],
    tools: [{ type: 'function', function: { name: 'write_range', parameters: { type: 'object', properties: {} } } }],
    onText: (t) => { text += t },
    onToolCall: (t) => { toolCalls = [t] }
  })
  return { text, out, toolCalls }
}

// CRLF 分隔
const crlf = await streamWith('crlf-stream')
ck('CRLF 分隔的 SSE 能解析', crlf.text === 'CRLF也能解析', JSON.stringify(crlf.text))

// 重复完整函数名
const dup = await streamWith('dup-name')
const dupName = dup.out.toolCalls[0]?.function?.name
ck('重复函数名不拼接', dupName === 'write_range', JSON.stringify(dupName))
const dupArgs = dup.out.toolCalls[0]?.function?.arguments
let dupOk = false
try { dupOk = JSON.parse(dupArgs).address === 'A1' } catch { dupOk = false }
ck('分片参数仍能拼成合法 JSON', dupOk, JSON.stringify(dupArgs))

// 末尾没有空行
const tail = await streamWith('no-trailing-blank')
ck('流末尾残留事件不丢', tail.text === '最后一句不能丢', JSON.stringify(tail.text))

console.log('\n[e2e] 重复工具调用保护')

const { SheetAgent } = await import('../src/core/agent.js')
const stuckAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'm1', thinking: false },
  onEvent: () => {}
})
const stuckOut = await stuckAgent.send('往 Sheet3 写表头')
ck('重复调用被拦下并给出说明', /已停止/.test(stuckOut.reply || ''), JSON.stringify(stuckOut.reply))
ck('未耗尽全部轮次（只执行了 2 次）', stuckOut.toolCalls.length === 2, String(stuckOut.toolCalls.length))
ck('说明里带出真实错误原因', /工作表不存在/.test(stuckOut.reply || ''), JSON.stringify(stuckOut.reply))

console.log('\n[e2e] 信息失真：错误归属 / 不可重试 / 参数截断')

/* ① 事件必须带调用 id —— 面板靠它把错误挂到正确的工具行上。
      以前用「最后一行」兜底，当前工具的错误会盖到上一条上。 */
{
  const evAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'm1', thinking: false },
    onEvent: () => {}
  })
  const evs = []
  evAgent.onEvent = (e) => evs.push(e)
  await evAgent.send('写个表头')
  const starts = evs.filter((e) => e.type === 'tool_start')
  const ends = evs.filter((e) => e.type === 'tool_end')
  ck('tool_start 事件带调用 id', starts.length > 0 && starts.every((e) => !!e.id), JSON.stringify(starts.map((e) => e.id)))
  ck('tool_end 事件带同一个 id',
    ends.length > 0 && starts.length === ends.length && starts.every((s, i) => s.id === ends[i].id),
    JSON.stringify({ s: starts.map((e) => e.id), e: ends.map((e) => e.id) }))
  ck('tool_end 事件带耗时（面板不用再靠猜）',
    ends.every((e) => typeof e.ms === 'number' && e.ms >= 0), JSON.stringify(ends.map((e) => e.ms)))
}

/* ② 参数语法坏掉：只能执行一次，第二次必须被拒绝 ——
      「参数坏了，重试一万次结果一样」。 */
{
  badJsonHits = 0
  const badAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'bad-json', thinking: false },
    onEvent: () => {}
  })
  const out = await badAgent.send('写 A1')
  ck('坏 JSON 只请求了有限次（不刷满轮次）', badJsonHits <= 3, `上游被调用 ${badJsonHits} 次`)
  const badRes = out.toolCalls.find((t) => t.name === 'write_range')
  ck('坏 JSON 一次都没真正执行工具（ZZ1 仍是空）',
    ws1.cells.get('1,702') === undefined && !!badRes?.result?.error,
    JSON.stringify({ cell: ws1.cells.get('1,702'), err: badRes?.result?.error?.slice(0, 60) }))
  ck('首个错误标记为不可重试', badRes && badRes.result.retryable === false, JSON.stringify(badRes?.result))
  ck('错误码标明是参数 JSON 问题', badRes && badRes.result.code === 'EARGSJSON', JSON.stringify(badRes?.result?.code))
  ck('错误文本点明「不是合法 JSON」', /不是合法 JSON/.test(String(badRes?.result?.error)), String(badRes?.result?.error).slice(0, 80))
  const rejected = out.toolCalls.filter((t) => t.result && t.result.code === 'EDUP')
  ck('第二次同参数调用被直接拒绝（EDUP）', rejected.length >= 1, JSON.stringify(out.toolCalls.map((t) => t.result?.code)))
  ck('拒绝说明里给出真实原因', rejected.length > 0 && /工作表|JSON|参数/.test(String(rejected[0].result.error)),
    JSON.stringify(rejected[0]?.result?.error))
}

/* ③ 参数被输出上限截断：不能当成「语法错」，要给出字段级诊断 */
{
  const cutAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'cut-args', thinking: false, maxTokens: 800 },
    onEvent: () => {}
  })
  const out = await cutAgent.send('把就业升学统计写成表')
  const r = out.toolCalls[0]?.result || {}
  ck('被截断的参数不执行工具', !!r.error && r.code === 'EARGS_TRUNCATED', JSON.stringify(r.code))
  ck('错误里点明「截断」而不是「语法错」', /截断/.test(String(r.error)), JSON.stringify(String(r.error).slice(0, 120)))
  ck('诊断给出断点字符数与字段名',
    r.truncatedArgs && r.truncatedArgs.length > 0 && r.truncatedArgs.openField?.key === 'value',
    JSON.stringify(r.truncatedArgs && { len: r.truncatedArgs.length, f: r.truncatedArgs.openField }))
  ck('诊断给出可执行的拆分建议', /分批|20~50 行/.test(String(r.error)), JSON.stringify(String(r.error)))
  ck('截断错误同样标记不可重试', r.retryable === false, JSON.stringify(r.retryable))
}

/* ④ 一直截断：最多续写 2 次，然后如实告知还没写完 */
{
  const triAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'truncate-thrice', thinking: false },
    onEvent: () => {}
  })
  const out = await triAgent.send('写一段很长的结论')
  ck('多次截断时会自动续写（不止一次）', out.continued === true, JSON.stringify(out.continued))
  ck('续写有上限（不会无限套娃）', (out.reply.match(/第\d段/g) || []).length <= 3,
    JSON.stringify(out.reply))
  ck('最终仍不完整时明确告知', /还没写完|截断/.test(out.reply), JSON.stringify(out.reply.slice(-80)))
}

/* ⑤ 思考太长把输出预算吃光：必须说清原因，而不是假装还能续写 */
{
  const heavyEvents = []
  const heavyAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'think-heavy', thinking: true, planFirst: false, maxTokens: 4096 },
    onEvent: (e) => heavyEvents.push(e)
  })
  const out = await heavyAgent.send('整理一下', { stream: true })
  ck('识别出「思考吃掉输出预算」', /花在思考上/.test(String(out.reply)), JSON.stringify(String(out.reply).slice(-140)))
  ck('这种情况下续写只做一次（再补也没用）',
    out.continued === true && (out.reply.match(/继续分析/g) || []).length === 1, JSON.stringify(out.reply))
  const truncEv = heavyEvents.filter((e) => e.type === 'truncated').pop()
  ck('截断事件标为 thinking-budget', truncEv && truncEv.reason === 'thinking-budget', JSON.stringify(truncEv))
  ck('截断事件带思考/正文的 token 拆分',
    truncEv && truncEv.thinkTokens > 0 && truncEv.bodyTokens >= 0,
    JSON.stringify(truncEv && { t: truncEv.thinkTokens, b: truncEv.bodyTokens }))
  ck('返回值里带上下文账目', out.context && out.context.toolHistoryTokens >= 0, JSON.stringify(out.context))
  ck('返回值里标出这是推理模型', out.context && out.context.reasoningModel === true, JSON.stringify(out.context))
}

/* ⑤b 只想了没说：正文为空要当成「没交卷」，重做一次并要求直接产出 */
{
  const blankEvents = []
  const blankAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'blank-think', thinking: true, planFirst: false, maxTokens: 4096 },
    onEvent: (e) => blankEvents.push(e)
  })
  const out = await blankAgent.send('把数据整理成工资表', { stream: true })
  ck('空正文会自动重做并拿到结果', /表已建好/.test(String(out.reply)), JSON.stringify(String(out.reply).slice(0, 80)))
  ck('重做后的回答不是「未产生文字回复」这类空壳',
    !/未产生文字回复|没有任何输出/.test(String(out.reply)), JSON.stringify(String(out.reply).slice(0, 80)))
  const noticeEv = blankEvents.filter((e) => e.type === 'notice').pop()
  ck('重做这件事在界面上留痕（否则用户只看到又一轮思考）',
    !!noticeEv && /只输出了/.test(String(noticeEv.text)), JSON.stringify(noticeEv))

  // 重做也救不回来时，必须给出思考末尾，而不是空串
  const blank2 = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'blank-always', thinking: true, planFirst: false, maxTokens: 4096 },
    onEvent: () => {}
  })
  const out2 = await blank2.send('把数据整理成工资表', { stream: true })
  ck('重做仍为空时不会返回空字符串', String(out2.reply).length > 0, String(out2.reply).length)
  ck('说明里点出「只输出了思考」', /只输出了思考/.test(String(out2.reply)), JSON.stringify(String(out2.reply).slice(0, 60)))
  ck('把思考末尾交给用户（方案没白想）', /表头设计好/.test(String(out2.reply)), JSON.stringify(String(out2.reply).slice(-60)))
  ck('只重做一次，不无限循环', (String(out2.reply).match(/只输出了思考/g) || []).length === 1,
    JSON.stringify(String(out2.reply).slice(0, 40)))
}

/* ⑥ 规划正文为空时，不能把几万字内心独白当计划刷屏 */
{
  const planEvents = []
  const planAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'plan-empty', thinking: true, planFirst: true, maxTokens: 4096 },
    onEvent: (e) => planEvents.push(e)
  })
  const out = await planAgent.send('统计行数', { stream: true })
  const planThink = planEvents.filter((e) => e.type === 'thinking').map((e) => String(e.delta || '')).join('')
  ck('规划 fallback 被压到 300 字以内', planThink.length <= 320, String(planThink.length))
  ck('规划 fallback 标注了「不是计划」', /未产出计划|思考末尾/.test(planThink), JSON.stringify(planThink.slice(0, 80)))
  ck('主流程照常给出结论', /18 行/.test(String(out.reply)), JSON.stringify(String(out.reply).slice(0, 60)))
}

/* ⑦ 文档变更：表集合变了要提醒（上一轮结论可能建立在已不存在的表上） */{
  const docWps = makeWpsApp({ sheetNames: ['明细', '汇总'], docName: 'doc.xlsx' })
  const prevWin = globalThis.window
  globalThis.window = docWps.window
  const docAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'm1', thinking: false },
    onEvent: () => {}
  })
  const first = docAgent.buildDocNotice()
  ck('首次不提示变更（没有上一轮可比）', first === '' || /保存状态/.test(first), JSON.stringify(first))
  // 模拟用户删掉一张表（重启后没保存的下场）
  docWps.sheets.Count
  docWps.sheet('汇总').Delete()
  const second = docAgent.buildDocNotice()
  ck('表消失后明确提示文档已变更', /文档已变更/.test(second), JSON.stringify(second))
  ck('提示里点名消失的表', /汇总/.test(second), JSON.stringify(second))
  ck('提示要求重新读取而不是沿用旧结论', /重新 read_range|不要直接沿用/.test(second), JSON.stringify(second))
  globalThis.window = prevWin
}

/* ⑧ 对话脉络：每轮都要留下「用户要什么 → 答了什么」 */{
  const tWps = makeWpsApp({ sheetNames: ['Sheet1'], docName: 'turn.xlsx' })
  const prevWin = globalThis.window
  globalThis.window = tWps.window
  const turnAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'turn-echo', thinking: false },
    onEvent: () => {}
  })
  await turnAgent.send('把 A 列空值填成 0，别动 B 列')
  await turnAgent.send('上一版排序错了，按人数从多到少重排')

  ck('两轮对话各留一条脉络', turnAgent.turns.length === 2, String(turnAgent.turns.length))
  ck('第一轮的诉求被记下', /A 列空值填成 0/.test(turnAgent.turns[0]), turnAgent.turns[0])
  ck('第二轮改主意的诉求也被记下', /按人数从多到少重排/.test(turnAgent.turns[1]), turnAgent.turns[1])
  ck('答复结论进了脉络', /答：收到：/.test(turnAgent.turns[1]), turnAgent.turns[1])

  const prompt = turnAgent.buildSystemPrompt('继续')
  ck('系统提示里带上了对话脉络', /【本次会话的对话脉络】/.test(prompt), prompt.slice(-220))
  ck('脉络里能看到上一轮改过的主意', /按人数从多到少重排/.test(prompt), prompt.slice(-220))

  // 会话切换：脉络跟着状态走
  const state = turnAgent.exportState()
  const back = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'turn-echo', thinking: false },
    onEvent: () => {}
  })
  back.importState(state)
  ck('恢复会话后脉络还在', back.turns.length === 2, String(back.turns.length))
  globalThis.window = prevWin
}

/* ⑨ 并发守卫：两条 send 不能交叉写 history */{
  const cWps = makeWpsApp({ sheetNames: ['Sheet1'], docName: 'concurrent.xlsx' })
  const prevWin = globalThis.window
  globalThis.window = cWps.window
  const cAgent = new SheetAgent({
    sheetApi,
    config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'turn-echo', thinking: false },
    onEvent: () => {}
  })

  const both = await Promise.allSettled([cAgent.send('第一条：统计 A 列'), cAgent.send('第二条：排序 B 列')])
  ck('并发时第二条被明确拒绝',
    both[1].status === 'rejected' && /还在执行中/.test(String(both[1].reason && both[1].reason.message || '')),
    both.map((x) => x.status).join('/'))
  ck('被拒时不污染 history（仍是 user/assistant 成对）',
    cAgent.budget.history.length === 2 &&
    cAgent.budget.history[0].role === 'user' &&
    cAgent.budget.history[1].role === 'assistant',
    JSON.stringify(cAgent.budget.history.map((m) => m.role)))
  ck('被拒的那条不进对话脉络', cAgent.turns.length === 1, String(cAgent.turns.length))

  // 忙状态必须复位，否则一次并发失败会把会话永久锁死
  const again = await cAgent.send('第三条：继续')
  ck('拒绝之后仍能正常发下一条', /第三条/.test(String(again.reply)), String(again.reply).slice(0, 40))
  globalThis.window = prevWin
}

/* ⑩ 上游不响应：必须超时，且不能把实例锁死 */{
  const hWps = makeWpsApp({ sheetNames: ['Sheet1'], docName: 'hang.xlsx' })
  const prevWin = globalThis.window
  globalThis.window = hWps.window
  const hangAgent = new SheetAgent({
    sheetApi,
    config: {
      baseUrl: llmBase, apiKey: 'sk-x', model: 'hang', thinking: false,
      // 把超时压到 700ms，不然这条用例要等两分钟
      timeoutMs: 700, idleTimeoutMs: 700
    },
    onEvent: () => {}
  })

  const t0 = Date.now()
  let hangErr = ''
  try {
    await hangAgent.send('上游不响应时会不会一直卡住')
  } catch (e) {
    hangErr = String(e.message || e)
  }
  const cost = Date.now() - t0

  ck('上游不响应时按超时报错，而不是永久挂起', /超时/.test(hangErr), hangErr)
  ck('超时在设定时间内触发（没有等满默认值）', cost < 4000, `${cost}ms`)
  ck('超时后 _busy 已复位', hangAgent._busy === false, String(hangAgent._busy))

  // 关键：超时之后还能继续发 —— 否则用户只能重启面板
  hangAgent.setConfig({ model: 'turn-echo' })
  const after = await hangAgent.send('超时之后还能继续发')
  ck('超时之后仍能正常发下一条', /收到：/.test(String(after.reply)), String(after.reply).slice(0, 40))
  globalThis.window = prevWin
}

console.log('\n[e2e] 初次思考：流式 + 简短计划')

/*
 * 两个回归点：
 *  1. 规划调用以前是非流式的 —— thinking_start 之后干等几秒，整段计划一次性蹦出来，
 *     面板上只剩一个转圈，看着像卡死；
 *  2. 计划以前被要求「写细」，动辄十几行，比正文还长，执行时又要重说一遍。
 */
const planEvents = []
const planAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'plan-stream', thinking: true, planFirst: true },
  onEvent: (ev) => planEvents.push(ev)
})
const planOut = await planAgent.send('按学院统计人数')

const firstRoundAt = planEvents.findIndex((e) => e.type === 'round')
const planDeltas = planEvents
  .slice(0, firstRoundAt < 0 ? planEvents.length : firstRoundAt)
  .filter((e) => e.type === 'thinking')
  .map((e) => e.delta)
ck('初次思考分多块到达（不是一次性整段）', planDeltas.length >= 2, JSON.stringify(planDeltas))
ck('计划内容拼接完整', planDeltas.join('').includes('按学院 COUNTIF 汇总'), JSON.stringify(planDeltas.join('')))
ck('规划阶段的内心独白不上屏', !planDeltas.join('').includes('内心独白'), JSON.stringify(planDeltas.join('')))
ck('规划请求走流式', lastPlanReq?.stream === true, JSON.stringify(lastPlanReq?.stream))
ck('规划请求 max_tokens 压到 220 以内',
  Number(lastPlanReq?.max_tokens) > 0 && Number(lastPlanReq.max_tokens) <= 220,
  JSON.stringify(lastPlanReq?.max_tokens))
ck('计划提示词要求 3 行以内',
  /3 行/.test(JSON.stringify(lastPlanReq?.messages || [])), JSON.stringify(lastPlanReq?.messages))
ck('规划后主流程照常收尾', planOut.reply === '计划已确认', JSON.stringify(planOut.reply))

// 规划也是几秒钟的网络等待：点「停止」不能等它把 3 行吐完
const ac = new AbortController()
ac.abort()
const abortAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'plan-stream', thinking: true, planFirst: true },
  onEvent: () => {}
})
let abortMsg = ''
try { await abortAgent.send('按学院统计人数', { signal: ac.signal }) } catch (e) { abortMsg = String(e?.message || e) }
ck('规划阶段点停止能立刻中断', /已停止/.test(abortMsg), abortMsg)

console.log('\n[e2e] 长度截断：自动续写 + 取证')

const truncAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'truncate-once', thinking: false },
  onEvent: () => {}
})
const truncOut = await truncAgent.send('总结一下 Sheet3', { stream: true })
ck('撞到长度上限后自动续写并拼接', /看完 Sheet3 里这/.test(truncOut.reply) && /些数据后，结论是 42/.test(truncOut.reply),
  JSON.stringify(truncOut.reply))
ck('续写次数与结束原因可查', truncOut.continued === true && truncOut.finishReason === 'stop',
  JSON.stringify({ c: truncOut.continued, f: truncOut.finishReason }))

const alwaysTrunc = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'always-truncate', thinking: false },
  onEvent: () => {}
})
const alwaysOut = await alwaysTrunc.send('继续写', { stream: true })
ck('续写一次仍被截断时明确告知（不再假装说完）',
  /仍被长度上限截断/.test(alwaysOut.reply || '') && alwaysOut.finishReason === 'length',
  JSON.stringify({ tail: String(alwaysOut.reply).slice(-40), f: alwaysOut.finishReason }))

console.log('\n[e2e] 多轮：每轮思考块 + 会话纪要 + 轮次上限')

const events = []
const mrAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'multi-round', thinking: true, planFirst: false },
  maxRounds: 30,
  onEvent: (ev) => events.push(ev)
})
await mrAgent.send('给 I2 写一个公式')
const starts = events.filter((e) => e.type === 'thinking_start')
const ends = events.filter((e) => e.type === 'thinking_end')
ck('每一轮都有独立的思考块', starts.length >= 2 && ends.length >= 2,
  `start=${starts.length} end=${ends.length}`)
ck('思考事件带轮次号', starts.every((e) => typeof e.round === 'number'),
  JSON.stringify(starts.map((e) => e.round)))
ck('轮次事件带上限', events.some((e) => e.type === 'round' && e.total === 30),
  JSON.stringify(events.filter((e) => e.type === 'round')))
ck('工具调用事件带轮次号', events.some((e) => e.type === 'tool_start' && e.round === 1),
  JSON.stringify(events.filter((e) => e.type === 'tool_start').map((e) => e.round)))
ck('纪要记住了用过的公式', mrAgent.recap.join('\n').includes('=H2+2'),
  JSON.stringify(mrAgent.recap))
ck('下一轮的系统提示带上纪要', mrAgent.buildSystemPrompt('继续').includes('=H2+2'))
ck('轮次上限可自定义（30）', mrAgent.maxRounds === 30, String(mrAgent.maxRounds))
ck('轮次上限硬夹在 100 以内', new SheetAgent({ sheetApi, maxRounds: 999 }).maxRounds === 100)
ck('轮次上限非法值回落默认', new SheetAgent({ sheetApi, maxRounds: 0 }).maxRounds === 16)

console.log('\n[e2e] 会话：保存 / 列表 / 归档 / 改名 / 删除')

/*
 * 会话走的是纯文件存储，不经过 WPS 桥接 —— 所以即使关掉表格它也该能读写。
 * 这里用真实 HTTP 走一遍，确认路由、鉴权豁免与返回结构都对。
 */
const sess = {
  id: 'e2e-session-1',
  title: '统计各学院人数',
  doc: 'e2e.xlsx',
  messages: [
    { role: 'user', html: '统计各学院人数' },
    { role: 'assistant', html: '已完成，共 5 个学院' }
  ],
  agent: { history: [{ role: 'user', content: '统计各学院人数' }], recap: ['• profile_range A1:C20'] }
}
const sv = await api('/api/sessions', { action: 'save', session: sess })
ck('会话保存成功', sv.ok === true && sv.result.saved === true, JSON.stringify(sv))
ck('保存后出现在列表', (sv.result.list?.sessions || []).some((m) => m.id === sess.id),
  JSON.stringify(sv.result.list?.sessions))

const got = await api(`/api/sessions?id=${sess.id}`)
ck('按 id 取回完整会话',
  got.ok === true && got.result.messages.length === 2 && got.result.agent.recap.length === 1,
  JSON.stringify(got.ok ? { m: got.result.messages.length } : got))

const ar = await api('/api/sessions', { action: 'archive', id: sess.id })
ck('归档后进入已归档分组',
  ar.ok === true && ar.result.list.sessions.length === 0 && ar.result.list.archived.length === 1,
  JSON.stringify(ar.result?.list))

const back = await api('/api/sessions', { action: 'unarchive', id: sess.id })
ck('可以取消归档', back.ok === true && back.result.list.sessions.length === 1, JSON.stringify(back.result?.list))

const rn = await api('/api/sessions', { action: 'rename', id: sess.id, title: '改过的标题' })
ck('改名生效', rn.ok === true && rn.result.session.title === '改过的标题', JSON.stringify(rn.result?.session))

const noSess = await api('/api/sessions', { action: 'save' })
ck('缺 session 参数返回可读错误', noSess.ok === false && /缺少参数 session/.test(noSess.error || ''), JSON.stringify(noSess))

const badAct = await api('/api/sessions', { action: 'nonsense' })
ck('未知动作返回可用动作清单', badAct.ok === false && /未知的会话操作/.test(badAct.error || ''), JSON.stringify(badAct))

const delSess = await api('/api/sessions', { action: 'delete', id: sess.id })
ck('删除后列表清空', delSess.ok === true && delSess.result.list.total === 0, JSON.stringify(delSess.result?.list))

console.log('\n[e2e] Chat 只读模式拦截 & 写前自动存档 + /api/checkpoints 生命周期')

const roEvents = []
const chatAgent = new SheetAgent({
  sheetApi,
  mode: 'chat',
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'chat-try-write', thinking: false },
  onEvent: (ev) => roEvents.push(ev),
  onBeforeWrite: () => { throw new Error('Chat 只读模式绝不应该触发写前存档') }
})
const chatOut = await chatAgent.send('请帮我修改 Z99')
const roEnd = roEvents.find((e) => e.type === 'tool_end' && e.name === 'write_range')
ck('Chat 模式：工具拦截 EREADONLY 且未写入目标格',
  roEnd?.result?.code === 'EREADONLY' && !ws1.cells.get('99,26')?.value,
  JSON.stringify(roEnd?.result))
ck('Chat 模式：模型收到的 tools 不含 write_range',
  /收到写工具数=0/.test(chatOut.reply || ''), JSON.stringify(chatOut.reply))

let cpTriggers = 0
const awAgent = new SheetAgent({
  sheetApi,
  mode: 'agent',
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'agent-write-once', thinking: false },
  onBeforeWrite: () => { cpTriggers++ }
})
await awAgent.send('先读再写 D1')
ck('Agent 模式：只在首次写工具前触发 1 次 onBeforeWrite',
  cpTriggers === 1 && ws1.cells.get('1,4')?.value === 'V1', `cpTriggers=${cpTriggers}`)

const snap = sheetApi.captureWorkbookCheckpoint({ label: 'E2E基线', source: 'manual', prompt: '测试存档' })
const cpSave = await api('/api/checkpoints', { action: 'save', checkpoint: snap })
ck('/api/checkpoints save 成功并返回列表',
  cpSave.ok === true && cpSave.result.saved === true && cpSave.result.list.checkpoints.some((c) => c.id === snap.id),
  JSON.stringify(cpSave))

const cpGet = await api(`/api/checkpoints?id=${encodeURIComponent(snap.id)}`)
ck('/api/checkpoints GET?id= 取回完整快照（含 sheets）',
  cpGet.ok === true && Array.isArray(cpGet.result.sheets) && cpGet.result.sheets.length >= 1,
  JSON.stringify(cpGet.ok ? { sheets: cpGet.result.sheets?.length } : cpGet))

const cpUpd = await api('/api/checkpoints', { action: 'update', id: snap.id, pinned: true, writes: 'write_range · 1 步' })
ck('/api/checkpoints update 置顶与写摘要生效',
  cpUpd.ok === true && cpUpd.result.checkpoint.pinned === true && cpUpd.result.checkpoint.writes === 'write_range · 1 步',
  JSON.stringify(cpUpd))

const cpClear = await api('/api/checkpoints', { action: 'clear', keepPinned: true })
ck('/api/checkpoints clear 保留已置顶存档',
  cpClear.ok === true && cpClear.result.list.checkpoints.some((c) => c.id === snap.id),
  JSON.stringify(cpClear))

const cpDel = await api('/api/checkpoints', { action: 'delete', id: snap.id })
ck('/api/checkpoints delete 后清空',
  cpDel.ok === true && cpDel.result.list.total === 0,
  JSON.stringify(cpDel))

console.log('\n[e2e] 流式思考结束顺序 & 工具前过程叙述完整性')
const tttEvents = []
const tttAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'think-then-text', thinking: true, planFirst: false },
  onEvent: (ev) => tttEvents.push(ev)
})
const tttOut = await tttAgent.send('检查表格', { stream: true })
const firstTextIdx = tttEvents.findIndex((e) => e.type === 'text')
const firstEndIdx = tttEvents.findIndex((e) => e.type === 'thinking_end' && e.round === 1)
const secondTextIdx = tttEvents.findIndex((e, i) => i > firstTextIdx && e.type === 'text' && /已核对完成/.test(e.delta || ''))
const secondEndIdx = tttEvents.findIndex((e) => e.type === 'thinking_end' && e.round === 2)
const toolStartIdx = tttEvents.findIndex((e) => e.type === 'tool_start')
const narrTexts = tttEvents.slice(0, toolStartIdx).filter((e) => e.type === 'text').map((e) => e.delta).join('')
ck('第一轮叙述完整落到 tool_start 之前',
  firstTextIdx >= 0 && toolStartIdx > firstTextIdx && narrTexts === '有三张明细表需要先核对一下。',
  JSON.stringify({ narrTexts, firstTextIdx, toolStartIdx }))
ck('每轮 thinking_end 严格早于本轮首个 text（防止刷新后思考跑到回答下面）',
  firstEndIdx >= 0 && firstEndIdx < firstTextIdx && secondEndIdx >= 0 && secondEndIdx < secondTextIdx && /已核对完成/.test(tttOut.reply || ''),
  JSON.stringify({ firstEndIdx, firstTextIdx, secondEndIdx, secondTextIdx }))

console.log('\n[e2e] 高危操作二次确认开关（confirmDestructive）')
let denyWrites = 0
const denyEvents = []
const denyAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'destructive-clear', thinking: false, confirmDestructive: true },
  onEvent: (ev) => denyEvents.push(ev),
  onBeforeWrite: () => { denyWrites++ },
  onConfirmAction: async () => false
})
const denyOut = await denyAgent.send('清空 D1')
const denyEnd = denyEvents.find((e) => e.type === 'tool_end' && e.name === 'clear_range')
ck('高危确认拒绝：返回 EUSERDENIED、未清空 D1、未触发写前存档',
  denyEnd?.result?.code === 'EUSERDENIED' && ws1.cells.get('1,4')?.value === 'V1' && denyWrites === 0 && /取消/.test(denyOut.reply || ''),
  JSON.stringify({ code: denyEnd?.result?.code, d1: ws1.cells.get('1,4')?.value, denyWrites }))

let allowWrites = 0
const allowAgent = new SheetAgent({
  sheetApi,
  config: { baseUrl: llmBase, apiKey: 'sk-x', model: 'destructive-clear', thinking: false, confirmDestructive: true },
  onBeforeWrite: () => { allowWrites++ },
  onConfirmAction: async () => true
})
await allowAgent.send('允许清空 D1')
ck('高危确认放行：正常清空 D1 并触发 1 次写前存档',
  allowWrites === 1 && !ws1.cells.get('1,4')?.value,
  JSON.stringify({ allowWrites, d1: ws1.cells.get('1,4')?.value }))

mock.close()

console.log(`\n  通过 ${pass} 项，失败 ${fail} 项\n`)
process.exit(fail===0?0:1)
