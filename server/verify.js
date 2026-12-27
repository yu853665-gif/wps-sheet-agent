/**
 * verify.js —— 加载项工程结构校验
 *
 * 检查 dist 产物是否满足 WPS 加载项的加载要求：
 *   1. 关键资源可访问
 *   2. manifest.xml 字段正确
 *   3. ribbon.xml 声明的回调在 ribbon.js 中都有定义
 *   4. main.js 正确引入 ribbon.js
 *   5. taskpane 引用的模块路径存在
 *   6. publish.xml 注册正确（指向本地服务）
 *
 * 运行：node server/verify.js
 */

import http from 'node:http'
import { readFile } from 'node:fs/promises'
import { join, extname, normalize } from 'node:path'
import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { existsSync } from 'node:fs'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = join(__dirname, '..', 'dist')

let pass = 0
let fail = 0
const ck = (name, cond, detail) => {
    if (cond) { pass++; console.log(`  ✓ ${name}`) }
    else { fail++; console.log(`  ✗ ${name}${detail ? ` — ${detail}` : ''}`) }
}

const MIME = {
    '.html': 'text/html; charset=utf-8',
    '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8',
    '.svg': 'image/svg+xml',
    '.xml': 'application/xml; charset=utf-8',
    '.json': 'application/json'
}

console.log('\n[verify] 加载项工程结构校验')

const server = http.createServer(async (req, res) => {
    let p = decodeURIComponent(new URL(req.url, 'http://x').pathname)
    if (p === '/') p = '/index.html'
    const fp = join(ROOT, normalize(p).replace(/^(\.\.[/\\])+/, ''))
    try {
        const buf = await readFile(fp)
        res.writeHead(200, { 'Content-Type': MIME[extname(fp)] || 'application/octet-stream' })
        res.end(buf)
    } catch {
        res.writeHead(404)
        res.end('404')
    }
})

await new Promise((r) => server.listen(0, '127.0.0.1', r))
const PORT = server.address().port
const base = `http://127.0.0.1:${PORT}`

/** 取资源文本。 */
async function get(path) {
    const res = await fetch(base + path)
    return { status: res.status, text: res.status === 200 ? await res.text() : '' }
}

/**
 * sheet 层的全部源码。
 *
 * 这一层已经拆成 sheet.js + sheet/{base,read,write,formula}.js。
 * 断言关心的是「实现里有没有用它」，不是「它在哪个文件里」——
 * 拼起来再匹配。否则每搬一次代码就要改几十条不相关的断言，
 * 而搬代码本来就不该改变行为契约。
 */
const SHEET_PARTS = [
    'src/core/sheet.js', 'src/core/sheet/base.js', 'src/core/sheet/read.js', 'src/core/sheet/profile.js',
    'src/core/sheet/backup.js', 'src/core/sheet/format.js',
    'src/core/sheet/write.js', 'src/core/sheet/sheet-ops.js', 'src/core/sheet/formula.js',
    'src/core/sheet/audit.js', 'src/core/sheet/transform.js',
    'src/core/sheet/analyze.js', 'src/core/sheet/checkpoint.js',
    'src/core/sheet/visual.js', 'src/core/sheet/link.js'
]
const UI_PARTS = [
    'src/ui/taskpane.js', 'src/ui/timeline.js', 'src/ui/metrics-ui.js',
    'src/ui/settings-modal.js', 'src/ui/session-modal.js',
    'src/ui/archive-modal.js', 'src/ui/welcome-view.js',
    'src/ui/selection-bar.js', 'src/ui/doc-status.js',
    'src/ui/fact-card.js', 'src/ui/run-progress.js', 'src/ui/turn-rewind.js', 'src/ui/slash-menu.js'
]
const AGENT_PARTS = [
    'src/core/agent.js', 'src/core/agent-guards.js', 'src/core/agent-compaction.js'
]
const TOOLS_PARTS = [
    'src/core/tools.js', 'src/core/tool-schemas.js', 'src/core/tool-registry.js', 'src/core/batch-tx.js', 'src/core/tool-normalize.js', 'src/core/common.js'
]
async function readUiSrc() {
    const out = []
    for (const rel of UI_PARTS) {
        const r = await get('/' + rel)
        if (r.status === 200) out.push(r.text)
    }
    return out.join('\n')
}
async function readSheetSrc() {
    const out = []
    for (const rel of SHEET_PARTS) {
        const r = await get('/' + rel)
        if (r.status === 200) out.push(r.text)
    }
    return out.join('\n')
}
async function readAgentSrc() {
    const out = []
    for (const rel of AGENT_PARTS) {
        const r = await get('/' + rel)
        if (r.status === 200) out.push(r.text)
    }
    return out.join('\n')
}
async function readToolsSrc() {
    const out = []
    for (const rel of TOOLS_PARTS) {
        const r = await get('/' + rel)
        if (r.status === 200) out.push(r.text)
    }
    return out.join('\n')
}

/* 0) dist 必须与源码同步
 *
 * verify 只服务 dist。忘了 build 时，下面所有 UI 断言测的都是旧产物：
 * 源码里明明有问题，测试却全绿 —— autoScroll 递归爆栈就是这么漏过去的
 * （src 是递归版、dist 还是好的，于是「滚动」那条断言一直通过）。
 */
console.log('\n[0] dist 与源码同步')
const SYNC_FILES = [
    'src/ui/taskpane.js', 'src/ui/timeline.js', 'src/ui/metrics-ui.js',
    'src/ui/settings-modal.js', 'src/ui/session-modal.js',
    'src/ui/archive-modal.js', 'src/ui/welcome-view.js',
    'src/ui/selection-bar.js', 'src/ui/doc-status.js',
    'src/ui/fact-card.js', 'src/ui/run-progress.js', 'src/ui/turn-rewind.js', 'src/ui/slash-menu.js',
    'src/ui/taskpane.css', 'src/ui/taskpane.html',
    'src/core/agent.js', 'src/core/agent-guards.js', 'src/core/agent-compaction.js',
    'src/core/sheet.js', 'src/core/tools.js', 'src/core/tool-schemas.js', 'src/core/tool-registry.js', 'src/core/batch-tx.js', 'src/core/tool-normalize.js', 'src/core/common.js',
    'src/core/checkpoints.js', 'src/core/http-client.js',
    'src/core/sheet/base.js', 'src/core/sheet/read.js', 'src/core/sheet/profile.js',
    'src/core/sheet/backup.js', 'src/core/sheet/format.js',
    'src/core/sheet/write.js', 'src/core/sheet/sheet-ops.js', 'src/core/sheet/formula.js',
    'src/core/sheet/audit.js', 'src/core/sheet/transform.js',
    'src/core/sheet/analyze.js', 'src/core/sheet/checkpoint.js',
    'src/core/sheet/visual.js', 'src/core/sheet/link.js',
    'src/core/word.js', 'src/core/word-tools.js', 'src/core/word-tool-schemas.js',
    'src/core/llm.js', 'src/core/bridge.js', 'src/core/budget.js',
    'src/functions.js'
]
for (const rel of SYNC_FILES) {
    const srcPath = join(__dirname, '..', rel)
    const distPath = join(ROOT, rel)
    let a = ''
    let b = ''
    try { a = await readFile(srcPath, 'utf8') } catch { /* 源码缺失 */ }
    try { b = await readFile(distPath, 'utf8') } catch { /* 产物缺失 */ }
    ck(`dist 同步：${rel}`, !!a && a === b, a ? '先跑 npm run build' : '源码不存在')
}

/* 1) 资源可达性 */
console.log('\n[1] 资源可达性')
const REQUIRED = [
    '/index.html', '/main.js', '/manifest.xml', '/ribbon.xml',
    '/src/ui/ribbon.js', '/src/ui/taskpane.html', '/src/ui/taskpane.js', '/src/ui/timeline.js', '/src/ui/taskpane.css',
    '/src/ui/metrics-ui.js', '/src/ui/settings-modal.js', '/src/ui/session-modal.js', '/src/ui/archive-modal.js',
    '/src/ui/welcome-view.js', '/src/ui/selection-bar.js', '/src/ui/doc-status.js',
    '/src/ui/fact-card.js', '/src/ui/run-progress.js', '/src/ui/turn-rewind.js', '/src/ui/slash-menu.js',
    '/src/core/sheet.js', '/src/core/sheet/profile.js', '/src/core/sheet/sheet-ops.js', '/src/core/sheet/backup.js', '/src/core/sheet/format.js', '/src/core/sheet/audit.js', '/src/core/sheet/transform.js', '/src/core/sheet/analyze.js',
    '/src/core/sheet/checkpoint.js', '/src/core/sheet/visual.js', '/src/core/sheet/link.js', '/src/core/checkpoints.js', '/src/core/http-client.js', '/src/core/common.js',
    '/src/core/word.js', '/src/core/word-tools.js', '/src/core/word-tool-schemas.js',
    '/src/core/agent.js', '/src/core/agent-guards.js', '/src/core/agent-compaction.js', '/src/core/budget.js', '/src/core/skills.js',
    '/src/core/tools.js', '/src/core/tool-schemas.js', '/src/core/tool-registry.js', '/src/core/batch-tx.js', '/src/core/tool-normalize.js', '/src/core/llm.js', '/src/core/bridge.js', '/src/core/config.js',
    '/images/agent.svg', '/images/formula.svg', '/images/api.svg'
]
for (const p of REQUIRED) {
    const r = await get(p)
    ck(`可访问 ${p}`, r.status === 200, `HTTP ${r.status}`)
}

/* 2) manifest 字段 */
console.log('\n[2] manifest.xml')
const mf = (await get('/manifest.xml')).text
const name = /<Name>(.*?)<\/Name>/.exec(mf)?.[1]
const ns = /<Namespace>(.*?)<\/Namespace>/.exec(mf)?.[1]
const apiVer = /<ApiVersion>(.*?)<\/ApiVersion>/.exec(mf)?.[1]
ck('含 Name 字段', !!name, name)
ck('Name 与目录/命名一致', name === 'WpsSheetAgent', name)
ck('含 Namespace 字段', !!ns, ns)
ck('含 ApiVersion', apiVer === '1.0.0', apiVer)

/* 3) ribbon 回调绑定 */
console.log('\n[3] ribbon.xml 回调绑定')
const rb = (await get('/ribbon.xml')).text
const rjs = (await get('/src/ui/ribbon.js')).text
const CALLBACKS = ['OnAddinLoad', 'OnAction', 'GetImage', 'OnGetEnabled', 'OnGetVisible', 'OnGetLabel']
for (const fn of CALLBACKS) {
    const declared = new RegExp(`="${fn}"`).test(rb)
    const defined = new RegExp(`function\\s+${fn}\\s*\\(`).test(rjs)
    ck(`回调 ${fn} 已绑定且已定义`, declared && defined, `绑定=${declared} 定义=${defined}`)
}
ck('ribbon.xml 引用 onLoad', rb.includes('onLoad="OnAddinLoad"'))

/*
 * OnAddinLoad 里绝不能出现走 JSAPI 桥的调用。
 * 真机事故：在这里同步订阅 ApiEvent，WPS 事件桥尚未就绪 → 主线程死锁在
 * OnAddinLoad 里，功能区图标都没渲染，整个 WPS 卡死只能强关。
 * 这里用「函数体 + 紧随其后的下一个 function 声明」切出函数体做静态检查。
 */
{
    const m = rjs.match(/function\s+OnAddinLoad\s*\([^)]*\)\s*\{([\s\S]*?)\n\}/)
    const body = m ? m[1] : ''
    ck('OnAddinLoad 函数体可定位', !!body)
    const BRIDGE_CALLS = ['ApiEvent', 'CreateTaskPane', 'GetTaskPane', 'InvalidateControl',
        'ActiveWorkbook', 'ActiveSheet', 'Selection', '.Range(', '.Sheets']
    const hit = BRIDGE_CALLS.filter((k) => body.includes(k))
    ck('OnAddinLoad 不直接调用 JSAPI 桥（卡死回归）', body.length > 0 && hit.length === 0,
        hit.length ? `出现：${hit.join('、')}` : '')
    // 自动打开必须经由定时器推迟：函数体里既不能直接调 autoOpenPane，也不能 await
    ck('OnAddinLoad 只排定时器、不同步执行',
        !/autoOpenPane\s*\(/.test(body) && !/^\s*await\s/m.test(body) && /scheduleAutoOpen\(/.test(body))
}

/* 4) main.js 引入 */
console.log('\n[4] 入口与模块引用')
const mj = (await get('/main.js')).text
ck('main.js 引入 ribbon.js', mj.includes('src/ui/ribbon.js'))

const tp = (await get('/src/ui/taskpane.html')).text
ck('taskpane.html 引入 taskpane.js', tp.includes('./taskpane.js'))
ck('taskpane.html 引入 taskpane.css', tp.includes('./taskpane.css'))

// taskpane.js 的相对 import 必须都能解析到
const tpjs = (await get('/src/ui/taskpane.js')).text
const imports = [...tpjs.matchAll(/from\s+'(\.[^']+)'/g)].map((m) => m[1])
ck('taskpane.js 使用相对模块导入', imports.length > 0)
for (const imp of imports) {
    // 以 /src/ui/ 为基准解析相对路径
    const resolved = normalize(join('/src/ui', imp)).replace(/\\/g, '/')
    const r = await get(resolved)
    ck(`导入路径可解析 ${imp}`, r.status === 200, `-> ${resolved} HTTP ${r.status}`)
}

/* 5) 关键 API 契约 */
console.log('\n[5] 表格 API 契约')
const sh = await readSheetSrc()
for (const api of ['Formula', 'Value2', 'ClearContents', 'Merge', 'UnMerge', 'NumberFormat', 'Interior', 'Font']) {
    ck(`sheet.js 使用 ${api}`, sh.includes(api))
}
ck('sheet.js 走 window.Application', sh.includes('window.Application'))
// 回归：WPS JSAPI 的 Range 没有 RowEnd / ColumnEnd，用了会得到 NaN
ck('sheet.js 不访问不存在的 Range.RowEnd', !/\.RowEnd\b/.test(sh))
ck('sheet.js 不访问不存在的 Range.ColumnEnd', !/\.ColumnEnd\b/.test(sh))
ck('sheet.js 用 Rows.Count 求行数', /Rows\.Count|Rows && r\.Rows\.Count|r\.Rows/.test(sh))

/* 6) publish.xml 注册 */
console.log('\n[6] WPS 注册文件')
const jsaddonsDir = join(process.env.APPDATA || '', 'kingsoft', 'wps', 'jsaddons')
const publishPath = join(jsaddonsDir, 'publish.xml')
if (existsSync(publishPath)) {
    const pub = await readFile(publishPath, 'utf8')
    ck('publish.xml 注册了本插件', pub.includes('WpsSheetAgent'))
    ck('publish.xml 类型为 et（表格）', /type="et"/.test(pub))
    const urlMatch = /url="([^"]+)"/.exec(pub)
    ck('publish.xml 指向 HTTP 地址', !!urlMatch && urlMatch[1].startsWith('http'), urlMatch?.[1])
    ck('publish.xml 是线上插件节点', pub.includes('jspluginonline'))
} else {
    ck('publish.xml 已生成（未注册）', false, `未找到 ${publishPath}，请执行 node server/register.js`)
}

/* 7) 语法校验
 *
 * src/ 下的文件由 copyFile 直接拷贝，不进 Vite 打包图 —— 构建不会发现它们的语法错误。
 * 这里用 esbuild 解析一遍（只解析、不执行），把这类错误拦在交付前。
 */
console.log('\n[7] 模块语法校验')
let esbuild = null
try { esbuild = await import('esbuild') } catch { /* 未安装则跳过 */ }

if (esbuild) {
    const MODULES = [
        '/src/ui/taskpane.js', '/src/ui/timeline.js', '/src/ui/metrics-ui.js',
        '/src/ui/settings-modal.js', '/src/ui/session-modal.js',
        '/src/ui/archive-modal.js',
        '/src/ui/ribbon.js',
        '/src/core/sheet.js', '/src/core/sheet/audit.js',
        '/src/core/sheet/transform.js', '/src/core/sheet/analyze.js',
        '/src/core/sheet/checkpoint.js', '/src/core/sheet/visual.js', '/src/core/sheet/link.js', '/src/core/checkpoints.js', '/src/core/http-client.js',
        '/src/core/word.js', '/src/core/word-tools.js',
        '/src/core/agent.js', '/src/core/budget.js',
        '/src/core/skills.js', '/src/core/tools.js', '/src/core/llm.js',
        '/src/core/bridge.js', '/src/core/config.js', '/src/core/session.js'
    ]
    for (const m of MODULES) {
        const src = (await get(m)).text
        try {
            await esbuild.transform(src, { loader: 'js', format: 'esm' })
            ck(`语法正确 ${m}`, true)
        } catch (e) {
            ck(`语法正确 ${m}`, false, String(e.message || e).split('\n')[0])
        }
    }
} else {
    console.log('  (esbuild 不可用，跳过语法校验)')
}

/* 8) 面板 DOM 契约
 *
 * JS 里 $('xxx') 取不到元素时不会报错，只会静默失效（例如设置面板打不开）。
 * 这里把「JS 引用的 id 必须都在 HTML 里」变成断言。
 */
console.log('\n[8] 面板 DOM 契约')
const htmlSrc = (await get('/src/ui/taskpane.html')).text
const jsSrc = await readUiSrc()
const cssSrc = (await get('/src/ui/taskpane.css')).text
const mdSrc = (await get('/src/ui/md.js')).text
const traceSrc = (await get('/src/ui/trace.js')).text
/*
 * 预览页与前端源码要从磁盘读。
 * HTTP 那条路会经过 vite：HTML 里的内联 module 被抽成 html-proxy，
 * JS 里的相对 import 被改写成绝对路径 —— 拿来断言源码内容全是假的。
 */
const previewSrc = await readFile(join(__dirname, '..', 'bench', 'ui-preview.html'), 'utf8')
const srcUiJs = [
    await readFile(join(__dirname, '..', 'src', 'ui', 'taskpane.js'), 'utf8'),
    await readFile(join(__dirname, '..', 'src', 'ui', 'timeline.js'), 'utf8')
].join('\n')

const domIds = new Set([...htmlSrc.matchAll(/id="([^"]+)"/g)].map((m) => m[1]))
const jsRefs = new Set([...jsSrc.matchAll(/\$\('([^']+)'\)/g)].map((m) => m[1]))
const missingIds = [...jsRefs].filter((id) => !domIds.has(id))
ck('taskpane.js 引用的元素 id 都存在', missingIds.length === 0, missingIds.join(', ') || '全部存在')

for (const cls of ['think', 'think-body', 'switch', 'model-tag', 'test-result', 'hint',
    'docbar', 'doc-main', 'sess-tab', 'sess-item', 'sess-list', 'sess-op',
    'sel-chip', 'sel-text', 'sel-x', 'msg-sel',
    'welcome', 'qa', 'md-table', 'code-block', 'msg-ops', 'jump', 'toast', 'composer-box']) {
    ck(`样式类 .${cls} 已定义`, cssSrc.includes(`.${cls}`))
}
ck('设置面板含思考开关', htmlSrc.includes('cfgThinking') && htmlSrc.includes('cfgPlanFirst'))
ck('设置面板含服务商预设下拉', htmlSrc.includes('cfgPreset'))

/* 8b) 选区跟随
 *
 * 少了这几个节点，面板不会报错，只会「选中单元格却什么都不显示」——
 * 用户根本无从判断是自己没选上还是功能坏了。
 */
console.log('\n[8b] 选区跟随契约')
for (const id of ['selChip', 'selText', 'btnSelClear']) {
    ck(`选区控件 ${id} 存在`, domIds.has(id))
}
ck('面板监听选区变化', /AddApiEventListener\('SelectionChange'/.test(jsSrc) || /refreshSelection/.test(jsSrc))
ck('发送时把选区交给 Agent', /selection:\s*selSnapshot/.test(jsSrc))

/* 9) 会话 UI 契约
 *
 * 会话是「对话不再丢」的唯一入口。按钮少一个、页签少一个，
 * 用户就没法新建或找回归档的对话，而这类缺失在页面上表现为「点了没反应」。
 */
console.log('\n[9] 会话 UI 契约')
for (const id of ['btnSessionList', 'btnNewSession', 'sessionModal', 'sessList',
    'tabActive', 'tabArchived', 'btnPurgeArchived', 'btnCloseSessions']) {
    ck(`会话控件 ${id} 存在`, domIds.has(id))
}
ck('会话弹窗含「已归档」页签', htmlSrc.includes('已归档'))
ck('会话说明写明存储位置', /sessions\//.test(htmlSrc))
ck('面板不再依赖 sessionStorage 存对话', !/const CHAT_KEY = 'agent_chat_history'/.test(jsSrc))

/* 10) 工具行归属契约
 *
 * 这是「错误归属串台」的防线：结束一个工具时必须按调用 id 找回它自己那一行。
 * 早期用 lastElementChild 兜底，于是 read_range 的错误被写到上一条 batch 上，
 * 用户照着错的线索去查。任何形式的「拿最后一条凑数」都不允许再出现。
 */
console.log('\n[10] 工具行归属契约')
ck('工具行按调用 id 记账', /toolLines\.set\(id/.test(jsSrc) && /toolLines\.get\(id/.test(jsSrc))
ck('过程卡片按调用 id 记账', /procCards\.set\(id/.test(jsSrc) && /procCards\.get\(id/.test(jsSrc))
ck('结束工具不再回落到「最后一条」',
    !/toolLogEl\.lastElementChild/.test(jsSrc) || !/const line = .*lastElementChild/.test(jsSrc))
ck('tool_end 不再直接覆写 last.innerHTML', !/last\.innerHTML\s*=/.test(jsSrc))
ck('开始/结束工具都带上事件里的 id',
    /beginTool\(ev\.name, ev\.args, ev\.id\)/.test(jsSrc) &&
    /endTool\(ev\.name, ev\.args, ev\.result, ev\.id\)/.test(jsSrc))
ck('过程卡片同样按 id 收尾', /endProcess\(ev\.name, ev\.args, ev\.result, dur, ev\.id\)/.test(jsSrc))
ck('错误里保留 retryable 供面板展示', /r\.retryable === false/.test(jsSrc))

/* 11) 长思考的渲染契约
 *
 * 推理模型一次能吐几万字、几千个 delta。每个 delta 都重写文本节点 + 强制滚动，
 * 在 WPS 内嵌浏览器里就是「思考一长就卡死」。这里把三条约束钉死。
 */
console.log('\n[11] 长思考渲染契约')
ck('思考增量不再整段重写文本节点', !/thinkBody\.textContent \+=|body\.textContent \+= delta/.test(jsSrc))
ck('思考增量用 appendData 追加', /appendData\(/.test(jsSrc))
ck('思考增量合并到一帧渲染', /requestAnimationFrame/.test(jsSrc) && /thinkRaf/.test(jsSrc))
ck('思考正文有 DOM 上限（不会无限长）', /THINK_DOM_LIMIT/.test(jsSrc))
ck('滚动只在「用户本来在底部」时跟随', /stickBottom/.test(jsSrc) && /autoScroll\(/.test(jsSrc))
ck('发送新消息时强制回到底部', /stickBottom = true[\s\S]{0,40}autoScroll\(true\)/.test(jsSrc))
/*
 * autoScroll 不能调用自己。
 *
 * 曾经用全局替换把调用点改成 autoScroll()，连函数体内那一行也换了 ——
 * stickBottom 默认为 true，于是每次追加消息、每次打开历史会话都无限递归，
 * 报 Maximum call stack size exceeded，整个面板的 JS 都没跑完，
 * 表现为「按回车没反应 + 打开旧会话报错」。这条断言就是用来守住那一行的。
 */
ck('autoScroll 不会调用自己（历史爆栈点）', (() => {
    const m = /function autoScroll\(force\)\s*\{([\s\S]*?)\n\}/.exec(jsSrc)
    if (!m) return false
    // 去掉注释再看，避免注释里提到函数名造成误报
    const body = m[1].replace(/\/\*[\s\S]*?\*\//g, '').replace(/\/\/.*$/gm, '')
    return !/autoScroll\s*\(/.test(body) && /chatEl\.scrollTop\s*=\s*chatEl\.scrollHeight/.test(body)
})(), 'autoScroll 函数体必须真的滚动，而不是递归')
ck('顶栏上下文账目带工具明细', /updateUsage\(res\.usage, res\.context\)/.test(jsSrc))
/* 标题只由第一条消息决定，之后不能再覆盖（否则老会话全变成最后一句「继续」） */
ck('自动标题只生效一次', /titleFromText\(text\)[\s\S]{0,700}?titleAuto = false/.test(jsSrc), '缺少 titleAuto = false')
ck('思考记录进会话时做了截断', /已省略/.test(jsSrc) && /thinkChars/.test(jsSrc))

/* 11b) 流式正文与「跑完就收」的契约
 *
 * 正文是比思考更长的流：推理模型一轮回复上万字，几十个上百个 delta。
 * 原来的 `streamBubble.textContent += ev.delta` 每个 delta 都重建文本节点（O(n²)），
 * 再读一次 innerHTML 存档、再滚一次底 —— 三笔开销叠起来就是「越写越卡」。
 * 另外对话结束后十几张过程卡片全摊着，找结论要翻好几屏。
 */
console.log('\n[11b] 流式正文与收尾折叠')
ck('流式正文不再整段重写文本节点', (() => {
    // 注释里会举例说明旧写法，先剥掉注释再判，否则注释自己就能让断言误报
    const code = jsSrc.replace(/\/\*[\s\S]*?\*\//g, '').replace(/\/\/.*$/gm, '')
    return !/streamBubble\.textContent \+=/.test(code) && /streamNode\.appendData\(/.test(code)
})())
ck('流式正文排版有节流（不随每个 delta 重排）',
    /function scheduleStreamPaint\(/.test(jsSrc) && /streamPaintTimer/.test(jsSrc) &&
    /streamText\.length > MD_LIVE_MAX/.test(jsSrc))
ck('流式正文存档有节流（不每个 delta 读一次 DOM）', (() => {
    const fn = (/^([ \t]*)function appendStreamText\(delta\) \{[\s\S]*?\n\1\}/m.exec(jsSrc) || [''])[0]
    return fn.length > 0 && /streamSavedAt/.test(fn) && !/innerHTML/.test(fn)
})())
ck('流式正文收尾会 flush 缓冲', /function settleStream\(/.test(jsSrc) && /settleStream\(\)/.test(jsSrc))
ck('高频滚动走合帧调度', /function scheduleScroll\(/.test(jsSrc) && /scheduleScroll\(\)/.test(jsSrc))
ck('对话结束统一收起过程卡片与思考块',
    /function collapseTraces\(/.test(jsSrc) &&
    /collapseTraces\(\)/.test(jsSrc) &&
    /\.msg\.process details, \.msg\.think details/.test(jsSrc))
ck('恢复历史会话时也收起（存档可能带着 open）',
    /function renderSession\([\s\S]{0,4200}?collapseTraces\(\)/.test(jsSrc))
ck('思考块结束后把正文移出 DOM，展开时才填充',
    /details\._fullText = full/.test(jsSrc) && /function fillThinkBody\(/.test(jsSrc))
ck('思考块只绑一次展开填充', /_toggleBound/.test(jsSrc))

/* 11b-2) 前端细节契约
 *
 * 这几条不是「好不好看」，而是「会不会静默失效」：
 * 面板跑在 WPS 内嵌浏览器里，样式盖掉 hidden、正文渲染成源码这类问题
 * 在开发机上往往看不出来，只有真机上才表现为「按钮点了没反应」。
 */
console.log('\n[11b-2] 前端细节')
ck('Markdown 渲染器独立成模块并导出 mdRender',
    /export function mdRender\(/.test(mdSrc) && /export function escapeHtml\(/.test(mdSrc))
ck('正文先转义再排版（模型输出里的 HTML 不会被解析）',
    /escapeHtml\(s\)/.test(mdSrc) && !/\.innerHTML\s*=/.test(mdSrc))
ck('表格与代码块都能独立成块渲染',
    /md-table/.test(mdSrc) && /code-block/.test(mdSrc) && /code-copy/.test(mdSrc))
ck('taskpane 用 mdRender 渲染助手正文（不再只认行内 code）',
    /import \{[^}]*\bmdRender\b[^}]*\bdecodeEntities\b[^}]*\} from '\.\/md\.js'/.test(jsSrc) &&
    /mdRender\(res\.reply/.test(jsSrc) && /mdRender\(streamText\)/.test(jsSrc))
ck('旧会话里转义过的纯文本会补一次排版（不做数据迁移）',
    /function restoreHtml\(/.test(jsSrc) && /decodeEntities\(raw\)/.test(jsSrc))
ck('欢迎页四个快捷入口可直接发问',
    /QUICK_ACTIONS/.test(jsSrc) && /data-prompt/.test(jsSrc) && /send\(quick\.getAttribute\('data-prompt'\)/.test(jsSrc))
ck('复制按钮走对话区事件代理（历史消息不用逐个绑定）',
    /chatEl\.addEventListener\('click'/.test(jsSrc) && /data-act="copy"/.test(jsSrc) && /\.code-copy/.test(jsSrc))
ck('hidden 属性优先于 display 规则（否则选区条永远显示）',
    /\[hidden\] \{ display: none !important; \}/.test(cssSrc))
ck('窄面板里表格可横向滚动、表头允许折行',
    /\.md-table \{[\s\S]{0,200}?overflow-x: auto/.test(cssSrc) &&
    /\.md-table th \{ white-space: normal; \}/.test(cssSrc))
ck('深色模式只换变量，不写第二套规则',
    /@media \(prefers-color-scheme: dark\)/.test(cssSrc) && /--bg: #14161b/.test(cssSrc))
ck('输入框随内容长高、长回复退回纯文本追加',
    /function autoGrow\(/.test(jsSrc) && /MD_LIVE_MAX = 6000/.test(jsSrc))
ck('实心块的渐变只用变量（深色模式下不能写死深色端点）',
    /--ink-a: #1d232c/.test(cssSrc) && /var\(--ink-a\)/.test(cssSrc) &&
    !/linear-gradient\([^)]*#0b0e13/.test(cssSrc) && !/linear-gradient\([^)]*#2b333f/.test(cssSrc))
ck('运行指示条只在忙碌时扫光',
    /\.activity \{[^}]*height: 2px/.test(cssSrc) && /\.busy \.activity::after/.test(cssSrc))
ck('欢迎页入口有序号与悬停箭头', /\.qa-n \{/.test(cssSrc) && /\.qa-go \{/.test(cssSrc))
ck('文档名用 em 限宽（百分比在收缩容器里会算成很小的值）',
    /\.doc-name \{[^}]*max-width: 9em/.test(cssSrc))
ck('减少动效时连延迟一起清零（否则卡片先隐形）',
    /animation-delay: 0s !important/.test(cssSrc))
/*
 * 过程折叠：一段任务里的思考与工具调用收进同一个容器，容器再折一行。
 * 这几条守的是「版面不再被执行细节淹没」——
 * 每步各折一行时，跑十几步仍然要翻好几屏才看得到结论。
 */
ck('思考块与工具卡片都挂进过程容器（不再各自占一行）',
    /className = 'trace-group'/.test(jsSrc) &&
    /thinks \+= 1[\s\S]{0,80}?group\.body\.appendChild\(wrap\)/.test(jsSrc) &&
    /steps \+= 1[\s\S]{0,120}?group\.body\.appendChild\(wrap\)/.test(jsSrc))
ck('一段过程只折一行：折叠按容器走，有失败才展开',
    /traceSealedOpen\(/.test(jsSrc) && /\.trace-group\[data-live="1"\]/.test(jsSrc))
ck('叙述气泡会断开容器（「话」留在外面，执行细节收进去）',
    /function openStreamBubble\(\)[\s\S]{0,700}?traceGroup = null/.test(jsSrc))
ck('恢复历史会话时也按容器重新分组（存档格式不变）',
    /function renderSession\([\s\S]{0,1400}?renderMessages\(/.test(jsSrc) &&
    /function renderMessages\([\s\S]{0,1400}?makeTraceGroup\(false\)/.test(jsSrc))
ck('过程时间线限高滚动（跑二十步也只占一块）',
    /\.tg-body \{[\s\S]{0,260}?max-height: 240px[\s\S]{0,140}?overflow-y: auto/.test(cssSrc))
ck('容器禁掉 flex 收缩（否则会被压成一条线）',
    /\.trace-group \{[\s\S]{0,600}?flex: none/.test(cssSrc))
ck('摘要文案与折叠判定在 trace.js，预览页复用同一份',
    /from '\.\/trace\.js'/.test(srcUiJs) && /export function traceMetaText/.test(traceSrc) &&
    /export function traceSealedOpen/.test(traceSrc) &&
    /from '\.\.\/src\/ui\/trace\.js'/.test(previewSrc) && /traceMetaText\(state\)/.test(previewSrc))
/*
 * 执行断点：关面板/刷新后要说得清「改到哪一步」。
 * 这几条守的是「别把一份旧计划当真」——
 * 恢复时只给断点摘要，由模型先读一遍现状再决定怎么继续。
 */
ck('每步执行都记进断点（工具名 + 地址 + 成败）',
    /recordRunStep\(ev\.name, ev\.args, r, isMut\)/.test(jsSrc) &&
    /function recordRunStep/.test(jsSrc))
ck('断点只存摘要，不存工具返回值（几十步也只有几 KB）',
    /run\.steps\.push\(\{\s*[\s\S]{0,80}?tool:/.test(jsSrc) &&
    !/run\.steps\.push\([\s\S]{0,200}?result/.test(jsSrc))
ck('任务正常结束会封口（中断/失败/超轮次保留 done:false 可续跑）',
    /function finalizeRun/.test(jsSrc) && /finalizeRun\(/.test(jsSrc) &&
    /run\.done\s*=\s*next\s*===\s*'completed'/.test(jsSrc))
ck('恢复时先读现状再动手，不拿旧计划硬改',
    /function buildResumePrompt/.test(jsSrc) &&
    /请先读取相关区域核对当前/.test(jsSrc) &&
    /不要重复执行/.test(jsSrc))
ck('中断卡片带「接着做」入口，且样式走变量',
    /data-act="resume"/.test(jsSrc) && /\.recover-card \{/.test(cssSrc) &&
    /\.recover-h \{/.test(cssSrc))
ck('点「接着做」时如果正在跑任务会拦住（不叠两个任务）',
    /data-act="resume"[\s\S]{0,200}?if \(streaming\)/.test(jsSrc))

ck('思考存档是裸 details，恢复时补回 .msg.think 外壳',
    /role === 'think' && \/\^<details\/i\.test\(html\.trim\(\)\)/.test(jsSrc))

/* 11c) 多工作簿与批量计算的三条硬约束
 *
 * 都是薪酬场景实测换来的，不是设计构想：
 *  · 多簿上下文只说「几张贴」→ 模型去猜 Sheet1，白撞一轮（社保核对 5'54" 里有一轮就花在这）；
 *  · 逐格 set_formula 做 60 人 × 15 列 → 4 分钟只算完 4 个人；
 *  · 跨表意图写成 =A2 → 自引用连撞三列 → 触发熔断，整个任务作废。
 */
console.log('\n[11c] 多簿与批量计算')
const paySheetSrc = await readSheetSrc()
const payAgentSrc = await readAgentSrc()
ck('多簿上下文列出表名而非只有数量', /briefSheets\(b\)/.test(paySheetSrc))
ck('循环引用提示点明「跨表必须带表名」', /跨表取数[\s\S]{0,30}必须带表名/.test(paySheetSrc))
ck('提示把多个 calculate 装进一次 batch', /把几十个 calculate 装进/.test(payAgentSrc))
ck('连续逐格写同列公式时劝停', /formulaCol/.test(payAgentSrc) && /已连续 5 次用 set_formula/.test(payAgentSrc))
ck('提示按主键拼结果行要抽查（实测有同行错位）', /按主键拼结果行/.test(payAgentSrc))
ck('提示中间辅助表用完就删', /辅助表[\s\S]{0,20}用完就删/.test(payAgentSrc))

/* ------------------------------------------------------------------ *
 * [12] 只想了没说：空正文必须救回来
 *
 * 推理模型的 reasoning 和正文共用 max_tokens。思考写到七八千字时正文预算见底，
 * 模型以空 content 收尾 —— 面板只剩一句「未产生文字回复」，
 * 而用户看到的是一整屏思考，方案其实已经想好了。
 * 这一组守住三条：会重做、会提高上限、绝不给空串。
 * ------------------------------------------------------------------ */
console.log('\n[12] 空正文救援契约')
{
    const agentSrc = await readAgentSrc()
    ck('空正文会被识别为「没交卷」而不是正常结束', /const blankReply = !finalReply\.trim\(\)/.test(agentSrc))
    ck('空正文会重做一次并明确要求直接产出',
        /只输出了思考过程/.test(agentSrc) && /emptyRescues < 1/.test(agentSrc),
        '缺少重做指令或次数上限')
    ck('重做时提高输出上限（否则再想一遍又吃光）',
        /boostTokens = Math\.min\(Math\.max\(base \* 2, (?:8192|16384)\)/.test(agentSrc),
        '缺少 boostTokens 计算')
    ck('重做这件事会通知界面', /type: 'notice'/.test(agentSrc))
    ck('最终兜底绝不返回空串（把思考末尾交出去）',
        /只输出了思考、没有产出正文/.test(agentSrc) && /没有任何输出/.test(agentSrc),
        '缺少空回复兜底文案')
}

console.log('\n[13] 面板接收 notice')
ck('面板处理 notice 事件', /ev\.type === 'notice'/.test(jsSrc))
ck('notice 写进过程区而不是消息流（不会变成假对话）', (() => {
    const i = jsSrc.indexOf("ev.type === 'notice'")
    const addNoticeIdx = jsSrc.indexOf('function addNotice(')
    if (i < 0 || addNoticeIdx < 0) return false
    const branch = jsSrc.slice(i, i + 200)
    const impl = jsSrc.slice(addNoticeIdx, addNoticeIdx + 400)
    return /timeline\.addNotice/.test(branch) && /toolLogEl\.appendChild/.test(impl) &&
        !/appendMsg\(/.test(branch) && !/appendMsg\(/.test(impl)
})(), 'notice 分支必须通过 timeline.addNotice 只往 toolLogEl 写')

/* ------------------------------------------------------------------ *
 * [14] 没有 WPS 应用对象的页面不许注册桥接
 *
 * 服务端把 op 广播给所有客户端、谁先回用谁。浏览器/预览面板也会加载这个页面，
 * 它没有 window.Application，却会连上同一个服务端 ——
 * 于是它的「WPS 应用对象不可用」抢在真实 WPS 之前回答，
 * 表现为「表格操作全挂了」，可 WPS 明明开着。
 * ------------------------------------------------------------------ */
console.log('\n[14] 桥接客户端资格')
ck('没有 Application 的页面不注册桥接', (() => {
    const i = jsSrc.indexOf('function createBridge()')
    if (i < 0) return false
    const seg = jsSrc.slice(i, i + 900)
    return /if \(!window\.Application\)/.test(seg) && /return null/.test(seg)
})(), 'createBridge 必须先判断 window.Application')
ck('预览模式有独立提示（不误导成「服务没起」）', /预览模式/.test(jsSrc))

/* ------------------------------------------------------------------ *
 * [16] 真机实测后的第二轮：少读一次、别交白卷
 * ------------------------------------------------------------------ */
console.log('\n[16] 实测迭代契约')
{
    const llmSrc = (await get('/src/core/llm.js')).text
    const agentSrc = await readAgentSrc()
    const sheetSrc = await readSheetSrc()
    const toolsSrc = await readToolsSrc()
    const bridgeSrc = (await get('/src/core/bridge.js')).text

    // value 不声明类型时，模型会把它序列化成字符串（每次多付 20%+ token）
    ck('write_range.value 声明了数组类型（阻止序列化成字符串）',
        /value: \{\s*\n?\s*type: \['array', 'string', 'number'\]/.test(toolsSrc))
    // deepseek-v4 名字里没有 r1/thinking，但确实吐 reasoning_content —— 漏判会多跑假计划
    ck('deepseek-v4 被判定为推理模型', /deepseek-v4/.test(llmSrc))
    // 规划只剩内心独白时，不能当计划塞进历史（会把模型逼成「只交计划」）
    ck('假计划不写入历史并标记推理模型',
        /if \(planned\.fallback\) this\.reasoningModel = true/.test(agentSrc) &&
        /planText && !planned\.fallback/.test(agentSrc))
    // list_sheets 带规模与首行，省掉「为了看表头再读一遍」
    ck('list_sheets 返回表规模',
        /sheetMeta/.test(sheetSrc) && /used = `\$\{cellRef\(1, 1\)\}/.test(sheetSrc))
    ck('list_sheets 返回首行预览', /head = headPreview\(ws, b\)/.test(sheetSrc))
    // 系统提示里的表清单也带表头：模型不必先读一眼才知道有哪几列
    ck('系统提示表清单带表头（含表头行号）', /｜表头行\$\{hRowNum\}：\$\{head\.text\}/.test(sheetSrc))
    /*
     * 表头预览必须覆盖到宽表的后半段，且中间空列不能挤掉后面的列。
     *
     * 实测：12 张同构表、18 列，要用的列在 I/J/K/L。预览只看 A:H 时，
     * 模型连着读了 I1:J5、I1:J22、K1:J22 去摸表头（单次 20~47 秒）。
     * 而 `.filter(Boolean)` 会让「中间空一列」变成「后面全体左移」，
     * 列映射错得无声无息。两条都定住。
     */
    ck('表头预览宽度 ≥ 12 列', /Math\.min\(b\.col2, 12\)/.test(sheetSrc))
    ck('表头预览保留中间空列占位', /（空）/.test(sheetSrc) && !/\.filter\(Boolean\)\s*\n\s*\.slice\(0, 6\)/.test(sheetSrc))
    /*
     * 多表一次算完的三条链路。
     *
     * 实测：10 张部门表求「去向分布」，模型只能逐表复制到临时表再 COUNTIF ——
     * 4 分 11 秒，最后一步 remove_duplicates 还超时失败。
     */
    ck('多表分组：mergeRegions 存在', /function mergeRegions/.test(sheetSrc))
    ck('多表分组：按表头名对齐而不是按列号', /按列名对齐/.test(sheetSrc))
    ck('多表分组：profile_range 接受 addresses 数组',
        /Array\.isArray\(addresses\)/.test(toolsSrc))
    /*
     * topN 必须真的按频次排。
     * 分组模式曾经完全忽略 topN：模型问「最多的 5 个」，拿回插入顺序的 5 个，
     * 判定工具没照做，于是 sortBy / topN:8 / 拆两半 —— 一次调用跑了 7 次。
     */
    ck('多表分组：topN 在分组模式生效', /truncatedByTopN/.test(sheetSrc))
    ck('多表分组：三层都透传 topN',
        /sortDir, topN, header/.test(toolsSrc) && /topN: p\.topN/.test(bridgeSrc))
    /*
     * 去重不能再逐格写。
     * 929 行 × 3 列 = 2787 次跨进程 Value2，真机撞 15 秒超时直接失败。
     */
    ck('去重：无公式时走整块写回',
        /hasFormula/.test(sheetSrc) && /Value2 = (?:isSingle \? [^\n]+ : )?out/.test(sheetSrc))
    // batch 汇总公式体检，省掉「写完了再读一遍验证」
    ck('batch 汇总公式体检', /formulaCheck/.test(toolsSrc) && /formulaCheckNote/.test(toolsSrc))
    // headless 环境不支持快照时给出可执行提示，而不是 JS TypeError
    ck('缺 captureCells 时给可执行错误', /EUNSUPPORTED.*captureCells/s.test(toolsSrc))
}
/* ------------------------------------------------------------------ *
 * [15] 省轮次契约：坏参数自述、精确报错、跨簿显式、备份折叠、统一截断
 *
 * 这些都是「一次没说清就要重跑一轮」的地方。轮次是上下文里最贵的资源，
 * 所以用静态断言把行为钉在源码里（动态行为在 selftest [1zn]/[1zo] 里验）。
 * ------------------------------------------------------------------ */
console.log('\n[15] 省轮次契约')
{
    const toolsSrc = await readToolsSrc()
    const sheetSrc = await readSheetSrc()
    const agentSrc = await readAgentSrc()
    const budgetSrc = (await get('/src/core/budget.js')).text
    const llmSrc = (await get('/src/core/llm.js')).text

    // ① batch：空参数回显 + schema 前置拦截 + 单对象自动包裹
    ck('batch 报错回显实际收到的值', /实际收到：\$\{describeReceived/.test(toolsSrc))
    ck('batch schema 声明 minItems: 1', /minItems:\s*1/.test(toolsSrc))
    ck('batch 每项 required 含 tool 与 args',
        /required:\s*\['tool',\s*'args'\]/.test(toolsSrc))
    ck('batch 接受单个对象并自动包成数组',
        (/operations = \[operations\]/.test(toolsSrc) || /parseBatchOps\(raw\)/.test(toolsSrc)) && /autoWrapped/.test(toolsSrc))
    ck('batch 会把 JSON 字符串形式的 operations 结构化',
        /typeof operations === 'string'/.test(toolsSrc) && /JSON\.parse\(t\)/.test(toolsSrc))
    ck('自动包裹会明确告知调用方', /autoWrapNote/.test(toolsSrc))

    // ② 形状错误指到格
    ck('三维/对象入格在写入前拦下', /function firstBadCell/.test(sheetSrc))
    ck('形状错误报出第几行第几列与地址',
        /第 \$\{badCell\.row\} 行第 \$\{badCell\.col\} 列/.test(sheetSrc) &&
        /位置 \$\{at\}/.test(sheetSrc))
    ck('形状错误有独立错误码', /codedError\('ESHAPE'/.test(sheetSrc))
    ck('ESHAPE 视为不可重试（同参数重试直接拒绝）', /'ESHAPE', 'EARRAY'/.test(agentSrc))

    // ③ 跨簿：目标簿 ≠ 当前簿要警告；同名表要指出歧义
    ck('跨簿写入非当前簿时给 bookWarning',
        /notActiveBook = true/.test(sheetSrc) && /bookWarning/.test(sheetSrc))
    ck('同名表跨簿时给 ambiguousSheet',
        /ambiguousSheet/.test(sheetSrc) && /alsoIn/.test(sheetSrc))
    ck('歧义提示给出带方括号的正确写法', /要操作另一本当写/.test(sheetSrc))
    ck('空表/空区域返回 empty 标记', /empty: true/.test(sheetSrc) && /emptyNote/.test(sheetSrc))

    // ④ 备份表折叠
    ck('备份表按前缀归类', /BACKUP_PREFIX\)/.test(sheetSrc) && /backupSheets/.test(sheetSrc))
    ck('列表默认不返回备份表', /sheets: normal/.test(sheetSrc))
    ck('全量清单保留给内部判断用', /allSheets: names/.test(sheetSrc))
    ck('事务判断新表用全量清单', /info\?\.allSheets/.test(toolsSrc))

    // ⑤ 截断字段统一
    ck('存在统一的截断字段生成器', /function truncTail/.test(sheetSrc))
    ck('read 使用统一截断字段', /truncTail\(\{[\s\S]{0,200}?nextOffset/.test(sheetSrc))
    ck('profile 也给出 nextAddress', /truncTail\(\{[\s\S]{0,220}?nextAddress/.test(sheetSrc))
    ck('find 用 truncatedNote', /truncatedNote: `只返回前/.test(sheetSrc))

    // ⑥ 事务边界 / 易失函数 / run id / 回放
    ck('事务列出不在回滚范围的步骤', /uncoveredSteps/.test(toolsSrc) && /TX_UNCOVERED/.test(toolsSrc))
    ck('易失函数识别并回报', /function volatileIn/.test(sheetSrc) && /volatileNote/.test(sheetSrc))
    ck('每次工具调用带 runId', /result\.runId = this\.nextRunId\(\)/.test(agentSrc) && /nextRunId\(\)/.test(agentSrc))
    ck('失败的 batch 步骤带 replay 参数', /replayOf\(i \+ 1, name, args\)/.test(toolsSrc))
    ck('结果裁剪不会丢掉 replay', /\.\.\.\(r\.replay \? \{ replay: r\.replay \}/.test(budgetSrc))

    /*
     * 连续失败熔断 + 输出上限放开。
     *
     * 这两条都是「体验卡住」的直接原因：
     *   · 模型认错列名后每轮换一点参数，旧规则（同参数才拦）一次都触发不了，
     *     于是跑到第 10 轮还在同一句「找不到列」上打转；
     *   · 输出上限 4096/8192 时，思考把预算吃完，正文只剩半句。
     */
    ck('连续失败 3 次即熔断',
        /FAIL_STREAK_LIMIT = 3/.test(agentSrc) && /failedStreak >= FAIL_STREAK_LIMIT/.test(agentSrc))
    ck('熔断后本轮剩余调用不再执行', /abortNote = `连续/.test(agentSrc))
    ck('熔断收尾区分「理解错」与「参数重复」', /stuck\.reason === 'streak'/.test(agentSrc))
    ck('输出上限默认 16384', /maxTokens: 16384/.test(llmSrc))
    // 注意：这里断言的是「有这段逻辑」，不要求匹配源码里的正则字面量（那样太脆）
    ck('上游拒绝 max_tokens 时自动折半重试',
        /retryableBadRequestBody|const tooBig =/.test(llmSrc) && /lastLimitNote/.test(llmSrc))
    ck('降级这件事会告知用户', /takeLimitNote/.test(agentSrc) && /takeLimitNote/.test(llmSrc))
}

/* ------------------------------------------------------------------ *
 * [15b] 多表批处理契约
 *
 * 用户实测的可执行需求：21 张同构表，轮次比准确度先耗尽。
 * 这些断言守的是「一次调用做完一批」的入口没有被后续重构悄悄拿掉。
 * ------------------------------------------------------------------ */
console.log('\n[15b] 多表批处理契约')
{
    const toolsSrc = await readToolsSrc()
    const sheetSrc = await readSheetSrc()
    const agentSrc = await readAgentSrc()
    const skillsSrc = (await get('/src/core/skills.js')).text
    const blocksSrc = (await get('/src/core/blocks.js')).text

    // ① 广播写入
    ck('write_range 声明 sheets 与 verify',
        /name:\s*'write_range'[\s\S]{0,2000}?sheets:/.test(toolsSrc) &&
        /name:\s*'write_range'[\s\S]{0,2400}?verify:/.test(toolsSrc))
    ck('write_range 声明 values（按表给不同值）',
        /name:\s*'write_range'[\s\S]{0,2600}?values:/.test(toolsSrc) && /valueMap/.test(sheetSrc))
    ck('广播时 value 与 values 二选一有明确报错', /只能给一个/.test(sheetSrc))
    ck('序列化的列数组会被还原', /function asArrayArg\(/.test(sheetSrc) && /asArrayArg\(opt\.key\)/.test(sheetSrc))
    ck('广播实现独立成 writeSheets', /function writeSheets\(/.test(sheetSrc))
    ck('广播按表名替换 {sheet}', /opt\.sheetToken/.test(sheetSrc) && /\{sheet\}/.test(sheetSrc))
    ck('公式里的表名只在必要时加引号', /function sheetRefName\(/.test(sheetSrc))
    ck('广播时 address 带表名会报错并给写法', /广播写入时 address 不要带表名/.test(sheetSrc))
    ck('单表失败不拖垮整批（failed 列表）', /failed\.push\(\{/.test(sheetSrc) && /sheet: split\.sheet/.test(sheetSrc))

    // ② 一站式分析
    ck('存在 analyze_sheet 工具', /name:\s*'analyze_sheet'/.test(toolsSrc))
    /*
     * groupBy 不再写死在 required 里：传 spec 时它由口径提供。
     * 但「两者至少有一个」必须成立，否则调用了也不知道按什么分组 ——
     * 所以这条断言改成检查 schema 里有 spec，且运行时会拦下两者都缺的调用。
     */
    ck('analyze_sheet 支持 spec 口径', /name:\s*'analyze_sheet'[\s\S]{0,2400}?spec:\s*\{\s*type:\s*'string'/.test(toolsSrc))
    ck('analyze_sheet 缺 groupBy 且无 spec 时报错', /analyze_sheet 需要 groupBy/.test(sheetSrc))
    ck('analyze_sheet 按口径补参数', /function withSpec\(/.test(sheetSrc) && /withSpec\(rawOpt\)/.test(sheetSrc))
    ck('analyze_sheet 支持 out 汇总到一张表', /function analyzeSheets\(/.test(sheetSrc) && /stackRows/.test(sheetSrc))
    ck('分析结果逐表回读（verifyOk）', /verifyOk/.test(sheetSrc))

    // ③ 批量体检
    ck('audit_range 声明 addresses', /name:\s*'audit_range'[\s\S]{0,600}addresses:/.test(toolsSrc))
    ck('audit 多表实现按表归类', /function auditMany\(/.test(sheetSrc) && /bySheet/.test(sheetSrc))

    // ④ 表头行口径
    ck('header 支持数字与 auto', /function headerSpec\(/.test(sheetSrc) && /detectHeaderRow/.test(sheetSrc))
    ck('表头指到数据行时给警告', /headerWarning/.test(sheetSrc))
    ck('profile_range 的 header 声明为多种类型', /header:\s*\{\s*type:\s*\['boolean',\s*'number',\s*'string'\]/.test(toolsSrc))

    // ⑤ 越界列提示
    ck('列在区域外时指出位置与正确地址', /function outOfRangeColumn\(/.test(sheetSrc) && /被地址从/.test(sheetSrc))

    // ⑥ 块登记
    ck('块登记簿独立成模块', /STORAGE_KEY/.test(blocksSrc) && /export function recordBlock/.test(blocksSrc))
    ck('写入后登记块并查重叠', /overlappingBlocks\(/.test(sheetSrc) && /recordBlock\(\{/.test(sheetSrc))
    ck('快路径也走收尾（verify/登记不丢）', /const finalize = \(out\) =>/.test(sheetSrc))
    ck('list_sheets 提供 blocks 模式', /name:\s*'list_sheets'[\s\S]{0,500}blocks:/.test(toolsSrc))
    ck('清空时移除块登记', /forgetBlocks\(/.test(sheetSrc))

    // ⑦ 提示词与新能力一致（常驻提示词只点名 ALWAYS_ON 工具，按需工具如 paste_values 归入 skills.js）
    ck('提示词教了广播写入', /write_range\(\{sheets:/.test(agentSrc))
    ck('提示词教了 analyze_sheet', /analyze_sheet\(\{sheets:/.test(agentSrc))
    ck('提示词教了已写块查询（list_sheets blocks / list_blocks）',
        /list_sheets\(\{blocks:true\}\)/.test(agentSrc) && /name:\s*'list_blocks'/.test(toolsSrc))
    ck('提示词提醒 header 绝对行号 / merge+2', /header 写绝对行号/.test(agentSrc) && /merge\+2/.test(agentSrc))
    ck('提示词提醒 verify 且技能教了固化值', /verify:true/.test(agentSrc) && /paste_values/.test(skillsSrc))

    /*
     * 「35 行」不等于「35 个人」。
     *
     * 真机验收里模型报「人数按数据行计算」、合计 94（真值 85），
     * 还建议用 =COUNTA(A3:A37) 让汇总「不再过期」—— 把错数固化成公式。
     * 工具必须自己把三个数并排给出来，并说清该用哪个。
     */
    const readSrc = (await get('/src/core/sheet/read.js')).text + '\n' + (await get('/src/core/sheet/profile.js')).text
    ck('主键重复：三件套一起导出',
        /export function keyDupInfo/.test(readSrc) && /export function keyDupNote/.test(readSrc) &&
        /export function looksLikeKey/.test(readSrc))
    ck('主键重复：profile 回报 duplicateRows',
        /duplicateRows: keyDup\.duplicateRows/.test(readSrc) && /duplicateNote: keyDupNote/.test(readSrc))
    ck('主键重复：inspect_sheet 提到顶层 keyConflict',
        /keyConflict: keyConflicts\.map/.test(readSrc) && /keyConflictNote:/.test(readSrc))
    ck('主键重复：提示词要求按 keyDistinct 报人数',
        /keyDistinct/.test(agentSrc) && /COUNTA/.test(agentSrc))
    /* 首行合并大标题：表头要下移，否则真表头会被当成一行数据 */
    ck('合并大标题：表头自动下移并说明',
        /export function titleRowAhead/.test(readSrc) && /titleRowSkipped: true/.test(readSrc) &&
        /titleRowNote:/.test(readSrc))
    ck('合并大标题：显式 header 不被覆盖', /isDefault && hs\.on && hs\.rel === 1/.test(readSrc))

    /* 12) Chat 只读模式与存档中心契约 */
    console.log('\n[12] Chat 只读模式与存档中心契约')
    for (const id of ['modeSeg', 'btnModeAgent', 'btnModeChat', 'btnArchive', 'archiveBadge',
        'archiveModal', 'btnCloseArchive', 'archiveLabelInput', 'btnCreateCheckpoint',
        'tabCheckpoints', 'tabSheetBackups', 'archiveList', 'btnRefreshArchive',
        'btnClearCheckpoints', 'btnCleanupSheetBackups']) {
        ck(`Chat/存档控件 ${id} 存在`, domIds.has(id))
    }
    ck('tools.js 含 Chat 只读运行时硬拦截 (EREADONLY)',
        /EREADONLY/.test(toolsSrc) && /export function isReadOnlyTool/.test(toolsSrc) &&
        /export function isMutatingCall/.test(toolsSrc))
    ck('agent.js 含 Chat 只读提示与写前存档钩子',
        /CHAT_MODE_PROMPT/.test(agentSrc) && /onBeforeWrite/.test(agentSrc) && /setMode\(/.test(agentSrc))
    ck('sheetApi 暴露时间点存档与回退接口',
        /captureWorkbookCheckpoint/.test(sheetSrc) && /restoreWorkbookCheckpoint/.test(sheetSrc) &&
        /listSheetBackups/.test(sheetSrc))
    ck('存档中心含回滚前自动保护逻辑', /pre-restore/.test(jsSrc) && /undo-cp/.test(jsSrc))

    /* 13) 思考顺序与中间过程叙述落盘回归契约 */
    console.log('\n[13] 思考顺序与中间过程叙述落盘')
    ck('tool_start 先 settleStream 再切换工具卡片（防叙述被截成单字）',
        /else if \(ev\.type === 'tool_start'\)[\s\S]{0,220}?settleStream\(\)/.test(jsSrc))
    ck('openStreamBubble 前先闭合未结束的思考块',
        /function openStreamBubble\(\)[\s\S]{0,120}?if \(thinkBlock\) endThinking\(\)/.test(jsSrc))
    ck('agent.js 在首个 text delta 前发出 thinking_end',
        /onBeforeText:\s*closeThink/.test(agentSrc) && /onBeforeText\(\)/.test(agentSrc))

    /* 14) 升级项 1–4 契约：时间线解耦、存档差异/样式/增量保护、快捷切模型、高危二次确认 */
    console.log('\n[14] 升级项 1–4 契约')
    ck('流式与过程时间线已独立成 src/ui/timeline.js',
        /export function createTimeline\(/.test(jsSrc) && /createTimeline\(/.test(srcUiJs))
    ck('存档中心支持 diffWorkbookCheckpoint 差异对比与轻量格式保护',
        /export function diffWorkbookCheckpoint\(/.test(sheetSrc) &&
        /captureSheetFormatting/.test(sheetSrc) &&
        /partialRange/.test(sheetSrc))
    for (const id of ['modelMenu', 'quickModelInput', 'btnQuickModelApply', 'quickRecentList',
        'quickPresetList', 'btnModelOpenSettings', 'cfgConfirmDestructive',
        'confirmModal', 'confirmTitle', 'confirmDesc', 'confirmDetail',
        'btnConfirmDeny', 'btnConfirmAllow']) {
        ck(`快捷切模型/高危确认控件 ${id} 存在`, domIds.has(id))
    }
    ck('tools.js 导出 isDestructiveCall 识别高危操作', /export function isDestructiveCall\(/.test(toolsSrc))

    /* 15) 开源规范、标准 SKILL 与图表/透视表契约 */
    console.log('\n[15] 开源规范与图表/透视表契约')
    ck('仓库根目录包含 MIT LICENSE', existsSync(join(__dirname, '..', 'LICENSE')))
    ck('仓库包含标准 SKILL.md 指南', existsSync(join(__dirname, '..', 'skills', 'wps-sheet-agent', 'SKILL.md')))
    ck('visual.js 导出 manageChart / manageImage 与 createPivot',
        /export function manageChart\(/.test(sheetSrc) &&
        /export function manageImage\(/.test(sheetSrc) &&
        /export function createPivot\(/.test(sheetSrc))
    const bridgeSrc = (await get('/src/core/bridge.js')).text
    ck('bridge.js 注册 manage_chart / manage_image 与 create_pivot',
        /this\.on\('manage_chart'/.test(bridgeSrc) &&
        /this\.on\('manage_image'/.test(bridgeSrc) &&
        /this\.on\('create_pivot'/.test(bridgeSrc))
    ck('tools.js 包含 manage_image schema', /name:\s*'manage_image'/.test(toolsSrc))

    /* 16) WPS 文字（Word）双宿主 Agent 与跨应用协同契约 */
    console.log('\n[16] WPS 文字（Word）双宿主 Agent 契约')
    const wordSubdir = ['base.js', 'doc.js', 'edit.js', 'layout.js', 'objects.js', 'review.js']
    const wordSrc = [
        (await get('/src/core/word.js')).text,
        ...(await Promise.all(wordSubdir.map(async (f) => (await get(`/src/core/word/${f}`)).text)))
    ].join('\n')
    const wordToolsSrc = [
        (await get('/src/core/word-tools.js')).text,
        (await get('/src/core/word-tool-schemas.js')).text
    ].join('\n')
    const regSrc = await readFile(join(__dirname, 'register.js'), 'utf8')
    ck('register.js 同时支持表格(et)与文字(wps)双宿主注册',
        (/type="et"/.test(regSrc) || /PLUGIN_TYPE\s*=\s*'et'/.test(regSrc)) && /type="wps"/.test(regSrc) && /WpsWordAgent/.test(regSrc))
    ck('word.js 导出全部核心与五轮增强接口',
        ['docInfo', 'readDoc', 'readRange', 'findPositions', 'manageDoc', 'replaceRange', 'smartFillField',
            'manageLists', 'insertWordTable', 'manageWordTable', 'manageBookmarks', 'insertImage',
            'manageHyperlinks', 'manageNotes', 'manageCaptions', 'formatTextRange', 'copyFormat',
            'setPageSetup', 'manageHeaderFooter', 'applyDocPreset', 'insertBreak', 'insertToc',
            'updateFields', 'proofreadDoc', 'trackChanges', 'manageComments', 'undoDoc', 'auditDoc',
            'captureDocCheckpoint'].every((fn) => new RegExp(`export function ${fn}\\(`).test(wordSrc)))
    ck('word-tools.js 导出 createWordAgentOptions 与完整工具链',
        /export function createWordAgentOptions\(/.test(wordToolsSrc) &&
        ['pull_sheet_data', 'insert_break', 'insert_toc', 'undo_doc', 'manage_doc', 'find_positions',
            'replace_range', 'smart_fill_field', 'set_page_setup', 'manage_header_footer',
            'apply_doc_preset', 'manage_word_table', 'manage_bookmarks', 'insert_image',
            'manage_hyperlinks', 'manage_notes', 'proofread_doc', 'track_changes', 'manage_comments']
            .every((tn) => wordToolsSrc.includes(tn)))
    ck('bridge.js 注册全部 Word 桥接操作',
        /registerWordOps\(/.test(bridgeSrc) &&
        ['word_read', 'word_read_range', 'word_find_positions', 'word_manage_doc', 'word_replace_range',
            'word_smart_fill', 'word_lists', 'word_table_manage', 'word_bookmarks', 'word_image',
            'word_hyperlinks', 'word_notes', 'word_captions', 'word_format_text', 'word_copy_format',
            'word_preset', 'word_page_setup', 'word_header_footer', 'word_break', 'word_toc',
            'word_update_fields', 'word_proofread', 'word_track_changes', 'word_comments',
            'word_undo', 'word_undo_list'].every((op) => bridgeSrc.includes(`this.on('${op}'`)))
}

server.close()
console.log('\n' + '='.repeat(46))
console.log(`  通过 ${pass} 项，失败 ${fail} 项`)
console.log('='.repeat(46) + '\n')
process.exit(fail === 0 ? 0 : 1)
