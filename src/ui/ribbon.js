/**
 * ribbon.js —— 功能区回调
 *
 * 约定函数名由 WPS 约定：OnAddinLoad / OnAction / GetImage / OnGetEnabled / OnGetVisible。
 * 本文件由 main.js 通过 document.write 引入，运行时在 WPS 加载项 webview 内。
 */

/**
 * 取当前 webview 的资源根路径。
 *
 * 加载项由本地 HTTP 服务提供时，这里得到形如
 * http://127.0.0.1:8787 的根路径，拼出的任务窗格地址同源可用。
 */
function getUrlPath() {
    const e = decodeURI(document.location.toString())
    const i = e.lastIndexOf('/')
    return i > 0 ? e.substring(0, i) : e
}

/** 判断当前运行宿主是否为 WPS 文字（Word）。 */
function isWordApp(app) {
    if (!app) return false
    if (app.__hostType === 'wps') return true
    return app.ActiveDocument !== undefined || (app.Documents !== undefined && app.ActiveWorkbook === undefined)
}

/**
 * 加载项初始化。
 *
 * ⚠️ 这个函数里只允许「赋值 + PluginStorage」，并且每一步都包 try。
 * 严禁在这里做任何会走 JSAPI 桥的调用：ApiEvent 订阅、CreateTaskPane、
 * 读 Selection / ActiveWorkbook、InvalidateControl。
 *
 * 踩过的坑：这里同步调过 ApiEvent.AddApiEventListener('WorkbookOpen')，
 * 而此时 WPS 的事件桥还没就绪 —— 主线程直接死锁在 OnAddinLoad 里，
 * 连功能区图标都没渲染（日志里 ribbon.js 之后再也没有 /images/*.svg），
 * 整个 WPS 卡死，只能强关。真实故障的代价是用户的工作簿。
 *
 * 所有需要 JSAPI 的事情都推迟到 UI 空闲之后（见 scheduleAutoOpen）。
 */
function OnAddinLoad(ribbonUI) {
    // 第一行就上报：这一步有没有跑，决定了「自动打开」是加载项没起来还是被拦住了。
    reportAddon('OnAddinLoad 已执行')
    try {
        if (typeof window.Application.ribbonUI !== 'object') {
            window.Application.ribbonUI = ribbonUI
        }
        // 加载项枚举兜底
        if (typeof window.Application.Enum !== 'object') {
            window.Application.Enum = window.WPS_Enum || {}
        }
        const store = window.Application.PluginStorage
        store.setItem('agent_panel_open', false)

        // 会话标记。PluginStorage 是「跟着 WPS 走」的持久存储，不会随进程退出清空，
        // 所以「本次会话不要自动弹」这种语义必须自己配一个会话 id 才立得住。
        // 踩过的坑：用户手动关过一次面板 → agent_panel_dismissed='1' 永久留在存储里
        // → 之后每次开 WPS 都在第 127 行静默 return，看起来就是「自启动坏了」。
        const session = String(Date.now()) + '-' + Math.random().toString(36).slice(2, 8)
        window.__agentSession = session
        try {
            if (store.getItem('agent_dismissed_session') !== session) {
                store.setItem('agent_panel_dismissed', '0')
            }
            store.setItem('agent_session_id', session)
        } catch { /* ignore */ }
    } catch (e) {
        console.warn('[sheet-agent] 初始化异常', e)
    }

    // 只排一个纯 JS 定时器，不在这里碰任何 WPS 对象
    scheduleAutoOpen('加载项就绪')

    return true
}

/**
 * 距 OnAddinLoad 多久才允许自动建面板。
 *
 * 功能区图标一般在加载项脚本之后约 2 秒才渲染，文档（尤其是云文档）
 * 打开得更晚。太早建面板等于在 WPS 最忙的时候插进去一个同步调用。
 */
const AUTO_OPEN_DELAY = 8000
/** 没有文档时每隔多久再看一次 */
const AUTO_OPEN_POLL = 3000
/** 最多等文档多久（之后放弃，不再打扰） */
const AUTO_OPEN_WAIT = 60000

/** 让出事件循环：每个 JSAPI 调用之间都隔一拍，别在主线程上连着压。 */
const tick = () => new Promise((r) => setTimeout(r, 60))

/** 往服务端日志写一行，自动打开这条链路是否走通全靠它来查。 */
function reportAddon(message) {
    try {
        fetch(getUrlPath() + '/log', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ level: 'op', source: 'addon', message })
        }).catch(() => { /* 上报失败不影响功能 */ })
    } catch { /* ignore */ }
}

function scheduleAutoOpen(reason) {
    setTimeout(() => { autoOpenPane(reason) }, AUTO_OPEN_DELAY)
}

/**
 * 自动打开 Agent 任务窗格。
 *
 * 目标：打开 WPS 就能直接用，不必先去点功能区按钮，也不必手动跑 start.bat
 * （本地服务由开机自启的 watchdog 负责，Ribbon 本身就是从本地服务加载的，
 *  加载成功本身就说明服务在跑）。
 *
 * 三道保险：
 *   1. 开关：设置里的「启动 WPS 时自动打开面板」（存在服务端配置里）关掉就不弹；
 *   2. 熔断：自动建面板前先打标记，面板脚本跑起来才清除。下次启动若标记还在，
 *      说明上次自动打开没能走完（卡死 / 崩溃）—— 这一次不再自动打开，
 *      宁可让用户多点一下按钮，也不让 WPS 再卡一次。
 *   3. 礼貌：用户手动关过面板后，本次 WPS 会话不再自动弹出。
 */
async function autoOpenPane(reason) {
    try {
        const base = getUrlPath()

        // 1) 开关（纯 HTTP，不碰 WPS）
        let cfg = {}
        try {
            const res = await fetch(base + '/config')
            const body = await res.json()
            cfg = (body && body.result) || body || {}
        } catch { /* 读不到配置按默认（开启）处理 */ }
        if (cfg.autoOpenPane === false) {
            reportAddon(`自动打开面板已关闭（设置里的开关）— 跳过（${reason}）`)
            return
        }

        const app = window.Application
        if (!app) return
        const store = app.PluginStorage

        // 2) 熔断
        let pending = null
        try { pending = store.getItem('agent_auto_pending') } catch { /* ignore */ }
        if (pending === '1') {
            // 只失败过一次就永久停用太狠（上一次可能只是服务恰好重启），
            // 但也不能无限重试 —— 连续两次没走完才真正停手。
            let trips = 0
            try { trips = Number(store.getItem('agent_fuse_count') || 0) || 0 } catch { /* ignore */ }
            trips++
            try { store.setItem('agent_fuse_count', String(trips)) } catch { /* ignore */ }
            if (trips >= 2) {
                reportAddon(`自动打开面板连续 ${trips} 次没有走完，已停用自动打开（${reason}）。手动点一次「打开 Agent 面板」即可恢复。`)
                return
            }
            try { store.setItem('agent_auto_pending', '0') } catch { /* ignore */ }
            reportAddon(`上次自动打开面板没走完（第 ${trips} 次），本次重试（${reason}）`)
        }

        // 3) 用户手动关过（只在当前会话内有效）
        try {
            if (store.getItem('agent_panel_dismissed') === '1') {
                reportAddon(`本会话内你手动关过面板，本次不自动打开（${reason}）`)
                return
            }
        } catch { /* ignore */ }

        // 等文档：没有文档就不弹（表格或 Word 任一有活动文档即可）
        const deadline = Date.now() + AUTO_OPEN_WAIT
        for (;;) {
            let hasDoc = false
            try { hasDoc = !!(app.ActiveWorkbook || app.ActiveDocument) } catch { hasDoc = false }
            if (hasDoc) break
            if (Date.now() > deadline) {
                reportAddon(`等待文档超时，放弃自动打开面板（${reason}）`)
                return
            }
            await new Promise((r) => setTimeout(r, AUTO_OPEN_POLL))
        }
        await tick()

        // 面板已经在（上次建过）：只显示，不新建
        let tsId = null
        try { tsId = store.getItem('agent_taskpane_id') } catch { /* ignore */ }
        let pane = null
        if (tsId) {
            try { pane = app.GetTaskPane(tsId) } catch { pane = null }
        }
        if (pane && pane.Visible) {
            try { store.setItem('agent_panel_open', true) } catch { /* ignore */ }
            return
        }

        // 熔断标记只在「新建面板」时打。面板已存在、只是显示出来的话，
        // 面板脚本不会重跑，也就没人清除标记 —— 那样下次启动会被误判成
        // 「上次自动打开没走完」。新建才是有风险的那一步。
        if (!pane) {
            try { store.setItem('agent_auto_pending', '1') } catch { /* ignore */ }
            await tick()
            try {
                pane = app.CreateTaskPane(base + '/src/ui/taskpane.html')
            } catch (e) {
                // 这一句会把 WPS 内部的原始报错（例如内核/网页组件起不来）原样留下来，
                // 否则外面只能看到一句笼统的「自动打开面板失败」。
                try { store.setItem('agent_auto_pending', '0') } catch { /* ignore */ }
                reportAddon(`CreateTaskPane 抛错：${(e && e.message) || e}（${reason}）`)
                return
            }
            if (!pane || !pane.ID) {
                try { store.setItem('agent_auto_pending', '0') } catch { /* ignore */ }
                reportAddon(`CreateTaskPane 没有返回有效面板（${reason}）`)
                return
            }
            tsId = pane.ID
            try { store.setItem('agent_taskpane_id', tsId) } catch { /* ignore */ }
        }

        await tick()
        try {
            pane.Visible = true
        } catch (e) {
            reportAddon(`设置面板可见失败：${(e && e.message) || e}（${reason}）`)
            return
        }
        try {
            store.setItem('agent_panel_open', true)
            store.setItem('agent_panel_dismissed', '0')
            store.setItem('agent_fuse_count', '0')
        } catch { /* ignore */ }

        reportAddon(`Agent 面板已自动打开（${reason}）`)

        // 最后才刷新按钮文案（它会同步回调 OnGetLabel）。放在面板显示之后，
        // 而且包在 try 里：文案没刷新只是小事，不能反过来影响面板。
        await tick()
        try { app.ribbonUI?.InvalidateControl?.('btnToggleAgent') } catch { /* ignore */ }
    } catch (e) {
        // 任何异常都不能让加载项带着 WPS 一起出事
        reportAddon(`自动打开面板失败：${(e && e.message) || e}`)
    }
}

/** 功能区按钮点击分发。 */
function OnAction(control) {
    const id = control.Id
    switch (id) {
        case 'btnToggleAgent': {
            toggleAgentPane()
            break
        }
        case 'btnApplyFormula': {
            applyFormulaInteractive()
            break
        }
        case 'btnApiStatus': {
            showApiStatus()
            break
        }
        default:
            break
    }
    return true
}

/** 打开/关闭 Agent 任务窗格。 */
function toggleAgentPane() {
    const app = window.Application
    const store = app.PluginStorage
    let tsId = store.getItem('agent_taskpane_id')
    let pane = null
    if (tsId) {
        try { pane = app.GetTaskPane(tsId) } catch { pane = null }
    }
    if (!pane) {
        pane = app.CreateTaskPane(getUrlPath() + '/src/ui/taskpane.html')
        if (!pane || !pane.ID) return
        tsId = pane.ID
        store.setItem('agent_taskpane_id', tsId)
        pane.Visible = true
        store.setItem('agent_panel_open', true)
        store.setItem('agent_panel_dismissed', '0')
    } else {
        pane.Visible = !pane.Visible
        store.setItem('agent_panel_open', pane.Visible)
        // 用户主动关掉 → 本次会话不再自动弹（别跟人抢注意力）；
        // 只记「哪个会话关的」，下次开 WPS 是新会话，自动打开照常进行。
        store.setItem('agent_panel_dismissed', pane.Visible ? '0' : '1')
        if (!pane.Visible) {
            try { store.setItem('agent_dismissed_session', window.__agentSession || '') } catch { /* ignore */ }
        }
    }
    // 手动点过按钮就说明人已经接管，把上次没收尾的熔断标记一并清掉，
    // 否则「自动打开失败一次」会变成「以后永远不自动打开」。
    try {
        store.setItem('agent_auto_pending', '0')
        store.setItem('agent_fuse_count', '0')
    } catch { /* ignore */ }
    // 通知按钮文案刷新
    try { app.ribbonUI.InvalidateControl('btnToggleAgent') } catch { /* ignore */ }
}

/** 优先使用 WPS ShowDialog 弹出轻量 HTML 对话框；不支持时回落原生弹窗。 */
function openRibbonDialog(mode, title, width, height) {
    try {
        const app = window.Application
        if (app && typeof app.ShowDialog === 'function') {
            app.ShowDialog(`${getUrlPath()}/src/ui/ribbon-dialog.html?mode=${encodeURIComponent(mode)}`, title, width, height, false)
            return true
        }
    } catch { /* 回落原生弹窗 */ }
    return false
}

/**
 * 交互式应用公式：优先打开轻量 HTML 弹窗；不支持时回落原生 prompt。
 */
function applyFormulaInteractive() {
    if (openRibbonDialog('formula', '写入公式 / 数值', 420, 240)) return
    const app = window.Application
    if (!app || !app.ActiveWorkbook) {
        alert('当前没有打开的表格文档')
        return
    }
    try {
        if (app.ActiveWorkbook.ReadOnly) {
            alert('当前工作簿为只读状态，无法写入公式或内容')
            return
        }
        if (app.ActiveSheet && app.ActiveSheet.ProtectContents) {
            alert('当前工作表已开启保护，无法写入公式或内容')
            return
        }
    } catch { /* 宿主不支持只读/保护属性时继续尝试 */ }

    let sel = null
    try { sel = app.Selection } catch { sel = null }
    if (!sel || typeof sel.Address !== 'function') {
        alert('当前没有可用选区')
        return
    }
    let addr = ''
    try { addr = String(sel.Address()) } catch { addr = '当前选区' }

    const input = prompt(`在 ${addr} 写入公式：\n（留空则清空内容）`)
    if (input === null) return

    try {
        if (!input.trim()) {
            sel.ClearContents()
            alert('已清空选区内容')
            return
        }
        const text = input.trim()
        if (text.startsWith('=')) {
            sel.Formula = text
            alert(`已在 ${addr} 写入公式：${text}`)
        } else {
            sel.Value2 = text
            alert(`已在 ${addr} 写入值：${text}`)
        }
    } catch (e) {
        alert(`写入失败：${(e && e.message) || e}`)
    }
}

/** 显示 API 服务连接状态。 */
function showApiStatus() {
    if (openRibbonDialog('status', 'WPS 表格 Agent · 服务状态', 440, 290)) return
    const app = window.Application
    const url = app.PluginStorage.getItem('agent_api_url') || 'ws://127.0.0.1:8787/bridge'
    const status = app.PluginStorage.getItem('agent_bridge_status') || '未连接'
    const inWord = isWordApp(app)

    let docInfo = inWord ? '当前没有打开的 Word 文档' : '当前没有打开的表格文档'
    if (inWord && app.ActiveDocument) {
        const d = app.ActiveDocument
        let paras = 0
        try { paras = Number(d.Paragraphs?.Count) || 0 } catch { paras = 0 }
        docInfo = `文档：${d.Name}\n段落数：${paras}`
    } else if (!inWord && app.ActiveWorkbook) {
        const doc = app.ActiveWorkbook
        let sheets = []
        try {
            const n = doc.Sheets.Count
            for (let i = 1; i <= n; i++) sheets.push(doc.Sheets.Item(i).Name)
        } catch { /* ignore */ }
        docInfo = `文档：${doc.Name}\n工作表：${sheets.join(', ') || '无'}`
    }

    alert(
        `${inWord ? 'WPS 文档 Agent' : 'WPS 表格 Agent'}\n\n` +
        `API 服务：${url}\n` +
        `桥接状态：${status}\n\n` +
        `${docInfo}\n\n` +
        `提示：API 服务需先运行 node server/server.js`
    )
}

/** 按钮图标。 */
function GetImage(control) {
    switch (control.Id) {
        case 'btnToggleAgent': return 'images/agent.svg'
        case 'btnApplyFormula': return 'images/formula.svg'
        case 'btnApiStatus': return 'images/api.svg'
        default: return 'images/agent.svg'
    }
}

/** 按钮可用性：无文档时禁用部分操作。 */
function OnGetEnabled(control) {
    switch (control.Id) {
        case 'btnApplyFormula':
            return !isWordApp(window.Application) && !!window.Application.ActiveWorkbook
        default:
            return true
    }
}

/** 按钮可见性：Word 宿主下隐藏表格专属的「应用公式」按钮。 */
function OnGetVisible(control) {
    if (control && control.Id === 'btnApplyFormula' && isWordApp(window.Application)) {
        return false
    }
    return true
}

/** 动态按钮文案。 */
function OnGetLabel(control) {
    if (control.Id === 'btnToggleAgent') {
        const open = window.Application.PluginStorage.getItem('agent_panel_open')
        const isOpen = open === true || open === 'true' || open === '1'
        return isOpen ? '关闭 Agent 面板' : '打开 Agent 面板'
    }
    if (control.Id === 'btnApplyFormula') {
        // 有选区时提示写入目标区域
        try {
            const sel = window.Application.Selection
            if (sel && sel.Address) return `写入 ${String(sel.Address())}`
        } catch { /* ignore */ }
        return '应用公式'
    }
    return ''
}
