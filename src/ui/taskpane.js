/**
 * taskpane.js —— 任务窗格交互
 *
 * 装配：Agent + 表格操作层 + 桥接客户端 + 配置面板。
 */

import sheetApi from '../core/sheet.js'
import { SheetAgent } from '../core/agent.js'
import { isMutatingCall } from '../core/tools.js'
import { BridgeClient } from '../core/bridge.js'
import { isMockHost } from '../core/host.js'
import { installMockApplication } from '../core/wps-mock.js'
import { mdRender, decodeEntities } from './md.js'
import { createTimeline } from './timeline.js'
import {
    esc, escAttr, mdLite, fmtMs, fmtTok, metricsBrief,
    summarizeSessionMetrics, buildErrorCardHtml, attachMetricsBar, attachUndoPill
} from './metrics-ui.js'
import { createSettingsModal } from './settings-modal.js'
import { createSessionModal } from './session-modal.js'
import { createArchiveModal } from './archive-modal.js'
import {
    loadConfig, loadConfigFromService, updateConfig, serviceBase, PRESETS
} from '../core/config.js'
import {
    saveCheckpoint, updateCheckpoint
} from '../core/checkpoints.js'
import {
    sessionsAvailable, fetchSessionList, fetchSession, saveSession,
    setActiveSession, createSession, titleFromText, isEmptySession
} from '../core/session.js'

/* ---------------- 错误上报 ----------------
 * 面板里的异常只发生在 WPS 内嵌浏览器里，服务端日志原本完全看不到。
 * 把真实错误送到本地服务，用户说「有 bug」时才查得动。
 */

/** 同类错误只报一次，避免周期性故障把日志刷爆。 */
const reportedKeys = new Set()
/** 单次会话上报上限，异常风暴时兜住。 */
let reportBudget = 200

/**
 * 上报一条错误到本地服务日志。
 * @param {string} source 来源，如 tool:write_range、llm、ui
 * @param {string} message 错误信息
 * @param {*} [detail] 附加信息（参数、堆栈等）
 */
function reportError(source, message, detail) {
    try {
        const text = String(message || '').trim()
        if (!text || reportBudget <= 0) return

        const key = `${source}|${text.slice(0, 120)}`
        if (reportedKeys.has(key)) return
        reportedKeys.add(key)
        reportBudget--

        const base = serviceBase()
        if (!base) return

        let payloadDetail = detail
        if (detail instanceof Error) {
            payloadDetail = { message: detail.message, stack: String(detail.stack || '').slice(0, 600) }
        } else if (detail && typeof detail === 'object') {
            try { payloadDetail = JSON.stringify(detail).slice(0, 900) } catch { payloadDetail = String(detail) }
        }

        fetch(`${base}/log`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ level: 'error', source, message: text, detail: payloadDetail })
        }).catch(() => { /* 上报失败不能递归报错 */ })
    } catch { /* 上报本身绝不能影响主流程 */ }
}

/** 未捕获异常与未处理的 Promise 拒绝，一律记下来。 */
window.addEventListener('error', (e) => {
    reportError('window.onerror', e.message || 'unknown error', {
        file: String(e.filename || '').split('/').pop(),
        line: e.lineno,
        col: e.colno
    })
})
window.addEventListener('unhandledrejection', (e) => {
    const r = e.reason
    reportError('unhandledrejection', (r && r.message) || String(r), r instanceof Error ? r : String(r))
})

/* ---------------- DOM 引用 ---------------- */
const $ = (id) => document.getElementById(id)
const chatEl = $('chat')
const inputEl = $('input')
const sendBtn = $('btnSend')
const stopBtn = $('btnStop')
const toolLogEl = $('toolLog')
const ctxEl = $('ctxUsage')
const docNameEl = $('docName')
const docDotEl = $('docDot')
const streamChk = $('chkStream')
const linkStateEl = $('linkState')
const modelTagEl = $('modelTag')
const appEl = document.querySelector('.app')
const jumpBtn = $('btnJump')
const toastEl = $('toast')
const composerBox = document.querySelector('.composer-box')
const statusBannerEl = $('statusBanner')
const stageBarEl = $('stageBar')
const stageTextEl = $('stageText')
const modeSegEl = $('modeSeg')
const btnModeAgent = $('btnModeAgent')
const btnModeChat = $('btnModeChat')
const modelMenuEl = $('modelMenu')
const quickModelInput = $('quickModelInput')
const btnQuickModelApply = $('btnQuickModelApply')
const quickRecentSec = $('quickRecentSec')
const quickRecentList = $('quickRecentList')
const quickPresetList = $('quickPresetList')
const btnModelOpenSettings = $('btnModelOpenSettings')
const ctxMenuEl = $('ctxMenu')
const ctxScaleBadge = $('ctxScaleBadge')
const ctxBarFill = $('ctxBarFill')
const ctxStatsEl = $('ctxStats')
const ctxSummaryBox = $('ctxSummaryBox')
const ctxSummaryText = $('ctxSummaryText')
const btnCompactCtx = $('btnCompactCtx')
const btnCompactRule = $('btnCompactRule')
const confirmModal = $('confirmModal')
const confirmTitleEl = $('confirmTitle')
const confirmDescEl = $('confirmDesc')
const confirmDetailEl = $('confirmDetail')
const btnConfirmDeny = $('btnConfirmDeny')
const btnConfirmAllow = $('btnConfirmAllow')

/* 选区条 */
const selChip = $('selChip')
const selTextEl = $('selText')
const btnSelClear = $('btnSelClear')

/* ------------------------------------------------------------------ *
 * 滚动跟随
 *
 * 一直无条件「滚到底」会让人没法回看：模型边想边写时，
 * 手刚往上翻两行就被拽回底部，长任务的思考过程根本读不了。
 * 只在「用户本来就在底部」时才跟着滚；一旦往上翻就停止跟随，
 * 发新消息时再强制回到最新（那是明确想看新内容）。
 * ------------------------------------------------------------------ */
let stickBottom = true
const BOTTOM_GAP = 80

function atBottom() {
    return chatEl.scrollHeight - chatEl.scrollTop - chatEl.clientHeight < BOTTOM_GAP
}

/*
 * 只在「有明确意图」时切换跟随状态：
 *   - 往上滚 → 停止跟随（用户要看上面的内容）
 *   - 滚回底部 → 恢复跟随
 *
 * 不能直接用 scroll 事件判断「离底部远不远」：内容一多 scrollHeight 就变大，
 * 明明人还停在原位，gap 却瞬间超过阈值，于是每一次追加都误判成「用户翻上去了」。
 */
chatEl.addEventListener('wheel', (e) => {
    if (e.deltaY < 0) stickBottom = false
    else if (atBottom()) stickBottom = true
}, { passive: true })

chatEl.addEventListener('scroll', () => {
    if (atBottom()) stickBottom = true
    updateJump()
}, { passive: true })

/**
 * 滚到底部。
 * @param {boolean} [force] 忽略跟随状态（发送新消息时用）
 */
function autoScroll(force) {
    if (!force && !stickBottom) return
    /*
     * 这里必须是真的滚动。
     *
     * 曾经为了省事，用「全文替换 chatEl.scrollTop = chatEl.scrollHeight → autoScroll()」
     * 批量改写调用点 —— 结果把本函数自己的这一行也替换掉了，
     * 变成 `autoScroll()` 调用自己：stickBottom 默认为 true，于是每次追加消息、
     * 每次打开历史会话都无限递归，报 Maximum call stack size exceeded，
     * 整个面板的 JS 都没跑完，回车自然也没反应。
     *
     * 教训：全局替换改不到「函数体内的那一行」，改完必须检查被替换的函数本身。
     * verify 里已加断言守住这一行（见 [11] 渲染契约）。
     */
    chatEl.scrollTop = chatEl.scrollHeight
    updateJump()
}

/**
 * 合帧滚动：高频路径（流式正文、思考增量、工具事件）统一走这里。
 *
 * 读 scrollHeight 会强制浏览器先把挂起的样式与布局全部算完。
 * 流式输出时每秒上百个 delta，如果每个 delta 都滚一次，布局就会被强制
 * flush 上百次 —— 这是「正文一长面板就卡」的主要来源之一。
 * 一行 rAF 就能把它压到每帧最多一次。
 */
let scrollRaf = 0
function scheduleScroll(force) {
    if (!force && !stickBottom) return
    if (scrollRaf) return
    scrollRaf = requestAnimationFrame(() => {
        scrollRaf = 0
        if (!stickBottom) return
        chatEl.scrollTop = chatEl.scrollHeight
        updateJump()
    })
}

/** 为内层可滚动容器（思考正文 / 过程时间线）绑定「默认跟随、上翻暂停」。 */
function bindFollow(el) {
    if (!el || el._followBound) return
    el._followBound = true
    el._stick = true
    el.addEventListener('wheel', (e) => {
        if (e.deltaY < 0) el._stick = false
        else if (el.scrollHeight - el.scrollTop - el.clientHeight < 48) el._stick = true
    }, { passive: true })
    el.addEventListener('scroll', () => {
        if (el.scrollHeight - el.scrollTop - el.clientHeight < 48) el._stick = true
    }, { passive: true })
}

/** 将内层容器滚到最新位置（若用户未手动上翻）。 */
function scrollFollow(el) {
    if (!el || el._stick === false) return
    el.scrollTop = el.scrollHeight
}

/** 「回到最新」按钮：只在用户翻上去、且内容确实超出一屏时出现。 */
function updateJump() {
    if (!jumpBtn) return
    const away = chatEl.scrollHeight - chatEl.scrollTop - chatEl.clientHeight
    jumpBtn.hidden = !(away > 120 && chatEl.scrollHeight > chatEl.clientHeight + 40)
}

/** 轻提示：复制成功这类一次性反馈，不占消息流。 */
let toastTimer = null
function toast(text) {
    if (!toastEl) return
    toastEl.textContent = text
    toastEl.classList.add('show')
    if (toastTimer) clearTimeout(toastTimer)
    toastTimer = setTimeout(() => {
        toastEl.classList.remove('show')
        toastTimer = null
    }, 1600)
}

/**
 * 复制文本。
 * WPS 内嵌浏览器里 navigator.clipboard 经常没有授权，所以必须有 execCommand 兜底。
 */
function copyText(text) {
    const t = String(text || '')
    if (!t) return

    const fallback = () => {
        try {
            const ta = document.createElement('textarea')
            ta.value = t
            ta.setAttribute('readonly', '')
            ta.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0'
            document.body.appendChild(ta)
            ta.select()
            const ok = document.execCommand('copy')
            ta.remove()
            toast(ok ? '已复制' : '复制失败，请手动选中')
        } catch {
            toast('复制失败，请手动选中')
        }
    }

    if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(t).then(() => toast('已复制')).catch(fallback)
    } else {
        fallback()
    }
}

/** 输入框随内容长高，最多到 CSS 里的 max-height。 */
function autoGrow() {
    if (!inputEl) return
    inputEl.style.height = 'auto'
    // +2：scrollHeight 是整数，行高 21.45 取整后差一点点就会冒出滚动条
    inputEl.style.height = `${Math.min(150, Math.max(34, inputEl.scrollHeight + 2))}px`
}

/* 会话 */
const sessionTitleEl = $('sessionTitle')
const sessionMetaEl = $('sessionMeta')

/* 模块化弹窗控制器（在 init 中装配） */
let settingsCtrl = null
let sessionCtrl = null
let archiveCtrl = null
const openSettings = () => settingsCtrl && settingsCtrl.openSettings()
const applyTheme = (t) => settingsCtrl && settingsCtrl.applyTheme(t)

/* ---------------- 状态 ---------------- */
let config = loadConfig()
let mode = config.mode === 'chat' ? 'chat' : 'agent'
let agent = null
let bridge = null
let streaming = false
let bridgeStatus = false
/** 当前桥接参数指纹，用于判断是否需要重连。 */
let bridgeKey = ''
/** 当前请求的中止控制器 */
let abortCtrl = null
/** 本轮写操作统计、自动存档 ID 与最近表内备份名（用于完成后显示一键回退条） */
let turnWrites = 0
let turnBackupSheet = ''
let turnCheckpointId = ''
const turnWriteTools = new Set()
let lastTurnBubble = null
let lastDocBadgeKey = null
/** 本轮累计平均速度统计（从本轮发送开始累计总输出 / 总耗时，结束时以 API usage 校准） */
let turnStartAt = 0
let liveOutChars = 0
let liveSpeedAt = 0
let liveSpeedText = ''
let liveStageBase = ''
let liveTurnMetrics = null

/** 设置实时执行阶段条文案；传空隐藏。 */
function setStage(text, withMetrics = true) {
    if (!stageBarEl || !stageTextEl) return
    const t = String(text || '').trim()
    if (!t) {
        liveStageBase = ''
        stageBarEl.hidden = true
        stageTextEl.textContent = ''
        return
    }
    liveStageBase = t
    const extra = withMetrics ? (metricsBrief(liveTurnMetrics) || liveSpeedText) : ''
    stageTextEl.textContent = extra ? `${t} · ${extra}` : t
    stageBarEl.hidden = false
}

/** 流式输出/思考期间按 ~400ms 节流刷新本轮累计平均输出速度（tok/s）。 */
function tickLiveSpeed(delta) {
    if (!delta) return
    const now = Date.now()
    if (!turnStartAt) turnStartAt = now
    liveOutChars += String(delta).length
    if (now - liveSpeedAt < 400 || !stageBarEl || stageBarEl.hidden) return
    liveSpeedAt = now
    const sec = (now - turnStartAt) / 1000
    if (sec < 0.25) return
    const estTok = Math.max(1, Math.round(liveOutChars / 3))
    const speed = (estTok / sec).toFixed(1)
    liveSpeedText = `均速 ≈${speed} tok/s`
    const base = liveStageBase || '生成中…'
    const cachedPart = liveTurnMetrics && liveTurnMetrics.inputTokens > 0
        ? ` · 缓存 ${Math.round((liveTurnMetrics.cachedTokens / liveTurnMetrics.inputTokens) * 100)}% · +${fmtTok(liveTurnMetrics.prefillTokens)}`
        : ''
    stageTextEl.textContent = `${base} · ${liveSpeedText}${cachedPart}`
}

/* ---------------- 消息渲染 ---------------- */

/**
 * 追加一条消息。
 * @param {'assistant'|'user'|'error'} role
 * @param {string} html 内容（已转义或可信 HTML）
 * @param {boolean} [persist] 是否写进会话记录
 * @param {boolean} [noScroll] 跳过滚动。批量恢复历史时用：一条一滚等于几十次强制布局
 */
function appendMsg(role, html, persist = true, noScroll = false) {
    const wrap = document.createElement('div')
    wrap.className = `msg ${role}`
    const bubble = document.createElement('div')
    bubble.className = 'bubble'
    bubble.innerHTML = html
    wrap.appendChild(bubble)
    if (role === 'assistant') addMsgOps(bubble)
    if (role === 'assistant') lastTurnBubble = bubble
    chatEl.appendChild(wrap)
    if (!noScroll) autoScroll()
    if (persist) {
        const entry = recordMessage(role, String(html))
        // 流式正文会在这个气泡里继续长，保存时要能找回来更新
        if (entry) bubble._entry = entry
    }
    return bubble
}

/**
 * 助手消息下方的操作条。
 *
 * 特意不写进气泡的 innerHTML：那段 HTML 会被原样存进会话记录，
 * 按钮跟着存下去，下次恢复就多出一排点不动的死按钮。
 * 所以它挂在 .msg 上，是纯界面层的东西。
 */
function addMsgOps(bubble) {
    const wrap = bubble && bubble.parentElement
    if (!wrap || wrap.querySelector('.msg-ops')) return
    const ops = document.createElement('div')
    ops.className = 'msg-ops'
    ops.innerHTML = '<button class="msg-op" data-act="copy" type="button" title="复制这条回复">复制</button>'
    wrap.appendChild(ops)
}

/* ------------------------------------------------------------------ *
 * 会话（对话记录）持久化
 *
 * 早期把消息 HTML 塞进 sessionStorage，只扛得住「面板自己 reload」：
 * 关掉 WPS、换文档、清缓存就全丢；更要紧的是模型侧的上下文根本不在里面 ——
 * 重开之后界面看着有历史，模型却完全不记得，用户一问「刚才那张表」它就懵。
 *
 * 现在两层一起存：
 *   显示层 messages（含工具过程卡片）→ 还原界面
 *   模型层 agent.history / agent.recap → 还原上下文
 * 存储放在本地服务端，面板只是读写方。
 * ------------------------------------------------------------------ */

/** 保存防抖：连续追加消息时不要每次都写盘。 */
const SAVE_DEBOUNCE = 600
/** 单个会话最多留多少条消息（与服务端上限一致）。 */
const SESSION_MAX_MESSAGES = 400
/** 旧版 sessionStorage 键，仅用于一次性迁移。 */
const LEGACY_CHAT_KEY = 'agent_chat_history'

/** 当前会话（完整对象）。 */
let currentSession = null
/** 会话索引（进行中 / 已归档）。 */
let sessionIndex = { activeId: '', sessions: [], archived: [], total: 0 }
/** 列表当前页签。 */
let sessionTab = 'active'
/** 防抖计时器与写入串行链。 */
let saveTimer = null
let saveChain = Promise.resolve()
let sessionDirty = false

/** 当前文档名（会话列表里用于区分「那次改的是哪张表」）。 */
function currentDocName() {
    try {
        const info = sheetApi.workbookInfo()
        return info.open ? (info.name || '') : ''
    } catch {
        return ''
    }
}

/** 记一条展示消息到当前会话。 */
function recordMessage(role, html) {
    if (!currentSession) return null
    const entry = { role, html: String(html ?? ''), at: new Date().toISOString() }
    currentSession.messages.push(entry)
    if (currentSession.messages.length > SESSION_MAX_MESSAGES) {
        currentSession.messages.splice(0, currentSession.messages.length - SESSION_MAX_MESSAGES)
    }
    touchSession()
    return entry
}

/** 已保存的消息内容变了（流式正文、工具卡片收尾）时同步过去。 */
function syncSaved(bubble, html) {
    const entry = bubble && bubble._entry
    if (!entry) return
    entry.html = String(html ?? '')
    touchSession()
}

/* ---------------- 执行断点 ----------------
 *
 * 会话存档里本来就有 agent 的对话上下文（history/recap/turns），
 * 但那说的是「聊过什么」，不是「改到哪一步了」：
 * 模型只存 user/assistant 文本，工具层的执行记录一条都没留下。
 *
 * 于是关掉面板再打开，用户看到的是一张已经改过的表 + 一段没有结尾的对话，
 * 完全不知道自己上次做到第几步、哪一步失败了。
 *
 * 这里只记摘要（每步一行、几十字节），不记工具返回值 ——
 * 完整返回值动辄几 KB，几十步就是几百 KB，塞进 localStorage 早晚爆；
 * 而恢复时最该做的是「重新读一遍确认现状」，不是相信一份旧快照。
 */

/** 最多记这么多步。超出丢最早的：越靠后的步骤越接近断点。 */
const RUN_MAX_STEPS = 80

/** 取（或建立）当前会话的执行记录。 */
function runOfSession() {
    if (!currentSession) return null
    if (!currentSession.run || typeof currentSession.run !== 'object') {
        currentSession.run = { at: new Date().toISOString(), steps: [], done: false }
    }
    if (!Array.isArray(currentSession.run.steps)) currentSession.run.steps = []
    return currentSession.run
}

/** 记一步。工具名 + 目标地址 + 成败，就这些。 */
function recordRunStep(name, args, result) {
    const run = runOfSession()
    if (!run) return
    const a = args || {}
    const r = result || {}
    const addr = a.address || a.total || a.from || a.out ||
        (Array.isArray(a.sheets) ? a.sheets.join('、') : '')
    run.steps.push({
        tool: String(name || ''),
        ...(addr ? { addr: String(addr).slice(0, 90) } : {}),
        ok: !r.error,
        ...(r.error ? { err: String(r.error).slice(0, 120) } : {})
    })
    if (run.steps.length > RUN_MAX_STEPS) {
        run.steps.splice(0, run.steps.length - RUN_MAX_STEPS)
    }
    run.done = false
    touchSession()
}

/**
 * 封口：这一轮任务结束了（成功、失败、用户中止都算）。
 *
 * 只有「页面被关掉/刷新」时 finally 不会执行，run 才会停在 done:false ——
 * 那正好就是我们想检测的那一种中断。
 */
function sealRun() {
    const run = currentSession && currentSession.run
    if (!run || run.done) return
    run.done = true
    run.finishedAt = new Date().toISOString()
    touchSession()
}

/** 一步的短描述：`write_range 汇总!B4`。 */
function stepLabel(s) {
    if (!s) return ''
    return s.addr ? `${s.tool} ${s.addr}` : String(s.tool || '')
}

/** `14:03` 这种短时间。 */
function shortTime(iso) {
    try {
        return new Date(iso).toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' })
    } catch { return '' }
}

/**
 * 上次执行中断了：在对话流末尾放一张卡，给一个「接着做」。
 *
 * 不做自动续跑 —— 面板可能已经关了几个小时，表格也可能被用户手改过。
 * 自动接着跑等于拿一份过期计划去改现在的表；这里只负责把断点说清楚，
 * 由人决定是否继续。
 */
function renderRunRecovery(run) {
    if (!run || run.done || !Array.isArray(run.steps) || !run.steps.length) return
    const okCount = run.steps.filter((s) => s.ok).length
    const bad = run.steps.length - okCount
    const last = run.steps[run.steps.length - 1]
    const when = shortTime(run.at)

    const wrap = document.createElement('div')
    wrap.className = 'msg recovery'
    wrap.innerHTML =
        '<div class="recover-card">' +
        '<div class="recover-h"><span class="recover-dot"></span>上次执行中断</div>' +
        `<div class="recover-b">${run.steps.length} 步已执行` +
        `（${bad ? `<b class="bad">${bad} 步失败</b>` : '全部成功'}）` +
        `，最后一步是 <code>${esc(stepLabel(last))}</code>${when ? ` · ${esc(when)}` : ''}。</div>` +
        `<div class="recover-note">改动已经写进表格；当时「打算做什么」没有保存。` +
        '接着做之前会先读一遍确认现状，不会照旧计划硬改。</div>' +
        '<button class="btn primary recover-btn" type="button" data-act="resume">接着做</button>' +
        '</div>'
    chatEl.appendChild(wrap)
}

/** 把断点拼成一句给模型看的话。只取最后几步，前面用数量带过。 */
function resumeBrief(run) {
    const steps = run.steps.slice(-8)
    const skipped = run.steps.length - steps.length
    const lines = steps.map((s) =>
        `${s.ok ? '✓' : '✗'} ${stepLabel(s)}${s.err ? `（${s.err.slice(0, 60)}）` : ''}`
    )
    return '（上一次执行在第 ' + run.steps.length + ' 步被中断。' +
        (skipped > 0 ? `前面还有 ${skipped} 步，这里只列最后几步：` : '已执行的步骤：') +
        lines.join('；') + '。\n' +
        '表格里已经有这些改动。请先读一遍相关区域确认当前状态，再决定从哪里继续；' +
        '已经成功的写入不要重复做。）'
}

/** 打脏标记并排一次保存。 */
function touchSession() {
    if (!currentSession) return
    currentSession.updatedAt = new Date().toISOString()
    currentSession.doc = currentDocName() || currentSession.doc || ''
    sessionDirty = true
    clearTimeout(saveTimer)
    saveTimer = setTimeout(() => { flushSave().catch(() => {}) }, SAVE_DEBOUNCE)
}

/**
 * 立即把当前会话写盘。
 *
 * 写入串成一条链：快速切换会话时可能出现多次保存，
 * 并发写同一文件会互相覆盖，链式执行能保证「后改的一定后写」。
 */
function flushSave() {
    clearTimeout(saveTimer)
    saveTimer = null
    if (!currentSession || !sessionDirty) return saveChain
    if (!sessionsAvailable()) return saveChain

    // 空会话不入库：否则每点一次「新会话」就多一条垃圾记录
    if (isEmptySession(currentSession)) {
        sessionDirty = false
        return saveChain
    }
    // 已归档的会话不再写：否则会把服务端的 archived 标记覆盖回 false
    if (currentSession.archived) {
        sessionDirty = false
        return saveChain
    }

    sessionDirty = false
    const payload = {
        ...currentSession,
        agent: agent ? agent.exportState() : (currentSession.agent || {}),
        usage: agent ? agent.usage() : null
    }

    saveChain = saveChain
        .then(() => saveSession(payload))
        .then((out) => {
            if (out?.list) applySessionIndex(out.list)
        })
        .catch((err) => {
            // 保存失败不能吞掉用户输入：标回脏，下次再试
            sessionDirty = true
            console.warn('[session] 保存失败：', err?.message || err)
        })
    return saveChain
}

/** 应用服务端返回的会话列表。 */
function applySessionIndex(list) {
    if (!list) return
    sessionIndex = {
        activeId: list.activeId || '',
        sessions: Array.isArray(list.sessions) ? list.sessions : [],
        archived: Array.isArray(list.archived) ? list.archived : [],
        total: Number(list.total) || 0
    }
    updateSessionMeta()
    // 正在行内改名时不重建列表：重建会把输入框连焦点一起冲掉，
    // 输入到一半的标题会以「blur 提交」的形式被误保存
    if (sessionCtrl && sessionCtrl.isOpen() && !sessionCtrl.isRenaming()) {
        sessionCtrl.renderSessionList()
    }
}

/** 更新会话条上的标题与计数。 */
function updateSessionMeta() {
    const sum = summarizeSessionMetrics(currentSession)
    if (sessionTitleEl) {
        sessionTitleEl.textContent = currentSession?.title || '新会话'
        const tipLines = [`${currentSession?.title || '新会话'}`, '点击切换或管理会话']
        if (sum.calls > 0) {
            tipLines.push(
                `会话累计：输入 ${fmtTok(sum.inputTokens)}（+${fmtTok(sum.prefillTokens)} · 缓存 ${sum.cachePct}%）· ` +
                `输出 ${fmtTok(sum.outputTokens)} · 均速 ${sum.tokPerSec} tok/s`
            )
        }
        sessionTitleEl.parentElement.title = tipLines.join('\n')
    }
    if (sessionMetaEl) {
        const n = sessionIndex.sessions.length
        const a = sessionIndex.archived.length
        if (sum.calls > 0 && sum.outputTokens > 0) {
            sessionMetaEl.textContent = `缓存${sum.cachePct}% · ${fmtTok(sum.outputTokens)}出`
        } else {
            sessionMetaEl.textContent = a ? `${n} 进行中 · ${a} 归档` : (n > 1 ? `${n} 个会话` : '')
        }
    }
}

/* ---------------- 欢迎页 ----------------
 * 空会话就是这块面板的「落地页」：用户第一次打开它，看到的应该是
 * 「它能干什么」，而不是一句「你好，我可以帮你」。
 * 四个入口直接对应四类最常见的任务，点一下就发出去。
 */

const BRAND_SVG = '<svg viewBox="0 0 24 24" width="22" height="22" fill="none">' +
    '<rect x="3" y="4.5" width="18" height="15" rx="3" stroke="currentColor" stroke-width="1.7"/>' +
    '<path d="M3 9.6h18M8.6 9.6v9.9M14.2 9.6v9.9" stroke="currentColor" stroke-width="1.1" opacity=".38"/>' +
    '<path d="M5.6 13.1h1.4M11 15.7h3.4" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"/>' +
    '</svg>'

const QUICK_ACTIONS = [
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><circle cx="10.5" cy="10.5" r="5.6" stroke="currentColor" stroke-width="1.7"/><path d="m15 15 4.2 4.2" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '看看这张表',
        desc: '读表头、认类型、标出可疑数据',
        prompt: '先看一下当前这张表，说明每个表是干什么的、每列是什么，有没有明显问题'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><path d="M6 5.5h6M6 12h5M6 18.5h6" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/><path d="M17.5 8.5 14 16" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '写一个公式',
        desc: '写入后立刻回读核对',
        prompt: '帮我把公式写进去，写完核对一下结果'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><path d="M12 4.5v10m0 0-3.8-3.8M12 14.5l3.8-3.8" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/><path d="M5 19.5h14" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '整列填充',
        desc: '按行套用同一个写法',
        prompt: '把 D 列按行填充成同一套公式，套到有数据的最后一行'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><rect x="3.5" y="4" width="7.5" height="6.5" rx="1.6" stroke="currentColor" stroke-width="1.6"/><rect x="13" y="13.5" width="7.5" height="6.5" rx="1.6" stroke="currentColor" stroke-width="1.6"/><path d="M11 7.2h3.2a2 2 0 0 1 2 2v4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/></svg>',
        title: '汇总到新表',
        desc: '分组统计，结果落到表里',
        prompt: '按部门统计人数和合计，结果写到一张新表'
    }
]

/** 欢迎页（空会话时显示，不写入会话记录）。 */
function renderWelcome() {
    chatEl.innerHTML = ''
    const wrap = document.createElement('div')
    wrap.className = 'welcome'
    /*
     * 第一次打开面板的人，多半还没有 API Key。
     * 不提示的话，他点第一个快捷入口，只会收到一条「请先在设置中填写 API Key」的错误 ——
     * 面板看起来像坏了。这里直接把入口放在他手指边上。
     */
    const needsKey = !(config && config.llm && config.llm.apiKey)
    const setupTip = needsKey
        ? '<button class="setup-tip" type="button" data-act="settings">' +
          '<span class="setup-tip-t">还没配置 API Key</span>' +
          '<span class="setup-tip-d">点这里填服务商和密钥，填完就能直接提问</span>' +
          '</button>'
        : ''
    const cards = QUICK_ACTIONS.map((a, i) =>
        `<button class="qa" type="button" data-prompt="${escAttr(a.prompt)}" style="--i:${i}">` +
        `<span class="qa-ico">${a.icon}</span>` +
        `<span class="qa-t">${esc(a.title)}</span>` +
        `<span class="qa-d">${esc(a.desc)}</span>` +
        `<span class="qa-n">0${i + 1}</span>` +
        '<span class="qa-go" aria-hidden="true">→</span>' +
        '</button>').join('')
    wrap.innerHTML =
        `<div class="welcome-mark">${BRAND_SVG}</div>` +
        '<h1>表格 Agent</h1>' +
        '<p class="welcome-sub">先看清，再动手。读表、改表、核对数字，都在这一个对话框里完成。</p>' +
        setupTip +
        `<div class="qa-grid">${cards}</div>` +
        '<p class="welcome-foot">选中单元格后再提问，会自动带上选区地址</p>'
    chatEl.appendChild(wrap)
}

/**
 * 还原一条历史消息。
 *
 * 旧版本存的是「转义后的纯文本」（也就是 Markdown 源码），新版存的是排版好的 HTML。
 * 这里用「有没有标签」区分：纯文本的补一次排版 —— 老会话打开也跟着变好看，
 * 而且不用做数据迁移（迁移脚本一旦写错，用户的对话就没了）。
 */
function restoreHtml(role, html) {
    const raw = String(html ?? '')
    if (role !== 'assistant') return raw
    const looksLikeHtml = /<(p|br|ul|ol|li|table|thead|tbody|tr|td|th|pre|code|div|span|strong|em|del|h[1-6]|blockquote|details|a)\b/i
        .test(raw)
    return looksLikeHtml ? raw : mdRender(decodeEntities(raw))
}

/** 把一条会话渲染到对话区。 */
function renderSession(session) {
    chatEl.innerHTML = ''
    const msgs = Array.isArray(session?.messages) ? session.messages : []
    if (!msgs.length) {
        renderWelcome()
        return
    }
    // 恢复几十条历史时不要逐条播放入场动画，那是几十次同时动画
    chatEl.classList.add('restoring')
    timeline.renderMessages(msgs)
    requestAnimationFrame(() => chatEl.classList.remove('restoring'))
    /*
     * 存档里可能留着展开状态：出错的卡片收尾时被自动展开，序列化后带 `open`。
     * 恢复会话时统一收起，否则打开一条跑了几十步的老会话，第一屏全是卡片。
     */
    timeline.collapseTraces()
    autoScroll()
}

/**
 * 切换到一条会话：还原界面 + 还原模型上下文。
 * @param {object} session
 */
function applySession(session) {
    currentSession = session
    renderSession(session)

    if (agent) {
        agent.reset()
        const restored = agent.importState(session.agent)
        updateUsage(agent.usage())
        if (restored.history) {
            console.log(`[session] 已恢复 ${restored.history} 条对话上下文、` +
                `${restored.turns || 0} 轮对话脉络、${restored.recap} 条操作纪要`)
        }
    }

    // 上次没跑完的任务：在对话末尾说清断在哪一步，并给一个「接着做」
    renderRunRecovery(session.run)
    autoScroll()

    toolLogEl.innerHTML = ''
    toolLogEl.classList.remove('show')
    updateSessionMeta()

    // 空的新会话还没有落盘，别把 activeId 指到一个不存在的 id 上
    if (!isEmptySession(session)) {
        setActiveSession(session.id)
            .then((out) => { if (out?.list) applySessionIndex(out.list) })
            .catch(() => { /* 服务没起时静默 */ })
    }
}

/** 新建一个会话（当前会话已自动保存，不会丢）。 */
async function newSession(opt = {}) {
    if (streaming) {
        // 静默无反应最糟：用户会以为按钮坏了
        appendMsg('assistant', '<span style="color:#8a919f">正在执行任务，先点「停止」再新建会话。</span>')
        return
    }
    await flushSave()
    applySession(createSession({ doc: currentDocName() }))
    if (!opt.silent) inputEl.focus()
}

/** 一次性把旧版 sessionStorage 里的对话迁移成一条会话。 */
async function migrateLegacyChat() {
    let old = []
    try { old = JSON.parse(sessionStorage.getItem(LEGACY_CHAT_KEY) || '[]') } catch { old = [] }
    try { sessionStorage.removeItem(LEGACY_CHAT_KEY) } catch { /* ignore */ }
    if (!Array.isArray(old) || !old.length) return

    const msgs = old
        .filter((m) => m && m.role && typeof m.html === 'string')
        .slice(-SESSION_MAX_MESSAGES)
        .map((m) => ({ role: m.role, html: m.html, at: new Date().toISOString() }))
    if (!msgs.length) return

    const firstUser = msgs.find((m) => m.role === 'user')
    const session = createSession({ doc: currentDocName() })
    session.title = firstUser ? titleFromText(firstUser.html) : '旧对话（已迁移）'
    session.titleAuto = false
    session.messages = msgs
    try {
        const out = await saveSession(session)
        if (out?.list) applySessionIndex(out.list)
    } catch { /* 服务没起就算了，至少不阻塞打开面板 */ }
}

/** 启动时装载会话：优先恢复上次打开的那条。 */
async function initSessions() {
    // 先画一个空会话，别让面板白屏等网络
    applySession(createSession({ doc: currentDocName() }))

    if (!sessionsAvailable()) return

    await migrateLegacyChat()

    try {
        const idx = await fetchSessionList()
        applySessionIndex(idx)
        const known = [...idx.sessions, ...idx.archived]
        const target = known.find((m) => m.id === idx.activeId) || idx.sessions[0]
        if (target) {
            const s = await fetchSession(target.id)
            // 用户手快、已经在临时会话里输入了：别把他正在用的会话换掉
            if (s && !currentSession?.messages?.length) {
                applySession(s)
                return
            }
        }
    } catch (err) {
        console.warn('[session] 读取列表失败：', err?.message || err)
    }

    // 一条都没有：开一个新的，但先不落盘（用户真发消息才存）
    applySession(createSession({ doc: currentDocName() }))
}

/* ---------------- 上下文占用显示 ---------------- */

/**
 * 更新顶栏的上下文占用。
 *
 * 只给总数看不出「为什么又满了」：长任务里占大头的是工具结果和写类调用的参数。
 * 这里把两项拆开显示，并把「本轮省了多少」写进 tooltip。
 * @param {object} usage ContextBudget.breakdown()
 */
function updateUsage(usage, ctx) {
    if (!usage) return
    const pct = usage.usage * 100
    // 顶栏空间紧，去掉空格
    ctxEl.textContent = `${(usage.total / 1000).toFixed(1)}K/${(usage.limit / 1000).toFixed(0)}K`
    ctxEl.classList.toggle('warn', pct > 80)

    const wm = usage.watermark || Math.round((usage.limit || 0) * 0.8)
    const ct = usage.compactTarget || Math.round((usage.limit || 0) * 0.58)
    const scaleNote = usage.calibrated ? ` · 已校准 ×${Number(usage.scale || 1).toFixed(2)}` : ''
    const lines = [
        `上下文占用：${usage.total} / ${usage.limit} token（达到 ${wm} 自动压回 ${ct}${scaleNote}）`,
        `系统 ${usage.system || 0} · 工具定义 ${usage.tools || 0} · 对话 ${usage.history || 0}` +
        (usage.memory ? ` · 摘要 ${usage.memory}` : '') +
        (usage.toolHistory ? ` · 工具结果 ${usage.toolHistory}` : '')
    ]
    if (ctx) {
        lines.push(`本轮工具消息 ${ctx.toolMessages || 0} 条，其中 ` +
            `${ctx.briefedArgs || 0} 条调用参数已精简、${ctx.dedupedReads || 0} 条重复读取已省略` +
            (ctx.compactions ? `，已压缩 ${ctx.compactions} 次` : ''))
        if (ctx.reasoningModel) lines.push('这个模型会输出思考过程（和正文共用输出上限）')
        if (ctx.lastReasoningChars) lines.push(`上一轮思考 ${ctx.lastReasoningChars} 字符`)
    }
    const sum = summarizeSessionMetrics(currentSession)
    if (sum.calls > 0) {
        lines.push(
            `本会话累计（${sum.turns} 轮 / ${sum.calls} 次调用）：` +
            `输入 ${fmtTok(sum.inputTokens)}（缓存 ${sum.cachePct}% / ${fmtTok(sum.cachedTokens)}，新增 +${fmtTok(sum.prefillTokens)}）· ` +
            `输出 ${fmtTok(sum.outputTokens)} · 均速 ${sum.tokPerSec} tok/s`
        )
    }
    lines.push('点击查看详情与手动压缩')
    ctxEl.title = lines.join('\n')
    if (ctxMenuEl && !ctxMenuEl.hidden) renderCtxMenu()
}

/** 上报一次工具耗时（供服务端日志与 /admin 控制台查看）。 */
let timingBudget = 40
function reportToolTiming(name, ms, ok) {
    if (timingBudget <= 0) return
    timingBudget--
    const base = serviceBase()
    if (!base) return
    fetch(`${base}/log`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
            level: ok ? 'op' : 'warn',
            source: 'tool',
            message: `${name} ${Math.round(ms)}ms ${ok ? 'ok' : 'fail'}`
        })
    }).catch(() => { /* 上报失败不影响对话 */ })
}

/* ---------------- 时间线与 Agent 事件 ---------------- */

const timeline = createTimeline({
    chatEl,
    toolLogEl,
    getSession: () => currentSession,
    appendMsg,
    addMsgOps,
    recordMessage,
    syncSaved,
    touchSession,
    restoreHtml,
    attachMetricsBar,
    autoScroll,
    scheduleScroll,
    bindFollow,
    scrollFollow,
    reportToolTiming,
    getLastTurnBubble: () => lastTurnBubble,
    setLastTurnBubble: (b) => { lastTurnBubble = b }
})

/**
 * Agent 事件回调。
 * @param {object} ev 事件
 */
function onAgentEvent(ev) {
    if (ev.type === 'thinking_start') {
        setStage(ev.phase === 'plan' ? '正在规划方案…' : '模型思考中…')
        timeline.ensureThinkBlock(ev.round, ev.phase)

    } else if (ev.type === 'thinking') {
        tickLiveSpeed(ev.delta || '')
        timeline.appendThinking(ev.delta || '')

    } else if (ev.type === 'thinking_end') {
        timeline.endThinking()

    } else if (ev.type === 'metrics') {
        liveTurnMetrics = ev.metrics || null
        if (liveStageBase) setStage(liveStageBase)

    } else if (ev.type === 'round') {
        // 进度已在过程容器的实时标题行展示

    } else if (ev.type === 'usage') {
        updateUsage(ev.usage)

    } else if (ev.type === 'notice') {
        timeline.addNotice(ev.text)

    } else if (ev.type === 'tool_start') {
        setStage(`正在执行 ${ev.name}…`)
        if (timeline.hasThinkBlock()) timeline.endThinking()
        // 调用工具前先把上一句过程叙述完整排版并落盘，再结束气泡，防止后续文本丢失
        timeline.settleStream()
        timeline.beginTool(ev.name, ev.args, ev.id)
        timeline.beginProcess(ev.name, ev.args, ev.round, ev.id)

    } else if (ev.type === 'tool_end') {
        setStage('正在汇总结果…')
        // 一律按调用 id 收尾，避免错误归属串台
        const dur = ev.ms !== undefined && ev.ms !== null ? ev.ms : null
        timeline.endTool(ev.name, ev.args, ev.result, ev.id)
        timeline.endProcess(ev.name, ev.args, ev.result, dur, ev.id)
        recordRunStep(ev.name, ev.args, ev.result)
        const r = ev.result || {}
        if (!r.error && isMutatingCall(ev.name, ev.args)) {
            turnWrites++
            turnWriteTools.add(ev.name)
            if (r.backup && r.backup.sheet) turnBackupSheet = r.backup.sheet
        }

        if (r.error) {
            // 区分「代码异常」和「业务失败」：前者是真 bug，后者多为参数不对
            const codeish = /TypeError|Cannot read|is not a function|is not defined|undefined|null is|SyntaxError/i.test(r.error)
            reportError(`tool:${ev.name}`, r.error, { args: ev.args, codeish, retryable: r.retryable })
        } else if (ev.name === 'batch' && Array.isArray(r.results)) {
            // 批量多步失败：tool_end 只有一条线，详细到第几步在过程卡片里看
            const bad = r.results.filter((x) => !x.ok)
            if (bad.length) {
                reportError(`tool:batch#${bad[0].tool}`, bad[0].error, { step: bad[0].step, args: bad[0].args })
            }
            const wrote = r.results.filter((x) => x.ok && isMutatingCall(x.tool, x.args))
            if (wrote.length) {
                turnWrites += wrote.length
                for (const w of wrote) {
                    if (w.tool) turnWriteTools.add(w.tool)
                    if (w.result && w.result.backup && w.result.backup.sheet) {
                        turnBackupSheet = w.result.backup.sheet
                    }
                }
            }
        }

    } else if (ev.type === 'text' && streaming) {
        setStage('正在生成回复…')
        tickLiveSpeed(ev.delta || '')
        timeline.appendStreamText(ev.delta || '')
    }
}

/* ---------------- 选区跟随 ----------------
 *
 * 用户天然会说「把这块改红」「这些加起来」，而 Agent 只看得到工作簿的结构摘要。
 * 没有选区信息时，它要么反问「哪一块」，要么猜错区域 —— 猜错比反问更糟。
 * 所以：选中单元格 → 输入框上方出现选区条 → 发送时把地址与前几行一起交过去。
 */

/** 当前显示的选区摘要。 */
let selShown = null
/** 用户点过 × 的地址：只忽略这一块，换选区自动恢复跟随。 */
let selMuted = ''

/** 读一次当前选区（失败静默：面板不该因为取不到选区而报错）。 */
function readSelection() {
    try {
        const s = sheetApi.selection()
        return s && s.address ? s : null
    } catch {
        return null
    }
}

/** 选区摘要文案：`Sheet1!A1:D20 · 20 行 × 4 列`。 */
function describeSelection(s) {
    const size = (s.rows > 1 || s.cols > 1) ? `${s.rows} 行 × ${s.cols} 列` : '单格'
    const multi = s.areas > 1 ? ` · ${s.areas} 个区域` : ''
    const big = s.cells > 20000 ? ' · 区域较大' : ''
    return `${s.sheet ? `${s.sheet}!` : ''}${s.address} · ${size}${multi}${big}`
}

/**
 * 拖动选区时 SelectionChange 会连着触发几十次，合并成一次读。
 * 120ms 足够让人眼觉得「跟手」，又不会把 JSAPI 调用打成串。
 */
let selDebounce = null
function scheduleSelectionRefresh() {
    if (selDebounce) return
    selDebounce = setTimeout(() => {
        selDebounce = null
        refreshSelection()
    }, 120)
}

/** 刷新选区条（只在真的变了才写 DOM）。 */
function refreshSelection() {
    const s = readSelection()

    // 点了 × 就只忽略这一块；换一块选区自动恢复
    if (selMuted && (!s || s.address !== selMuted)) selMuted = ''

    const key = (x) => (x ? `${x.sheet}|${x.address}|${x.rows}|${x.cols}|${x.areas}` : '')
    const prev = key(selShown)
    selShown = s

    if (!s || selMuted === s.address) {
        if (!selChip.hidden) selChip.hidden = true
        return
    }
    if (key(s) !== prev || selChip.hidden) {
        selTextEl.textContent = describeSelection(s)
        selChip.title = `${describeSelection(s)}\n发送时会把选区地址与前几行内容一并交给 Agent`
        selChip.hidden = false
    }
}

/**
 * 开始跟随选区。
 *
 * 事件负责「立刻」（拖动时马上变），轮询负责「一定」（个别版本事件不触发、
 * 且不支持的监听名往往静默失效）。两者都调幂等的 refreshSelection。
 * ⚠ 必须在面板初始化之后订阅：在 OnAddinLoad 里同步订阅会把 WPS 主线程卡死。
 * @returns {boolean} 是否成功挂上事件
 */
function watchSelection() {
    refreshSelection()
    let bound = false
    try {
        const api = window.Application?.ApiEvent
        if (api && typeof api.AddApiEventListener === 'function') {
            api.AddApiEventListener('SelectionChange', () => {
                // 执行期间工具自己会移动选区，别把「工具的操作」当成用户新选区
                if (streaming) return
                scheduleSelectionRefresh()
            })
            bound = true
        }
    } catch { bound = false }

    setInterval(() => {
        if (streaming) return
        refreshSelection()
    }, 2500)

    return bound
}

/* ---------------- 发送 ---------------- */

/**
 * 提示一下，但不刷聊天记录。
 *
 * 以前「上一条还在跑」时直接 `return`：用户按回车没有任何反应，
 * 第一反应是键盘坏了或插件死了 —— 一句提示比静默失败有用得多。
 *
 * @param {string} text
 */
let nudgeTimer = null
function nudge(text) {
    if (nudgeTimer) clearTimeout(nudgeTimer)
    const prev = inputEl.placeholder
    inputEl.placeholder = text
    if (composerBox) composerBox.classList.add('nudge')
    if (stopBtn && !stopBtn.hidden) stopBtn.classList.add('nudge')
    nudgeTimer = setTimeout(() => {
        inputEl.placeholder = prev
        if (composerBox) composerBox.classList.remove('nudge')
        if (stopBtn) stopBtn.classList.remove('nudge')
        nudgeTimer = null
    }, 2600)
}

/** 发送当前输入。 */
/**
 * 发送一条消息。
 * @param {string} [prefill] 指定内容（欢迎页的快捷入口用）；不传就读输入框
 */
async function send(prefill) {
    /*
     * 只有字符串才是「预填内容」。直接 bind 时事件对象也会进来
     * （addEventListener('click', send) 会把 PointerEvent 当第一个参数），
     * 这里挡一道，免得把 "[object PointerEvent]" 当成一句话发出去。
     */
    const text = String(typeof prefill === 'string' ? prefill : inputEl.value).trim()
    if (!text) return
    if (streaming) {
        nudge('上一条还在执行，先点「停止」或等它结束')
        return
    }

    // 主动发消息 = 想看新内容，无条件回到最新
    stickBottom = true
    autoScroll(true)

    if (!config.llm.apiKey) {
        appendMsg('error', '请先在设置中填写 API Key（右上角 ⚙）。')
        openSettings()
        return
    }

    /*
     * 选区快照：只在发送这一刻读值。
     *
     * 每选一次就读一遍整块内容，会把 WPS 的 JS 线程拖慢，而用户大多数时候
     * 只是路过点了一下。这里最多读 3 行，够模型认表头和数据形态即可。
     */
    let selSnapshot = null
    if (!selChip.hidden) {
        try { selSnapshot = sheetApi.selectionSnapshot({ maxRows: 3 }) } catch { selSnapshot = null }
    }
    // 气泡里标一句，用户才知道这句话带上了哪块区域（title 里放完整地址，防截断）
    const selLabel = selSnapshot ? describeSelection(selSnapshot) : ''
    const selNote = selLabel
        ? `<div class="msg-sel" title="${esc(selLabel)}">▣ ${esc(selLabel)}</div>`
        : ''

    /*
     * 落地页退场放在这里，而不是函数开头：
     * 上面那条「没配 Key」会提前 return，若先把欢迎页删了，
     * 用户点完快捷入口只会看到一个错误，原来的入口和自己那句话都没了。
     */
    const landing = chatEl.querySelector('.welcome')
    if (landing) landing.remove()

    appendMsg('user', mdLite(text) + selNote)

    // 第一条用户消息决定会话标题，列表里才认得出这是哪一次任务
    if (currentSession && currentSession.titleAuto) {
        currentSession.title = titleFromText(text)
        /*
         * 命名一次就把自动标记关掉。
         *
         * 以前只改 title、不关标记，于是**每发一条消息都会重命名**：
         * 一条跑了几十轮的老会话，标题会变成最后一句「继续」或「只回复两个字」，
         * 列表里完全认不出它是哪一次任务。
         */
        currentSession.titleAuto = false
        updateSessionMeta()
        touchSession()
    }

    inputEl.value = ''
    autoGrow()
    sendBtn.disabled = true
    abortCtrl = new AbortController()
    stopBtn.hidden = false

    appEl?.classList.add('busy')
    turnWrites = 0
    turnBackupSheet = ''
    turnCheckpointId = ''
    turnWriteTools.clear()
    lastTurnBubble = null
    turnStartAt = Date.now()
    liveOutChars = 0
    liveSpeedAt = 0
    liveSpeedText = ''
    liveTurnMetrics = null
    setStage('正在读取表格上下文…', false)
    /*
     * 新一轮任务：断点从零重算。
     * 放在发请求之前 —— 这样即使第一次工具调用就崩，run 也已经存在，
     * 用户至少能看到「0 步，任务刚开始就断了」。
     */
    if (currentSession) {
        currentSession.run = { at: new Date().toISOString(), steps: [], done: false }
    }
    // 恢复卡已经被这次发送消费掉，别留着重复点
    for (const old of chatEl.querySelectorAll('.msg.recovery')) old.remove()
    streaming = streamChk.checked
    timeline.resetTurn()
    let bubble = null
    if (!streaming) bubble = appendMsg('assistant', '<span style="color:#8a919f">思考中…</span>')

    const finalizeTurnCheckpoint = () => {
        if (turnCheckpointId && turnWrites > 0) {
            const summary = `${[...turnWriteTools].slice(0, 4).join('、')} · ${turnWrites} 步`
            updateCheckpoint(turnCheckpointId, { writes: summary })
                .then(() => archiveCtrl?.refreshBadge())
                .catch(() => {})
        } else if (turnCheckpointId) {
            archiveCtrl?.refreshBadge()
        }
    }

    try {
        const res = await agent.send(text, {
            stream: streaming,
            mode,
            signal: abortCtrl.signal,
            selection: selSnapshot
        })
        if (timeline.hasThinkBlock()) timeline.endThinking()
        timeline.settleStream()
        let fallbackBubble = null
        if (streaming) {
            if (!timeline.isTextRendered()) {
                if (res && res.reply) {
                    timeline.markTextRendered()
                    fallbackBubble = appendMsg('assistant', mdRender(res.reply))
                } else {
                    fallbackBubble = appendMsg('assistant', '<span style="color:#8a919f">（未产生文字回复）</span>')
                }
            }
        } else {
            bubble.innerHTML = mdRender(res.reply || '（无回复）')
            syncSaved(bubble, bubble.innerHTML)
        }
        const targetBubble = lastTurnBubble || fallbackBubble || bubble
        if (res && res.metrics && res.metrics.calls > 0 && targetBubble) {
            attachMetricsBar(targetBubble, res.metrics, touchSession)
        }
        updateUsage(res.usage, res.context)
        updateSessionMeta()
        finalizeTurnCheckpoint()
        if (turnWrites > 0 && targetBubble) {
            attachUndoPill(targetBubble, turnWrites, turnBackupSheet, turnCheckpointId)
        }
    } catch (err) {
        const msg = String(err?.message || err)
        const aborted = !!abortCtrl?.signal.aborted || /abort|已停止/i.test(msg)

        if (streaming) timeline.abortStream()
        if (aborted) {
            // 用户主动停止，不是错误；若停止前已经发生写入，照常附上回退条
            let stoppedBubble = bubble
            if (bubble) {
                bubble.innerHTML = '<span style="color:#8a919f">已停止</span>'
                syncSaved(bubble, bubble.innerHTML)
            } else {
                stoppedBubble = appendMsg('assistant', '<span style="color:#8a919f">已停止</span>')
            }
            finalizeTurnCheckpoint()
            if (turnWrites > 0 && stoppedBubble) {
                attachUndoPill(stoppedBubble, turnWrites, turnBackupSheet, turnCheckpointId)
            }
        } else {
            finalizeTurnCheckpoint()
            appendMsg('error', buildErrorCardHtml(msg, text))
            reportError('agent.send', msg, {
                model: config.llm.model,
                stream: streaming,
                detail: String(err?.stack || '').slice(0, 600)
            })
        }
    } finally {
        setStage('')
        timeline.finishTurn()
        sealRun()
        streaming = false
        appEl?.classList.remove('busy')
        abortCtrl = null
        stopBtn.hidden = true
        sendBtn.disabled = false
        inputEl.focus()
        // 一轮任务结束后落盘：此时 agent 的 history / recap 才是完整的
        flushSave().catch(() => {})
    }
}

/* ---------------- 设置面板 & 桥接 ---------------- */

/** 切换交互模式（agent 可改表 / chat 只读问答），同步提示、工具预算与样式。 */
function applyMode(nextMode, { persist = false, silent = false } = {}) {
    mode = nextMode === 'chat' ? 'chat' : 'agent'
    if (appEl) appEl.classList.toggle('mode-chat', mode === 'chat')
    if (btnModeAgent) btnModeAgent.classList.toggle('active', mode === 'agent')
    if (btnModeChat) btnModeChat.classList.toggle('active', mode === 'chat')
    if (modeSegEl) modeSegEl.dataset.mode = mode
    if (inputEl) {
        inputEl.placeholder = mode === 'chat'
            ? '只读问答模式：提问、核对公式或分析数据（不修改表格）…'
            : '说说要在表里做什么…'
    }
    if (agent) {
        agent.setMode(mode)
        try {
            agent.buildSystemPrompt('')
            updateUsage(agent.usage())
        } catch { /* 无文档时忽略 */ }
    }
    if (persist) {
        config = updateConfig({ mode })
    }
    if (!silent) {
        toast(mode === 'chat'
            ? '已切换到 Chat 只读模式（仅分析与问答，禁止改表）'
            : '已切换到 Agent 编辑模式（修改前会自动存档）')
    }
}

/** 顶栏显示当前模型。 */
function updateModelTag() {
    if (!modelTagEl) return
    const m = config.llm.model || '未配置'
    modelTagEl.textContent = m
    modelTagEl.title = `${m}\n${config.llm.baseUrl || '未设置 Base URL'}\n点击快速切换模型`
}

let pendingConfirmResolve = null

/** 高危操作前弹窗二次确认（返回 true 允许执行，false 取消）。 */
function requestActionConfirm({ name, args, reason }) {
    if (!confirmModal) return Promise.resolve(true)
    if (pendingConfirmResolve) pendingConfirmResolve(false)

    if (confirmTitleEl) confirmTitleEl.textContent = `确认${reason || name}？`
    if (confirmDescEl) {
        confirmDescEl.textContent = `当前已开启高危操作保护，Agent 即将执行「${reason || name}」。确认后仍会自动保留改前存档。`
    }
    if (confirmDetailEl) {
        let preview = ''
        try { preview = JSON.stringify(args || {}, null, 2).slice(0, 400) } catch { preview = '' }
        confirmDetailEl.textContent = preview ? `${name}\n${preview}` : name
        confirmDetailEl.hidden = false
    }
    confirmModal.hidden = false
    return new Promise((resolve) => {
        pendingConfirmResolve = (ok) => {
            pendingConfirmResolve = null
            confirmModal.hidden = true
            resolve(!!ok)
        }
    })
}

function closeModelMenu() {
    if (modelMenuEl) modelMenuEl.hidden = true
}

function closeCtxMenu() {
    if (ctxMenuEl) ctxMenuEl.hidden = true
}

let compacting = false
function renderCtxMenu() {
    if (!ctxMenuEl || !agent) return
    const usage = agent.usage()
    if (!usage) return
    const pct = Math.min(100, Math.max(0, (usage.usage || 0) * 100))
    if (ctxBarFill) {
        ctxBarFill.style.width = `${pct.toFixed(1)}%`
        ctxBarFill.classList.toggle('warn', pct > 80)
    }
    if (ctxScaleBadge) {
        ctxScaleBadge.hidden = !usage.calibrated
        if (usage.calibrated) ctxScaleBadge.textContent = `校准 ×${Number(usage.scale || 1).toFixed(2)}`
    }
    if (ctxStatsEl) {
        const sum = summarizeSessionMetrics(currentSession)
        const cacheStr = sum.calls > 0 ? `${sum.cachePct}% (${fmtTok(sum.cachedTokens)})` : '—'
        const items = [
            ['总占用', `${fmtTok(usage.total)} / ${fmtTok(usage.limit)} (${pct.toFixed(0)}%)`],
            ['滞回水位', `${fmtTok(usage.watermark || 80000)} → ${fmtTok(usage.compactTarget || 58000)}`],
            ['系统+工具', `${fmtTok((usage.system || 0) + (usage.tools || 0))}`],
            ['对话+摘要', `${fmtTok((usage.history || 0) + (usage.memory || 0))}`],
            ['活跃技能 / 压缩', `${agent.skills?.length || 0}/3 · ${agent._compactions || 0} 次`],
            ['累计缓存命中', cacheStr]
        ]
        ctxStatsEl.innerHTML = items.map(([k, v]) =>
            `<div class="ctx-stat-item"><span class="ctx-stat-label">${esc(k)}</span><span class="ctx-stat-val">${esc(v)}</span></div>`
        ).join('')
    }
    const mem = String(agent.memorySummary || '').trim()
    if (ctxSummaryBox && ctxSummaryText) {
        ctxSummaryBox.hidden = !mem
        ctxSummaryText.textContent = mem
    }
    if (btnCompactCtx) btnCompactCtx.disabled = streaming || compacting
    if (btnCompactRule) btnCompactRule.disabled = streaming || compacting
}

async function runManualCompact(useLLM) {
    if (!agent || streaming || compacting) return
    compacting = true
    if (btnCompactCtx) {
        btnCompactCtx.disabled = true
        if (useLLM) btnCompactCtx.textContent = '压缩中…'
    }
    if (btnCompactRule) {
        btnCompactRule.disabled = true
        if (!useLLM) btnCompactRule.textContent = '裁剪中…'
    }
    try {
        const res = await agent.compact({ useLLM })
        if (!res.compacted) {
            toast(res.reason || '当前上下文已很精简')
        } else {
            updateUsage(res.after)
            scheduleSave()
            const kind = res.usedLLM ? 'AI 摘要' : '规则裁剪'
            toast(`已压缩（${kind}）：释放 ${(res.savedTokens / 1000).toFixed(1)}K token`)
        }
    } catch (err) {
        toast(`压缩失败：${err?.message || err}`)
    } finally {
        compacting = false
        if (btnCompactCtx) btnCompactCtx.textContent = 'AI 压缩上下文'
        if (btnCompactRule) btnCompactRule.textContent = '极速裁剪'
        renderCtxMenu()
    }
}

function renderModelMenu() {
    if (!modelMenuEl) return
    if (quickModelInput) quickModelInput.value = config.llm.model || ''

    const recents = Array.isArray(config.recentModels) ? config.recentModels : []
    if (quickRecentSec && quickRecentList) {
        quickRecentList.innerHTML = ''
        quickRecentSec.hidden = recents.length === 0
        for (const m of recents) {
            const btn = document.createElement('button')
            btn.type = 'button'
            btn.className = `qm-item${m === config.llm.model ? ' active' : ''}`
            btn.dataset.quickModel = m
            btn.innerHTML = `<span>${esc(m)}</span><span class="qm-sub">${m === config.llm.model ? '当前' : '切换'}</span>`
            quickRecentList.appendChild(btn)
        }
    }

    if (quickPresetList) {
        quickPresetList.innerHTML = ''
        const curBase = String(config.llm.baseUrl || '').replace(/\/+$/, '').toLowerCase()
        for (const p of PRESETS) {
            if (p.id === 'custom') continue
            const isCur = p.baseUrl.toLowerCase() === curBase && p.model.toLowerCase() === String(config.llm.model || '').toLowerCase()
            const btn = document.createElement('button')
            btn.type = 'button'
            btn.className = `qm-item${isCur ? ' active' : ''}`
            btn.dataset.quickPreset = p.id
            btn.innerHTML = `<span>${esc(p.label)}</span><span class="qm-sub">${esc(p.model)}</span>`
            quickPresetList.appendChild(btn)
        }
    }
}

function applyQuickModel(patchLlm) {
    if (streaming) {
        nudge('正在执行任务，请等当前轮结束再切换模型')
        return
    }
    const next = updateConfig({ llm: patchLlm })
    applyConfig(next)
    closeModelMenu()
    toast(`已切换模型为 ${next.llm.model}`)
}

/**
 * 新建并接通一条桥接连接。
 *
 * init 与 applyConfig 各需要一次（后者是改完地址/token 后的重连）。
 * 这段原先在两处各写了一遍，改一处忘另一处时就会出现
 * 「重连后状态灯不再更新」这类只在一半路径上复现的问题。
 */
function createBridge() {
    /*
     * 只有真正跑在 WPS 里的页面才注册桥接。
     *
     * 同一个页面在浏览器/预览面板里也会加载：它没有 window.Application，
     * 却能连上同一个服务端。而服务端把 op 广播给所有客户端、谁先回用谁 ——
     * 于是浏览器的「WPS 应用对象不可用」会抢在真实 WPS 之前回答，
     * 表现为「表格操作全挂了」，可 WPS 明明开着。
     * 不能执行就别占坑：让能干的客户端独占这条通道。
     */
    if (!window.Application) {
        console.log('[bridge] 当前页面没有 WPS 应用对象，不注册桥接（浏览器预览只做对话）')
        // 别显示「未连接 / 请确认已运行服务」—— 那会把人引向错误的方向
        if (linkStateEl) {
            linkStateEl.textContent = '预览模式'
            linkStateEl.className = 'link-state off'
            linkStateEl.title = '当前是浏览器预览，没有 WPS 应用对象：可以对话，但表格操作不可用。要在 WPS 里打开面板才能改表。'
        }
        return null
    }
    if (isMockHost()) {
        if (linkStateEl) {
            linkStateEl.textContent = '演示模式'
            linkStateEl.className = 'link-state ok'
            linkStateEl.title = '浏览器 Mock 演示模式：已挂载内存工作簿，可完整预览选区、读写与边界状态'
        }
        return null
    }
    const b = new BridgeClient({
        // url 留空表示自动同源，由 BridgeClient 自行解析地址
        url: config.api.url || undefined,
        token: config.api.token,
        onStatusChange: ({ connected }) => {
            updateLinkState(connected)
            try {
                window.Application?.PluginStorage?.setItem('agent_bridge_status', connected ? '已连接' : '未连接')
            } catch { /* ignore */ }
        }
    })
    b.registerSheetOps()
    b.connect()
    return b
}

/** 应用配置到运行中的 Agent 与桥接。 */
function applyConfig(next) {
    config = next
    applyTheme(config.theme)
    if (next.mode && next.mode !== mode) applyMode(next.mode, { persist: false, silent: true })
    updateModelTag()
    if (agent) {
        agent.setConfig({
            ...config.llm,
            maxRounds: config.maxRounds,
            confirmDestructive: !!config.confirmDestructive
        })
        agent.budget.limit = config.contextLimit
    }

    // 只改了模型相关字段时不动桥接，避免连接状态来回跳
    const key = `${config.api.url || ''}|${config.api.token || ''}`
    if (bridge && key === bridgeKey) return
    bridgeKey = key

    if (bridge) {
        bridge.disconnect()
        bridge = createBridge()
    }
}

/* ---------------- 桥接状态显示 ---------------- */

/**
 * 更新顶栏的桥接状态。
 * @param {boolean} connected 是否已连接本地服务
 */
function updateLinkState(connected) {
    bridgeStatus = connected
    if (!linkStateEl) return
    // 顶栏窄，芯片只显示状态词，完整说明放 title
    linkStateEl.textContent = connected ? '已连接' : '未连接'
    linkStateEl.className = `link-state ${connected ? 'ok' : 'off'}`
    linkStateEl.title = connected
        ? '已连接到本地 API 服务，外部程序可调用接口操作本表格'
        : '未连接到本地服务。请确认已运行 npm run server；外部 API 调用也会失败'
}

/* ---------------- 文档状态 ---------------- */

/** 根据当前宿主与工作簿状态刷新顶部上下文横幅。 */
function updateStatusBanner(info) {
    if (!statusBannerEl) return
    if (isMockHost()) {
        const mock = window.__wpsMock
        const ro = !!(mock && mock.readOnly)
        const noDoc = !info || !info.open
        statusBannerEl.className = `status-banner ${ro || noDoc ? 'warn' : 'mock'}`
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            `<span>${noDoc ? '演示模式 · 无文档' : (ro ? '演示模式 · 当前只读（写入将被拦截）' : '演示模式 · 内存工作簿')}</span></div>` +
            '<div class="banner-actions">' +
            `<button class="banner-btn${ro ? ' active' : ''}" type="button" data-mock="readonly">${ro ? '取消只读' : '模拟只读'}</button>` +
            '<button class="banner-btn" type="button" data-mock="sel">切换选区</button>' +
            `<button class="banner-btn${noDoc ? ' active' : ''}" type="button" data-mock="open">${noDoc ? '打开表' : '模拟无表'}</button>` +
            '</div>'
        statusBannerEl.hidden = false
        return
    }
    if (!window.Application) {
        statusBannerEl.className = 'status-banner info'
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            '<span>浏览器预览模式（未连接 WPS 客户端）</span></div>' +
            '<div class="banner-actions">' +
            '<button class="banner-btn active" type="button" data-mock="enable">启用演示工作簿</button>' +
            '</div>'
        statusBannerEl.hidden = false
        return
    }
    if (!info || !info.open) {
        statusBannerEl.className = 'status-banner warn'
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            '<span>当前未打开表格文档，请先在 WPS 中新建或打开工作簿。</span></div>'
        statusBannerEl.hidden = false
        return
    }
    if (info.readOnly || info.sheetProtected) {
        statusBannerEl.className = 'status-banner warn'
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            `<span>${info.readOnly ? '当前工作簿为只读状态' : '当前工作表受保护'}，仅支持读取与分析，无法写入修改。</span></div>`
        statusBannerEl.hidden = false
        return
    }
    statusBannerEl.hidden = true
    statusBannerEl.innerHTML = ''
}

/** 刷新顶栏的文档信息。 */
function refreshDocInfo() {
    let info = { open: false }
    try {
        info = sheetApi.workbookInfo()
        if (info.open) {
            const roTag = info.readOnly ? '（只读）' : (info.sheetProtected ? '（受保护）' : '')
            docNameEl.textContent = (info.name || '未命名') + roTag
            docDotEl.className = (info.readOnly || info.sheetProtected) ? 'dot warn' : 'dot ok'
            docDotEl.title = `${info.sheetCount} 个工作表：${info.sheets.join(', ')}${roTag}`
        } else {
            docNameEl.textContent = '未打开文档'
            docDotEl.className = 'dot off'
        }
    } catch {
        docNameEl.textContent = '未打开文档'
        docDotEl.className = 'dot off'
    }
    updateStatusBanner(info)
    const docKey = info?.open ? (info.name || '未命名') : ''
    if (docKey !== lastDocBadgeKey) {
        lastDocBadgeKey = docKey
        archiveCtrl?.refreshBadge()
    }
}

/* ---------------- 初始化 ---------------- */

async function init() {
    /*
     * 浏览器 UI 预览支持：URL 带 ?mock=1 且不在 WPS 内时，自动注入轻量 Mock 工作簿，
     * 方便在 macOS/Linux (arm64) 笔记本上直接验收文档栏、选区跟随与只读态。
     */
    try {
        if (!window.Application && typeof location !== 'undefined' &&
            new URLSearchParams(location.search).get('mock') === '1') {
            installMockApplication()
        }
    } catch { /* ignore */ }

    /*
     * 能走到这里 = 面板页面已经真正跑起来了（多半是 ribbon.js 自动打开的）。
     * 立刻清掉熔断标记：标记由自动打开流程在 CreateTaskPane 之前打上，
     * 若下次启动时它还在，说明上次自动打开没走完（WPS 卡死/崩溃），
     * 那一次就不会再自动弹。
     */
    try { window.Application?.PluginStorage?.setItem('agent_auto_pending', '0') } catch { /* ignore */ }

    // 装配弹窗控制器并绑定事件
    settingsCtrl = createSettingsModal({
        $,
        getConfig: () => config,
        applyConfig,
        chatEl,
        renderWelcome,
        toast,
        reportError
    })
    sessionCtrl = createSessionModal({
        $,
        getCurrentSession: () => currentSession,
        getSessionIndex: () => sessionIndex,
        applySessionIndex,
        applySession,
        flushSave,
        newSession,
        currentDocName,
        isStreaming: () => streaming,
        updateSessionMeta
    })
    archiveCtrl = createArchiveModal({
        $,
        sheetApi,
        currentDocName,
        isStreaming: () => streaming,
        refreshDocInfo,
        toast,
        reportError
    })

    // 先从服务端取持久化配置（重开 WPS 也不用重填），失败回落本地缓存
    try {
        config = await loadConfigFromService()
    } catch { /* 用本地缓存 */ }
    applyTheme(config.theme)
    mode = config.mode === 'chat' ? 'chat' : 'agent'

    agent = new SheetAgent({
        sheetApi,
        config: {
            ...config.llm,
            maxRounds: config.maxRounds,
            confirmDestructive: !!config.confirmDestructive
        },
        mode,
        maxRounds: config.maxRounds,
        limit: config.contextLimit,
        onEvent: onAgentEvent,
        onConfirmAction: requestActionConfirm,
        onBeforeWrite: async ({ prompt, args }) => {
            const brief = String(prompt || '').replace(/\s+/g, ' ').trim().slice(0, 26)
            let targetRange = null
            if (args && typeof args === 'object') {
                const rawAddr = args.address || args.to || args.from || ''
                if (typeof rawAddr === 'string' && rawAddr.trim()) {
                    targetRange = rawAddr.trim()
                }
            }
            const snap = sheetApi.captureWorkbookCheckpoint({
                label: brief ? `AI 修改前：${brief}` : 'AI 修改前自动存档',
                source: 'auto',
                prompt,
                sessionId: currentSession?.id || '',
                targetRange
            })
            const saved = await saveCheckpoint(snap)
            turnCheckpointId = saved?.checkpoint?.id || snap.id
            archiveCtrl?.refreshBadge()
        }
    })

    // 桥接：让外部 API 能操作当前表格
    bridge = createBridge()
    bridgeKey = `${config.api.url || ''}|${config.api.token || ''}`

    // 先把常驻部分（系统提示 + 工具定义）记进预算账本。
    // 否则面板一打开显示 0.0K，看起来像上下文是空的 —— 其实已经占了约 2.5K。
    applyMode(mode, { persist: false, silent: true })

    refreshDocInfo()
    updateUsage(agent.usage())
    updateModelTag()

    // 事件绑定
    sendBtn.addEventListener('click', () => send())
    sessionCtrl.bind()
    settingsCtrl.bind()
    archiveCtrl.bind()
    archiveCtrl.refreshBadge()

    const switchMode = (next) => {
        if (streaming) {
            nudge('正在执行，请等任务结束或点「停止」后再切换模式')
            return
        }
        applyMode(next, { persist: true })
    }
    btnModeAgent?.addEventListener('click', () => switchMode('agent'))
    btnModeChat?.addEventListener('click', () => switchMode('chat'))

    // 快捷切模型浮层与上下文压缩浮层、高危操作二次确认弹窗事件
    ctxEl?.addEventListener('click', (e) => {
        e.stopPropagation()
        if (!ctxMenuEl) return
        closeModelMenu()
        if (ctxMenuEl.hidden) {
            renderCtxMenu()
            ctxMenuEl.hidden = false
        } else {
            closeCtxMenu()
        }
    })
    ctxMenuEl?.addEventListener('click', (e) => e.stopPropagation())
    btnCompactCtx?.addEventListener('click', () => runManualCompact(true))
    btnCompactRule?.addEventListener('click', () => runManualCompact(false))

    modelTagEl?.addEventListener('click', (e) => {
        e.stopPropagation()
        closeCtxMenu()
        if (!modelMenuEl) return
        if (modelMenuEl.hidden) {
            renderModelMenu()
            modelMenuEl.hidden = false
            quickModelInput?.focus()
        } else {
            closeModelMenu()
        }
    })
    btnQuickModelApply?.addEventListener('click', () => {
        const m = String(quickModelInput?.value || '').trim()
        if (m) applyQuickModel({ model: m })
    })
    quickModelInput?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault()
            const m = String(quickModelInput.value || '').trim()
            if (m) applyQuickModel({ model: m })
        }
    })
    modelMenuEl?.addEventListener('click', (e) => {
        e.stopPropagation()
        const target = e.target instanceof Element ? e.target : null
        const recentBtn = target?.closest('[data-quick-model]')
        if (recentBtn) {
            const m = recentBtn.getAttribute('data-quick-model') || ''
            if (m) applyQuickModel({ model: m })
            return
        }
        const presetBtn = target?.closest('[data-quick-preset]')
        if (presetBtn) {
            const pid = presetBtn.getAttribute('data-quick-preset') || ''
            const preset = PRESETS.find((p) => p.id === pid)
            if (preset && preset.baseUrl) {
                applyQuickModel({ baseUrl: preset.baseUrl, model: preset.model })
            }
        }
    })
    btnModelOpenSettings?.addEventListener('click', () => {
        closeModelMenu()
        openSettings()
    })
    document.addEventListener('click', () => {
        closeModelMenu()
        closeCtxMenu()
    })
    document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
            closeModelMenu()
            closeCtxMenu()
            if (pendingConfirmResolve) pendingConfirmResolve(false)
        }
    })
    btnConfirmDeny?.addEventListener('click', () => {
        if (pendingConfirmResolve) pendingConfirmResolve(false)
    })
    btnConfirmAllow?.addEventListener('click', () => {
        if (pendingConfirmResolve) pendingConfirmResolve(true)
    })

    // 关面板 / 切到后台时立刻落盘，别等防抖计时器（它可能永远不触发）
    window.addEventListener('beforeunload', () => { flushSave().catch(() => {}) })
    document.addEventListener('visibilitychange', () => {
        if (document.hidden) flushSave().catch(() => {})
    })

    if (statusBannerEl) {
        statusBannerEl.addEventListener('click', (e) => {
            const btn = e.target instanceof Element ? e.target.closest('[data-mock]') : null
            if (!btn) return
            const act = btn.dataset.mock
            if (act === 'enable') {
                installMockApplication()
                try {
                    window.Application?.ApiEvent?.AddApiEventListener?.('NewWorkbook', refreshDocInfo)
                    window.Application?.ApiEvent?.AddApiEventListener?.('WorkbookOpen', refreshDocInfo)
                } catch { /* ignore */ }
                bridge = createBridge()
                refreshDocInfo()
                watchSelection()
                toast('已启用演示工作簿（2026春季销售汇总.xlsx）')
                return
            }
            const mock = window.__wpsMock
            if (!mock) return
            if (act === 'readonly') {
                mock.setReadOnly(!mock.readOnly)
                refreshDocInfo()
            } else if (act === 'open') {
                mock.setOpen(!mock.open)
                refreshDocInfo()
                refreshSelection()
            } else if (act === 'sel') {
                const cycle = ['A1:F6', 'D2:D6', 'B1:C4']
                const next = cycle[(cycle.indexOf(mock.selection) + 1) % cycle.length]
                mock.setSelection(next)
                refreshSelection()
            }
        })
    }

    // 中止：打断正在进行的模型请求与工具循环
    stopBtn.addEventListener('click', () => {
        if (pendingConfirmResolve) pendingConfirmResolve(false)
        if (!abortCtrl) return
        abortCtrl.abort()
        stopBtn.disabled = true
        setTimeout(() => { stopBtn.disabled = false }, 600)
    })

    inputEl.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault()
            send()
        }
    })

    // 输入框随内容长高：窄面板里三行以上的长任务描述很常见，
    // 固定两行会让人一边打字一边滚。
    inputEl.addEventListener('input', autoGrow)

    /*
     * 对话区的事件代理：复制按钮、代码块复制、欢迎页的快捷入口。
     * 用代理而不是给每个按钮单独绑 —— 历史会话一次能恢复几十条消息。
     */
    chatEl.addEventListener('click', async (e) => {
        const target = e.target instanceof Element ? e.target : null
        if (!target) return

        const copyMsg = target.closest('[data-act="copy"]')
        if (copyMsg) {
            const bubble = copyMsg.closest('.msg')?.querySelector('.bubble')
            copyText(bubble ? bubble.innerText : '')
            return
        }

        const setup = target.closest('[data-act="settings"]')
        if (setup) {
            openSettings()
            return
        }

        /*
         * 「接着做」：把断点摘要作为一句话发出去。
         *
         * 不自动续跑。面板可能已经关了几个小时，表格也可能被手改过 ——
         * 自动接着跑等于拿一份过期计划去改现在的表。
         * 这里只把「做到哪、最后一步是什么」交给模型，让它先读再动手。
         */
        const resume = target.closest('[data-act="resume"]')
        if (resume) {
            if (streaming) {
                nudge('正在执行，先等它结束或点「停止」')
                return
            }
            const run = currentSession && currentSession.run
            if (!run || !Array.isArray(run.steps) || !run.steps.length) {
                appendMsg('assistant', '<span style="color:#8a919f">这条会话没有留下执行记录，无法接着做。</span>')
                return
            }
            resume.closest('.msg.recovery')?.remove()
            send(resumeBrief(run))
            return
        }

        const copyCode = target.closest('.code-copy')
        if (copyCode) {
            const pre = copyCode.closest('.code-block')?.querySelector('pre')
            copyText(pre ? pre.textContent : '')
            return
        }

        const retryBtn = target.closest('[data-act="retry"]')
        if (retryBtn) {
            const retryText = retryBtn.getAttribute('data-retry') || ''
            if (retryText) send(retryText)
            return
        }

        const undoCpBtn = target.closest('[data-act="undo-cp"]')
        if (undoCpBtn) {
            const cpId = undoCpBtn.getAttribute('data-cp') || ''
            if (!cpId || !archiveCtrl) return
            undoCpBtn.disabled = true
            try {
                await archiveCtrl.restoreById(cpId)
                undoCpBtn.textContent = '已回退'
            } catch {
                undoCpBtn.disabled = false
            }
            return
        }

        const openArchiveBtn = target.closest('[data-act="open-archive"]')
        if (openArchiveBtn) {
            archiveCtrl?.openArchive()
            return
        }

        const undoBtn = target.closest('[data-act="undo"]')
        if (undoBtn) {
            const bk = undoBtn.getAttribute('data-backup') || ''
            if (!bk) return
            undoBtn.disabled = true
            try {
                sheetApi.restoreBackup({ backup: bk })
                undoBtn.textContent = '已撤销'
                refreshDocInfo()
                toast(`已从备份「${bk}」恢复表格`)
            } catch (err) {
                undoBtn.disabled = false
                toast(`撤销失败：${err?.message || err}`)
            }
            return
        }

        const quick = target.closest('[data-prompt]')
        if (quick) {
            send(quick.getAttribute('data-prompt') || '')
        }
    })

    jumpBtn?.addEventListener('click', () => {
        stickBottom = true
        autoScroll(true)
        jumpBtn.hidden = true
    })
    autoGrow()

    // 文档切换时刷新信息
    try {
        window.Application?.ApiEvent?.AddApiEventListener?.('NewWorkbook', refreshDocInfo)
        window.Application?.ApiEvent?.AddApiEventListener?.('WorkbookOpen', refreshDocInfo)
    } catch { /* ignore */ }

    // 选区跟随：选中单元格就把地址挂到输入框上方
    btnSelClear.addEventListener('click', () => {
        selMuted = selShown?.address || ''
        selChip.hidden = true
        inputEl.focus()
    })
    watchSelection()

    // 会话：从服务端恢复上次打开的对话（含模型上下文），没有就开新的。
    // 不 await —— 它内部先同步画好一个空会话，网络慢不该让面板看起来卡住。
    initSessions().catch(() => { /* 内部已兜底 */ })

    setInterval(refreshDocInfo, 3000)
    watchSourceChanges()
    inputEl.focus()
}

/* ------------------------------------------------------------------ *
 * 开发期自动重载
 *
 * 本地服务托管的是工程里的 src/，改完代码本该「刷新即生效」。但面板不会
 * 自己刷新自己，于是经常出现「明明改好了、现象还在」——上一轮真机调试就
 * 因此白折腾了两回（bridge.js 加了新操作，面板却一直报「未支持的操作」）。
 *
 * 这里每 5 秒问一次服务端「源码变了没」，变了且当前空闲就 reload。
 * ------------------------------------------------------------------ */

let srcStamp = ''

async function watchSourceChanges() {
    const url = `${location.origin}/api/version`
    /*
     * 注意返回结构：服务端统一包了一层 { ok, result } ——
     * 早期这里直接读 `.version`，永远是 undefined，于是 srcStamp 恒为空、
     * 下面的比较永远不成立，热重载从来没生效过（面板一直跑旧代码，
     * 排查时表现为「改了代码却没变化」，非常耽误事）。
     */
    const pickVersion = (d) => (d && (d.version || (d.result && d.result.version))) || ''

    try {
        const r = await fetch(url, { cache: 'no-store' })
        srcStamp = pickVersion(await r.json())
        if (!srcStamp) console.warn('[dev] 没能读到源码指纹，热重载不可用')
    } catch {
        return
    }

    setInterval(async () => {
        if (abortCtrl) return   // 正在对话/请求，别把用户打断
        // 有对话也可以刷：记录存在 sessionStorage 里，重启后自动还原
        try {
            const r = await fetch(url, { cache: 'no-store' })
            const next = pickVersion(await r.json())
            if (next && srcStamp && next !== srcStamp) {
                console.log('[dev] 检测到源码变更，重新载入面板')
                location.reload()
            }
        } catch { /* 服务正在重启，下一轮再说 */ }
    }, 5000)
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init)
} else {
    init()
}
