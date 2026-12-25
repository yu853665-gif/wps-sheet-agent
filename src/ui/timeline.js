/**
 * timeline.js —— 流式正文、思考过程、过程折叠容器与工具卡片状态机
 *
 * 将原本散落在 taskpane.js 的十余个全局状态变量与原子收尾顺序收口到单一状态机中，
 * 确保「思考 → 叙述 → 工具过程 → 终轮回复」无论在实时流式输出、用户中断，
 * 还是会话落盘重渲染后都能保持严格一致的顺序与完整性。
 */
import { mdRender, sanitizeSavedHtml } from './md.js'
import { traceMetaText, traceSealedOpen, traceTitle, traceDotClass } from './trace.js'
import { esc, fmtMs } from './metrics-ui.js'

const MD_LIVE_MAX = 6000
const THINK_LIVE_CHARS = 8000
const THINK_DOM_LIMIT = 60000
const THINK_KEEP_CHARS = 60000
const THINK_FLUSH_MS = 100

export function createTimeline(ctx) {
    const {
        chatEl,
        toolLogEl,
        getSession,
        appendMsg,
        addMsgOps,
        recordMessage,
        syncSaved,
        touchSession,
        restoreHtml,
        attachMetricsBar,
        attachFactCard,
        autoScroll,
        scheduleScroll,
        bindFollow,
        scrollFollow,
        reportToolTiming,
        getLastTurnBubble,
        setLastTurnBubble
    } = ctx

    /* ---------------- 内部状态 ---------------- */
    const toolLines = new Map()
    const procCards = new Map()
    let runningTool = null
    let procCard = null

    let streamBubble = null
    let streamNode = null
    let streamText = ''
    let streamMode = 'md'
    let streamPaintAt = 0
    let streamPaintTimer = null
    let streamSavedAt = 0
    let textRendered = false

    let thinkBlock = null
    let thinkTimer = null
    let thinkStart = 0
    let thinkMeta = { round: 0, phase: 'plan' }
    let thinkBodyNode = null
    let thinkBodyEl = null
    let thinkChars = 0
    let thinkBuf = ''
    let thinkRaf = 0
    let thinkFlushTimer = 0
    let thinkFull = ''

    let traceGroup = null
    let traceTimer = 0

    /* ---------------- 工具计时日志 ---------------- */

    function beginTool(name, _args, id) {
        const entry = { name, t0: Date.now(), timer: 0 }
        if (id) toolLines.set(id, entry)
        runningTool = entry
        return entry
    }

    function endTool(name, _args, result, id) {
        const r = result || {}
        const entry = (id && toolLines.get(id)) || null
        const dur = entry ? Date.now() - entry.t0 : null
        if (dur !== null && typeof reportToolTiming === 'function') {
            reportToolTiming(name, dur, !r.error)
        }
        if (entry && entry.timer) clearInterval(entry.timer)
        if (id) toolLines.delete(id)
        if (runningTool === entry) runningTool = null
        return null
    }

    function addNotice(text) {
        if (!toolLogEl) return
        if (!toolLogEl.classList.contains('show')) toolLogEl.classList.add('show')
        const note = document.createElement('div')
        note.className = 'tool-line notice'
        note.textContent = String(text || '')
        toolLogEl.appendChild(note)
        toolLogEl.scrollTop = toolLogEl.scrollHeight
    }

    /* ---------------- 过程容器（TraceGroup） ---------------- */

    function makeTraceGroup(open) {
        const wrap = document.createElement('div')
        wrap.className = 'trace-group'
        wrap.innerHTML =
            `<details${open ? ' open' : ''}>` +
            '<summary>' +
            '<span class="tg-dot"></span>' +
            '<span class="tg-title">执行中…</span>' +
            '<span class="tg-meta"></span>' +
            '</summary>' +
            '<div class="tg-body"></div>' +
            '</details>'
        const body = wrap.querySelector('.tg-body')
        bindFollow(body)
        return {
            wrap,
            body,
            title: wrap.querySelector('.tg-title'),
            meta: wrap.querySelector('.tg-meta'),
            dot: wrap.querySelector('.tg-dot'),
            steps: 0,
            fails: 0,
            thinks: 0,
            t0: Date.now()
        }
    }

    function refreshTraceSummary(live) {
        const g = traceGroup
        if (!g || !g.wrap.isConnected) return
        const state = {
            steps: g.steps,
            thinks: g.thinks,
            fails: g.fails,
            seconds: (Date.now() - g.t0) / 1000,
            live: !!live,
            compact: !!live,
            lastTool: g.lastTool || ''
        }
        g.meta.textContent = traceMetaText(state)
        g.title.textContent = traceTitle(state)
        g.dot.className = traceDotClass(state)
    }

    function ensureTraceGroup() {
        if (traceGroup && traceGroup.wrap.isConnected) return traceGroup
        const g = makeTraceGroup(true)
        g.wrap.dataset.live = '1'
        chatEl.appendChild(g.wrap)
        traceGroup = g
        autoScroll()
        clearInterval(traceTimer)
        traceTimer = setInterval(() => {
            const cur = traceGroup
            if (!cur || !cur.wrap.isConnected) {
                clearInterval(traceTimer)
                traceTimer = 0
                return
            }
            refreshTraceSummary(true)
        }, 1000)
        return g
    }

    function sealTraceGroup() {
        const g = traceGroup
        if (!g || !g.wrap.isConnected) return
        clearInterval(traceTimer)
        traceTimer = 0
        refreshTraceSummary(false)
        const d = g.wrap.querySelector('details')
        if (d) d.open = traceSealedOpen(g.fails)
        for (const sp of g.wrap.querySelectorAll('summary .spin')) sp.remove()
    }

    function summarizeTraceGroup(wrap) {
        const steps = wrap.querySelectorAll('.msg.process').length
        const thinks = wrap.querySelectorAll('.msg.think').length
        const fails = wrap.querySelectorAll('.msg.process summary .err').length
        const title = wrap.querySelector('.tg-title')
        const meta = wrap.querySelector('.tg-meta')
        const dot = wrap.querySelector('.tg-dot')
        if (title) title.textContent = traceTitle({ fails })
        if (dot) dot.className = traceDotClass({ fails })
        if (meta && !meta.textContent) {
            const bits = []
            if (steps) bits.push(`${steps} 步`)
            if (thinks) bits.push(`思考 ${thinks} 轮`)
            if (fails) bits.push(`${fails} 处失败`)
            meta.textContent = bits.join(' · ')
        }
    }

    function collapseTraces(onlyLive) {
        const groups = chatEl.querySelectorAll(
            onlyLive ? '.trace-group[data-live="1"]' : '.trace-group'
        )
        for (const wrap of groups) {
            const d = wrap.querySelector('details')
            if (!d) continue
            summarizeTraceGroup(wrap)
            d.open = traceSealedOpen(wrap.querySelectorAll('.msg.process summary .err').length)
            for (const sp of wrap.querySelectorAll('summary .spin')) sp.remove()
            if (onlyLive) {
                delete wrap.dataset.live
                for (const host of wrap.querySelectorAll('.msg[data-live="1"]')) delete host.dataset.live
            }
        }
        const loose = chatEl.querySelectorAll(
            onlyLive ? '.msg.process[data-live="1"] details, .msg.think[data-live="1"] details'
                     : '.msg.process details, .msg.think details'
        )
        for (const d of loose) {
            if (!d.closest('.trace-group')) {
                if (d.open) d.open = false
                const sp = d.querySelector('summary .spin')
                if (sp) sp.remove()
            }
        }
    }

    /* ---------------- 流式正文与中间叙述 ---------------- */

    function discardStreamBubble(bubble) {
        if (!bubble) return
        const entry = bubble._entry
        const currentSession = getSession()
        if (entry && currentSession && Array.isArray(currentSession.messages)) {
            const idx = currentSession.messages.indexOf(entry)
            if (idx >= 0) {
                currentSession.messages.splice(idx, 1)
                touchSession()
            }
        }
        if (getLastTurnBubble() === bubble) setLastTurnBubble(null)
        const wrap = bubble.parentElement
        if (wrap && wrap.classList.contains('msg')) wrap.remove()
        else bubble.remove()
    }

    function openStreamBubble() {
        if (thinkBlock) endThinking()
        if (traceGroup) {
            sealTraceGroup()
            traceGroup = null
        }
        streamBubble = appendMsg('assistant', '')
        const ops = streamBubble.parentElement && streamBubble.parentElement.querySelector('.msg-ops')
        if (ops) ops.remove()
        streamNode = document.createTextNode('')
        streamBubble.appendChild(streamNode)
        streamText = ''
        streamMode = 'md'
        streamSavedAt = 0
        streamPaintAt = 0
        textRendered = true
    }

    function paintStream() {
        if (!streamBubble || streamMode === 'text') return
        streamPaintAt = Date.now()
        streamBubble.innerHTML = mdRender(streamText) + '<span class="stream-dot"></span>'
        scheduleScroll()
    }

    function scheduleStreamPaint() {
        if (streamPaintTimer) return
        // 按正文长度自适应节流：长回复减少 mdRender + innerHTML 全量重排频率，收尾时再一次精排
        const len = streamText.length
        const interval = len > 4000 ? 850 : (len > 1500 ? 520 : 240)
        const wait = Math.max(0, interval - (Date.now() - streamPaintAt))
        streamPaintTimer = setTimeout(() => {
            streamPaintTimer = null
            paintStream()
        }, wait)
    }

    function appendStreamText(delta) {
        if (!streamBubble || !streamBubble.isConnected) {
            if (!String(delta || '').trim()) return
            openStreamBubble()
        }
        streamText += delta

        if (streamMode === 'text') {
            if (streamNode) streamNode.appendData(delta)
            scheduleScroll()
        } else if (streamText.length > MD_LIVE_MAX) {
            streamMode = 'text'
            streamBubble.textContent = streamText
            streamNode = streamBubble.firstChild || document.createTextNode('')
            if (!streamNode.parentNode) streamBubble.appendChild(streamNode)
            scheduleScroll()
        } else {
            scheduleStreamPaint()
        }

        // 中途存档降低频率（1.5s），避免流式期间反复 esc 全文 + 触发主线程写盘
        if (streamText.length <= 20000 && Date.now() - streamSavedAt > 1500) {
            streamSavedAt = Date.now()
            syncSaved(streamBubble, esc(streamText))
        }
    }

    function settleStream() {
        if (streamPaintTimer) { clearTimeout(streamPaintTimer); streamPaintTimer = null }
        if (streamBubble && streamBubble.isConnected) {
            if (!streamText.trim()) {
                discardStreamBubble(streamBubble)
            } else {
                streamBubble.innerHTML = mdRender(streamText)
                addMsgOps(streamBubble)
                setLastTurnBubble(streamBubble)
                syncSaved(streamBubble, streamBubble.innerHTML)
            }
        }
        streamBubble = null
        streamNode = null
        streamText = ''
        streamMode = 'md'
        streamPaintAt = 0
    }

    function abortStream() {
        if (streamPaintTimer) { clearTimeout(streamPaintTimer); streamPaintTimer = null }
        if (streamBubble) discardStreamBubble(streamBubble)
        streamBubble = null
        streamNode = null
        streamText = ''
        streamMode = 'md'
        streamPaintAt = 0
    }

    /* ---------------- 思考过程 ---------------- */

    function ensureThinkBlock(round, phase) {
        if (thinkBlock && thinkBlock.isConnected) return thinkBlock
        const wrap = document.createElement('div')
        wrap.className = 'msg think'
        wrap.dataset.live = '1'
        wrap.innerHTML =
            '<details open><summary><span class="spin"></span>' +
            '<span class="think-live">正在思考…</span></summary>' +
            '<div class="think-body"></div></details>'
        const group = ensureTraceGroup()
        group.thinks += 1
        group.lastTool = null
        group.body.appendChild(wrap)
        scrollFollow(group.body)
        autoScroll()
        thinkBlock = wrap
        thinkMeta = { round: round ?? 0, phase: phase || 'act' }

        const body = wrap.querySelector('.think-body')
        thinkBodyEl = body
        bindFollow(body)
        thinkBodyNode = document.createTextNode('')
        if (body) body.appendChild(thinkBodyNode)
        thinkChars = 0
        thinkFull = ''
        thinkBuf = ''

        thinkStart = Date.now()
        clearInterval(thinkTimer)
        const sumEl = wrap.querySelector('summary')
        const liveEl = sumEl ? sumEl.querySelector('.think-live') : null
        thinkTimer = setInterval(() => {
            if (!wrap.isConnected) { clearInterval(thinkTimer); thinkTimer = null; return }
            if (!liveEl) return
            const ms = Date.now() - thinkStart
            const sec = (ms / 1000).toFixed(0)
            liveEl.textContent = `正在思考… ${sec}s` +
                (thinkChars > 0 ? ` · ${thinkChars} 字` : '') +
                (ms > 20000 ? '（模型响应较慢，仍在等待）' : '')
        }, 1000)

        return wrap
    }

    function appendThinking(delta) {
        const wrap = ensureThinkBlock(thinkMeta.round, thinkMeta.phase)
        if (!wrap || !thinkBodyNode) return
        thinkChars += delta.length
        if (thinkFull.length < THINK_KEEP_CHARS) {
            const room = THINK_KEEP_CHARS - thinkFull.length
            thinkFull += delta.length > room ? delta.slice(0, room) : delta
        }
        thinkBuf += delta
        if (thinkFlushTimer || thinkRaf) return
        // 节流到 ~10fps 后合并进单帧 rAF，避免 60fps 反复触发 scrollHeight 同步重排
        thinkFlushTimer = setTimeout(() => {
            thinkFlushTimer = 0
            thinkRaf = requestAnimationFrame(() => {
                thinkRaf = 0
                if (!thinkBuf || !thinkBodyNode) return
                thinkBodyNode.appendData(thinkBuf)
                thinkBuf = ''
                const over = thinkBodyNode.length - THINK_LIVE_CHARS
                if (over > 0) thinkBodyNode.deleteData(0, over)
                scrollFollow(thinkBodyEl)
                if (traceGroup && traceGroup.body) scrollFollow(traceGroup.body)
                scheduleScroll()
            })
        }, THINK_FLUSH_MS)
    }

    function fillThinkBody(details) {
        if (!details || details._fullText === undefined) return
        const body = details.querySelector('.think-body')
        if (!body || body.dataset.filled === '1') return
        const txt = String(details._fullText || '')
        const shown = txt.length > THINK_DOM_LIMIT ? txt.slice(0, THINK_DOM_LIMIT) : txt
        const tail = txt.length > shown.length
            ? `\n…（共 ${txt.length} 字，这里显示前 ${THINK_DOM_LIMIT} 字）`
            : ''
        body.textContent = ''
        body.appendChild(document.createTextNode(shown + tail))
        body.dataset.filled = '1'
    }

    function bindThinkLazy(details) {
        if (!details || details._toggleBound) return
        details._toggleBound = true
        details.addEventListener('toggle', () => {
            if (details.open) fillThinkBody(details)
        })
    }

    function endThinking() {
        clearInterval(thinkTimer)
        thinkTimer = null
        if (thinkFlushTimer) { clearTimeout(thinkFlushTimer); thinkFlushTimer = 0 }
        if (thinkRaf) { cancelAnimationFrame(thinkRaf); thinkRaf = 0 }
        if (thinkBuf) {
            if (thinkBodyNode) thinkBodyNode.appendData(thinkBuf)
            const over = thinkBodyNode ? thinkBodyNode.length - THINK_LIVE_CHARS : 0
            if (thinkBodyNode && over > 0) thinkBodyNode.deleteData(0, over)
            thinkBuf = ''
        }
        const wrap = thinkBlock
        thinkBlock = null
        thinkBodyNode = null
        thinkBodyEl = null
        if (!wrap || !wrap.isConnected) return

        const details = wrap.querySelector('details')
        const summary = wrap.querySelector('summary')
        const body = wrap.querySelector('.think-body')
        const text = String(thinkFull || '').trim()
        const full = thinkFull

        if (!text && !thinkChars) {
            const host = wrap.parentElement && wrap.parentElement.closest('.trace-group')
            if (traceGroup && traceGroup.wrap === host && traceGroup.thinks > 0) {
                traceGroup.thinks -= 1
            }
            wrap.remove()
            const groupEmpty = host && !host.querySelector('.msg')
            if (groupEmpty) {
                if (traceGroup && traceGroup.wrap === host) {
                    clearInterval(traceTimer)
                    traceTimer = 0
                    traceGroup = null
                }
                host.remove()
            }
            return
        }
        const spin = summary?.querySelector('.spin')
        if (spin) spin.remove()
        const tag = thinkMeta.phase === 'plan' ? '计划' : `第 ${thinkMeta.round} 轮`
        if (summary) summary.textContent = `思考 · ${tag} · ${thinkChars} 字（点开查看）`

        if (details) {
            details._fullText = full
            bindThinkLazy(details)
            details.open = false
        }
        if (body) {
            body.textContent = ''
            body.dataset.filled = '0'
        }

        if (getSession()) {
            const brief = text.length > 2000 ? `${text.slice(0, 2000)}\n…（共 ${thinkChars} 字，已省略）` : text
            recordMessage('think',
                `<details><summary>思考 · ${tag} · ${thinkChars} 字</summary>` +
                `<div class="think-body">${esc(brief)}</div></details>`)
        }
    }

    /* ---------------- 过程工具卡片 ---------------- */

    function procDetails(name, args) {
        const a = args || {}
        const rows = []
        if (a.address) rows.push(['地址', String(a.address)])
        if (a.formula) rows.push(['公式', String(a.formula)])
        if (a.template) rows.push(['模板', String(a.template)])
        if (a.value !== undefined) {
            const v = typeof a.value === 'string' ? a.value : JSON.stringify(a.value)
            rows.push(['值', String(v).slice(0, 200)])
        }
        if (a.column || a.keys) rows.push(['排序列', String(a.column || JSON.stringify(a.keys))])
        if (name === 'batch' && Array.isArray(a.operations)) {
            rows.push(['步骤', `${a.operations.length} 步`])
        }
        if (a.what) rows.push(['查找', String(a.what)])
        return rows
    }

    function procSummary(_name, args) {
        const a = args || {}
        const bits = []
        if (a.address) bits.push(String(a.address))
        if (a.formula) bits.push(String(a.formula))
        else if (a.template) bits.push(String(a.template))
        return bits.join('  ')
    }

    function beginProcess(name, args, _round, id) {
        // 进入工具阶段后重置 textRendered：避免第 1 轮先流式说了过渡话、后面触发熔断/轮次上限时终轮 res.reply 被吞掉
        textRendered = false
        const wrap = document.createElement('div')
        wrap.className = 'msg process'
        wrap.dataset.live = '1'
        const rows = procDetails(name, args)
        const body = rows.length
            ? `<div class="proc-body">${rows.map(([k, v]) =>
                `<div class="proc-row"><span class="k">${esc(k)}</span><code>${esc(v)}</code></div>`).join('')}</div>`
            : '<div class="proc-body"><div class="proc-row"><span class="k">参数</span><code>' +
              esc(JSON.stringify(args || {}).slice(0, 300)) + '</code></div></div>'
        wrap.innerHTML =
            `<details><summary><span class="run"><span class="spin"></span></span>` +
            `<span class="tname">${esc(name)}</span>` +
            `<span class="tsum">${esc(procSummary(name, args))}</span></summary>${body}</details>`
        const group = ensureTraceGroup()
        group.steps += 1
        group.lastTool = name
        group.body.appendChild(wrap)
        refreshTraceSummary(true)
        scrollFollow(group.body)
        autoScroll()
        const card = { wrap, name }
        if (id) procCards.set(id, card)
        procCard = card
        return card
    }

    function endProcess(name, args, result, durMs, id) {
        const card = (id && procCards.get(id)) || null
        if (id) procCards.delete(id)
        if (procCard === card) procCard = null
        if (!card) return
        const r = result || {}
        const ok = !r.error
        const sum = card.wrap.querySelector('summary')
        if (sum) {
            sum.innerHTML =
                `<span class="${ok ? 'ok' : 'err'}">${ok ? '✓' : '✗'}</span>` +
                `<span class="tname">${esc(name)}</span>` +
                `<span class="tsum">${esc(procSummary(name, args))}</span>` +
                `<span class="el">${durMs === null || durMs === undefined ? '' : fmtMs(durMs)}</span>`
        }
        const body = card.wrap.querySelector('.proc-body')
        if (body) {
            let note = ''
            if (r.error) {
                note = `<div class="proc-row"><span class="k err">错误</span><code>${esc(String(r.error).slice(0, 400))}</code></div>`
                if (r.retryable === false) {
                    note += '<div class="proc-row"><span class="k">处理</span><code>此错误不可重试：相同参数再调一次结果一样，需先修正参数</code></div>'
                }
                if (r.hint) {
                    note += `<div class="proc-row"><span class="k">建议</span><code>${esc(String(r.hint).slice(0, 400))}</code></div>`
                }
            } else {
                const bits = []
                for (const k of ['sheet', 'address', 'book', 'affected', 'written', 'filled', 'rows', 'cols', 'formulasFrozen', 'verified', 'tiedRows', 'cells']) {
                    if (r[k] !== undefined) bits.push(`${k}=${typeof r[k] === 'object' ? JSON.stringify(r[k]) : r[k]}`)
                }
                if (r.warning) bits.push(String(r.warning).slice(0, 160))
                if (r.bookWarning) bits.push(String(r.bookWarning).slice(0, 160))
                if (r.ambiguousSheet && r.ambiguousSheet.note) bits.push(String(r.ambiguousSheet.note).slice(0, 160))
                if (r.empty && r.emptyNote) bits.push(String(r.emptyNote).slice(0, 120))
                if (r.note) bits.push(String(r.note).slice(0, 160))
                if (bits.length) {
                    note = `<div class="proc-row"><span class="k">结果</span><code>${esc(bits.join('  '))}</code></div>`
                }
            }
            if (note) body.insertAdjacentHTML('beforeend', note)
            if (!ok) {
                const d = card.wrap.querySelector('details')
                if (d) d.open = true
                if (traceGroup && traceGroup.wrap.contains(card.wrap)) traceGroup.fails += 1
            }
        }
        if (traceGroup) {
            refreshTraceSummary(true)
            scrollFollow(traceGroup.body)
        }
        autoScroll()

        if (getSession()) recordMessage('process', card.wrap.outerHTML)
    }

    /* ---------------- 生命周期 & 历史重建 ---------------- */

    function resetTurn() {
        if (streamPaintTimer) { clearTimeout(streamPaintTimer); streamPaintTimer = null }
        clearInterval(thinkTimer)
        thinkTimer = null
        if (thinkFlushTimer) { clearTimeout(thinkFlushTimer); thinkFlushTimer = 0 }
        if (thinkRaf) { cancelAnimationFrame(thinkRaf); thinkRaf = 0 }
        clearInterval(traceTimer)
        traceTimer = 0
        streamBubble = null
        streamNode = null
        streamText = ''
        streamMode = 'md'
        streamPaintAt = 0
        streamSavedAt = 0
        thinkBlock = null
        thinkBodyNode = null
        thinkBodyEl = null
        thinkChars = 0
        thinkBuf = ''
        thinkFull = ''
        traceGroup = null
        textRendered = false
    }

    function finishTurn() {
        if (thinkBlock) endThinking()
        settleStream()
        clearInterval(traceTimer)
        traceTimer = 0
        collapseTraces(true)
        traceGroup = null
    }

    function renderMessages(msgs) {
        let group = null
        for (const m of msgs) {
            if (!m || !m.role) continue
            if (m.role === 'process' || m.role === 'think') {
                if (!group) {
                    group = makeTraceGroup(false)
                    chatEl.appendChild(group.wrap)
                }
                const html = sanitizeSavedHtml(String(m.html || ''))
                if (m.role === 'think' && /^<details/i.test(html.trim())) {
                    group.body.insertAdjacentHTML('beforeend', `<div class="msg think">${html}</div>`)
                } else {
                    group.body.insertAdjacentHTML('beforeend', html)
                }
            } else {
                if (m.role === 'assistant' && !String(m.html || '').replace(/<[^>]*>/g, '').trim()) continue
                group = null
                const b = appendMsg(m.role, restoreHtml(m.role, m.html), false, true)
                b._entry = m
                if (m.role === 'assistant' && m.factSummary && typeof attachFactCard === 'function') {
                    attachFactCard(b, m.factSummary)
                }
                if (m.role === 'assistant' && m.metrics && m.metrics.calls > 0) {
                    attachMetricsBar(b, m.metrics)
                }
            }
        }
    }

    return {
        beginTool,
        endTool,
        addNotice,
        beginProcess,
        endProcess,
        ensureThinkBlock,
        appendThinking,
        endThinking,
        openStreamBubble,
        appendStreamText,
        settleStream,
        abortStream,
        collapseTraces,
        resetTurn,
        finishTurn,
        renderMessages,
        ensureTraceGroup,
        hasThinkBlock: () => !!thinkBlock,
        isTextRendered: () => textRendered,
        markTextRendered: () => { textRendered = true }
    }
}
