/**
 * ui-timeline.mjs —— 前端流式时间线与刷新重建 DOM 回归测试（零外部依赖）
 *
 * 直接挂载真实 `src/ui/timeline.js` + `md.js` + `metrics-ui.js`，验证：
 *   1. 多轮流式「思考 → 工具前叙述 → 工具卡片 → 终轮思考 → 终轮回答」在实时态与刷新重渲染后顺序完全一致
 *   2. 即使文本先于迟到的 thinking_end 到达，思考块也绝不会落到最终回答之后
 *   3. 工具调用前仅有空白字符时不会切出空泡或割裂过程折叠容器
 *   4. 空思考块移除后不留下空的 .trace-group 壳子
 *   5. 并发/乱序 tool_end 按调用 id 精准归属，失败段保持展开
 *   6. 中途中止（abortStream）清理掉半截 DOM 与 session.messages 占位
 */

let pass = 0
let fail = 0
function ck(name, cond, detail) {
    if (cond) {
        pass++
        console.log(`  ✓ ${name}`)
    } else {
        fail++
        console.log(`  ✗ ${name}${detail ? ` — ${detail}` : ''}`)
    }
}

/* ------------------------------------------------------------------ *
 * 轻量内存 DOM 仿真（覆盖 timeline.js / md.js / metrics-ui.js 用到的完整原语）
 * ------------------------------------------------------------------ */

function decodeXmlAttr(s) {
    return String(s || '')
        .replace(/&quot;/g, '"')
        .replace(/&#39;/g, "'")
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&amp;/g, '&')
}

function encodeHtmlText(s) {
    return String(s || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
}

function parseTagAttrs(raw) {
    const attrs = {}
    const re = /([a-zA-Z0-9_-]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g
    let m
    while ((m = re.exec(raw))) {
        const k = m[1]
        const v = m[2] ?? m[3] ?? m[4] ?? ''
        attrs[k] = decodeXmlAttr(v)
    }
    return attrs
}

const VOID_TAGS = new Set(['br', 'hr', 'img', 'input'])

function parseHtmlNodes(html, doc) {
    const root = doc.createElement('div')
    const stack = [root]
    const re = /<!--[\s\S]*?-->|<(\/?)([a-zA-Z0-9-]+)([^>]*)>|([^<]+)/g
    let m
    while ((m = re.exec(String(html || '')))) {
        if (m[4] !== undefined) {
            stack[stack.length - 1].appendChild(doc.createTextNode(decodeXmlAttr(m[4])))
            continue
        }
        if (m[0].startsWith('<!--')) continue
        const closing = m[1] === '/'
        const tag = m[2].toLowerCase()
        if (closing) {
            for (let i = stack.length - 1; i >= 1; i--) {
                if (stack[i].tagName.toLowerCase() === tag) {
                    stack.length = i
                    break
                }
            }
            continue
        }
        const el = doc.createElement(tag)
        const attrs = parseTagAttrs(m[3])
        for (const [k, v] of Object.entries(attrs)) {
            if (k === 'open') el._open = true
            else el.setAttribute(k, v)
        }
        stack[stack.length - 1].appendChild(el)
        if (!VOID_TAGS.has(tag) && !/\/>\s*$/.test(m[0])) {
            stack.push(el)
        }
    }
    return root.childNodes.slice()
}

function matchesSingle(el, sel) {
    let s = sel.trim()
    if (!s) return false
    const attrMatches = []
    s = s.replace(/\[([^\]=]+)(?:="([^"]*)")?\]/g, (_, k, v) => {
        attrMatches.push([k.trim(), v])
        return ''
    })
    let tag = ''
    let classes = []
    if (s) {
        const parts = s.split('.')
        tag = parts[0].toLowerCase()
        classes = parts.slice(1).filter(Boolean)
    }
    if (tag && el.tagName.toLowerCase() !== tag) return false
    for (const c of classes) {
        if (!el.classList.contains(c)) return false
    }
    for (const [k, v] of attrMatches) {
        const val = k === 'open' ? (el._open ? '' : undefined) : el._attrs.get(k)
        if (val === undefined) return false
        if (v !== undefined && val !== v) return false
    }
    return true
}

function matchesSelector(el, selector) {
    return selector.split(',').some((group) => {
        const parts = group.trim().split(/\s+/).filter(Boolean)
        if (!parts.length) return false
        if (!matchesSingle(el, parts[parts.length - 1])) return false
        let cur = el.parentElement
        for (let i = parts.length - 2; i >= 0; i--) {
            while (cur && !matchesSingle(cur, parts[i])) cur = cur.parentElement
            if (!cur) return false
            cur = cur.parentElement
        }
        return true
    })
}

function createTextNode(text) {
    return {
        nodeType: 3,
        parentNode: null,
        parentElement: null,
        _data: String(text ?? ''),
        get data() { return this._data },
        set data(v) { this._data = String(v ?? '') },
        get textContent() { return this._data },
        set textContent(v) { this._data = String(v ?? '') },
        get length() { return this._data.length },
        appendData(s) { this._data += String(s ?? '') },
        deleteData(start, count) {
            this._data = this._data.slice(0, start) + this._data.slice(start + count)
        },
        remove() {
            if (!this.parentNode) return
            const arr = this.parentNode.childNodes
            const i = arr.indexOf(this)
            if (i >= 0) arr.splice(i, 1)
            this.parentNode = null
            this.parentElement = null
        }
    }
}

function createElement(tag, doc) {
    const el = {
        nodeType: 1,
        tagName: String(tag || 'div').toUpperCase(),
        parentNode: null,
        parentElement: null,
        childNodes: [],
        _attrs: new Map(),
        _listeners: new Map(),
        _open: false,
        _isRoot: false,
        scrollTop: 0,
        scrollHeight: 100,
        clientHeight: 100,
        classList: null,
        dataset: null,
        get isConnected() {
            let p = this
            while (p.parentElement) p = p.parentElement
            return !!p._isRoot
        },
        get open() { return !!this._open },
        set open(v) { this._open = !!v },
        get className() { return this._attrs.get('class') || '' },
        set className(v) {
            const s = String(v || '').trim()
            if (s) this._attrs.set('class', s)
            else this._attrs.delete('class')
        },
        get title() { return this._attrs.get('title') || '' },
        set title(v) { this._attrs.set('title', String(v ?? '')) },
        get children() { return this.childNodes.filter((n) => n.nodeType === 1) },
        get firstChild() { return this.childNodes[0] || null },
        setAttribute(k, v) {
            if (k === 'open') this._open = true
            else this._attrs.set(k, String(v ?? ''))
        },
        getAttribute(k) { return this._attrs.has(k) ? this._attrs.get(k) : null },
        appendChild(child) {
            if (child.parentNode) child.remove()
            child.parentNode = this
            child.parentElement = this
            this.childNodes.push(child)
            return child
        },
        insertBefore(child, ref) {
            if (!ref) return this.appendChild(child)
            if (child.parentNode) child.remove()
            const i = this.childNodes.indexOf(ref)
            if (i < 0) return this.appendChild(child)
            child.parentNode = this
            child.parentElement = this
            this.childNodes.splice(i, 0, child)
            return child
        },
        remove() {
            if (!this.parentNode) return
            const arr = this.parentNode.childNodes
            const i = arr.indexOf(this)
            if (i >= 0) arr.splice(i, 1)
            this.parentNode = null
            this.parentElement = null
        },
        get textContent() {
            return this.childNodes.map((n) => n.textContent).join('')
        },
        set textContent(v) {
            for (const n of this.childNodes) { n.parentNode = null; n.parentElement = null }
            this.childNodes = []
            if (v !== null && v !== undefined && String(v) !== '') {
                this.appendChild(doc.createTextNode(String(v)))
            }
        },
        get innerHTML() {
            return this.childNodes.map((n) => (n.nodeType === 3 ? encodeHtmlText(n.data) : n.outerHTML)).join('')
        },
        set innerHTML(html) {
            for (const n of this.childNodes) { n.parentNode = null; n.parentElement = null }
            this.childNodes = []
            for (const n of parseHtmlNodes(html, doc)) this.appendChild(n)
        },
        get outerHTML() {
            const t = this.tagName.toLowerCase()
            const attrs = []
            for (const [k, v] of this._attrs) {
                attrs.push(`${k}="${String(v).replace(/"/g, '&quot;')}"`)
            }
            if (this._open) attrs.push('open')
            const attrStr = attrs.length ? ` ${attrs.join(' ')}` : ''
            if (VOID_TAGS.has(t)) return `<${t}${attrStr}>`
            return `<${t}${attrStr}>${this.innerHTML}</${t}>`
        },
        insertAdjacentHTML(pos, html) {
            if (pos === 'beforeend') {
                for (const n of parseHtmlNodes(html, doc)) this.appendChild(n)
            }
        },
        querySelectorAll(sel) {
            const out = []
            const walk = (node) => {
                for (const c of node.children) {
                    if (matchesSelector(c, sel)) out.push(c)
                    walk(c)
                }
            }
            walk(this)
            return out
        },
        querySelector(sel) {
            return this.querySelectorAll(sel)[0] || null
        },
        closest(sel) {
            let cur = this
            while (cur) {
                if (matchesSelector(cur, sel)) return cur
                cur = cur.parentElement
            }
            return null
        },
        contains(target) {
            let cur = target
            while (cur) {
                if (cur === this) return true
                cur = cur.parentElement
            }
            return false
        },
        addEventListener(ev, fn) {
            if (!this._listeners.has(ev)) this._listeners.set(ev, [])
            this._listeners.get(ev).push(fn)
        }
    }

    el.classList = {
        _list() { return (el._attrs.get('class') || '').split(/\s+/).filter(Boolean) },
        contains(c) { return this._list().includes(c) },
        add(...cs) {
            const set = new Set(this._list())
            for (const c of cs) if (c) set.add(c)
            el.className = [...set].join(' ')
        },
        remove(...cs) {
            const drop = new Set(cs)
            el.className = this._list().filter((c) => !drop.has(c)).join(' ')
        }
    }

    el.dataset = new Proxy({}, {
        get(_, prop) {
            const attr = 'data-' + String(prop).replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`)
            return el._attrs.get(attr)
        },
        set(_, prop, val) {
            const attr = 'data-' + String(prop).replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`)
            el._attrs.set(attr, String(val))
            return true
        },
        deleteProperty(_, prop) {
            const attr = 'data-' + String(prop).replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`)
            el._attrs.delete(attr)
            return true
        }
    })

    return el
}

const rafQueue = []
let rafSeq = 1
const doc = {
    createElement: (tag) => createElement(tag, doc),
    createTextNode: (t) => createTextNode(t)
}
globalThis.document = doc
globalThis.requestAnimationFrame = (fn) => {
    const id = rafSeq++
    rafQueue.push({ id, fn })
    return id
}
globalThis.cancelAnimationFrame = (id) => {
    const i = rafQueue.findIndex((x) => x.id === id)
    if (i >= 0) rafQueue.splice(i, 1)
}
function flushRaf() {
    while (rafQueue.length) {
        const item = rafQueue.shift()
        item.fn(Date.now())
    }
}

const { createTimeline } = await import('../src/ui/timeline.js')
const { mdRender, decodeEntities } = await import('../src/ui/md.js')
const { attachMetricsBar } = await import('../src/ui/metrics-ui.js')

function makeHarness() {
    const root = doc.createElement('div')
    root._isRoot = true
    const chatEl = doc.createElement('main')
    const toolLogEl = doc.createElement('div')
    root.appendChild(chatEl)
    root.appendChild(toolLogEl)

    let currentSession = { id: 's-ui-1', messages: [] }
    let lastTurnBubble = null

    const recordMessage = (role, html) => {
        const entry = { role, html: String(html ?? ''), at: new Date().toISOString() }
        currentSession.messages.push(entry)
        return entry
    }
    const syncSaved = (bubble, html) => {
        if (bubble && bubble._entry) bubble._entry.html = String(html ?? '')
    }
    const addMsgOps = (bubble) => {
        const wrap = bubble && bubble.parentElement
        if (!wrap || wrap.querySelector('.msg-ops')) return
        const ops = doc.createElement('div')
        ops.className = 'msg-ops'
        ops.innerHTML = '<button class="msg-op" data-act="copy" type="button">复制</button>'
        wrap.appendChild(ops)
    }
    const appendMsg = (role, html, persist = true) => {
        const wrap = doc.createElement('div')
        wrap.className = `msg ${role}`
        const bubble = doc.createElement('div')
        bubble.className = 'bubble'
        bubble.innerHTML = html
        wrap.appendChild(bubble)
        if (role === 'assistant') {
            addMsgOps(bubble)
            lastTurnBubble = bubble
        }
        chatEl.appendChild(wrap)
        if (persist) bubble._entry = recordMessage(role, String(html))
        return bubble
    }
    const restoreHtml = (role, html) => {
        const raw = String(html ?? '')
        if (role !== 'assistant') return raw
        const looksLikeHtml = /<(p|br|ul|ol|li|table|thead|tbody|tr|td|th|pre|code|div|span|strong|em|del|h[1-6]|blockquote|details|a)\b/i.test(raw)
        return looksLikeHtml ? raw : mdRender(decodeEntities(raw))
    }

    const timeline = createTimeline({
        chatEl,
        toolLogEl,
        getSession: () => currentSession,
        appendMsg,
        addMsgOps,
        recordMessage,
        syncSaved,
        touchSession: () => {},
        restoreHtml,
        attachMetricsBar,
        autoScroll: () => {},
        scheduleScroll: () => {},
        bindFollow: () => {},
        scrollFollow: () => {},
        reportToolTiming: () => {},
        getLastTurnBubble: () => lastTurnBubble,
        setLastTurnBubble: (b) => { lastTurnBubble = b }
    })

    return {
        chatEl,
        getSession: () => currentSession,
        appendMsg,
        timeline,
        reload() {
            chatEl.innerHTML = ''
            lastTurnBubble = null
            timeline.renderMessages(currentSession.messages)
            timeline.collapseTraces()
        }
    }
}

console.log('\n[ui-timeline] 前端流式与刷新重渲染 DOM 回归测试')

// 1) 多轮「思考 → 叙述 → 工具 → 思考 → 终轮回复」+ 刷新重渲染一致性
{
    const h = makeHarness()
    const { timeline, chatEl } = h
    timeline.resetTurn()
    h.appendMsg('user', '核对所有表')

    // Round 1: think -> narration (1st chunk "有" + rest chunk) -> tool -> end
    timeline.ensureThinkBlock(1, 'act')
    timeline.appendThinking('先看看表结构')
    flushRaf()
    timeline.endThinking()

    // 紧接着分两块吐过程反馈（复现真实截屏里只剩单字 "有" 的时序）
    timeline.appendStreamText('有')
    timeline.appendStreamText('三张明细表需要先核对一下。')
    // 直接进入 tool_start（间隔极短，280ms 节流和 400ms 存档还没到期）
    if (timeline.hasThinkBlock()) timeline.endThinking()
    timeline.settleStream()
    timeline.beginTool('read_range', { address: 'Sheet1!A1:B2' }, 'call_1')
    timeline.beginProcess('read_range', { address: 'Sheet1!A1:B2' }, 1, 'call_1')
    timeline.endTool('read_range', { address: 'Sheet1!A1:B2' }, { values: [[1]] }, 'call_1')
    timeline.endProcess('read_range', { address: 'Sheet1!A1:B2' }, { values: [[1]] }, 18, 'call_1')

    // Round 2: think -> end -> final reply
    timeline.ensureThinkBlock(2, 'act')
    timeline.appendThinking('准备最终结论')
    flushRaf()
    timeline.endThinking()
    timeline.appendStreamText('已核对完成，**没有发现错误**。')
    timeline.finishTurn()

    const liveClasses = chatEl.children.map((c) => c.className)
    const liveAssists = chatEl.querySelectorAll('.msg.assistant')
    ck('实时态 DOM 结构顺序：[user, trace-group, assistant(叙述), trace-group, assistant(终答)]',
        liveClasses.join(',') === 'msg user,trace-group,msg assistant,trace-group,msg assistant',
        liveClasses.join(','))
    ck('工具前叙述完整保留（未被截成单字 "有"）且带复制栏',
        liveAssists[0]?.textContent.includes('有三张明细表需要先核对一下。') &&
        !!liveAssists[0]?.querySelector('.msg-ops'),
        liveAssists[0]?.outerHTML)

    const savedRoles = h.getSession().messages.map((m) => m.role)
    ck('持久化消息顺序正确：终轮 think 严格在终轮 assistant 之前',
        savedRoles.join(',') === 'user,think,assistant,process,think,assistant',
        savedRoles.join(','))

    // 模拟刷新页面后根据 saved messages 重建
    h.reload()
    const reloadedClasses = chatEl.children.map((c) => c.className)
    const reloadedAssists = chatEl.querySelectorAll('.msg.assistant')
    const groupsAfter = chatEl.querySelectorAll('.trace-group')
    ck('刷新重渲染 DOM 结构与实时态一致',
        reloadedClasses.join(',') === 'msg user,trace-group,msg assistant,trace-group,msg assistant',
        reloadedClasses.join(','))
    ck('刷新后中间过程叙述全文完整且第二组包含 1 步工具与 1 轮思考',
        reloadedAssists[0]?.textContent.includes('有三张明细表需要先核对一下。') &&
        groupsAfter[1]?.querySelector('.tg-meta')?.textContent.includes('1 步'),
        reloadedAssists[0]?.textContent + ' | ' + groupsAfter[1]?.querySelector('.tg-meta')?.textContent)
}

// 2) 防御性检查：若正文比迟到的 thinking_end 先到，openStreamBubble 必须先闭合思考
{
    const h = makeHarness()
    const { timeline } = h
    timeline.resetTurn()
    timeline.ensureThinkBlock(1, 'act')
    timeline.appendThinking('正在思考怎么回答')
    flushRaf()
    timeline.appendStreamText('这是回答正文')
    timeline.finishTurn()

    const savedRoles = h.getSession().messages.map((m) => m.role)
    ck('防御时序：text 先到时自动先闭合思考块，存档顺序仍为 think -> assistant',
        savedRoles.join(',') === 'think,assistant',
        savedRoles.join(','))
}

// 3) 纯空白 delta 不得切出空 assistant 气泡并割裂 trace-group
{
    const h = makeHarness()
    const { timeline, chatEl } = h
    timeline.resetTurn()
    timeline.ensureThinkBlock(1, 'act')
    timeline.appendThinking('思考中')
    flushRaf()
    timeline.endThinking()
    timeline.appendStreamText('\n  \t ')
    timeline.settleStream()
    timeline.beginProcess('read_range', { address: 'A1' }, 1, 'call_ws')
    timeline.endProcess('read_range', { address: 'A1' }, { values: [[1]] }, 5, 'call_ws')
    timeline.finishTurn()

    ck('工具前纯空白输出不开空气泡、不打断同一段 trace-group',
        chatEl.querySelectorAll('.msg.assistant').length === 0 &&
        chatEl.querySelectorAll('.trace-group').length === 1 &&
        h.getSession().messages.every((m) => m.role !== 'assistant'),
        JSON.stringify(h.getSession().messages.map((m) => m.role)))
}

// 4) 空思考块移除后必须同步清理空的 trace-group 壳子
{
    const h = makeHarness()
    const { timeline, chatEl } = h
    timeline.resetTurn()
    timeline.ensureThinkBlock(1, 'act')
    timeline.endThinking()
    timeline.appendStreamText('直接答复')
    timeline.finishTurn()

    ck('空思考块清理时不遗留空 .trace-group',
        chatEl.querySelectorAll('.trace-group').length === 0 &&
        chatEl.querySelectorAll('.msg.assistant').length === 1,
        chatEl.children.map((c) => c.className).join(','))
}

// 5) 乱序 tool_end 按调用 id 精准匹配，且有失败时容器保持展开
{
    const h = makeHarness()
    const { timeline, chatEl } = h
    timeline.resetTurn()
    timeline.beginProcess('write_range', { address: 'A1' }, 1, 'id_a')
    timeline.beginProcess('read_range', { address: 'B1' }, 1, 'id_b')
    timeline.endProcess('read_range', { address: 'B1' }, { error: '表不存在', retryable: false }, 12, 'id_b')
    timeline.endProcess('write_range', { address: 'A1' }, { affected: 1 }, 9, 'id_a')
    timeline.finishTurn()

    const cards = chatEl.querySelectorAll('.msg.process')
    const tg = chatEl.querySelector('.trace-group details')
    ck('乱序 tool_end 按 id 精准落回对应卡片，失败段自动保持展开',
        cards[0].querySelector('summary .ok') !== null &&
        cards[1].querySelector('summary .err') !== null &&
        tg?.open === true,
        cards.map((c) => c.querySelector('summary')?.textContent).join(' | '))
}

// 6) 中止（abortStream）清理半截 DOM 与 session.messages 占位
{
    const h = makeHarness()
    const { timeline, chatEl } = h
    timeline.resetTurn()
    timeline.appendStreamText('半截内容')
    timeline.abortStream()
    timeline.finishTurn()

    ck('abortStream 同时移除 DOM 半截泡与会话占位',
        chatEl.querySelectorAll('.msg.assistant').length === 0 &&
        h.getSession().messages.length === 0,
        `dom=${chatEl.querySelectorAll('.msg.assistant').length} saved=${h.getSession().messages.length}`)
}

console.log('\n' + '='.repeat(46))
console.log(`  通过 ${pass} 项，失败 ${fail} 项`)
console.log('='.repeat(46) + '\n')
process.exit(fail === 0 ? 0 : 1)
