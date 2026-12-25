/**
 * selection-bar.js —— 输入框上方选区跟随条（支持表格选区与 Word 选中文本）
 *
 * 从 taskpane.js 拆出：负责 SelectionChange 监听防抖、兜底轮询、用户点 × 静音与自动恢复。
 */

/** 选区摘要文案。 */
export function describeSelection(s) {
    if (!s) return ''
    if (s.kind === 'word' || s.text !== undefined) {
        const preview = String(s.text || '').replace(/\s+/g, ' ').trim().slice(0, 22)
        return `已选 ${s.chars || preview.length} 字 · "${preview}${String(s.text || '').length > 22 ? '…' : ''}"`
    }
    const size = (s.rows > 1 || s.cols > 1) ? `${s.rows} 行 × ${s.cols} 列` : '单格'
    const multi = s.areas > 1 ? ` · ${s.areas} 个区域` : ''
    const big = s.cells > 20000 ? ' · 区域较大' : ''
    return `${s.sheet ? `${s.sheet}!` : ''}${s.address} · ${size}${multi}${big}`
}

/**
 * 构造选区跟随控制器。
 * @param {object} deps
 */
export function createSelectionTracker({ isWordHost, sheetApi, wordApi, selChip, selTextEl, isStreaming }) {
    let selShown = null
    let selMuted = ''
    let selDebounce = null

    const addrIdOf = (s) => (s ? (s.address || `word:${s.start}:${s.end}:${s.chars}`) : '')
    const keyOf = (x) => (x ? `${x.kind || 'et'}|${x.sheet || ''}|${x.address || ''}|${x.chars || 0}|${x.start || 0}|${x.end || 0}` : '')

    function readSelection() {
        try {
            if (isWordHost()) {
                const s = wordApi.selectionSnapshot()
                return s && s.text ? s : null
            }
            const s = sheetApi.selection()
            return s && s.address ? s : null
        } catch {
            return null
        }
    }

    function refreshSelection() {
        const s = readSelection()
        const addrId = addrIdOf(s)

        if (selMuted && (!s || addrId !== selMuted)) selMuted = ''

        const prev = keyOf(selShown)
        selShown = s

        if (!s || selMuted === addrId) {
            if (!selChip.hidden) selChip.hidden = true
            return
        }
        if (keyOf(s) !== prev || selChip.hidden) {
            const label = describeSelection(s)
            selTextEl.textContent = label
            selChip.title = `${label}\n发送时会把选区内容一并交给 Agent`
            selChip.hidden = false
        }
    }

    function scheduleSelectionRefresh() {
        if (selDebounce) return
        selDebounce = setTimeout(() => {
            selDebounce = null
            refreshSelection()
        }, 120)
    }

    function watchSelection() {
        refreshSelection()
        let bound = false
        try {
            const api = window.Application?.ApiEvent
            if (api && typeof api.AddApiEventListener === 'function') {
                api.AddApiEventListener('SelectionChange', () => {
                    if (isStreaming()) return
                    scheduleSelectionRefresh()
                })
                bound = true
            }
        } catch { bound = false }

        setInterval(() => {
            if (isStreaming() || document.hidden) return
            refreshSelection()
        }, 4000)

        return bound
    }

    function muteCurrent() {
        selMuted = addrIdOf(selShown)
        selChip.hidden = true
    }

    return {
        readSelection,
        describeSelection,
        refreshSelection,
        scheduleSelectionRefresh,
        watchSelection,
        muteCurrent
    }
}
