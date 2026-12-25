/**
 * session-modal.js —— 会话管理弹窗控制器
 *
 * 负责会话列表渲染、进行中/已归档页签切换、归档/恢复、改名、二次点击删除与清空归档。
 */
import {
    sessionsAvailable, fetchSessionList, fetchSession,
    archiveSession, renameSession, deleteSession, purgeArchivedSessions,
    createSession, formatSessionTime
} from '../core/session.js'
import { esc } from './metrics-ui.js'

export function createSessionModal(ctx) {
    const {
        $, getCurrentSession, getSessionIndex, applySessionIndex,
        applySession, flushSave, cancelPendingSave, waitSaveChain, newSession,
        currentDocName, currentHost, isStreaming, updateSessionMeta
    } = ctx
    const hostKey = () => (typeof currentHost === 'function' ? currentHost() : '')

    const sessionModal = $('sessionModal')
    const sessListEl = $('sessList')
    const tabActiveEl = $('tabActive')
    const tabArchivedEl = $('tabArchived')
    const btnPurgeArchived = $('btnPurgeArchived')

    let sessionTab = 'active'
    let switchSeq = 0

    function isOpen() {
        return !!(sessionModal && !sessionModal.hidden)
    }

    function isRenaming() {
        return !!(sessListEl && sessListEl.querySelector('.sess-rename'))
    }

    function openSessions() {
        sessionModal.hidden = false
        refreshSessionList()
    }

    function closeSessions() {
        sessionModal.hidden = true
    }

    function showSessionTip(text) {
        const tip = document.createElement('div')
        tip.className = 'sess-empty'
        tip.textContent = text
        sessListEl.prepend(tip)
        setTimeout(() => tip.remove(), 3000)
    }

    async function switchSession(id) {
        const currentSession = getCurrentSession()
        if (!id) return
        if (id === currentSession?.id) {
            closeSessions()
            return
        }
        if (isStreaming()) {
            showSessionTip('正在执行任务，先点「停止」再切换会话')
            return
        }
        const seq = ++switchSeq
        await flushSave()
        try {
            const data = await fetchSession(id)
            if (seq !== switchSeq) return
            if (isStreaming()) {
                showSessionTip('正在执行任务，已取消切换会话')
                return
            }
            if (!data) {
                showSessionTip('这个会话已经不存在了，可能被删除')
                return
            }
            applySession(data)
            closeSessions()
        } catch (err) {
            showSessionTip(`打开会话失败：${err?.message || err}`)
        }
    }

    async function refreshSessionList() {
        const sessionIndex = getSessionIndex()
        if (sessListEl && !sessionIndex.sessions.length && !sessionIndex.archived.length && sessionsAvailable()) {
            sessListEl.innerHTML = '<div class="skeleton-list"><div class="skel-row"></div><div class="skel-row"></div><div class="skel-row"></div></div>'
        } else {
            renderSessionList()
        }
        if (!sessionsAvailable()) {
            sessListEl.innerHTML = '<div class="sess-empty">本地服务未连接，会话无法读取或保存</div>'
            return
        }
        try {
            applySessionIndex(await fetchSessionList(hostKey()))
            renderSessionList()
        } catch (err) {
            sessListEl.innerHTML = `<div class="sess-empty">读取会话失败：${esc(err?.message || err)}</div>`
        }
    }

    function renderSessionList() {
        if (!sessListEl) return
        const sessionIndex = getSessionIndex()
        const list = sessionTab === 'archived' ? sessionIndex.archived : sessionIndex.sessions

        if (tabActiveEl) {
            tabActiveEl.classList.toggle('active', sessionTab === 'active')
            tabActiveEl.textContent = `进行中 ${sessionIndex.sessions.length}`
        }
        if (tabArchivedEl) {
            tabArchivedEl.classList.toggle('active', sessionTab === 'archived')
            tabArchivedEl.textContent = `已归档 ${sessionIndex.archived.length}`
        }
        if (btnPurgeArchived) {
            btnPurgeArchived.hidden = sessionTab !== 'archived' || !sessionIndex.archived.length
        }

        sessListEl.innerHTML = ''
        if (!list.length) {
            sessListEl.innerHTML = sessionTab === 'archived'
                ? '<div class="sess-empty">没有归档的会话<br>归档只是收起来，随时可以恢复</div>'
                : '<div class="sess-empty">还没有会话<br>直接提问就会自动建一个</div>'
            return
        }
        for (const meta of list) sessListEl.appendChild(sessionRow(meta))
    }

    function sessionRow(meta) {
        const currentSession = getCurrentSession()
        const row = document.createElement('div')
        row.className = `sess-item${meta.id === currentSession?.id ? ' current' : ''}`

        const main = document.createElement('div')
        main.className = 'sess-item-main'

        const title = document.createElement('div')
        title.className = 'sess-item-title'
        title.textContent = meta.title || '会话'
        title.title = meta.title || ''

        const sub = document.createElement('div')
        sub.className = 'sess-item-meta'
        const bits = [formatSessionTime(meta.updatedAt)]
        if (meta.count) bits.push(`${meta.count} 条`)
        if (meta.doc) bits.push(meta.doc)
        sub.textContent = bits.filter(Boolean).join(' · ')
        sub.title = meta.preview || ''

        main.appendChild(title)
        main.appendChild(sub)

        const ops = document.createElement('div')
        ops.className = 'sess-item-ops'

        const mkBtn = (label, op, cls = '') => {
            const b = document.createElement('button')
            b.className = `sess-op ${cls}`.trim()
            b.textContent = label
            b.dataset.op = op
            return b
        }

        if (sessionTab === 'archived') {
            ops.appendChild(mkBtn('恢复', 'restore'))
        } else {
            if (meta.id !== currentSession?.id) ops.appendChild(mkBtn('打开', 'open'))
            ops.appendChild(mkBtn('改名', 'rename'))
            ops.appendChild(mkBtn('归档', 'archive'))
        }
        ops.appendChild(mkBtn('删除', 'delete', 'danger'))

        row.appendChild(main)
        row.appendChild(ops)

        row.addEventListener('click', (e) => {
            const op = e.target?.dataset?.op
            if (!op) {
                if (sessionTab !== 'archived') switchSession(meta.id)
                return
            }
            e.stopPropagation()
            handleSessionOp(op, meta, row, title)
        })

        return row
    }

    async function handleSessionOp(op, meta, row, titleEl) {
        try {
            const currentSession = getCurrentSession()
            if (op === 'open') {
                await switchSession(meta.id)
            } else if (op === 'archive') {
                if (meta.id === currentSession?.id && isStreaming()) {
                    showSessionTip('当前会话正在执行中，请先停止后再归档')
                    return
                }
                await flushSave()
                const out = await archiveSession(meta.id, true)
                if (out?.list) applySessionIndex(out.list)
                if (meta.id === currentSession?.id) {
                    if (currentSession) currentSession.archived = true
                    applySession(createSession({ doc: currentDocName() }))
                }
                renderSessionList()
            } else if (op === 'restore') {
                const out = await archiveSession(meta.id, false)
                if (out?.list) applySessionIndex(out.list)
                renderSessionList()
            } else if (op === 'delete') {
                await confirmDelete(meta, row)
            } else if (op === 'rename') {
                startRename(meta, titleEl)
            }
        } catch (err) {
            showSessionTip(`操作失败：${err?.message || err}`)
        }
    }

    async function confirmDelete(meta, row) {
        if (meta.id === getCurrentSession()?.id && isStreaming()) {
            showSessionTip('当前会话正在执行中，请先停止后再删除')
            return
        }
        if (row.dataset.confirm !== '1') {
            row.dataset.confirm = '1'
            const btn = row.querySelector('[data-op="delete"]')
            if (btn) {
                btn.textContent = '确认删除？'
                btn.classList.add('danger')
            }
            setTimeout(() => {
                if (!row.isConnected) return
                row.dataset.confirm = '0'
                const b = row.querySelector('[data-op="delete"]')
                if (b) b.textContent = '删除'
            }, 4000)
            return
        }

        const h = hostKey()
        if (meta.id === getCurrentSession()?.id) {
            if (typeof cancelPendingSave === 'function') cancelPendingSave()
            if (typeof waitSaveChain === 'function') await waitSaveChain().catch(() => {})
        }
        const out = await deleteSession(meta.id, h)
        if (out?.list) applySessionIndex(out.list)
        if (meta.id === getCurrentSession()?.id) {
            applySession(createSession({ doc: currentDocName(), host: h || 'sheet' }))
        }
        renderSessionList()
    }

    function startRename(meta, titleEl) {
        const input = document.createElement('input')
        input.className = 'sess-rename'
        input.value = meta.title || ''
        titleEl.replaceWith(input)
        input.focus()
        input.select()

        let done = false
        const commit = async (save) => {
            if (done) return
            done = true
            const next = input.value.trim()
            if (save && next && next !== meta.title) {
                try {
                    const out = await renameSession(meta.id, next)
                    if (out?.list) applySessionIndex(out.list)
                    const currentSession = getCurrentSession()
                    if (meta.id === currentSession?.id && currentSession) {
                        currentSession.title = next
                        currentSession.titleAuto = false
                        updateSessionMeta()
                    }
                } catch (err) {
                    showSessionTip(`改名失败：${err?.message || err}`)
                }
            }
            renderSessionList()
        }

        input.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') { e.preventDefault(); commit(true) }
            if (e.key === 'Escape') { e.preventDefault(); commit(false) }
        })
        input.addEventListener('click', (e) => e.stopPropagation())
        input.addEventListener('blur', () => commit(true))
    }

    function bind() {
        $('btnSessionList').addEventListener('click', openSessions)
        $('btnNewSession').addEventListener('click', () => newSession())
        $('btnCloseSessions').addEventListener('click', closeSessions)
        $('btnNewSessionFromList').addEventListener('click', async () => {
            await newSession({ silent: true })
            closeSessions()
        })
        if (tabActiveEl) {
            tabActiveEl.addEventListener('click', () => { sessionTab = 'active'; renderSessionList() })
        }
        if (tabArchivedEl) {
            tabArchivedEl.addEventListener('click', () => { sessionTab = 'archived'; renderSessionList() })
        }
        if (btnPurgeArchived) {
            btnPurgeArchived.addEventListener('click', async () => {
                const sessionIndex = getSessionIndex()
                if (btnPurgeArchived.dataset.confirm !== '1') {
                    btnPurgeArchived.dataset.confirm = '1'
                    btnPurgeArchived.textContent = `确认清空 ${sessionIndex.archived.length} 条？`
                    setTimeout(() => {
                        btnPurgeArchived.dataset.confirm = '0'
                        btnPurgeArchived.textContent = '清空归档'
                    }, 4000)
                    return
                }
                btnPurgeArchived.dataset.confirm = '0'
                btnPurgeArchived.textContent = '清空归档'
                try {
                    const out = await purgeArchivedSessions()
                    if (out?.list) applySessionIndex(out.list)
                    renderSessionList()
                } catch (err) {
                    showSessionTip(`清空失败：${err?.message || err}`)
                }
            })
        }
        sessionModal.addEventListener('click', (e) => {
            if (e.target === sessionModal) closeSessions()
        })
    }

    return { openSessions, closeSessions, renderSessionList, isOpen, isRenaming, bind }
}
