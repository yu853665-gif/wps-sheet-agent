/**
 * archive-modal.js —— 存档中心弹窗控制器
 *
 * 统一管理两部分回退能力：
 *   1. 时间点存档（自动改前快照 / 手动存档 / 回滚前自动保护快照）
 *   2. 表内自动备份（排序 / 去重 / 插删行生成的 `_备份_*` 工作表）
 */
import {
    fetchCheckpointList, fetchCheckpoint, saveCheckpoint,
    updateCheckpoint, deleteCheckpoint, clearCheckpoints, formatCheckpointTime
} from '../core/checkpoints.js'
import { esc } from './metrics-ui.js'

export function createArchiveModal(ctx) {
    const {
        $, sheetApi, currentDocName, isStreaming, refreshDocInfo, toast, reportError
    } = ctx

    const btnArchive = $('btnArchive')
    const archiveBadge = $('archiveBadge')
    const archiveModal = $('archiveModal')
    const btnCloseArchive = $('btnCloseArchive')
    const archiveLabelInput = $('archiveLabelInput')
    const btnCreateCheckpoint = $('btnCreateCheckpoint')
    const tabCheckpoints = $('tabCheckpoints')
    const tabSheetBackups = $('tabSheetBackups')
    const archiveListEl = $('archiveList')
    const btnRefreshArchive = $('btnRefreshArchive')
    const btnClearCheckpoints = $('btnClearCheckpoints')
    const btnCleanupSheetBackups = $('btnCleanupSheetBackups')

    let activeTab = 'checkpoints'
    let cpList = []
    let sheetBackups = []
    let busy = false

    function isOpen() {
        return !!(archiveModal && !archiveModal.hidden)
    }

    function openArchive() {
        if (!archiveModal) return
        archiveModal.hidden = false
        refreshAll()
    }

    function closeArchive() {
        if (archiveModal) archiveModal.hidden = true
    }

    function updateBadgeCount(n) {
        if (!archiveBadge) return
        const count = Number(n) || 0
        archiveBadge.textContent = count > 99 ? '99+' : String(count)
        archiveBadge.hidden = count <= 0
    }

    async function refreshBadge() {
        try {
            const doc = typeof currentDocName === 'function' ? currentDocName() : ''
            const res = await fetchCheckpointList(doc)
            cpList = Array.isArray(res?.checkpoints) ? res.checkpoints : []
            updateBadgeCount(cpList.length)
        } catch {
            updateBadgeCount(0)
        }
    }

    async function refreshAll() {
        if (!archiveListEl) return
        if (activeTab === 'checkpoints' && !cpList.length) {
            archiveListEl.innerHTML = '<div class="skeleton-list"><div class="skel-row"></div><div class="skel-row"></div></div>'
        }
        try {
            const doc = typeof currentDocName === 'function' ? currentDocName() : ''
            const [cpRes, bkRes] = await Promise.all([
                fetchCheckpointList(doc),
                Promise.resolve().then(() => sheetApi.listSheetBackups())
            ])
            cpList = Array.isArray(cpRes?.checkpoints) ? cpRes.checkpoints : []
            sheetBackups = Array.isArray(bkRes?.backups) ? bkRes.backups : []
            updateBadgeCount(cpList.length)
            render()
        } catch (err) {
            archiveListEl.innerHTML = `<div class="sess-empty">加载存档失败：${esc(err?.message || err)}</div>`
        }
    }

    function sourceTag(source) {
        if (source === 'auto') return { cls: 'auto', text: '改前自动' }
        if (source === 'pre-restore') return { cls: 'pre-restore', text: '回滚前保护' }
        return { cls: 'manual', text: '手动存档' }
    }

    function render() {
        if (!archiveListEl) return
        if (tabCheckpoints) {
            tabCheckpoints.classList.toggle('active', activeTab === 'checkpoints')
            tabCheckpoints.textContent = `时间点存档 ${cpList.length}`
        }
        if (tabSheetBackups) {
            tabSheetBackups.classList.toggle('active', activeTab === 'backups')
            tabSheetBackups.textContent = `表内备份 ${sheetBackups.length}`
        }
        if (btnClearCheckpoints) {
            btnClearCheckpoints.hidden = activeTab !== 'checkpoints' || !cpList.some((c) => !c.pinned)
        }
        if (btnCleanupSheetBackups) {
            btnCleanupSheetBackups.hidden = activeTab !== 'backups' || sheetBackups.length <= 1
        }

        archiveListEl.innerHTML = ''
        if (activeTab === 'checkpoints') {
            if (!cpList.length) {
                archiveListEl.innerHTML = '<div class="sess-empty">暂无时间点存档<br>Agent 首次修改表格前会自动保存一份，也可点击上方「立即存档」手动备份。</div>'
                return
            }
            for (const cp of cpList) archiveListEl.appendChild(renderCheckpointRow(cp))
            return
        }

        if (!sheetBackups.length) {
            archiveListEl.innerHTML = '<div class="sess-empty">当前工作簿中没有 <code>_备份_*</code> 工作表<br>排序、去重、删行/固化公式时会自动生成。</div>'
            return
        }
        for (const bk of sheetBackups) archiveListEl.appendChild(renderSheetBackupRow(bk))
    }

    function armTwoClickConfirm(btn, armLabel, restoreLabel, onConfirm) {
        if (btn.dataset.confirm !== '1') {
            btn.dataset.confirm = '1'
            btn.textContent = armLabel
            setTimeout(() => {
                if (!btn.isConnected) return
                btn.dataset.confirm = '0'
                btn.textContent = restoreLabel
            }, 4000)
            return
        }
        btn.dataset.confirm = '0'
        btn.textContent = restoreLabel
        onConfirm()
    }

    function renderCheckpointRow(cp) {
        const row = document.createElement('div')
        row.className = 'cp-item'
        const tag = sourceTag(cp.source)
        const sheets = Array.isArray(cp.sheetNames) ? cp.sheetNames : []
        const sheetSummary = sheets.length > 4
            ? `${sheets.slice(0, 4).join('、')} 等 ${sheets.length} 表`
            : sheets.join('、')

        const head = document.createElement('div')
        head.className = 'cp-head'
        const title = document.createElement('div')
        title.className = 'cp-title'
        title.textContent = cp.label || '工作簿存档'
        title.title = cp.prompt ? `触发需求：${cp.prompt}` : title.textContent

        const badge = document.createElement('span')
        badge.className = `cp-badge ${tag.cls}`
        badge.textContent = tag.text
        head.appendChild(title)
        head.appendChild(badge)

        if (cp.pinned) {
            const pinTag = document.createElement('span')
            pinTag.className = 'cp-badge'
            pinTag.textContent = '已置顶'
            head.appendChild(pinTag)
        }

        const meta = document.createElement('div')
        meta.className = 'cp-meta'
        const bits = [
            formatCheckpointTime(cp.createdAt),
            cp.doc || '',
            sheetSummary ? `${sheetSummary}` : '',
            `${cp.totalCells || 0} 格`
        ]
        if (cp.partial) bits.push('部分大表已跳过')
        if (cp.writes) bits.push(`后续改动：${cp.writes}`)
        meta.textContent = bits.filter(Boolean).join(' · ')

        const ops = document.createElement('div')
        ops.className = 'cp-ops'

        const btnDiff = document.createElement('button')
        btnDiff.className = 'sess-op'
        btnDiff.type = 'button'
        btnDiff.textContent = '对比差异'

        const btnRestore = document.createElement('button')
        btnRestore.className = 'sess-op'
        btnRestore.type = 'button'
        btnRestore.textContent = '回退到此版本'
        btnRestore.addEventListener('click', () => {
            armTwoClickConfirm(btnRestore, '确认回退？', '回退到此版本', () => {
                restoreById(cp.id).catch(() => {})
            })
        })

        const btnPin = document.createElement('button')
        btnPin.className = 'sess-op'
        btnPin.type = 'button'
        btnPin.textContent = cp.pinned ? '取消置顶' : '置顶'
        btnPin.addEventListener('click', async () => {
            try {
                const res = await updateCheckpoint(cp.id, { pinned: !cp.pinned })
                if (res?.list?.checkpoints) cpList = res.list.checkpoints
                else await refreshAll()
                render()
            } catch (err) {
                toast(`操作失败：${err?.message || err}`)
            }
        })

        const spacer = document.createElement('span')
        spacer.className = 'sess-spacer'

        const btnDel = document.createElement('button')
        btnDel.className = 'sess-op danger'
        btnDel.type = 'button'
        btnDel.textContent = '删除'
        btnDel.addEventListener('click', () => {
            armTwoClickConfirm(btnDel, '确认删除？', '删除', async () => {
                try {
                    const doc = typeof currentDocName === 'function' ? currentDocName() : ''
                    const res = await deleteCheckpoint(cp.id, doc)
                    if (res?.list?.checkpoints) {
                        cpList = res.list.checkpoints
                        updateBadgeCount(cpList.length)
                        render()
                    } else {
                        await refreshAll()
                    }
                    toast('已删除存档')
                } catch (err) {
                    toast(`删除失败：${err?.message || err}`)
                }
            })
        })

        const diffBox = document.createElement('div')
        diffBox.className = 'cp-diff'
        diffBox.hidden = true

        btnDiff.addEventListener('click', async () => {
            if (!diffBox.hidden) {
                diffBox.hidden = true
                btnDiff.textContent = '对比差异'
                return
            }
            btnDiff.disabled = true
            btnDiff.textContent = '比对中…'
            try {
                const full = await fetchCheckpoint(cp.id)
                if (!full) throw new Error('找不到对应的存档快照文件')
                const diff = sheetApi.diffWorkbookCheckpoint(full)
                diffBox.innerHTML = formatDiffHtml(diff)
                diffBox.hidden = false
                btnDiff.textContent = '收起差异'
            } catch (err) {
                diffBox.innerHTML = `<div class="cp-diff-head err">对比失败：${esc(err?.message || err)}</div>`
                diffBox.hidden = false
                btnDiff.textContent = '收起差异'
            } finally {
                btnDiff.disabled = false
            }
        })

        ops.appendChild(btnDiff)
        ops.appendChild(btnRestore)
        ops.appendChild(btnPin)
        ops.appendChild(spacer)
        ops.appendChild(btnDel)

        row.appendChild(head)
        row.appendChild(meta)
        row.appendChild(ops)
        row.appendChild(diffBox)
        return row
    }

    function formatDiffHtml(diff) {
        if (!diff) return '<div class="cp-diff-head">无法获取差异信息</div>'
        if (!diff.matchedDoc) {
            return `<div class="cp-diff-head warn">存档属于「${esc(diff.snapshotDoc)}」，当前为「${esc(diff.doc)}」</div>`
        }
        const rows = []
        const hasDiff = diff.changedCells > 0 || diff.addedSheets.length > 0 || diff.deletedSheets.length > 0 ||
            (diff.sheets || []).some((s) => s.mergeChanged)
        const summary = hasDiff
            ? `与当前相比：${diff.changedSheets} 张表有变化 · ${diff.changedCells} 处单元格不同`
            : '与当前工作簿内容完全一致'
        rows.push(`<div class="cp-diff-head${hasDiff ? '' : ' same'}">${esc(summary)}</div>`)

        if (diff.deletedSheets.length) {
            rows.push(`<div class="cp-diff-note">回退将重建已删除的表：<code>${esc(diff.deletedSheets.join('、'))}</code></div>`)
        }
        if (diff.addedSheets.length) {
            rows.push(`<div class="cp-diff-note">回退将清理后续新增表：<code>${esc(diff.addedSheets.join('、'))}</code></div>`)
        }

        const samples = []
        for (const s of diff.sheets || []) {
            for (const item of s.samples || []) {
                if (samples.length >= 10) break
                samples.push({ sheet: s.name, ...item })
            }
        }
        if (samples.length) {
            rows.push('<div class="cp-diff-list">' + samples.map((x) =>
                `<div class="cp-diff-row">` +
                `<span class="d-addr">${esc(x.sheet)}!${esc(x.addr)}</span>` +
                `<span class="d-cur" title="当前值">${esc(x.current)}</span>` +
                `<span class="d-arrow">→</span>` +
                `<span class="d-sav" title="回退后恢复为">${esc(x.saved)}</span>` +
                `</div>`).join('') + '</div>')
        }
        return rows.join('')
    }

    function renderSheetBackupRow(bk) {
        const row = document.createElement('div')
        row.className = 'cp-item'

        const head = document.createElement('div')
        head.className = 'cp-head'
        const title = document.createElement('div')
        title.className = 'cp-title'
        title.textContent = bk.backup
        title.title = bk.backup
        head.appendChild(title)

        const meta = document.createElement('div')
        meta.className = 'cp-meta'
        const bits = [
            `源表：${bk.sourceSheet || '未知'}`,
            bk.address ? `原区域：${bk.address}` : '未登记区域（如由历史会话创建）',
            bk.atText || ''
        ]
        meta.textContent = bits.filter(Boolean).join(' · ')

        const ops = document.createElement('div')
        ops.className = 'cp-ops'
        const btnRestore = document.createElement('button')
        btnRestore.className = 'sess-op'
        btnRestore.type = 'button'
        btnRestore.textContent = '恢复原区域'
        btnRestore.addEventListener('click', () => {
            if (isStreaming && isStreaming()) {
                toast('正在执行任务，请先停止再恢复')
                return
            }
            armTwoClickConfirm(btnRestore, '确认恢复？', '恢复原区域', () => {
                try {
                    sheetApi.restoreBackup({ backup: bk.backup })
                    if (typeof refreshDocInfo === 'function') refreshDocInfo()
                    toast(`已从表内备份「${bk.backup}」恢复`)
                    refreshAll()
                } catch (err) {
                    toast(`恢复失败：${err?.message || err}`)
                }
            })
        })
        ops.appendChild(btnRestore)

        row.appendChild(head)
        row.appendChild(meta)
        row.appendChild(ops)
        return row
    }

    async function createManualCheckpoint(customLabel = '') {
        if (busy) return null
        if (isStreaming && isStreaming()) {
            toast('正在执行任务，建议等待结束或停止后再手动存档')
            return null
        }
        busy = true
        if (btnCreateCheckpoint) btnCreateCheckpoint.disabled = true
        try {
            const label = String(customLabel || archiveLabelInput?.value || '').trim() ||
                `手动存档 ${formatCheckpointTime(new Date().toISOString())}`
            const snap = sheetApi.captureWorkbookCheckpoint({
                label,
                source: 'manual'
            })
            const saved = await saveCheckpoint(snap)
            if (archiveLabelInput) archiveLabelInput.value = ''
            if (saved?.list?.checkpoints) {
                cpList = saved.list.checkpoints
                updateBadgeCount(cpList.length)
                render()
            } else {
                await refreshAll()
            }
            toast(`已创建存档「${snap.label}」（${snap.sheetCount} 张表 · ${snap.totalCells} 格）`)
            return saved?.checkpoint || snap
        } catch (err) {
            toast(`存档失败：${err?.message || err}`)
            if (typeof reportError === 'function') reportError('checkpoint:save', err?.message || err)
            return null
        } finally {
            busy = false
            if (btnCreateCheckpoint) btnCreateCheckpoint.disabled = false
        }
    }

    async function restoreById(id) {
        if (!id || busy) return null
        if (isStreaming && isStreaming()) {
            toast('正在执行任务，先点「停止」再回退')
            return null
        }
        busy = true
        try {
            const cp = await fetchCheckpoint(id)
            if (!cp) throw new Error('找不到对应的存档快照文件')

            // 回退前先自动保护当前工作簿状态，防止误回退后无法反悔
            try {
                const guard = sheetApi.captureWorkbookCheckpoint({
                    label: `回滚前保护（将退回 ${cp.label || '历史版本'}）`,
                    source: 'pre-restore'
                })
                await saveCheckpoint(guard)
            } catch { /* 当前文档异常或超限时仍允许继续执行用户指定的回退 */ }

            const out = sheetApi.restoreWorkbookCheckpoint(cp)
            if (typeof refreshDocInfo === 'function') refreshDocInfo()
            await refreshAll()
            const extraNote = out.extraSheetsRemaining?.length
                ? `；另有 ${out.extraSheetsRemaining.length} 张新建表需手动删除`
                : ''
            toast(`已回退到「${cp.label || '存档'}」（${out.restoredSheets.length} 张表 · ${out.restoredCells} 格${extraNote}）`)
            return out
        } catch (err) {
            toast(`回退失败：${err?.message || err}`)
            if (typeof reportError === 'function') reportError('checkpoint:restore', err?.message || err)
            throw err
        } finally {
            busy = false
        }
    }

    function bind() {
        btnArchive?.addEventListener('click', openArchive)
        btnCloseArchive?.addEventListener('click', closeArchive)
        archiveModal?.addEventListener('click', (e) => {
            if (e.target === archiveModal) closeArchive()
        })
        btnCreateCheckpoint?.addEventListener('click', () => createManualCheckpoint())
        archiveLabelInput?.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault()
                createManualCheckpoint()
            }
        })
        tabCheckpoints?.addEventListener('click', () => {
            activeTab = 'checkpoints'
            render()
        })
        tabSheetBackups?.addEventListener('click', () => {
            activeTab = 'backups'
            render()
        })
        btnRefreshArchive?.addEventListener('click', refreshAll)
        btnClearCheckpoints?.addEventListener('click', () => {
            const removable = cpList.filter((c) => !c.pinned).length
            armTwoClickConfirm(
                btnClearCheckpoints,
                `确认清理 ${removable} 条？`,
                '清理未置顶',
                async () => {
                    try {
                        const doc = typeof currentDocName === 'function' ? currentDocName() : ''
                        const res = await clearCheckpoints({ doc, keepPinned: true })
                        if (res?.list?.checkpoints) cpList = res.list.checkpoints
                        updateBadgeCount(cpList.length)
                        render()
                        toast(`已清理 ${res?.removed ?? removable} 条未置顶存档`)
                    } catch (err) {
                        toast(`清理失败：${err?.message || err}`)
                    }
                }
            )
        })
        btnCleanupSheetBackups?.addEventListener('click', () => {
            armTwoClickConfirm(
                btnCleanupSheetBackups,
                '确认只留每表最新 1 份？',
                '清理旧备份',
                () => {
                    try {
                        const out = sheetApi.cleanupBackups({ keep: 1, dryRun: false })
                        if (out.blocked) {
                            toast(out.blockedNote || '无法静默删除表内备份，请手动删除')
                        } else {
                            toast(`已清理 ${out.deleted?.length || 0} 张旧备份表`)
                        }
                        refreshAll()
                    } catch (err) {
                        toast(`清理失败：${err?.message || err}`)
                    }
                }
            )
        })
    }

    return {
        bind,
        openArchive,
        closeArchive,
        isOpen,
        refreshBadge,
        refreshAll,
        createManualCheckpoint,
        restoreById
    }
}
