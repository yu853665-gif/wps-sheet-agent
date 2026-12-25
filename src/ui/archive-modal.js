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
        $, sheetApi, wordApi, isWordMode, currentDocName, isStreaming, refreshDocInfo, toast, reportError
    } = ctx
    const inWord = () => (typeof isWordMode === 'function' ? !!isWordMode() : false)

    const btnArchive = $('btnArchive')
    const archiveBadge = $('archiveBadge')
    const archiveModal = $('archiveModal')
    const archiveBox = archiveModal ? archiveModal.querySelector('.archive-box') : null
    const btnCloseArchive = $('btnCloseArchive')
    const archiveLabelInput = $('archiveLabelInput')
    const btnCreateCheckpoint = $('btnCreateCheckpoint')
    const tabCheckpoints = $('tabCheckpoints')
    const tabSheetBackups = $('tabSheetBackups')
    const archiveFilterBar = $('archiveFilterBar')
    const archiveSearchInput = $('archiveSearchInput')
    const archiveHintEl = $('archiveHint')
    const archiveStatusEl = $('archiveStatus')
    const archiveListEl = $('archiveList')
    const btnRefreshArchive = $('btnRefreshArchive')
    const btnClearCheckpoints = $('btnClearCheckpoints')
    const btnCleanupSheetBackups = $('btnCleanupSheetBackups')

    let activeTab = 'checkpoints'
    let sourceFilter = 'all'
    let searchQuery = ''
    let cpList = []
    let sheetBackups = []
    let busy = false

    const nextFrame = () => new Promise((r) => setTimeout(r, 30))

    function formatBytes(n) {
        const b = Number(n) || 0
        if (b <= 0) return ''
        if (b >= 1024 * 1024) return `${(b / (1024 * 1024)).toFixed(1)} MB`
        if (b >= 1024) return `${Math.round(b / 1024)} KB`
        return `${b} B`
    }

    function setStatus(text, tone = 'info', details = []) {
        if (!archiveStatusEl) return
        const msg = String(text || '').trim()
        if (!msg) {
            archiveStatusEl.hidden = true
            archiveStatusEl.innerHTML = ''
            return
        }
        const safeTone = ['info', 'ok', 'warn', 'err'].includes(tone) ? tone : 'info'
        archiveStatusEl.className = `archive-status as-${safeTone}`
        const detailHtml = Array.isArray(details) && details.length
            ? `<ul class="as-details">${details.slice(0, 6).map((d) => `<li>${esc(d)}</li>`).join('')}</ul>`
            : ''
        archiveStatusEl.innerHTML =
            `<div class="as-head"><span class="as-text">${esc(msg)}</span>` +
            `<button class="as-close" type="button" aria-label="关闭提示">×</button></div>` +
            detailHtml
        const cls = archiveStatusEl.querySelector('.as-close')
        if (cls) cls.addEventListener('click', () => setStatus(''))
        archiveStatusEl.hidden = false
    }

    function setBusy(on) {
        busy = !!on
        if (archiveBox) archiveBox.classList.toggle('busy', busy)
        if (btnCreateCheckpoint) btnCreateCheckpoint.disabled = busy
        if (btnRefreshArchive) btnRefreshArchive.disabled = busy
        if (btnClearCheckpoints) btnClearCheckpoints.disabled = busy
        if (btnCleanupSheetBackups) btnCleanupSheetBackups.disabled = busy
    }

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
            const kind = inWord() ? 'word' : 'sheet'
            const res = await fetchCheckpointList(doc, kind)
            cpList = Array.isArray(res?.checkpoints) ? res.checkpoints : []
            updateBadgeCount(cpList.length)
        } catch {
            updateBadgeCount(0)
        }
    }

    async function refreshAll() {
        if (!archiveListEl) return
        if (inWord()) activeTab = 'checkpoints'
        if (activeTab === 'checkpoints' && !cpList.length) {
            archiveListEl.innerHTML = '<div class="skeleton-list"><div class="skel-row"></div><div class="skel-row"></div></div>'
        }
        try {
            const doc = typeof currentDocName === 'function' ? currentDocName() : ''
            const kind = inWord() ? 'word' : 'sheet'
            const [cpRes, bkRes] = await Promise.all([
                fetchCheckpointList(doc, kind),
                inWord()
                    ? Promise.resolve({ backups: [] })
                    : Promise.resolve().then(() => sheetApi.listSheetBackups())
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
        const wordMode = inWord()
        if (wordMode) activeTab = 'checkpoints'
        if (tabCheckpoints) {
            tabCheckpoints.classList.toggle('active', activeTab === 'checkpoints')
            tabCheckpoints.textContent = `时间点存档 ${cpList.length}`
        }
        if (tabSheetBackups) {
            tabSheetBackups.hidden = wordMode
            tabSheetBackups.classList.toggle('active', activeTab === 'backups')
            tabSheetBackups.textContent = `表内备份 ${sheetBackups.length}`
        }
        if (btnClearCheckpoints) {
            btnClearCheckpoints.hidden = activeTab !== 'checkpoints' || !cpList.some((c) => !c.pinned)
        }
        if (btnCleanupSheetBackups) {
            btnCleanupSheetBackups.hidden = wordMode || activeTab !== 'backups' || sheetBackups.length <= 1
        }
        if (archiveFilterBar) {
            archiveFilterBar.hidden = activeTab !== 'checkpoints' || !cpList.length
            for (const pill of archiveFilterBar.querySelectorAll('.af-pill')) {
                pill.classList.toggle('active', pill.getAttribute('data-filter') === sourceFilter)
            }
        }
        if (archiveSearchInput) {
            archiveSearchInput.placeholder = wordMode ? '按备注或文档名筛选…' : '按备注或表名筛选…'
        }
        if (archiveHintEl) {
            archiveHintEl.innerHTML = wordMode
                ? 'Agent 每次首次修改 Word 文档前会自动存一份持久化「时间点存档」到 <code>checkpoints/</code>（含正文、样式、表格、目录、页眉页脚与书签）；即使面板重载或重开 WPS 也可一键回退。'
                : 'Agent 每次首次修改表格前会自动存一份「时间点存档」到 <code>checkpoints/</code>（含值与公式）；回退前还会自动保护当前状态，误回退也能反悔。'
        }

        archiveListEl.innerHTML = ''
        if (activeTab === 'checkpoints') {
            if (!cpList.length) {
                archiveListEl.innerHTML = wordMode
                    ? '<div class="sess-empty">暂无时间点存档<br>Agent 首次修改 Word 文档前会自动保存一份，也可点击上方「立即存档」手动备份。</div>'
                    : '<div class="sess-empty">暂无时间点存档<br>Agent 首次修改表格前会自动保存一份，也可点击上方「立即存档」手动备份。</div>'
                return
            }
            const q = searchQuery.trim().toLowerCase()
            const filtered = cpList.filter((cp) => {
                if (sourceFilter === 'manual' && cp.source !== 'manual') return false
                if (sourceFilter === 'auto' && cp.source !== 'auto') return false
                if (sourceFilter === 'pinned' && !cp.pinned) return false
                if (q) {
                    const hay = [
                        cp.label || '', cp.doc || '', cp.prompt || '',
                        cp.writes || '', ...(Array.isArray(cp.sheetNames) ? cp.sheetNames : [])
                    ].join(' ').toLowerCase()
                    if (!hay.includes(q)) return false
                }
                return true
            })
            if (!filtered.length) {
                archiveListEl.innerHTML = '<div class="sess-empty">没有符合当前筛选条件的存档</div>'
                return
            }
            for (const cp of filtered) archiveListEl.appendChild(renderCheckpointRow(cp))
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
        title.textContent = cp.label || (cp.kind === 'word' ? '文档存档' : '工作簿存档')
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
        const isHeavy = cp.kind !== 'word' && (Number(cp.formulaCount) >= 2000 || Number(cp.totalCells) >= 30000)
        if (isHeavy) {
            const heavyTag = document.createElement('span')
            heavyTag.className = 'cp-badge warn'
            heavyTag.textContent = '大存档'
            heavyTag.title = '含大量公式或单元格；如回退较慢可改点「仅恢复值」'
            head.appendChild(heavyTag)
        }

        const meta = document.createElement('div')
        meta.className = 'cp-meta'
        const isWordCp = cp.kind === 'word'
        const bits = isWordCp
            ? [
                formatCheckpointTime(cp.createdAt),
                cp.doc || '',
                `${cp.paragraphs || 0} 段 · ${cp.words || 0} 字`,
                Number(cp.tablesCount) > 0 ? `${cp.tablesCount} 表` : '',
                Number(cp.tocsCount) > 0 ? `${cp.tocsCount} 目录` : '',
                formatBytes(cp.sizeBytes)
            ]
            : [
                formatCheckpointTime(cp.createdAt),
                cp.doc || '',
                sheetSummary ? `${sheetSummary}` : '',
                `${cp.totalCells || 0} 格`,
                Number(cp.formulaCount) > 0 ? `${cp.formulaCount} 公式` : '',
                formatBytes(cp.sizeBytes)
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
                restoreById(cp.id, { restoreMode: 'full' }).catch(() => {})
            })
        })

        let btnRestoreValues = null
        if (!isWordCp) {
            btnRestoreValues = document.createElement('button')
            btnRestoreValues.className = 'sess-op'
            btnRestoreValues.type = 'button'
            btnRestoreValues.textContent = '仅恢复值'
            btnRestoreValues.title = '跳过全部公式，只恢复缓存静态值（极速且不会触发外部引用弹窗）'
            btnRestoreValues.addEventListener('click', () => {
                armTwoClickConfirm(btnRestoreValues, '确认只恢复值？', '仅恢复值', () => {
                    restoreById(cp.id, { restoreMode: 'values_only' }).catch(() => {})
                })
            })
        }

        const btnPin = document.createElement('button')
        btnPin.className = 'sess-op'
        btnPin.type = 'button'
        btnPin.textContent = cp.pinned ? '取消置顶' : '置顶'
        btnPin.addEventListener('click', async () => {
            try {
                const doc = typeof currentDocName === 'function' ? currentDocName() : ''
                const kind = inWord() ? 'word' : 'sheet'
                const res = await updateCheckpoint(cp.id, { pinned: !cp.pinned, doc, kind })
                if (res?.list?.checkpoints) {
                    cpList = res.list.checkpoints
                    updateBadgeCount(cpList.length)
                } else {
                    await refreshAll()
                }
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
                    const kind = inWord() ? 'word' : 'sheet'
                    const res = await deleteCheckpoint(cp.id, doc, kind)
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
                const diff = full.kind === 'word' && wordApi
                    ? wordApi.diffDocCheckpoint(full)
                    : sheetApi.diffWorkbookCheckpoint(full)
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
        if (btnRestoreValues) ops.appendChild(btnRestoreValues)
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
        if (Array.isArray(diff.samples) && diff.changedParagraphs !== undefined) {
            const hasDiff = diff.changedParagraphs > 0
            const rows = [
                `<div class="cp-diff-head${hasDiff ? '' : ' same'}">${esc(
                    hasDiff
                        ? `与当前相比：${diff.changedParagraphs} 处段落不同（存档 ${diff.beforeParagraphs} 段 / 当前 ${diff.afterParagraphs} 段）`
                        : '与当前 Word 文档内容完全一致'
                )}</div>`
            ]
            if (diff.samples.length) {
                rows.push('<div class="cp-diff-list">' + diff.samples.map((x) =>
                    `<div class="cp-diff-row">` +
                    `<span class="d-addr">P${esc(x.para)}</span>` +
                    `<span class="d-cur" title="当前">${esc(x.after)}</span>` +
                    `<span class="d-arrow">→</span>` +
                    `<span class="d-sav" title="回退后恢复为">${esc(x.before)}</span>` +
                    `</div>`).join('') + '</div>')
            }
            return rows.join('')
        }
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
            if (inWord() && wordApi) {
                const snap = wordApi.captureDocCheckpoint({ label, source: 'manual' })
                const saved = await saveCheckpoint(snap)
                if (archiveLabelInput) archiveLabelInput.value = ''
                if (saved?.list?.checkpoints) {
                    cpList = saved.list.checkpoints
                    updateBadgeCount(cpList.length)
                    render()
                } else {
                    await refreshAll()
                }
                toast(`已创建文档存档「${snap.label}」（${snap.paragraphs} 段 · ${snap.words} 字）`)
                return saved?.checkpoint || snap
            }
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

    async function restoreById(id, opt = {}) {
        if (!id || busy) return null
        if (isStreaming && isStreaming()) {
            toast('正在执行任务，先点「停止」再回退')
            return null
        }
        const restoreMode = opt.restoreMode === 'values_only' ? 'values_only' : 'full'
        setBusy(true)
        try {
            setStatus('1/3 正在读取存档快照…', 'info')
            await nextFrame()
            const cp = await fetchCheckpoint(id)
            if (!cp) throw new Error('找不到对应的存档快照文件')
            const cpIsWord = cp.kind === 'word'
            if (cpIsWord !== !!inWord()) {
                throw new Error(`存档宿主不匹配：该存档属于 ${cpIsWord ? 'Word 文档' : 'Excel 表格'}，不能在当前宿主还原`)
            }

            if (cpIsWord && wordApi) {
                setStatus('2/3 正在保存回滚前保护快照…', 'info')
                await nextFrame()
                try {
                    const guard = wordApi.captureDocCheckpoint({
                        label: `回滚前保护（将退回 ${cp.label || '历史版本'}）`,
                        source: 'pre-restore'
                    })
                    await saveCheckpoint(guard)
                } catch { /* ignore */ }
                setStatus('3/3 正在恢复 Word 文档…', 'info')
                await nextFrame()
                const out = wordApi.restoreDocCheckpoint(cp)
                if (typeof refreshDocInfo === 'function') refreshDocInfo()
                await refreshAll()
                const warnNote = Array.isArray(out.warnings) && out.warnings.length
                    ? `；注意：${out.warnings[0]}`
                    : ''
                setStatus(`已回退到「${cp.label || '存档'}」（恢复 ${out.restoredParagraphs} 段）`, warnNote ? 'warn' : 'ok', out.warnings || [])
                toast(`已回退到「${cp.label || '存档'}」（恢复 ${out.restoredParagraphs} 段${warnNote}）`)
                return out
            }

            // 回退前先自动保护当前工作簿状态，防止误回退后无法反悔
            setStatus('2/3 正在保存回滚前保护快照（防误回退）…', 'info')
            await nextFrame()
            try {
                const guard = sheetApi.captureWorkbookCheckpoint({
                    label: `回滚前保护（将退回 ${cp.label || '历史版本'}）`,
                    source: 'pre-restore'
                })
                await saveCheckpoint(guard)
            } catch { /* 当前文档异常或超限时仍允许继续执行用户指定的回退 */ }

            setStatus(
                restoreMode === 'values_only'
                    ? '3/3 正在极速恢复静态值（跳过公式）…'
                    : '3/3 正在校验公式并安全恢复工作簿…',
                'info'
            )
            await nextFrame()
            const out = sheetApi.restoreWorkbookCheckpoint(cp, { restoreMode })
            if (typeof refreshDocInfo === 'function') refreshDocInfo()
            await refreshAll()

            const details = []
            if (out.repairedFormulas > 0) details.push(`自动修复 ${out.repairedFormulas} 条历史乱码公式引用`)
            if (out.fallbackValueFormulas > 0) details.push(`${out.fallbackValueFormulas} 条失效/外部引用公式已安全退回静态值（未弹窗阻塞）`)
            if (out.skippedFormulas > 0) details.push(`已跳过 ${out.skippedFormulas} 条公式，仅恢复缓存静态值`)
            if (Array.isArray(out.warnings) && out.warnings.length) details.push(...out.warnings)
            if (out.extraSheetsRemaining?.length) details.push(`另有 ${out.extraSheetsRemaining.length} 张新建表需手动删除`)

            const tone = (out.fallbackValueFormulas > 0 || out.extraSheetsRemaining?.length) ? 'warn' : 'ok'
            const summary = `已回退到「${cp.label || '存档'}」（${out.restoredSheets.length} 张表 · ${out.restoredCells} 格${restoreMode === 'values_only' ? ' · 仅值模式' : ''}）`
            setStatus(summary, tone, details)
            toast(summary)
            return out
        } catch (err) {
            const msg = String(err?.message || err)
            setStatus(`回退失败：${msg}`, 'err')
            toast(`回退失败：${msg}`)
            if (typeof reportError === 'function') reportError('checkpoint:restore', msg)
            throw err
        } finally {
            setBusy(false)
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
        archiveFilterBar?.addEventListener('click', (e) => {
            const pill = e.target && e.target.closest ? e.target.closest('.af-pill') : null
            if (!pill) return
            sourceFilter = pill.getAttribute('data-filter') || 'all'
            render()
        })
        archiveSearchInput?.addEventListener('input', () => {
            searchQuery = archiveSearchInput.value || ''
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
                        const kind = inWord() ? 'word' : 'sheet'
                        const res = await clearCheckpoints({ doc, kind, keepPinned: true })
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
