/**
 * slash-menu.js —— 斜杠命令（/）与持久化自定义提示词模板
 *
 * 为 Sheet / Word 双宿主提供内置最佳实践指令，并支持用户自定义、编辑、删除模板。
 * 纯 DOM + 纯工具函数分离，便于单测直接校验过滤与展开逻辑。
 */

import { esc } from './metrics-ui.js'

export const BUILTIN_SHEET_TEMPLATES = [
    {
        id: 'bi_sheet_clean',
        cmd: '清洗',
        title: '脏数据体检与清洗',
        desc: 'audit_range 扫问题并按需转数值/去重',
        host: 'sheet',
        prompt: '请先调用 audit_range 对当前活动表做全面脏数据体检（检查重复行、文本型数字、首尾空格、缺失列）。列出发现的问题后，用 coerce_numbers 修正文本型数字，若有明确可安全修正的空格用 replace_cells 清理；涉及删行去重请先说明重复数再执行 remove_duplicates。'
    },
    {
        id: 'bi_sheet_summary',
        cmd: '汇总',
        title: '分组统计与汇总表',
        desc: 'profile_range 精准聚合后写入报表',
        host: 'sheet',
        prompt: '请根据当前工作簿结构，用 profile_range 对主数据表按主要分类列做分组统计（计数、求和、均值，注意若需加权平均请使用 wavg 并指定权重列），并将结果写入新的「汇总」工作表，做好表头加粗、数字格式与 auto_fit 列宽自适应。'
    },
    {
        id: 'bi_sheet_split',
        cmd: '拆分',
        title: '按列拆分为动态分表',
        desc: 'filter_to_sheet(splitBy, linkMode:"filter")',
        host: 'sheet',
        prompt: '请用 filter_to_sheet 按分组列将当前主表一键拆分为多张分表，优先使用 linkMode:"filter" 建立总表→分表动态溢出联动（严禁手写 SMALL(IF) 数组公式或大范围跨表公式）。完成后回报新建分表清单及是否成功动态联动。'
    },
    {
        id: 'bi_sheet_reconcile',
        cmd: '对账',
        title: '多表勾稽对账',
        desc: 'reconcile 定位差额与公式异常',
        host: 'sheet',
        prompt: '请用 reconcile 对当前工作簿的汇总表与各分表进行勾稽对账，并配合 lint_range 检查关键汇总公式是否存在硬编码、未锁区间或吞错。逐条报告一致项与差额位置，不要把未核对的项目写成已核验。'
    },
    {
        id: 'bi_sheet_chart',
        cmd: '图表',
        title: '智能生成规范图表',
        desc: '自动避开编号列与混合量纲单轴图',
        host: 'sheet',
        prompt: '请基于当前表数据用 manage_chart 创建清晰易读的图表：明确指定 categoryColumn 与 valueColumns（避开学号/编号列）；量纲悬殊的指标拆图或使用 combo 副轴；中文标签较多或较长优先用横向条形图 bar。完成后根据返回的 series/warnings 检查并微调。'
    },
    {
        id: 'bi_sheet_format',
        cmd: '美化',
        title: '标准报表排版美化',
        desc: '表头底色、数字格式、冻结首行、列宽自适应',
        host: 'sheet',
        prompt: '请先用 read_format 了解当前活动表的合并区与现有样式，在不改动任何数据与公式的前提下做专业报表美化：表头加粗居中浅灰底、数值统一格式与对齐、末行汇总加粗上边框、冻结首行，最后调用 auto_fit 避免文字被截断。'
    }
]

export const BUILTIN_WORD_TEMPLATES = [
    {
        id: 'bi_word_thesis',
        cmd: '论文',
        title: '学术论文分析与规范排版',
        desc: 'format_thesis 先 analyze + dryRun 再执行',
        host: 'word',
        prompt: '请先调用 format_thesis({ action:"analyze", profile:"general" }) 诊断当前文档结构与 GB/T 合规问题，再用 dryRun:true 预览 planDetails 和 conflicts。向我简要汇报发现的问题和将修改的范围，如有现有标题/页面设置/页眉页脚请优先保留。'
    },
    {
        id: 'bi_word_official',
        cmd: '公文',
        title: '公文标准格式排版',
        desc: 'apply_doc_preset("official") 预览与套用',
        host: 'word',
        prompt: '请先调用 apply_doc_preset({ preset:"official", dryRun:true }) 预览公文排版方案（纸张边距、标题层级、正文字体行距与页码），核对无误后执行排版，并调用 audit_doc 复核最终问题数。'
    },
    {
        id: 'bi_word_proofread',
        cmd: '校对',
        title: '开启修订留痕并全面校对',
        desc: 'track_changes + proofread_doc',
        host: 'word',
        prompt: '请先开启修订模式 track_changes({ action:"enable" })，再调用 proofread_doc({ mode:"formal", dryRun:true }) 全面扫描错别字、的得地、在再、叠词、标点混用与口语化表达。列出高置信度问题并说明建议，待我确认后再执行自动修复或添加批注。'
    },
    {
        id: 'bi_word_toc',
        cmd: '目录',
        title: '检查标题大纲并更新目录域',
        desc: 'insert_toc(inspect/insert) + 核验页码',
        host: 'word',
        prompt: '请先用 read_doc({ outlineOnly:true }) 检查标题大纲层级是否存在跳级或自动编号冲突，再调用 insert_toc({ action:"inspect" }) 查看现有目录域状态；如需重建或刷新目录，执行后再用 inspect 核验条目数与页码。'
    },
    {
        id: 'bi_word_fill',
        cmd: '填表',
        title: '模板占位符智能填槽',
        desc: '识别 {{占位符}}、下划线与表格标签',
        host: 'word',
        prompt: '请读取当前文档中的模板占位符、下划线填空与表格标签右邻格，整理出所有待填字段清单，并使用 smart_fill_field（多字段合并为 fields 批量）安全填写，严禁用 replace_doc_text 误删字段标签。'
    },
    {
        id: 'bi_word_pull',
        cmd: '拉数',
        title: '从 WPS 表格拉取数据写报告',
        desc: 'pull_sheet_data 读取并插入三线表',
        host: 'word',
        prompt: '请调用 pull_sheet_data({ action:"context" }) 查看当前已打开的 WPS 表格结构，读取关键汇总指标或分组统计后，用简洁准确的文字写入当前 Word 文档，并可用 pull_sheet_data({ action:"insert_table", tableStyle:"three_line" }) 直接插入规范三线表。'
    }
]

/**
 * 获取当前宿主可用的全部模板（自定义在前，内置在后）。
 * @param {'sheet'|'word'} host
 * @param {Array} [customTemplates]
 */
export function getTemplatesForHost(host, customTemplates = []) {
    const h = host === 'word' ? 'word' : 'sheet'
    const customs = (Array.isArray(customTemplates) ? customTemplates : [])
        .filter((t) => t && t.cmd && t.prompt && (!t.host || t.host === 'all' || t.host === h))
        .map((t) => ({
            id: t.id || `custom_${t.cmd}`,
            cmd: String(t.cmd).replace(/^\/+/, ''),
            title: String(t.title || t.cmd),
            desc: String(t.prompt).replace(/\s+/g, ' ').slice(0, 44),
            host: t.host || 'all',
            prompt: String(t.prompt),
            custom: true
        }))
    const builtins = (h === 'word' ? BUILTIN_WORD_TEMPLATES : BUILTIN_SHEET_TEMPLATES)
        .filter((b) => !customs.some((c) => c.cmd.toLowerCase() === b.cmd.toLowerCase()))
        .map((b) => ({ ...b, custom: false }))
    return [...customs, ...builtins]
}

/**
 * 按关键字过滤斜杠模板（匹配命令名、标题或简介）。
 * @param {Array} templates
 * @param {string} query
 */
export function filterSlashTemplates(templates, query = '') {
    const list = Array.isArray(templates) ? templates : []
    const q = String(query || '').trim().replace(/^\/+/, '').toLowerCase()
    if (!q) return list
    return list.filter((t) =>
        String(t.cmd || '').toLowerCase().includes(q) ||
        String(t.title || '').toLowerCase().includes(q) ||
        String(t.desc || '').toLowerCase().includes(q)
    )
}

/**
 * 展开以 `/命令` 开头的输入文本；未命中则返回原文。
 * @param {string} rawText
 * @param {Array} templates
 * @returns {{ expanded: boolean, cmd: string, prompt: string }}
 */
export function expandSlashCommand(rawText, templates = []) {
    const text = String(rawText || '').trim()
    if (!text.startsWith('/')) return { expanded: false, cmd: '', prompt: rawText }
    const m = /^\/([^\s/]+)(?:\s+([\s\S]*))?$/.exec(text)
    if (!m) return { expanded: false, cmd: '', prompt: rawText }
    const cmd = m[1].toLowerCase()
    const tail = String(m[2] || '').trim()
    const hit = (Array.isArray(templates) ? templates : [])
        .find((t) => t && String(t.cmd || '').toLowerCase() === cmd)
    if (!hit) return { expanded: false, cmd: '', prompt: rawText }
    const prompt = tail ? `${hit.prompt}\n\n补充要求：${tail}` : hit.prompt
    return { expanded: true, cmd: hit.cmd, prompt }
}

/**
 * 斜杠命令浮层与自定义模板弹窗控制器。
 */
export function createSlashMenu(ctx) {
    const { $, inputEl, isWordHost, getConfig, onSaveCustomTemplates, autoGrow, toast } = ctx

    const menuEl = $('slashMenu')
    const triggerBtn = $('btnSlashMenu')
    const tplModal = $('templateModal')
    const tplTitleEl = $('tplModalTitle')
    const tplCmdInput = $('tplCmdInput')
    const tplNameInput = $('tplNameInput')
    const tplHostSelect = $('tplHostSelect')
    const tplPromptInput = $('tplPromptInput')
    const btnCloseTpl = $('btnCloseTplModal')
    const btnCancelTpl = $('btnCancelTpl')
    const btnSaveTpl = $('btnSaveTpl')

    let activeIdx = 0
    let visibleItems = []
    let editingId = ''
    let openedByButton = false

    const curHost = () => (typeof isWordHost === 'function' && isWordHost() ? 'word' : 'sheet')
    const customList = () => {
        const cfg = typeof getConfig === 'function' ? getConfig() : null
        return Array.isArray(cfg?.customTemplates) ? cfg.customTemplates : []
    }

    function close() {
        openedByButton = false
        if (menuEl) menuEl.hidden = true
        visibleItems = []
        activeIdx = 0
    }

    function isOpen() {
        return !!(menuEl && !menuEl.hidden && visibleItems.length >= 0)
    }

    function render(query = '') {
        if (!menuEl) return
        const all = getTemplatesForHost(curHost(), customList())
        visibleItems = filterSlashTemplates(all, query)
        if (activeIdx >= visibleItems.length) activeIdx = Math.max(0, visibleItems.length - 1)

        const rows = visibleItems.map((t, i) => {
            const safeAttrId = esc(t.id).replace(/"/g, '&quot;').replace(/'/g, '&#39;')
            const ops = t.custom
                ? `<span class="slash-ops">` +
                  `<button class="slash-op" type="button" data-tpl-edit="${safeAttrId}" title="编辑">编辑</button>` +
                  `<button class="slash-op danger" type="button" data-tpl-del="${safeAttrId}" title="删除">删</button>` +
                  `</span>`
                : ''
            const badge = t.custom ? '<span class="slash-badge">自定义</span>' : ''
            return `<div class="slash-item${i === activeIdx ? ' active' : ''}" data-tpl-idx="${i}">` +
                `<div class="slash-item-head">` +
                `<code class="slash-cmd">/${esc(t.cmd)}</code>` +
                `<span class="slash-title">${esc(t.title)}</span>${badge}${ops}` +
                `</div>` +
                `<div class="slash-desc">${esc(t.desc)}</div>` +
                `</div>`
        }).join('')

        const empty = visibleItems.length ? '' : '<div class="slash-empty">没有匹配的指令，可点击下方新建自定义模板</div>'
        const foot =
            `<div class="slash-foot">` +
            `<button class="slash-foot-btn" type="button" data-tpl-new="1">＋ 新建自定义模板</button>` +
            (inputEl && inputEl.value.trim() && !inputEl.value.trim().startsWith('/')
                ? `<button class="slash-foot-btn" type="button" data-tpl-save-cur="1">存当前输入为模板</button>`
                : '') +
            `</div>`

        menuEl.innerHTML = `<div class="slash-list">${rows}${empty}</div>${foot}`
        menuEl.hidden = false
        const activeEl = menuEl.querySelector('.slash-item.active')
        if (activeEl && typeof activeEl.scrollIntoView === 'function') {
            activeEl.scrollIntoView({ block: 'nearest' })
        }
    }

    function selectItem(idx) {
        const item = visibleItems[idx]
        if (!item || !inputEl) return
        inputEl.value = item.prompt
        if (typeof autoGrow === 'function') autoGrow()
        close()
        inputEl.focus()
        try {
            const len = inputEl.value.length
            inputEl.setSelectionRange(len, len)
        } catch { /* ignore */ }
    }

    function openTemplateModal(opt = {}) {
        close()
        if (!tplModal) return
        editingId = opt.id || ''
        if (tplTitleEl) tplTitleEl.textContent = editingId ? '编辑自定义模板' : '新建自定义模板'
        if (tplCmdInput) tplCmdInput.value = opt.cmd || ''
        if (tplNameInput) tplNameInput.value = opt.title || ''
        if (tplHostSelect) tplHostSelect.value = opt.host || curHost()
        if (tplPromptInput) tplPromptInput.value = opt.prompt || ''
        tplModal.hidden = false
        if (tplCmdInput) tplCmdInput.focus()
    }

    function closeTemplateModal() {
        if (tplModal) tplModal.hidden = true
        editingId = ''
    }

    function saveTemplateFromModal() {
        const cmd = String(tplCmdInput?.value || '').trim().replace(/^\/+/, '').replace(/\s+/g, '')
        const title = String(tplNameInput?.value || '').trim() || cmd
        const host = tplHostSelect?.value === 'sheet' || tplHostSelect?.value === 'word' ? tplHostSelect.value : 'all'
        const prompt = String(tplPromptInput?.value || '').trim()
        if (!cmd) {
            if (toast) toast('请填写命令名（如：月报）')
            tplCmdInput?.focus()
            return
        }
        if (!prompt) {
            if (toast) toast('请填写模板提示词内容')
            tplPromptInput?.focus()
            return
        }
        const cur = customList().slice()
        const dup = cur.find((x) => String(x.cmd || '').toLowerCase() === cmd.toLowerCase() && x.id !== editingId)
        if (dup) {
            if (toast) toast(`已存在同名自定义命令 /${cmd}`)
            return
        }
        if (editingId) {
            const idx = cur.findIndex((x) => x.id === editingId)
            if (idx >= 0) cur[idx] = { ...cur[idx], cmd, title, host, prompt }
            else cur.unshift({ id: editingId, cmd, title, host, prompt })
        } else {
            cur.unshift({ id: `tpl_${Date.now().toString(36)}`, cmd, title, host, prompt })
        }
        if (typeof onSaveCustomTemplates === 'function') onSaveCustomTemplates(cur)
        closeTemplateModal()
        if (toast) toast(`已保存模板 /${cmd}`)
    }

    function handleKeydown(e) {
        if (!menuEl || menuEl.hidden) return false
        if (e.key === 'Escape') {
            e.preventDefault()
            close()
            return true
        }
        if (!visibleItems.length) return false
        if (e.key === 'ArrowDown') {
            e.preventDefault()
            activeIdx = (activeIdx + 1) % visibleItems.length
            const nodes = menuEl.querySelectorAll('.slash-item')
            nodes.forEach((n, i) => n.classList.toggle('active', i === activeIdx))
            nodes[activeIdx]?.scrollIntoView?.({ block: 'nearest' })
            return true
        }
        if (e.key === 'ArrowUp') {
            e.preventDefault()
            activeIdx = (activeIdx - 1 + visibleItems.length) % visibleItems.length
            const nodes = menuEl.querySelectorAll('.slash-item')
            nodes.forEach((n, i) => n.classList.toggle('active', i === activeIdx))
            nodes[activeIdx]?.scrollIntoView?.({ block: 'nearest' })
            return true
        }
        if (e.key === 'Tab') {
            e.preventDefault()
            selectItem(activeIdx)
            return true
        }
        if (e.key === 'Enter' && !e.shiftKey) {
            // 若用户只打了精确命令并准备传补充参数（如 "/论文 保留页边距"），交回 send() 自动展开
            const val = String(inputEl?.value || '')
            if (/^\/[^\s/]+\s+/.test(val)) {
                close()
                return false
            }
            e.preventDefault()
            selectItem(activeIdx)
            return true
        }
        return false
    }

    function onInput() {
        if (!inputEl || !menuEl) return
        const val = inputEl.value || ''
        const m = /^\/([^\s\n/]*)$/.exec(val)
        if (m) {
            openedByButton = false
            activeIdx = 0
            render(m[1])
        } else if (!openedByButton) {
            close()
        }
    }

    function bind() {
        if (inputEl) inputEl.addEventListener('input', onInput)
        if (triggerBtn) {
            triggerBtn.addEventListener('click', (e) => {
                e.stopPropagation()
                if (menuEl && !menuEl.hidden) {
                    close()
                } else {
                    openedByButton = true
                    activeIdx = 0
                    render('')
                }
            })
        }
        if (menuEl) {
            menuEl.addEventListener('click', (e) => {
                e.stopPropagation()
                const target = e.target instanceof Element ? e.target : null
                if (!target) return
                const editBtn = target.closest('[data-tpl-edit]')
                if (editBtn) {
                    const id = editBtn.getAttribute('data-tpl-edit') || ''
                    const found = customList().find((x) => x.id === id)
                    if (found) openTemplateModal(found)
                    return
                }
                const delBtn = target.closest('[data-tpl-del]')
                if (delBtn) {
                    const id = delBtn.getAttribute('data-tpl-del') || ''
                    const next = customList().filter((x) => x.id !== id)
                    if (typeof onSaveCustomTemplates === 'function') onSaveCustomTemplates(next)
                    if (toast) toast('已删除自定义模板')
                    render(openedByButton ? '' : (inputEl?.value || ''))
                    return
                }
                if (target.closest('[data-tpl-new]')) {
                    openTemplateModal()
                    return
                }
                if (target.closest('[data-tpl-save-cur]')) {
                    openTemplateModal({ prompt: String(inputEl?.value || '').trim() })
                    return
                }
                const row = target.closest('[data-tpl-idx]')
                if (row) {
                    const idx = Number(row.getAttribute('data-tpl-idx'))
                    if (Number.isFinite(idx)) selectItem(idx)
                }
            })
        }
        btnCloseTpl?.addEventListener('click', closeTemplateModal)
        btnCancelTpl?.addEventListener('click', closeTemplateModal)
        btnSaveTpl?.addEventListener('click', saveTemplateFromModal)
        tplModal?.addEventListener('click', (e) => {
            if (e.target === tplModal) closeTemplateModal()
        })
    }

    return { bind, close, isOpen, handleKeydown, openTemplateModal, closeTemplateModal }
}
