/**
 * fact-card.js —— 工具事实回执卡（显示在助手回复上方，由工具真实回执直出）
 *
 * 目的：把「实际改了哪几张表/多少格、是否有备份、有哪些未核验/失败/告警项、
 * 模型口头总结是否与工具回执冲突」交给前端直接渲染，避免只听模型口头总结。
 */
import { esc } from './metrics-ui.js'

const VERIFY_LABELS = {
    ok: '已通过',
    warn: '有提醒',
    unverified: '未核验',
    fail: '不一致'
}

/**
 * 判断本轮事实回执是否值得展示卡片（纯聊天或无写/无核验/无异常的轻量读取不打扰）。
 * @param {object} factSummary
 * @returns {boolean}
 */
export function shouldShowFactCard(factSummary) {
    return !!(factSummary && typeof factSummary === 'object' && factSummary.severity && factSummary.severity !== 'none')
}

/**
 * 生成工具事实回执卡 HTML（全部外部文本经 esc 转义）。
 * @param {object} fs
 * @returns {string}
 */
export function buildFactCardHtml(fs) {
    if (!shouldShowFactCard(fs)) return ''
    const sev = ['ok', 'warn', 'danger'].includes(fs.severity) ? fs.severity : 'ok'
    const badges = []
    if (fs.writeCalls > 0) badges.push(`<span class="fc-badge fc-write">写入 ${Number(fs.writeCalls)}</span>`)
    if (fs.readCalls > 0) badges.push(`<span class="fc-badge fc-read">只读 ${Number(fs.readCalls)}</span>`)
    if (fs.failedCalls > 0) badges.push(`<span class="fc-badge fc-err">失败 ${Number(fs.failedCalls)}</span>`)
    const backups = Array.isArray(fs.backups) ? fs.backups : []
    if (backups.length > 0) badges.push(`<span class="fc-badge fc-bk">备份 ${backups.length}</span>`)
    const verifications = Array.isArray(fs.verifications) ? fs.verifications : []
    if (verifications.some((v) => v.status === 'unverified')) {
        badges.push('<span class="fc-badge fc-err">未核验</span>')
    } else if (verifications.some((v) => v.status === 'fail')) {
        badges.push('<span class="fc-badge fc-err">核验不符</span>')
    }
    const contradictions = Array.isArray(fs.contradictions) ? fs.contradictions : []
    if (contradictions.length > 0) {
        badges.push('<span class="fc-badge fc-err">回执冲突</span>')
    }

    const rows = []
    const mods = Array.isArray(fs.modifiedTargets) ? fs.modifiedTargets : []
    if (mods.length > 0) {
        const shown = mods.slice(0, 6).map((m) => esc(m.label || m.address || m.tool || ''))
        const tail = mods.length > 6 ? ` 等 ${mods.length} 项` : ''
        rows.push(
            `<div class="fc-row"><span class="fc-k">实际改动</span>` +
            `<span class="fc-v">${shown.join(' · ')}${esc(tail)}</span></div>`
        )
    }

    if (backups.length > 0) {
        const shown = backups.slice(0, 3).map((b) => `<code>${esc(b)}</code>`).join(' ')
        const tail = backups.length > 3 ? ` 等 ${backups.length} 份` : ''
        rows.push(
            `<div class="fc-row"><span class="fc-k">已留备份</span>` +
            `<span class="fc-v">${shown}${esc(tail)}</span></div>`
        )
    }

    if (verifications.length > 0) {
        const items = verifications.slice(0, 4).map((v) => {
            const st = VERIFY_LABELS[v.status] ? v.status : 'warn'
            return `<span class="fc-pill fc-pill-${st}">${esc(VERIFY_LABELS[st])}</span> ${esc(v.label || v.tool)}`
        }).join('<br>')
        rows.push(
            `<div class="fc-row"><span class="fc-k">核验回执</span>` +
            `<span class="fc-v">${items}</span></div>`
        )
    }

    const alerts = []
    for (const c of contradictions) {
        alerts.push(`<strong>回执冲突：</strong>${esc(c.note || c.issue || '')}`)
    }
    const warnings = Array.isArray(fs.warnings) ? fs.warnings : []
    for (const w of warnings.slice(0, 4)) {
        alerts.push(esc(w))
    }
    if (alerts.length > 0) {
        rows.push(
            `<div class="fc-row fc-row-alert"><span class="fc-k">告警对账</span>` +
            `<span class="fc-v">${alerts.join('<br>')}</span></div>`
        )
    }

    const bodyHtml = rows.length ? `<div class="fc-body">${rows.join('')}</div>` : ''
    return (
        `<div class="fact-card fact-${sev}" data-fact-severity="${sev}">` +
        `<div class="fc-head"><span class="fc-dot"></span><span class="fc-title">工具事实回执</span>` +
        `<span class="fc-badges">${badges.join('')}</span></div>` +
        bodyHtml +
        `</div>`
    )
}

/**
 * 将工具事实回执卡挂在助手消息气泡正上方（不污染 .bubble 正文 HTML）。
 * @param {HTMLElement} bubble 助手 .bubble 元素
 * @param {object} factSummary buildTurnFactSummary() 输出
 * @param {Function} [touchSession] 实时回合传入以持久化 m.factSummary；历史重建时可省略
 * @returns {HTMLElement|null}
 */
export function attachFactCard(bubble, factSummary, touchSession) {
    if (!shouldShowFactCard(factSummary)) return null
    const wrap = bubble && bubble.parentElement
    if (!wrap) return null
    const old = wrap.querySelector('.fact-card')
    if (old) old.remove()

    const html = buildFactCardHtml(factSummary)
    if (!html) return null
    const holder = document.createElement('div')
    holder.innerHTML = html
    const card = holder.firstElementChild
    if (!card) return null

    wrap.insertBefore(card, bubble)

    if (bubble._entry && typeof touchSession === 'function') {
        bubble._entry.factSummary = factSummary
        touchSession()
    }
    return card
}
