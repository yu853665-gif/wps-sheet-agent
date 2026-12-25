/**
 * run-progress.js —— 长任务结构化进度清单与断点续跑
 *
 * 兼容旧版 session.run = { at, steps, done } 结构；新增 prompt / host / plan / status / stopReason，
 * 确保主动停止、执行异常、轮次上限、防震荡中止及页面重载中断均可从断点清晰续跑。
 */
import { esc } from './metrics-ui.js'

/** 最多保留的步骤条数（超出丢最早的，保证越接近断点的记录越完整）。 */
export const RUN_MAX_STEPS = 80

const STATUS_LABEL = {
    aborted: '已主动停止',
    error: '执行异常中断',
    max_rounds: '达到轮次上限',
    breaker: '防震荡已中止',
    running: '上次执行中断',
    hallucination_blocked: '未执行工具已拦截'
}

/** 创建新一轮任务执行记录。 */
export function createRunState(prompt = '', host = 'sheet') {
    return {
        at: new Date().toISOString(),
        prompt: String(prompt || '').replace(/\s+/g, ' ').trim().slice(0, 240),
        host: host === 'word' ? 'word' : 'sheet',
        plan: [],
        steps: [],
        status: 'running',
        stopReason: '',
        done: false
    }
}

/** 写入结构化计划步骤（最多 8 项）。 */
export function setRunPlan(run, steps) {
    if (!run || typeof run !== 'object') return
    const list = Array.isArray(steps) ? steps : []
    run.plan = list
        .map((s) => {
            if (typeof s === 'string') return { text: s.trim().slice(0, 120), status: 'pending' }
            if (s && typeof s.text === 'string' && s.text.trim()) {
                return { text: s.text.trim().slice(0, 120), status: s.status || 'pending' }
            }
            return null
        })
        .filter(Boolean)
        .slice(0, 8)
}

/** 一步的短描述：`write_range 汇总!B4`。 */
export function stepLabel(s) {
    if (!s) return ''
    return s.addr ? `${s.tool} ${s.addr}` : String(s.tool || '')
}

function shortTime(iso) {
    try {
        return new Date(iso).toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' })
    } catch { return '' }
}

/**
 * 记录一次工具调用执行结果。
 * @param {object} run
 * @param {string} name
 * @param {object} args
 * @param {object} result
 * @param {boolean} [mutated=false]
 */
export function recordRunStep(run, name, args, result, mutated = false) {
    if (!run || typeof run !== 'object') return
    if (!Array.isArray(run.steps)) run.steps = []
    const a = args || {}
    const r = result || {}
    const addr = a.address || a.total || a.from || a.out || a.target ||
        (Array.isArray(a.sheets) ? a.sheets.join('、') : '') ||
        (a.match ? String(a.match).slice(0, 40) : '') ||
        (Number.isFinite(a.paraIndex) ? `P${a.paraIndex}` : '')
    const ok = !r.error
    run.steps.push({
        tool: String(name || ''),
        ...(addr ? { addr: String(addr).slice(0, 90) } : {}),
        ok,
        mutated: !!mutated,
        ...(r.error ? { err: String(r.error).slice(0, 120) } : {})
    })
    if (run.steps.length > RUN_MAX_STEPS) {
        run.steps.splice(0, run.steps.length - RUN_MAX_STEPS)
    }

    // 轻量推进计划条目状态：有写入或明确报错时推进当前首个 pending 项
    if (Array.isArray(run.plan) && run.plan.length) {
        const idx = run.plan.findIndex((p) => p.status === 'pending' || p.status === 'in_progress')
        if (idx >= 0) {
            if (!ok) {
                run.plan[idx].status = 'failed'
            } else if (mutated || run.steps.length >= (idx + 1) * 2) {
                run.plan[idx].status = 'done'
                if (idx + 1 < run.plan.length && run.plan[idx + 1].status === 'pending') {
                    run.plan[idx + 1].status = 'in_progress'
                }
            } else if (run.plan[idx].status === 'pending') {
                run.plan[idx].status = 'in_progress'
            }
        }
    }

    run.done = false
}

/**
 * 结束本轮运行记录。
 * 只有 status === 'completed' 才标记 done: true，其余中断状态保留 done: false 供用户续跑。
 */
export function finalizeRun(run, status = 'completed', stopReason = '') {
    if (!run || typeof run !== 'object') return
    const next = STATUS_LABEL[status] || status === 'completed' ? status : 'error'
    run.status = next
    run.stopReason = String(stopReason || '').slice(0, 200)
    run.finishedAt = new Date().toISOString()
    run.done = next === 'completed'
    if (Array.isArray(run.plan)) {
        for (const p of run.plan) {
            if (next === 'completed' && (p.status === 'pending' || p.status === 'in_progress')) {
                p.status = 'done'
            } else if (next !== 'completed' && p.status === 'in_progress') {
                p.status = next === 'error' ? 'failed' : 'pending'
            }
        }
    }
}

function buildLiveProgressHtml(run) {
    const plan = Array.isArray(run?.plan) ? run.plan : []
    const steps = Array.isArray(run?.steps) ? run.steps : []
    const okCount = steps.filter((s) => s.ok).length
    const badCount = steps.length - okCount
    const donePlan = plan.filter((p) => p.status === 'done').length
    const summaryMeta = plan.length
        ? `计划 ${donePlan}/${plan.length} · 已执行 ${steps.length} 步${badCount ? `（${badCount} 失败）` : ''}`
        : `已执行 ${steps.length} 步（${okCount} 成功${badCount ? `，${badCount} 失败` : ''}）`
    const safePlanStatus = (st) => (['pending', 'in_progress', 'done', 'failed'].includes(st) ? st : 'pending')
    const planItems = plan.length
        ? `<ul class="rp-list">${plan.map((p) => {
            const st = safePlanStatus(p.status)
            const sym = st === 'done' ? '✓' : (st === 'failed' ? '✗' : (st === 'in_progress' ? '…' : '○'))
            return `<li class="rp-item rp-${st}"><span class="rp-ic">${sym}</span><span>${esc(p.text)}</span></li>`
        }).join('')}</ul>`
        : ''
    return (
        `<div class="rp-head"><span class="rp-title">任务进度</span><span class="rp-meta">${esc(summaryMeta)}</span></div>` +
        planItems
    )
}

/** 创建过程容器内嵌的实时进度条元素。 */
export function renderLiveProgressEl(run) {
    const el = document.createElement('div')
    el.className = 'run-progress'
    el.innerHTML = buildLiveProgressHtml(run)
    return el
}

/** 增量刷新实时进度条内容。 */
export function updateLiveProgressEl(el, run) {
    if (!el || !run) return
    el.innerHTML = buildLiveProgressHtml(run)
}

/**
 * 判断 run 是否需要渲染断点续跑卡片（兼容旧版无 status 字段的 run）。
 */
export function isRunResumable(run) {
    if (!run || typeof run !== 'object' || run.done) return false
    const steps = Array.isArray(run.steps) ? run.steps : []
    const plan = Array.isArray(run.plan) ? run.plan : []
    const status = run.status || 'running'
    return steps.length > 0 || plan.length > 0 || status !== 'running'
}

/**
 * 在对话流末尾渲染断点续跑卡片。
 * @param {HTMLElement} chatEl
 * @param {object} run
 * @returns {HTMLElement|null}
 */
export function renderRunRecovery(chatEl, run) {
    if (!chatEl || !isRunResumable(run)) return null
    for (const old of chatEl.querySelectorAll('.msg.recovery')) old.remove()

    const steps = Array.isArray(run.steps) ? run.steps : []
    const plan = Array.isArray(run.plan) ? run.plan : []
    const okCount = steps.filter((s) => s.ok).length
    const bad = steps.length - okCount
    const last = steps[steps.length - 1]
    const when = shortTime(run.finishedAt || run.at)
    const statusKey = run.status || 'running'
    const badge = STATUS_LABEL[statusKey] || '上次执行中断'

    const goalHtml = run.prompt
        ? `<div class="recover-goal">目标：${esc(run.prompt.slice(0, 120))}${run.prompt.length > 120 ? '…' : ''}</div>`
        : ''

    const safePlanStatus = (st) => (['pending', 'in_progress', 'done', 'failed'].includes(st) ? st : 'pending')
    const planHtml = plan.length
        ? `<ul class="rp-list recover-plan">${plan.map((p) => {
            const st = safePlanStatus(p.status)
            const sym = st === 'done' ? '✓' : (st === 'failed' ? '✗' : (st === 'in_progress' ? '…' : '○'))
            return `<li class="rp-item rp-${st}"><span class="rp-ic">${sym}</span><span>${esc(p.text)}</span></li>`
        }).join('')}</ul>`
        : ''

    const stepHtml = steps.length
        ? `${steps.length} 步已执行（${bad ? `<b class="bad">${bad} 步失败</b>` : '全部成功'}）` +
          `${last ? `，最后一步是 <code>${esc(stepLabel(last))}</code>` : ''}${when ? ` · ${esc(when)}` : ''}。`
        : `尚未执行工具调用${when ? ` · ${esc(when)}` : ''}。`

    const reasonHtml = run.stopReason && run.stopReason !== statusKey
        ? `<div class="recover-reason">原因：${esc(run.stopReason)}</div>`
        : ''

    const noun = run.host === 'word' ? '文档' : '表格'
    const wrap = document.createElement('div')
    wrap.className = 'msg recovery'
    wrap.innerHTML =
        '<div class="recover-card">' +
        `<div class="recover-h"><span class="recover-dot"></span>${esc(badge)}</div>` +
        goalHtml +
        `<div class="recover-b">${stepHtml}</div>` +
        reasonHtml +
        planHtml +
        `<div class="recover-note">已生效的改动保留在${noun}中。点「从断点接着做」会先核对当前状态，跳过已完成写入，继续未完成部分。</div>` +
        '<div class="recover-actions">' +
        '<button class="btn primary recover-btn" type="button" data-act="resume">从断点接着做</button>' +
        '<button class="btn recover-dismiss" type="button" data-act="dismiss-recovery">忽略</button>' +
        '</div>' +
        '</div>'
    chatEl.appendChild(wrap)
    return wrap
}

/**
 * 拼装发给模型的断点续跑提示词：带原始目标、中断原因、已执行步骤（明确禁重复写）、最后报错与剩余计划。
 * @param {object} run
 * @returns {string}
 */
export function buildResumePrompt(run) {
    if (!run || typeof run !== 'object') return '请先检查当前状态再继续。'
    const steps = Array.isArray(run.steps) ? run.steps : []
    const plan = Array.isArray(run.plan) ? run.plan : []
    const noun = run.host === 'word' ? '文档' : '表格'
    const statusLabel = STATUS_LABEL[run.status || 'running'] || '中断'
    const recent = steps.slice(-8)
    const skipped = Math.max(0, steps.length - recent.length)
    const succeededWrites = steps.filter((s) => s.ok && s.mutated).map(stepLabel)
    const lastErr = [...steps].reverse().find((s) => !s.ok && s.err)
    const remainingPlan = plan.filter((p) => p.status !== 'done').map((p) => p.text)

    const parts = [`（断点续跑：上一次任务因「${statusLabel}」停在第 ${steps.length} 步${run.stopReason && run.stopReason !== run.status ? `（${run.stopReason}）` : ''}。`]
    if (run.prompt) parts.push(`原始目标：${run.prompt}`)
    if (recent.length) {
        const lines = recent.map((s) =>
            `${s.ok ? '✓' : '✗'} ${stepLabel(s)}${s.err ? `（${s.err.slice(0, 60)}）` : ''}`
        )
        parts.push((skipped > 0 ? `前面还有 ${skipped} 步，最近执行：` : '已执行步骤：') + lines.join('；') + '。')
    }
    if (succeededWrites.length) {
        parts.push(`以下写入已经成功生效，不要重复执行：${[...new Set(succeededWrites)].slice(-8).join('；')}。`)
    }
    if (lastErr) {
        parts.push(`最后一次报错：${stepLabel(lastErr)} — ${lastErr.err}`)
    }
    if (remainingPlan.length) {
        parts.push(`未完成的计划项：${remainingPlan.join('；')}。`)
    }
    parts.push(`请先读取相关区域核对当前${noun}状态，再从断点继续完成剩余部分。）`)
    return parts.join('\n')
}
