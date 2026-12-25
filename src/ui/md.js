/**
 * md.js —— 轻量 Markdown 渲染
 *
 * 只覆盖模型实际会输出的那几种结构：标题、列表、表格、代码块、引用、粗斜体、链接。
 *
 * 为什么不用第三方库：
 *   面板跑在 WPS 内嵌浏览器里，多一个依赖就多一次「加载失败 → 面板白屏」的可能；
 *   而且这段代码要能在流式过程中被反复调用（每 300ms 一次），体积越小越好。
 *
 * 安全前提：**先转义、再排版**。转义之后所有 `<` `>` `&` 都已是实体，
 * 后面插入的标签才是唯一的真实标签，模型输出里的 HTML 不会被解析。
 */

/** HTML 转义（含双引号与单引号，杜绝属性值注入 XSS）。 */
export function escapeHtml(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;')
}

/**
 * 净化从历史会话恢复的 HTML（防御历史数据被篡改或旧版残留恶意标签/事件属性）。
 */
export function sanitizeSavedHtml(html) {
    let s = String(html ?? '')
    if (!s) return ''
    // 移除危险可执行标签及其内容（含 svg/math 等可承载 onload 的命名空间标签）
    s = s.replace(/<\s*(script|iframe|object|embed|style|base|meta|link|svg|math|form|template)\b[^>]*>[\s\S]*?<\s*\/\s*\1\s*>/gi, '')
    s = s.replace(/<\s*(script|iframe|object|embed|style|base|meta|link|svg|math|form|template)\b[^>]*\/?>/gi, '')
    // 移除所有内联 on* 事件属性（收敛循环 + 兼容空白/斜杠/引号紧贴，如 <img src="x"onerror="alert(1)">）
    let prev
    do {
        prev = s
        s = s.replace(/([\s/"'])on[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '$1')
    } while (s !== prev)
    // 阻断 href/src/xlink:href/formaction 中的危险协议（含无引号形式与 HTML 实体编码绕过）
    const isDangerousUri = (rawVal) => {
        const dec = String(rawVal || '')
            .replace(/&#x([0-9a-f]+);?/gi, (_, h) => String.fromCharCode(parseInt(h, 16) || 0))
            .replace(/&#(\d+);?/g, (_, d) => String.fromCharCode(parseInt(d, 10) || 0))
            .replace(/[\u0000-\u0020]+/g, '')
            .toLowerCase()
        return /^(?:javascript|vbscript|data:text\/html|data:image\/svg)/i.test(dec)
    }
    s = s.replace(/\b(href|src|formaction)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/gi, (m, attr, d, sq, uq) => {
        const val = d ?? sq ?? uq ?? ''
        return isDangerousUri(val) ? `${attr}="#"` : m
    })
    return s
}

/** 把 esc() 的结果还原回纯文本（用于升级旧会话里存的转义正文）。 */
export function decodeEntities(s) {
    return String(s ?? '')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&#39;/g, "'")
        .replace(/&amp;/g, '&')
}

const FENCE = /^\s*```\s*([\w#+.\-]*)\s*$/
const FENCE_END = /^\s*```\s*$/
const HEADING = /^(#{1,6})\s+(.*)$/
const HR = /^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/
const QUOTE = /^\s*>\s?/
const UL = /^\s*[-*+]\s+(.*)$/
const OL = /^\s*(\d{1,2})[.)]\s+(.*)$/

/** 表格分隔行：| --- | :--: | */
function isTableSep(line) {
    const t = String(line || '').trim()
    if (!t.includes('|')) return false
    const cells = t.replace(/^\|/, '').replace(/\|$/, '').split('|')
    if (!cells.length) return false
    return cells.every((c) => /^:?-{2,}:?$/.test(c.trim()) || /^:?-+:?$/.test(c.trim()))
}

function splitRow(line) {
    return String(line || '')
        .trim()
        .replace(/^\|/, '')
        .replace(/\|$/, '')
        .split('|')
        .map((c) => c.trim())
}

function alignOf(sep) {
    return splitRow(sep).map((c) => {
        const t = c.trim()
        const l = t.startsWith(':')
        const r = t.endsWith(':')
        if (l && r) return 'center'
        if (r) return 'right'
        if (l) return 'left'
        return ''
    })
}

/** 行内标记：`code` **粗** *斜* ~~删~~ [链接](url) */
function inline(s) {
    let out = escapeHtml(s)
    const codes = []
    // 先把行内代码抽走，避免里面的 * _ 被当成强调
    out = out.replace(/`([^`\n]+)`/g, (m, c) => {
        codes.push(c)
        return `\u0000${codes.length - 1}\u0000`
    })
    out = out.replace(/\*\*([^*\n]+)\*\*/g, '<strong>$1</strong>')
    out = out.replace(/(^|[^\w*])\*([^*\n]+)\*(?!\w)/g, '$1<em>$2</em>')
    out = out.replace(/~~([^~\n]+)~~/g, '<del>$1</del>')
    out = out.replace(
        /\[([^\]\n]{1,80})\]\((https?:\/\/[^\s)<>"']+?)\)/g,
        (m, label, url) => {
            // 拒绝含转义引号的恶意 URL，杜绝 href 属性逃逸
            if (/&quot;|&#39;/i.test(url)) return m
            return `<a href="${url}" target="_blank" rel="noopener noreferrer">${label}</a>`
        }
    )
    // 还原行内代码（内容已在转义之后取得，可直接用）
    out = out.replace(/\u0000(\d+)\u0000/g, (m, n) => `<code>${codes[Number(n)]}</code>`)
    return out
}

function codeBlock(code, lang) {
    const label = lang ? escapeHtml(lang) : '代码'
    return '<div class="code-block"><div class="code-head">' +
        `<span class="code-lang">${label}</span>` +
        '<button class="code-copy" type="button" title="复制这段代码">复制</button>' +
        `</div><pre><code>${escapeHtml(code)}</code></pre></div>`
}

function tableHtml(head, aligns, rows) {
    const cell = (tag, text, i) => {
        const a = aligns[i] ? ` style="text-align:${aligns[i]}"` : ''
        return `<${tag}${a}>${inline(text)}</${tag}>`
    }
    const thead = head.map((c, i) => cell('th', c, i)).join('')
    const tbody = rows
        .map((r) => `<tr>${head.map((_, i) => cell('td', r[i] ?? '', i)).join('')}</tr>`)
        .join('')
    return `<div class="md-table"><table><thead><tr>${thead}</tr></thead>` +
        (tbody ? `<tbody>${tbody}</tbody>` : '') + '</table></div>'
}

/**
 * 渲染入口。
 * @param {string} src Markdown 原文（未转义）
 * @returns {string} HTML
 */
export function mdRender(src) {
    const text = String(src ?? '').replace(/\r\n?/g, '\n')
    if (!text.trim()) return ''

    const out = []
    const lines = text.split('\n')
    let i = 0
    /* 段落缓冲：空行、标题、列表、表格都会把当前段落刷出去 */
    let para = []
    const flush = () => {
        if (!para.length) return
        out.push(`<p>${para.map((x) => inline(x)).join('<br>')}</p>`)
        para = []
    }

    while (i < lines.length) {
        const line = lines[i]

        // 围栏代码块（未闭合也照收，流式中途常见）
        const fence = FENCE.exec(line)
        if (fence) {
            flush()
            const buf = []
            i++
            while (i < lines.length && !FENCE_END.test(lines[i])) { buf.push(lines[i]); i++ }
            i++
            out.push(codeBlock(buf.join('\n'), fence[1]))
            continue
        }

        // 表格：当前行有竖线，下一行是分隔行
        if (line.includes('|') && i + 1 < lines.length && isTableSep(lines[i + 1])) {
            flush()
            const head = splitRow(line)
            const aligns = alignOf(lines[i + 1])
            i += 2
            const rows = []
            while (i < lines.length && lines[i].includes('|') && lines[i].trim()) {
                rows.push(splitRow(lines[i]))
                i++
            }
            out.push(tableHtml(head, aligns, rows))
            continue
        }

        // 标题
        const h = HEADING.exec(line)
        if (h) {
            flush()
            // 对话里 h1 太重，整体降两级
            const lv = Math.min(5, h[1].length + 2)
            out.push(`<h${lv} class="md-h">${inline(h[2])}</h${lv}>`)
            i++
            continue
        }

        // 分隔线
        if (HR.test(line)) {
            flush()
            out.push('<hr class="md-hr">')
            i++
            continue
        }

        // 引用
        if (QUOTE.test(line)) {
            flush()
            const buf = []
            while (i < lines.length && QUOTE.test(lines[i])) {
                buf.push(lines[i].replace(QUOTE, ''))
                i++
            }
            out.push(`<blockquote>${buf.map((x) => inline(x)).join('<br>')}</blockquote>`)
            continue
        }

        // 无序列表
        if (UL.test(line)) {
            flush()
            const items = []
            while (i < lines.length && UL.test(lines[i])) {
                items.push(inline(UL.exec(lines[i])[1]))
                i++
            }
            out.push(`<ul>${items.map((x) => `<li>${x}</li>`).join('')}</ul>`)
            continue
        }

        // 有序列表
        if (OL.test(line)) {
            flush()
            const items = []
            while (i < lines.length && OL.test(lines[i])) {
                items.push(inline(OL.exec(lines[i])[2]))
                i++
            }
            out.push(`<ol>${items.map((x) => `<li>${x}</li>`).join('')}</ol>`)
            continue
        }

        // 空行：断段
        if (!line.trim()) {
            flush()
            i++
            continue
        }

        para.push(line)
        i++
    }
    flush()
    return out.join('')
}
