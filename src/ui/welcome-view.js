/**
 * welcome-view.js —— 任务窗格空会话落地页（表格 / 文档双宿主快捷入口）
 *
 * 从 taskpane.js 拆出，保持 taskpane.js 聚焦于事件协调与发送流。
 */

import { esc, escAttr } from './metrics-ui.js'

export const BRAND_SVG = '<svg viewBox="0 0 24 24" width="22" height="22" fill="none">' +
    '<rect x="3" y="4.5" width="18" height="15" rx="3" stroke="currentColor" stroke-width="1.7"/>' +
    '<path d="M3 9.6h18M8.6 9.6v9.9M14.2 9.6v9.9" stroke="currentColor" stroke-width="1.1" opacity=".38"/>' +
    '<path d="M5.6 13.1h1.4M11 15.7h3.4" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"/>' +
    '</svg>'

export const QUICK_ACTIONS = [
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><circle cx="10.5" cy="10.5" r="5.6" stroke="currentColor" stroke-width="1.7"/><path d="m15 15 4.2 4.2" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '看看这张表',
        desc: '读表头、认类型、标出可疑数据',
        prompt: '先看一下当前这张表，说明每个表是干什么的、每列是什么，有没有明显问题'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><path d="M6 5.5h6M6 12h5M6 18.5h6" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/><path d="M17.5 8.5 14 16" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '写一个公式',
        desc: '写入后立刻回读核对',
        prompt: '帮我把公式写进去，写完核对一下结果'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><path d="M12 4.5v10m0 0-3.8-3.8M12 14.5l3.8-3.8" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/><path d="M5 19.5h14" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '整列填充',
        desc: '按行套用同一个写法',
        prompt: '把 D 列按行填充成同一套公式，套到有数据的最后一行'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><rect x="3.5" y="4" width="7.5" height="6.5" rx="1.6" stroke="currentColor" stroke-width="1.6"/><rect x="13" y="13.5" width="7.5" height="6.5" rx="1.6" stroke="currentColor" stroke-width="1.6"/><path d="M11 7.2h3.2a2 2 0 0 1 2 2v4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/></svg>',
        title: '汇总到新表',
        desc: '分组统计，结果落到表里',
        prompt: '按部门统计人数和合计，结果写到一张新表'
    }
]

export const WORD_QUICK_ACTIONS = [
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><circle cx="10.5" cy="10.5" r="5.6" stroke="currentColor" stroke-width="1.7"/><path d="m15 15 4.2 4.2" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '体检与中文校对',
        desc: '查错别字、的得地、跳级标题与空行',
        prompt: '先运行 audit_doc 全面体检，再执行 proofread_doc({ mode:"formal" }) 校对错别字与标点问题并给出修复清单'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><path d="M5 6.5h14M5 12h10M5 17.5h12" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '论文与公文专项排版',
        desc: 'GB/T 7713/7714 论文分析、三线表与预设',
        prompt: '若当前是论文请先运行 format_thesis({ action:"analyze", profile:"general" }) 诊断结构与 GB/T 规范问题并预览排版；若为公文请先预览 apply_doc_preset({ preset:"official", dryRun:true })'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><rect x="4" y="4" width="16" height="16" rx="2" stroke="currentColor" stroke-width="1.7"/><path d="M8 9h8M8 13h5M8 17h3" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
        title: '模板智能填槽',
        desc: '识别占位符、下划线、表格邻格与书签',
        prompt: '先用 find_positions 和 manage_bookmarks({ action:"list" }) 检查文档里待填写的模板字段和书签位置'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><path d="M4 20h4l10.5-10.5a2 2 0 0 0-2.8-2.8L5.2 17.2 4 20Z" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/></svg>',
        title: '修订留痕与批注',
        desc: '开启修订模式并审阅/回复批注',
        prompt: '先开启修订模式 track_changes({ action:"enable" })，再查看当前修订和批注清单并润色选中段落'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><path d="M4 6h16M4 10.5h16M4 18h16" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/><path d="M4 6v12M20 6v12" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" opacity=".4"/></svg>',
        title: '三线表与表格管理',
        desc: '美化现有表格、排序、增删行列与导CSV',
        prompt: '先用 manage_word_table({ action:"list" }) 查看文档内所有表格，并将第 1 个表格美化为学术三线表'
    },
    {
        icon: '<svg viewBox="0 0 24 24" width="14" height="14" fill="none"><rect x="3.5" y="4" width="7.5" height="6.5" rx="1.6" stroke="currentColor" stroke-width="1.6"/><rect x="13" y="13.5" width="7.5" height="6.5" rx="1.6" stroke="currentColor" stroke-width="1.6"/><path d="M11 7.2h3.2a2 2 0 0 1 2 2v4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/></svg>',
        title: '从隔壁表格写报告',
        desc: '跨应用拉取 WPS 表格汇总并插表',
        prompt: '从当前打开的 WPS 表格拉取部门汇总数据，在文档末尾新增章节并插入现代风格汇总表格'
    }
]

/**
 * 构建欢迎页 DOM 元素。
 * @param {{ inWord: boolean, needsKey: boolean }} opt
 */
export function buildWelcomeElement({ inWord, needsKey }) {
    const wrap = document.createElement('div')
    wrap.className = 'welcome'
    const setupTip = needsKey
        ? '<button class="setup-tip" type="button" data-act="settings">' +
          '<span class="setup-tip-t">还没配置 API Key</span>' +
          '<span class="setup-tip-d">点这里填服务商和密钥，填完就能直接提问</span>' +
          '</button>'
        : ''
    const list = inWord ? WORD_QUICK_ACTIONS : QUICK_ACTIONS
    const cards = list.map((a, i) =>
        `<button class="qa" type="button" data-prompt="${escAttr(a.prompt)}" style="--i:${i}">` +
        `<span class="qa-ico">${a.icon}</span>` +
        `<span class="qa-t">${esc(a.title)}</span>` +
        `<span class="qa-d">${esc(a.desc)}</span>` +
        `<span class="qa-n">0${i + 1}</span>` +
        '<span class="qa-go" aria-hidden="true">→</span>' +
        '</button>').join('')
    wrap.innerHTML =
        `<div class="welcome-mark">${BRAND_SVG}</div>` +
        `<h1>${inWord ? '文档 Agent' : '表格 Agent'}</h1>` +
        `<p class="welcome-sub">${inWord
            ? '大纲排版、公文预设、智能填模板、三线表编辑、中文校对修订与表格拉数写报告，全在一个对话框里完成。'
            : '先看清，再动手。读表、改表、核对数字，都在这一个对话框里完成。'}</p>` +
        setupTip +
        `<div class="qa-grid">${cards}</div>` +
        `<p class="welcome-foot">${inWord
            ? '选中任意段落文本后再提问，会自动带上选中文本'
            : '选中单元格后再提问，会自动带上选区地址'}</p>`
    return wrap
}
