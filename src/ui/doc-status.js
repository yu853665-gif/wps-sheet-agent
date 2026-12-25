/**
 * doc-status.js —— 顶部宿主/文档状态横幅渲染
 *
 * 从 taskpane.js 拆出：统一处理演示模式、浏览器预览、未打开文档与只读/受保护横幅。
 */

/**
 * 根据当前宿主与文档状态刷新顶部状态横幅。
 *
 * @param {HTMLElement|null} statusBannerEl
 * @param {object} info
 * @param {{ isWordHost: Function, isMockHost: Function }} ctx
 */
export function renderStatusBanner(statusBannerEl, info, { isWordHost, isMockHost }) {
    if (!statusBannerEl) return
    const inWord = isWordHost()
    if (isMockHost()) {
        const mock = window.__wpsMock
        const ro = !!(mock && mock.readOnly)
        const noDoc = !info || !info.open
        statusBannerEl.className = `status-banner ${ro || noDoc ? 'warn' : 'mock'}`
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            `<span>${inWord
                ? (noDoc ? 'Word 演示 · 无文档' : (ro ? 'Word 演示 · 只读（写入将被拦截）' : 'Word 演示 · 内存文档'))
                : (noDoc ? '演示模式 · 无文档' : (ro ? '演示模式 · 当前只读（写入将被拦截）' : '演示模式 · 内存工作簿'))}</span></div>` +
            '<div class="banner-actions">' +
            `<button class="banner-btn${ro ? ' active' : ''}" type="button" data-mock="readonly">${ro ? '取消只读' : '模拟只读'}</button>` +
            '<button class="banner-btn" type="button" data-mock="sel">切换选区</button>' +
            `<button class="banner-btn${noDoc ? ' active' : ''}" type="button" data-mock="open">${noDoc ? (inWord ? '打开文档' : '打开表') : (inWord ? '模拟无文档' : '模拟无表')}</button>` +
            `<button class="banner-btn" type="button" data-mock="${inWord ? 'switch-sheet' : 'switch-word'}">${inWord ? '切到表格' : '切到 Word'}</button>` +
            '</div>'
        statusBannerEl.hidden = false
        return
    }
    if (!window.Application) {
        statusBannerEl.className = 'status-banner info'
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            '<span>浏览器预览模式（未连接 WPS 客户端）</span></div>' +
            '<div class="banner-actions">' +
            '<button class="banner-btn active" type="button" data-mock="enable">演示表格</button>' +
            '<button class="banner-btn" type="button" data-mock="enable-word">演示 Word</button>' +
            '</div>'
        statusBannerEl.hidden = false
        return
    }
    if (!info || !info.open) {
        statusBannerEl.className = 'status-banner warn'
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            `<span>${inWord ? '当前未打开 Word 文档，请先在 WPS 文字中新建或打开文档。' : '当前未打开表格文档，请先在 WPS 中新建或打开工作簿。'}</span></div>`
        statusBannerEl.hidden = false
        return
    }
    if (info.readOnly || info.sheetProtected) {
        statusBannerEl.className = 'status-banner warn'
        statusBannerEl.innerHTML =
            '<div class="banner-main"><span class="banner-dot"></span>' +
            `<span>${info.readOnly ? (inWord ? '当前文档为只读状态' : '当前工作簿为只读状态') : '当前工作表受保护'}，仅支持读取与分析，无法写入修改。</span></div>`
        statusBannerEl.hidden = false
        return
    }
    statusBannerEl.hidden = true
    statusBannerEl.innerHTML = ''
}
