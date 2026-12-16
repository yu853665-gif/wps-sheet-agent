/**
 * functions.js —— 加载项自定义函数
 *
 * 注册到 WPS 后，可在表格公式里直接使用：
 *   =WpsSheetAgent.count_greater("B2:B10", 100)
 *   =WpsSheetAgent.sum_values("B2:B10")
 *
 * 注意：自定义函数只支持同步调用。
 */

/**
 * 遍历区域内的单元格，逐个把值交给 fn。
 *
 * 两个自定义函数原本各写了一遍骨架，而且行列数是这么取的：
 * `r.RowEnd - r.Row + 1` —— WPS JSAPI 的 Range **没有** RowEnd / ColumnEnd，
 * 取到 undefined，相减得 NaN，循环一次都不执行，函数于是永远返回 0。
 * （sheet.js 早因同一个坑改成 Rows.Count / Columns.Count，这里对齐同一口径。）
 *
 * @param {string} range 区域地址，如 B2:B10
 * @param {function(*):void} fn 每个单元格调用一次
 */
function forEachCell(range, fn) {
    const app = window.Application
    const ws = app && app.ActiveWorkbook && app.ActiveWorkbook.ActiveSheet
    if (!ws) return
    const r = ws.Range(range)
    if (!r) return

    let rows = 0
    let cols = 0
    try { rows = Number(r.Rows && r.Rows.Count) || 0 } catch { rows = 0 }
    try { cols = Number(r.Columns && r.Columns.Count) || 0 } catch { cols = 0 }
    if (rows <= 0 || cols <= 0) return

    /*
     * 整列/整行误用直接放弃：A:A 是 104 万格，自定义函数跑在 WPS 主线程上，
     * 真搬一遍会把表格卡死，而用户看到的仍然只是一个数字 —— 代价完全不可见。
     */
    if (rows * cols > 50000) return

    // 一次取回二维数组（跨进程只走一趟）；单格时 Value2 直接是标量
    const grid = r.Value2
    const lines = Array.isArray(grid) ? grid : [[grid]]
    for (const line of lines) {
        if (Array.isArray(line)) {
            for (const v of line) fn(v)
        } else {
            fn(line)
        }
    }
}

/**
 * 统计区域内数值大于阈值的单元格个数
 * @customfunction
 * @param {string} range - 区域地址，如 B2:B10
 * @param {number} threshold - 比较阈值
 * @returns {number} 符合条件的单元格数量
 */
function count_greater(range, threshold) {
    try {
        const limit = Number(threshold)
        let count = 0
        forEachCell(range, (v) => {
            const n = Number(v)
            if (!isNaN(n) && n > limit) count++
        })
        return count
    } catch (e) {
        console.warn('[WpsSheetAgent] count_greater 执行失败:', e)
        return 0
    }
}

/**
 * 返回指定区域内数值单元格的总和
 * @customfunction
 * @param {string} range - 区域地址，如 B2:B10
 * @returns {number} 数值单元格之和
 */
function sum_values(range) {
    try {
        let sum = 0
        forEachCell(range, (v) => {
            const n = Number(v)
            if (!isNaN(n)) sum += n
        })
        return sum
    } catch (e) {
        console.warn('[WpsSheetAgent] sum_values 执行失败:', e)
        return 0
    }
}
