/**
 * sheet/visual.js —— 图表、图片与数据透视表能力（依赖 base.js / read.js / write.js）
 *
 * 图表采用 WPS ET 原生双路径创建（Shapes.AddChart2 优先，回退 ChartObjects().Add），
 * 并默认计算不遮挡源数据与已有图表的右侧安全坐标；支持 create / list / update / delete / export。
 *
 * 图片采用 WPS ET 原生双路径插入（Shapes.AddPicture 优先，回退 Pictures().Insert），
 * 支持 insert / list / update / delete / export_range（区域导出 PNG/JPG/GIF/BMP）。
 *
 * 数据透视表支持双模式（mode）：
 *   - auto（默认）：优先尝试原生 PivotCaches.Create + CreatePivotTable；
 *     若宿主不支持或触发 COM 受限，自动降级为可编辑的 matrix 交叉汇总表；
 *   - native：强制创建原生 PivotTable；
 *   - matrix：直接生成带行列合计、表头样式与自动列宽的二维交叉汇总矩阵。
 */

import {
    assertWritable, attachBook, bookByName, bookLabel, cellRef, codedError,
    colToNum, numToCol, parseTarget, range, rangeBounds, sheet, sheetIn, sheetNames, sheetOrCreateIn,
    usedBounds, workbook
} from './base.js'
import { read } from './read.js'
import { round3, toNumberish } from './profile.js'
import { autoFit, format, toBgr, write } from './write.js'

const CHART_TYPES = new Map([
    ['column', { code: 51, key: 'column', label: '簇状柱形图' }],
    ['column_clustered', { code: 51, key: 'column', label: '簇状柱形图' }],
    ['柱状图', { code: 51, key: 'column', label: '簇状柱形图' }],
    ['柱形图', { code: 51, key: 'column', label: '簇状柱形图' }],
    ['簇状柱形图', { code: 51, key: 'column', label: '簇状柱形图' }],
    ['column_stacked', { code: 52, key: 'column_stacked', label: '堆积柱形图' }],
    ['堆积柱形图', { code: 52, key: 'column_stacked', label: '堆积柱形图' }],
    ['column_stacked_100', { code: 53, key: 'column_stacked_100', label: '百分比堆积柱形图' }],
    ['百分比堆积柱形图', { code: 53, key: 'column_stacked_100', label: '百分比堆积柱形图' }],
    ['bar', { code: 57, key: 'bar', label: '簇状条形图' }],
    ['条形图', { code: 57, key: 'bar', label: '簇状条形图' }],
    ['line', { code: 4, key: 'line', label: '折线图' }],
    ['折线图', { code: 4, key: 'line', label: '折线图' }],
    ['line_markers', { code: 65, key: 'line_markers', label: '带数据标记折线图' }],
    ['标记折线图', { code: 65, key: 'line_markers', label: '带数据标记折线图' }],
    ['pie', { code: 5, key: 'pie', label: '饼图' }],
    ['饼图', { code: 5, key: 'pie', label: '饼图' }],
    ['doughnut', { code: -4120, key: 'doughnut', label: '圆环图' }],
    ['圆环图', { code: -4120, key: 'doughnut', label: '圆环图' }],
    ['area', { code: 1, key: 'area', label: '面积图' }],
    ['面积图', { code: 1, key: 'area', label: '面积图' }],
    ['scatter', { code: -4169, key: 'scatter', label: '散点图' }],
    ['散点图', { code: -4169, key: 'scatter', label: '散点图' }],
    ['radar', { code: -4151, key: 'radar', label: '雷达图' }],
    ['雷达图', { code: -4151, key: 'radar', label: '雷达图' }],
    ['combo', { code: 51, key: 'combo', label: '双轴组合图（柱形+折线）' }],
    ['组合图', { code: 51, key: 'combo', label: '双轴组合图（柱形+折线）' }],
    ['双轴图', { code: 51, key: 'combo', label: '双轴组合图（柱形+折线）' }]
])

const CHART_PALETTES = {
    business: ['2F6DF6', '0F7B57', 'F59E0B', 'EF4444', '7C3AED', '06B6D4', 'EC4899', '64748B'],
    soft: ['5B8FF9', '61DDAA', 'F6BD16', 'E8684A', '9270CA', '6DC8EC'],
    contrast: ['1D4ED8', 'DC2626', '059669', 'D97706', '7C3AED', '0891B2'],
    mono: ['1E40AF', '3B82F6', '60A5FA', '93C5FD', 'BFDBFE']
}

const ID_HEADER_RE = /^(学号|工号|编号|序号|ID|身份证|身份证号|手机号|电话|邮编|订单号|单号|卡号)$/i
const PCT_HEADER_RE = /(率|占比|比例|百分比|增长|同比|环比|%)/

const LEGEND_POS = {
    top: -4160,
    bottom: -4107,
    left: -4131,
    right: -4152
}

const PIVOT_AGGS = {
    sum: { code: -4157, label: '求和' },
    count: { code: -4112, label: '计数' },
    avg: { code: -4106, label: '平均值' },
    average: { code: -4106, label: '平均值' },
    max: { code: -4136, label: '最大值' },
    min: { code: -4139, label: '最小值' }
}

function resolveChartType(raw) {
    const k = String(raw || 'column').trim().toLowerCase()
    const hit = CHART_TYPES.get(k)
    if (!hit) {
        throw codedError('EARGS', `不支持的图表类型：${raw}`, {
            hint: '可选：column(柱状图)、column_stacked(堆积柱形图)、column_stacked_100(百分比堆积柱形图)、bar(条形图)、line(折线图)、line_markers(标记折线图)、pie(饼图)、doughnut(圆环图)、area(面积图)、scatter(散点图)、radar(雷达图)、combo(双轴组合图)'
        })
    }
    return hit
}

const VISUAL_UNITS = { pt: 1, cm: 28.3464567, mm: 2.83464567, px: 0.75 }
const PLACEMENT_MAP = { move_and_size: 1, move: 2, free: 3 }
const PLACEMENT_NAMES = { 1: 'move_and_size', 2: 'move', 3: 'free' }
const IMAGE_EXPORT_FORMATS = new Set(['PNG', 'JPG', 'JPEG', 'GIF', 'BMP'])

function visualUnitToPt(val, unit = 'pt', fieldName = 'size') {
    const u = String(unit || 'pt').trim().toLowerCase()
    const factor = VISUAL_UNITS[u]
    if (!factor) {
        throw codedError('EARGS', `不支持的尺寸单位 unit="${unit}"（${fieldName}）`, {
            hint: '可选单位：pt（磅）、cm（厘米）、mm（毫米）、px（像素）'
        })
    }
    const n = Number(val)
    if (!Number.isFinite(n) || n <= 0) {
        throw codedError('EARGS', `${fieldName}=${val} 非法，必须为大于 0 的数值`, {
            hint: '示例：width: 240, unit: "pt" 或 width: 8, unit: "cm"'
        })
    }
    return round3(n * factor)
}

function visualCoordToPt(val, unit = 'pt', fieldName = 'position') {
    const u = String(unit || 'pt').trim().toLowerCase()
    const factor = VISUAL_UNITS[u]
    if (!factor) {
        throw codedError('EARGS', `不支持的坐标单位 unit="${unit}"（${fieldName}）`, {
            hint: '可选单位：pt（磅）、cm（厘米）、mm（毫米）、px（像素）'
        })
    }
    const n = Number(val)
    if (!Number.isFinite(n) || n < 0) {
        throw codedError('EARGS', `${fieldName}=${val} 非法，必须为大于或等于 0 的数值`)
    }
    return round3(n * factor)
}

function normalizeExportFormat(rawFormat, outputPath = '') {
    let f = String(rawFormat || '').trim().toUpperCase()
    if (!f && outputPath) {
        const m = /\.([a-z0-9]+)$/i.exec(String(outputPath).trim())
        if (m) f = m[1].toUpperCase()
    }
    if (!f) f = 'PNG'
    if (!IMAGE_EXPORT_FORMATS.has(f)) {
        throw codedError('EARGS', `不支持的图片导出格式 format="${f}"`, {
            hint: '可选格式：PNG、JPG、GIF、BMP'
        })
    }
    return f === 'JPEG' ? 'JPG' : f
}

function resolvePlacement(raw, defaultCode = 2) {
    if (raw === undefined || raw === null || raw === '') return defaultCode
    if (typeof raw === 'number' && PLACEMENT_NAMES[raw]) return raw
    const key = String(raw).trim().toLowerCase()
    if (PLACEMENT_MAP[key] !== undefined) return PLACEMENT_MAP[key]
    throw codedError('EARGS', `不支持的图片停靠模式 placement="${raw}"`, {
        hint: '可选：move_and_size（随单元格移动并缩放）、move（随单元格移动不缩放）、free（自由浮动）'
    })
}

function parseAnchorBox(ws, anchorStr, fallbackWidth = 240, fallbackHeight = 160) {
    const raw = String(anchorStr || '').trim()
    if (!raw) return null
    const cleanAddr = raw.includes('!') ? parseTarget(raw, ws.Name).addr : raw
    const r = ws.Range(cleanAddr || raw)
    const b = rangeBounds(r)
    const leftVal = Number(r.Left)
    const topVal = Number(r.Top)
    const widthVal = Number(r.Width)
    const heightVal = Number(r.Height)
    const left = Number.isFinite(leftVal) ? leftVal : (b.col1 - 1) * 64
    const top = Number.isFinite(topVal) ? topVal : (b.row1 - 1) * 20
    const isMultiCell = b.rows > 1 || b.cols > 1
    const width = Number.isFinite(widthVal) && widthVal > 0 ? widthVal : (isMultiCell ? b.cols * 64 : fallbackWidth)
    const height = Number.isFinite(heightVal) && heightVal > 0 ? heightVal : (isMultiCell ? b.rows * 20 : fallbackHeight)
    return { left, top, width, height, isMultiCell, address: cleanAddr || raw }
}

function getShapeCollection(ws) {
    if (!ws) return null
    try {
        return ws.Shapes || null
    } catch {
        return null
    }
}

function getPicturesCollection(ws) {
    if (!ws) return null
    try {
        if (typeof ws.Pictures === 'function') return ws.Pictures()
        return ws.Pictures || null
    } catch {
        return null
    }
}

function getChartCollection(ws) {
    if (!ws) return null
    try {
        if (typeof ws.ChartObjects === 'function') return ws.ChartObjects()
        return ws.ChartObjects || null
    } catch {
        return null
    }
}

function safeRangeAddr(cellObj) {
    if (!cellObj) return ''
    try {
        if (typeof cellObj.Address === 'function') {
            return String(cellObj.Address(false, false) || '').replace(/\$/g, '')
        }
        return String(cellObj.Address || '').replace(/\$/g, '')
    } catch {
        return ''
    }
}

function resolveSheetAndBook(sheetOpt, bookOpt) {
    const wb = bookOpt ? bookByName(bookOpt) : workbook()
    const ws = sheetOpt ? sheetIn(wb, sheetOpt) : wb.ActiveSheet
    if (!ws) throw codedError('ENOSHEET', `找不到工作表「${sheetOpt || ''}」`)
    return { wb, ws }
}

function findChartObject(ws, opt = {}) {
    const col = getChartCollection(ws)
    const count = col ? (Number(col.Count) || 0) : 0
    if (!col || count === 0) {
        throw codedError('ENOENT', `工作表「${ws.Name}」里没有任何图表`)
    }
    const wantName = opt.name !== undefined && opt.name !== null ? String(opt.name).trim() : ''
    const wantIdx = Number(opt.index)
    const names = []
    for (let i = 1; i <= count; i++) {
        let item = null
        try { item = col.Item(i) } catch { item = null }
        if (!item) continue
        const itemName = String(item.Name || `Chart ${i}`)
        names.push(itemName)
        if (wantName && itemName === wantName) {
            return { item, name: itemName, index: i }
        }
        if (!wantName && Number.isFinite(wantIdx) && i === wantIdx) {
            return { item, name: itemName, index: i }
        }
    }
    throw codedError('ENOENT', `在「${ws.Name}」找不到目标图表（${wantName || `index=${opt.index}`}）`, {
        hint: `现有图表：${names.join('、')}`
    })
}

/**
 * 定位目标图表对象：显式传 sheet 时只查该表；未传 sheet 且传了 name、活动表未找到时，
 * 自动扫描工作簿其余工作表，恰好命中 1 个图表则直接定位，命中多张表则抛带清单的 EARGS。
 */
function resolveChartTarget(opt = {}) {
    const { wb, ws } = resolveSheetAndBook(opt.sheet, opt.book)
    const explicitSheet = !!(opt.sheet && String(opt.sheet).trim())
    const wantName = opt.name !== undefined && opt.name !== null ? String(opt.name).trim() : ''
    try {
        const found = findChartObject(ws, opt)
        return { wb, ws, ...found, resolvedAcrossSheets: false }
    } catch (firstErr) {
        if (explicitSheet || !wantName) throw firstErr
        const hits = []
        const names = (() => { try { return sheetNames(wb) } catch { return [] } })()
        for (const sn of names) {
            if (sn === ws.Name) continue
            let otherWs = null
            try { otherWs = sheetIn(wb, sn) } catch { continue }
            if (!otherWs) continue
            const col = getChartCollection(otherWs)
            const cnt = col ? (Number(col.Count) || 0) : 0
            for (let i = 1; i <= cnt; i++) {
                let item = null
                try { item = col.Item(i) } catch { item = null }
                if (!item) continue
                const itemName = String(item.Name || `Chart ${i}`)
                if (itemName === wantName) {
                    hits.push({ ws: otherWs, item, name: itemName, index: i })
                }
            }
        }
        if (hits.length === 1) {
            return { wb, ...hits[0], resolvedAcrossSheets: true }
        }
        if (hits.length > 1) {
            const loc = hits.map((h) => h.ws.Name).join('、')
            throw codedError('EARGS', `工作表「${ws.Name}」未找到图表「${wantName}」，但多张工作表均有同名图表（${loc}），请显式传入 sheet 参数`, {
                hint: `可用表：${loc}`
            })
        }
        throw firstErr
    }
}

function isPictureShape(sh) {
    if (!sh) return false
    if (sh._isPicture === true) return true
    const t = Number(sh.Type)
    return t === 13 || t === 11
}

function collectSheetImages(ws) {
    const seen = new Set()
    const out = []
    const shapes = getShapeCollection(ws)
    if (shapes && typeof shapes.Item === 'function') {
        const count = Number(shapes.Count) || 0
        for (let i = 1; i <= count; i++) {
            let sh = null
            try { sh = shapes.Item(i) } catch { sh = null }
            if (!isPictureShape(sh)) continue
            if (seen.has(sh)) continue
            seen.add(sh)
            out.push(sh)
        }
    }
    if (!out.length) {
        const pics = getPicturesCollection(ws)
        if (pics && typeof pics.Item === 'function') {
            const count = Number(pics.Count) || 0
            for (let i = 1; i <= count; i++) {
                let p = null
                try { p = pics.Item(i) } catch { p = null }
                if (!p || seen.has(p)) continue
                seen.add(p)
                out.push(p)
            }
        }
    }
    return out
}

function serializeImageShape(sh, index) {
    const placementCode = Number(sh.Placement)
    return {
        index,
        name: String(sh.Name || `Picture ${index}`),
        type: Number(sh.Type) === 11 ? 'linked_picture' : 'picture',
        left: Number(sh.Left) || 0,
        top: Number(sh.Top) || 0,
        width: Number(sh.Width) || 0,
        height: Number(sh.Height) || 0,
        topLeftCell: safeRangeAddr(sh.TopLeftCell),
        bottomRightCell: safeRangeAddr(sh.BottomRightCell),
        placement: PLACEMENT_NAMES[placementCode] || (Number.isFinite(placementCode) && placementCode > 0 ? String(placementCode) : 'move'),
        altText: String(sh.AlternativeText || ''),
        rotation: Number(sh.Rotation) || 0
    }
}

function findImageObject(ws, opt = {}) {
    const list = collectSheetImages(ws)
    if (!list.length) {
        throw codedError('ENOENT', `工作表「${ws.Name}」里没有任何图片`)
    }
    const wantName = opt.name !== undefined && opt.name !== null ? String(opt.name).trim() : ''
    const wantIdx = Number(opt.index)
    const names = []
    for (let i = 0; i < list.length; i++) {
        const item = list[i]
        const itemName = String(item.Name || `Picture ${i + 1}`)
        names.push(itemName)
        if (wantName && itemName === wantName) {
            return { item, name: itemName, index: i + 1, list }
        }
        if (!wantName && Number.isFinite(wantIdx) && i + 1 === wantIdx) {
            return { item, name: itemName, index: i + 1, list }
        }
    }
    throw codedError('ENOENT', `在「${ws.Name}」找不到目标图片（${wantName || `index=${opt.index}`}）`, {
        hint: `现有图片：${names.join('、')}`
    })
}

function collectChartBoxes(targetWs, ignoreName = '') {
    const col = getChartCollection(targetWs)
    const boxes = []
    if (!col) return boxes
    const n = Number(col.Count) || 0
    for (let i = 1; i <= n; i++) {
        let item = null
        try { item = col.Item(i) } catch { item = null }
        if (!item) continue
        const nm = String(item.Name || `Chart ${i}`)
        if (ignoreName && nm === ignoreName) continue
        boxes.push({
            name: nm,
            left: Number(item.Left) || 0,
            top: Number(item.Top) || 0,
            width: Number(item.Width) || 0,
            height: Number(item.Height) || 0
        })
    }
    return boxes
}

function boxesOverlap(a, b, pad = 6) {
    return a.left < b.left + b.width + pad &&
        a.left + a.width + pad > b.left &&
        a.top < b.top + b.height + pad &&
        a.top + a.height + pad > b.top
}

function resolveChartPosition(targetWs, opt = {}, existingCount = 0, plan = null) {
    const catCount = Number(plan?.categoryCount || 0)
    const maxLen = Number(plan?.maxCategoryLabelLen || 0)
    const chartKey = plan?.chartTypeKey || 'column'

    let width = Number(opt.width) > 40 ? Math.round(Number(opt.width)) : 480
    let height = Number(opt.height) > 40 ? Math.round(Number(opt.height)) : 300

    // 智能尺寸：未显式固定宽高时按图表类型与分类数自适应放大，避免中文标签挤压截断
    if (!(Number(opt.width) > 40) && (chartKey === 'column' || chartKey === 'line' || chartKey === 'line_markers' || chartKey === 'combo')) {
        if (catCount >= 8 || (maxLen >= 5 && catCount >= 6)) {
            width = Math.max(width, Math.min(760, catCount * 42 + 120))
        }
    }
    if (!(Number(opt.height) > 40)) {
        if (chartKey === 'bar' && catCount >= 6) {
            height = Math.max(height, Math.min(680, catCount * 28 + 100))
        } else if ((chartKey === 'column' || chartKey === 'combo') && (catCount >= 8 || maxLen >= 5)) {
            height = Math.max(height, 340)
        }
    }

    let left = 24
    let top = 20 + existingCount * (height + 16)
    let explicitAnchor = false

    if (Number.isFinite(Number(opt.left)) || Number.isFinite(Number(opt.top))) {
        left = Number.isFinite(Number(opt.left)) ? Number(opt.left) : 24
        top = Number.isFinite(Number(opt.top)) ? Number(opt.top) : 20
        explicitAnchor = true
    } else if (opt.anchor) {
        try {
            const cleanAnchor = String(opt.anchor).trim()
            const r = targetWs.Range(cleanAnchor.includes('!') ? parseTarget(cleanAnchor, targetWs.Name).addr : cleanAnchor)
            left = Number.isFinite(Number(r.Left)) ? Number(r.Left) : ((Number(r.Column) || 1) - 1) * 64
            top = Number.isFinite(Number(r.Top)) ? Number(r.Top) : ((Number(r.Row) || 1) - 1) * 20
            explicitAnchor = true
        } catch { /* 退回自动排布 */ }
    } else {
        let col2 = 0
        try {
            const u = usedBounds(targetWs)
            col2 = u?.col2 || 0
        } catch { col2 = 0 }
        try {
            const safeCell = targetWs.Range(cellRef(1, Math.max(1, col2 + 2)))
            left = Number.isFinite(Number(safeCell.Left)) ? Number(safeCell.Left) : Math.min(920, Math.max(24, col2 * 64 + 24))
        } catch {
            left = Math.min(920, Math.max(24, col2 * 64 + 24))
        }
        top = 20
    }

    // 与已有图表做碰撞检测与自动下移避让
    let positionAdjusted = false
    const avoid = opt.avoidOverlap !== false
    const existingBoxes = collectChartBoxes(targetWs, opt._ignoreName || '')
    if (avoid && existingBoxes.length) {
        const candidate = { left, top, width, height }
        let guard = 0
        while (guard++ < 20) {
            const hits = existingBoxes.filter((b) => boxesOverlap(candidate, b, 10))
            if (!hits.length) break
            const maxBottom = Math.max(...hits.map((b) => b.top + b.height))
            candidate.top = Math.round(maxBottom + 24)
            positionAdjusted = true
        }
        top = candidate.top
    }

    return {
        left: Math.round(left),
        top: Math.round(top),
        width,
        height,
        positionAdjusted,
        explicitAnchor
    }
}

function toColRefList(raw) {
    if (raw === undefined || raw === null || raw === '') return []
    const arr = Array.isArray(raw) ? raw : [raw]
    return arr.map((x) => String(x || '').trim()).filter(Boolean)
}

function matchColumnSpec(cols, spec) {
    const raw = String(spec || '').trim()
    if (!raw) return null
    const exact = cols.find((c) => c.header === raw)
    if (exact) return exact
    const ci = cols.find((c) => c.header.toLowerCase() === raw.toLowerCase())
    if (ci) return ci
    if (/^[A-Za-z]{1,3}$/.test(raw)) {
        const letter = raw.toUpperCase()
        const byLetter = cols.find((c) => c.colLetter === letter)
        if (byLetter) return byLetter
    }
    const partial = cols.find((c) => c.header && (c.header.includes(raw) || raw.includes(c.header)))
    return partial || null
}

function detectIdColumn(header, numVals) {
    if (ID_HEADER_RE.test(String(header || '').trim())) return true
    if (numVals.length < 3) return false
    const allLargeInt = numVals.every((v) => Number.isInteger(v) && Math.abs(v) >= 1e5)
    if (!allLargeInt) return false
    const sorted = [...numVals].sort((a, b) => a - b)
    const span = sorted[sorted.length - 1] - sorted[0]
    let mono = 0
    for (let i = 1; i < numVals.length; i++) {
        if (numVals[i] >= numVals[i - 1]) mono++
    }
    return span >= 0 && span <= numVals.length * 10 && mono >= Math.floor((numVals.length - 1) * 0.8)
}

/**
 * 预检源数据：识别分类列、数值列、疑似学号/编号列、百分比列、量纲混排与长标签拥挤问题。
 */
function analyzeChartData(src, opt = {}, typeKey = 'column') {
    const b = rangeBounds(src.r)
    let matrix = []
    try {
        const rd = read(attachBook(`${src.sheetName}!${src.addr}`, src.book || opt.book), { noBudget: true })
        matrix = Array.isArray(rd?.values) ? rd.values : []
    } catch { matrix = [] }

    const headers = matrix.length ? matrix[0].map((v) => String(v ?? '').trim()) : []
    const dataRows = matrix.length > 1 ? matrix.slice(1) : []
    const cols = []

    for (let j = 0; j < b.cols; j++) {
        const absCol = b.col1 + j
        const colLetter = numToCol(absCol)
        const header = headers[j] || colLetter
        const numVals = []
        let textCount = 0
        for (const row of dataRows) {
            const cell = row ? row[j] : null
            if (cell === null || cell === undefined || cell === '') continue
            const nv = typeof cell === 'number' ? cell : toNumberish(cell)
            if (nv !== null && Number.isFinite(nv)) numVals.push(nv)
            else textCount++
        }
        let hasPctFmt = false
        for (let rOff = 0; rOff < Math.min(3, dataRows.length); rOff++) {
            try {
                const nf = String(src.ws.Range(cellRef(b.row1 + 1 + rOff, absCol)).NumberFormat || '')
                if (nf.includes('%')) { hasPctFmt = true; break }
            } catch { /* ignore */ }
        }
        const min = numVals.length ? Math.min(...numVals) : null
        const max = numVals.length ? Math.max(...numVals) : null
        const avg = numVals.length ? round3(numVals.reduce((s, x) => s + x, 0) / numVals.length) : null
        const isIdColumn = detectIdColumn(header, numVals)
        const isPercent = hasPctFmt || (PCT_HEADER_RE.test(header) && numVals.length > 0 && numVals.every((v) => Math.abs(v) <= 2))
        cols.push({
            colIdx: j,
            absCol,
            colLetter,
            header,
            numericCount: numVals.length,
            textCount,
            min,
            max,
            avg,
            isIdColumn,
            isPercent,
            catAddr: dataRows.length ? `${cellRef(b.row1 + 1, absCol)}:${cellRef(b.row2, absCol)}` : cellRef(b.row1, absCol),
            fullAddr: `${cellRef(b.row1, absCol)}:${cellRef(b.row2, absCol)}`
        })
    }

    const warnings = []
    const autoExcludedColumns = []
    let layoutTip = ''

    const explicitCats = opt.categoryColumn !== undefined && opt.categoryColumn !== null && String(opt.categoryColumn).trim() !== ''
    const explicitVals = toColRefList(opt.valueColumns)
    const explicitExcl = new Set(
        toColRefList(opt.excludeColumns)
            .map((sp) => matchColumnSpec(cols, sp))
            .filter(Boolean)
            .map((c) => c.colIdx)
    )

    // 1) 解析分类列
    let catCol = null
    if (explicitCats) {
        catCol = matchColumnSpec(cols, opt.categoryColumn)
        if (!catCol) {
            throw codedError('ENOENT', `找不到分类列 categoryColumn="${opt.categoryColumn}"`, {
                hint: `可用列名：${cols.map((c) => `${c.header}(${c.colLetter})`).join('、')}`
            })
        }
    } else {
        // 优先选第一个非编号的文本列（避免学号+姓名表把学号当分类或值）
        catCol = cols.find((c) => !c.isIdColumn && c.textCount > c.numericCount) ||
            cols.find((c) => !c.isIdColumn) ||
            cols[0] || null
    }

    // 2) 解析数值列
    let valCols = []
    if (explicitVals.length) {
        for (const sp of explicitVals) {
            const hit = matchColumnSpec(cols, sp)
            if (!hit) {
                throw codedError('ENOENT', `找不到数值列 valueColumns 中的「${sp}」`, {
                    hint: `可用列名：${cols.map((c) => `${c.header}(${c.colLetter})`).join('、')}`
                })
            }
            if (catCol && hit.colIdx === catCol.colIdx) continue
            if (hit.isIdColumn) {
                warnings.push(`列「${hit.header}」疑似学号/编号（范围 ${hit.min}~${hit.max}），将其作为数值绘图可能造成坐标轴畸变`)
            }
            if (!valCols.some((v) => v.colIdx === hit.colIdx)) valCols.push(hit)
        }
    } else {
        for (const c of cols) {
            if (catCol && c.colIdx === catCol.colIdx) continue
            if (explicitExcl.has(c.colIdx)) continue
            if (c.numericCount === 0) continue
            if (c.isIdColumn) {
                autoExcludedColumns.push(c.header)
                continue
            }
            valCols.push(c)
        }
    }

    // 3) 分类标签统计
    const categories = []
    let maxCategoryLabelLen = 0
    if (catCol) {
        for (const row of dataRows) {
            const label = String(row?.[catCol.colIdx] ?? '').trim()
            if (label) {
                categories.push(label)
                if (label.length > maxCategoryLabelLen) maxCategoryLabelLen = label.length
            }
        }
    }

    // 4) 自动双轴分配（type: "combo" 或用户显式指定 secondarySeries）
    const secSpecs = toColRefList(opt.secondarySeries)
    const secondarySet = new Set()
    if (secSpecs.length) {
        for (const sp of secSpecs) {
            const byIdx = /^\d+$/.test(sp) ? valCols[Number(sp) - 1] : null
            const hit = byIdx || matchColumnSpec(valCols, sp)
            if (hit) secondarySet.add(hit.colIdx)
        }
    } else if (typeKey === 'combo' && valCols.length >= 2) {
        const pctCols = valCols.filter((c) => c.isPercent)
        if (pctCols.length) pctCols.forEach((c) => secondarySet.add(c.colIdx))
        else secondarySet.add(valCols[valCols.length - 1].colIdx)
    }

    // 5) 量纲混排检测（单系列 KV 汇总表 & 多系列主轴）
    if (valCols.length === 1 && catCol && dataRows.length >= 2) {
        const vc = valCols[0]
        const pctItems = []
        const bigItems = []
        const posVals = []
        for (const row of dataRows) {
            const lb = String(row?.[catCol.colIdx] ?? '').trim()
            const nv = typeof row?.[vc.colIdx] === 'number' ? row[vc.colIdx] : toNumberish(row?.[vc.colIdx])
            if (nv === null || !Number.isFinite(nv)) continue
            if (nv > 0) posVals.push({ lb, nv })
            if (PCT_HEADER_RE.test(lb) && Math.abs(nv) <= 1.5) pctItems.push({ lb, nv })
            else if (Math.abs(nv) >= 10) bigItems.push({ lb, nv })
        }
        if (pctItems.length && bigItems.length) {
            const p0 = pctItems[0]
            const b0 = [...bigItems].sort((a, b2) => Math.abs(b2.nv) - Math.abs(a.nv))[0]
            const ratio = Math.abs(p0.nv) > 0 ? Math.round(Math.abs(b0.nv) / Math.abs(p0.nv)) : 0
            warnings.push(`量纲混排警告：「${p0.lb}(${p0.nv})」与「${b0.lb}(${b0.nv})」相差约 ${ratio} 倍，百分比/小数项会被压扁到贴近 0，建议拆成两张独立图表`)
        } else if (posVals.length >= 2) {
            const maxIt = posVals.reduce((a, b2) => (b2.nv > a.nv ? b2 : a))
            const minIt = posVals.reduce((a, b2) => (b2.nv < a.nv ? b2 : a))
            if (minIt.nv > 0 && maxIt.nv / minIt.nv > 25) {
                warnings.push(`量纲跨度过大：「${minIt.lb}(${minIt.nv})」与「${maxIt.lb}(${maxIt.nv})」相差 ${(maxIt.nv / minIt.nv).toFixed(1)} 倍，小数值项可读性差，建议拆分或调整图型`)
            }
        }
    } else if (valCols.length >= 2) {
        const primaryCols = valCols.filter((c) => !secondarySet.has(c.colIdx))
        const pctPrim = primaryCols.filter((c) => c.isPercent)
        const bigPrim = primaryCols.filter((c) => !c.isPercent && c.max !== null && Math.abs(c.max) >= 10)
        if (pctPrim.length && bigPrim.length) {
            warnings.push(`量纲混排警告：主轴同时包含百分比列「${pctPrim.map((c) => c.header).join('/')}」与大数值列「${bigPrim.map((c) => c.header).join('/')}」，建议改用 type:"combo" 并设置 secondarySeries:["${pctPrim[0].header}"]`)
        } else if (primaryCols.length >= 2) {
            const maxes = primaryCols.map((c) => Math.abs(c.max || 0)).filter((x) => x > 0)
            if (maxes.length >= 2 && Math.max(...maxes) / Math.min(...maxes) > 20) {
                warnings.push(`主轴多系列量级相差 ${(Math.max(...maxes) / Math.min(...maxes)).toFixed(1)} 倍，建议使用双轴组合图（type:"combo" + secondarySeries）`)
            }
        }
    }

    // 6) 长中文标签拥挤提示
    if (typeKey === 'column' && (categories.length >= 10 || (maxCategoryLabelLen >= 6 && categories.length >= 6))) {
        layoutTip = `分类项较多（${categories.length} 项）或标签较长（最长 ${maxCategoryLabelLen} 字），已自动加宽/倾斜标签；如需更清晰可读建议改用横向条形图 type:"bar"`
    }

    const isContiguousAll = !explicitCats && !explicitVals.length && !explicitExcl.size &&
        !autoExcludedColumns.length && catCol && catCol.colIdx === 0 &&
        valCols.length === cols.length - 1 && valCols.every((c, idx) => c.colIdx === idx + 1)

    return {
        chartTypeKey: typeKey,
        cols,
        catCol,
        valCols,
        secondarySet,
        categories: categories.slice(0, 30),
        categoryCount: categories.length,
        maxCategoryLabelLen,
        autoExcludedColumns,
        warnings,
        layoutTip,
        needsSeriesBinding: !isContiguousAll || secondarySet.size > 0 || (Array.isArray(opt.series) && opt.series.length > 0),
        dataRowCount: dataRows.length,
        headerBounds: b
    }
}

function resolveRefOrRange(ws, spec, fallbackBook) {
    const raw = String(spec || '').trim()
    if (!raw) return null
    if (raw.includes('!')) return range(attachBook(raw, fallbackBook)).r
    return ws.Range(raw)
}

/**
 * 精确绑定图表数据系列（支持非相邻列、显式 series[]、自动剔除学号列以及 SetSourceData 降级）。
 */
function bindChartSeries(chart, src, plan, opt = {}) {
    const explicitSeries = Array.isArray(opt.series) && opt.series.length ? opt.series : null
    const seriesMeta = []
    let bindingMode = 'source_data'

    if (explicitSeries) {
        let cleared = false
        try {
            if (typeof chart.SeriesCollection === 'function') {
                const sc = chart.SeriesCollection()
                while ((Number(sc?.Count) || 0) > 0) {
                    const first = sc.Item(1)
                    if (first && typeof first.Delete === 'function') { first.Delete(); cleared = true }
                    else break
                }
                if (typeof sc.NewSeries === 'function') {
                    bindingMode = 'explicit_series'
                    for (let i = 0; i < explicitSeries.length; i++) {
                        const spec = explicitSeries[i] || {}
                        const s = sc.NewSeries()
                        const sName = String(spec.name || `系列${i + 1}`)
                        try { s.Name = sName } catch { /* ignore */ }
                        if (spec.values) {
                            const vr = resolveRefOrRange(src.ws, spec.values, src.book || opt.book)
                            if (vr) s.Values = vr
                        }
                        if (spec.categories) {
                            const cr = resolveRefOrRange(src.ws, spec.categories, src.book || opt.book)
                            if (cr) s.XValues = cr
                        }
                        const axisGroup = spec.axis === 2 || spec.axis === 'secondary' ? 2 : 1
                        if (axisGroup === 2) {
                            try { s.AxisGroup = 2 } catch { /* ignore */ }
                        }
                        if (spec.type) {
                            try { s.ChartType = resolveChartType(spec.type).code } catch { /* ignore */ }
                        }
                        seriesMeta.push({
                            name: sName,
                            axisGroup,
                            ...(spec.color ? { color: String(spec.color) } : {}),
                            ...(spec.type ? { type: String(spec.type) } : {})
                        })
                    }
                    return { bindingMode, seriesMeta, cleared }
                }
            }
        } catch { /* fallback below */ }
    }

    if (plan.needsSeriesBinding && plan.catCol && plan.valCols.length > 0) {
        let bound = false
        try {
            if (typeof chart.SeriesCollection === 'function') {
                const sc = chart.SeriesCollection()
                if (typeof sc.NewSeries === 'function') {
                    while ((Number(sc?.Count) || 0) > 0) {
                        const first = sc.Item(1)
                        if (first && typeof first.Delete === 'function') first.Delete()
                        else break
                    }
                    const catRange = src.ws.Range(plan.catCol.catAddr)
                    const b = plan.headerBounds
                    for (const vc of plan.valCols) {
                        const s = sc.NewSeries()
                        try { s.Name = vc.header } catch { /* ignore */ }
                        try { s.XValues = catRange } catch { /* ignore */ }
                        try {
                            const valAddr = plan.dataRowCount > 0
                                ? `${cellRef(b.row1 + 1, vc.absCol)}:${cellRef(b.row2, vc.absCol)}`
                                : vc.fullAddr
                            s.Values = src.ws.Range(valAddr)
                        } catch { /* ignore */ }
                        const isSec = plan.secondarySet.has(vc.colIdx)
                        if (isSec) {
                            try { s.AxisGroup = 2 } catch { /* ignore */ }
                            try {
                                s.ChartType = resolveChartType(opt.secondaryType || 'line_markers').code
                            } catch { /* ignore */ }
                        }
                        seriesMeta.push({
                            name: vc.header,
                            column: vc.colLetter,
                            min: vc.min,
                            max: vc.max,
                            avg: vc.avg,
                            isPercent: vc.isPercent,
                            axisGroup: isSec ? 2 : 1,
                            ...(isSec ? { type: opt.secondaryType || 'line_markers' } : {})
                        })
                    }
                    bindingMode = 'series'
                    bound = true
                }
            }
        } catch { bound = false }

        if (!bound) {
            // 回退路径：联合区域 SetSourceData
            try {
                const unionAddr = [plan.catCol.fullAddr, ...plan.valCols.map((v) => v.fullAddr)].join(',')
                if (typeof chart.SetSourceData === 'function') {
                    chart.SetSourceData(src.ws.Range(unionAddr))
                    bindingMode = 'union_source'
                    bound = true
                }
            } catch { bound = false }
        }

        if (!bound && typeof chart.SetSourceData === 'function') {
            chart.SetSourceData(src.r)
            bindingMode = 'source_data'
        }

        if (!seriesMeta.length) {
            for (const vc of plan.valCols) {
                seriesMeta.push({
                    name: vc.header,
                    column: vc.colLetter,
                    min: vc.min,
                    max: vc.max,
                    avg: vc.avg,
                    isPercent: vc.isPercent,
                    axisGroup: plan.secondarySet.has(vc.colIdx) ? 2 : 1
                })
            }
        }
        return { bindingMode, seriesMeta }
    }

    // 简单连续区域：直接走 SetSourceData
    if (typeof chart.SetSourceData === 'function') {
        chart.SetSourceData(src.r)
    }
    for (const vc of plan.valCols) {
        const isSec = plan.secondarySet.has(vc.colIdx)
        seriesMeta.push({
            name: vc.header,
            column: vc.colLetter,
            min: vc.min,
            max: vc.max,
            avg: vc.avg,
            isPercent: vc.isPercent,
            axisGroup: isSec ? 2 : 1
        })
    }
    // 连续表若用户指定了 secondarySeries，也在 SetSourceData 后挂副轴
    if (plan.secondarySet.size > 0) {
        try {
            const sc = chart.SeriesCollection?.()
            const cnt = Number(sc?.Count) || 0
            for (let i = 0; i < plan.valCols.length && i < cnt; i++) {
                if (!plan.secondarySet.has(plan.valCols[i].colIdx)) continue
                const s = sc.Item(i + 1)
                if (!s) continue
                try { s.AxisGroup = 2 } catch { /* ignore */ }
                try { s.ChartType = resolveChartType(opt.secondaryType || 'line_markers').code } catch { /* ignore */ }
            }
        } catch { /* ignore */ }
    }
    return { bindingMode, seriesMeta }
}

/**
 * 商务级视觉抛光：智能图例、现代配色板、柱间距、字体与网格线、坐标轴上下界/格式与标签倾斜。
 * 每项均独立 try/catch，兼容不同版本的 WPS ET COM。
 */
function applyChartPolish(chart, plan, seriesMeta, opt = {}) {
    const typeKey = plan?.chartTypeKey || 'column'
    const isPieLike = typeKey === 'pie' || typeKey === 'doughnut'
    const isBarOrCol = typeKey === 'column' || typeKey === 'column_stacked' || typeKey === 'column_stacked_100' || typeKey === 'bar' || typeKey === 'combo'
    const seriesCount = Math.max(1, seriesMeta.length || 0)

    // 1) 智能图例：单系列非饼图默认隐藏冗余图例；多系列或饼图默认置底
    try {
        if (opt.legend === false) {
            chart.HasLegend = false
        } else if (opt.legend === true) {
            chart.HasLegend = true
        } else {
            chart.HasLegend = isPieLike || seriesCount >= 2
        }
        if (chart.HasLegend && chart.Legend) {
            const posKey = String(opt.legendPosition || 'bottom').toLowerCase()
            if (LEGEND_POS[posKey]) chart.Legend.Position = LEGEND_POS[posKey]
            if (chart.Legend.Font) {
                chart.Legend.Font.Name = 'Microsoft YaHei'
                chart.Legend.Font.Size = 9.5
                chart.Legend.Font.Color = toBgr('4B5563')
            }
        }
    } catch { /* ignore */ }

    // 2) 标题字体美化
    try {
        if (chart.HasTitle && chart.ChartTitle?.Font) {
            chart.ChartTitle.Font.Name = 'Microsoft YaHei'
            chart.ChartTitle.Font.Size = 13
            chart.ChartTitle.Font.Bold = true
            chart.ChartTitle.Font.Color = toBgr('1F2937')
        }
    } catch { /* ignore */ }

    // 3) 调色板（饼图/圆环图跳过系列级纯色填充，否则所有扇区会被涂成同一个颜色；仅改标题/位置时 skipPalette 不覆盖已有配色）
    if (!isPieLike && !opt.skipPalette) {
        const paletteKey = String(opt.palette || 'business').toLowerCase()
        const palette = Array.isArray(opt.colors) && opt.colors.length
            ? opt.colors
            : (CHART_PALETTES[paletteKey] || CHART_PALETTES.business)
        try {
            const sc = chart.SeriesCollection?.()
            const cnt = Number(sc?.Count) || 0
            for (let i = 1; i <= cnt; i++) {
                const s = sc.Item(i)
                if (!s) continue
                const meta = seriesMeta[i - 1]
                const hex = String((meta && meta.color) || palette[(i - 1) % palette.length] || '2F6DF6').replace(/^#/, '')
                const bgr = toBgr(hex)
                try {
                    if (s.Format?.Fill?.ForeColor) s.Format.Fill.ForeColor.RGB = bgr
                } catch { /* ignore */ }
                try {
                    if (s.Format?.Line?.ForeColor) s.Format.Line.ForeColor.RGB = bgr
                } catch { /* ignore */ }
            }
        } catch { /* ignore */ }
    }

    // 4) 柱宽间距 & 简洁外框
    if (isBarOrCol) {
        try {
            const cg = chart.ChartGroups?.(1)
            if (cg) cg.GapWidth = 80
        } catch { /* ignore */ }
    }
    try {
        if (chart.ChartArea?.Border) chart.ChartArea.Border.Color = toBgr('E5E7EB')
    } catch { /* ignore */ }

    // 5) 坐标轴（主 X 轴、主 Y 轴、副 Y 轴）
    try {
        const xAx = chart.Axes?.(1)
        if (xAx) {
            if (opt.xTitle !== undefined) {
                if (opt.xTitle === false || String(opt.xTitle).trim() === '') xAx.HasTitle = false
                else { xAx.HasTitle = true; if (xAx.AxisTitle) xAx.AxisTitle.Text = String(opt.xTitle) }
            }
            if (xAx.TickLabels?.Font) {
                xAx.TickLabels.Font.Name = 'Microsoft YaHei'
                xAx.TickLabels.Font.Size = 9.5
                xAx.TickLabels.Font.Color = toBgr('4B5563')
            }
            const angle = opt.categoryAngle !== undefined && Number.isFinite(Number(opt.categoryAngle))
                ? Number(opt.categoryAngle)
                : (typeKey === 'column' && (plan?.maxCategoryLabelLen || 0) >= 5 && (plan?.categoryCount || 0) >= 6 ? -45 : null)
            if (angle !== null && xAx.TickLabels) {
                try { xAx.TickLabels.Orientation = angle } catch { /* ignore */ }
            }
        }
    } catch { /* ignore */ }

    try {
        const yAx = chart.Axes?.(2, 1) || chart.Axes?.(2)
        if (yAx) {
            if (opt.yTitle !== undefined) {
                if (opt.yTitle === false || String(opt.yTitle).trim() === '') yAx.HasTitle = false
                else { yAx.HasTitle = true; if (yAx.AxisTitle) yAx.AxisTitle.Text = String(opt.yTitle) }
            }
            if (opt.yMin !== undefined && Number.isFinite(Number(opt.yMin))) yAx.MinimumScale = Number(opt.yMin)
            if (opt.yMax !== undefined && Number.isFinite(Number(opt.yMax))) yAx.MaximumScale = Number(opt.yMax)
            if (opt.yMajorUnit !== undefined && Number.isFinite(Number(opt.yMajorUnit)) && Number(opt.yMajorUnit) > 0) {
                yAx.MajorUnit = Number(opt.yMajorUnit)
            }
            if (opt.yFormat && yAx.TickLabels) yAx.TickLabels.NumberFormat = String(opt.yFormat)
            if (yAx.TickLabels?.Font) {
                yAx.TickLabels.Font.Name = 'Microsoft YaHei'
                yAx.TickLabels.Font.Size = 9.5
                yAx.TickLabels.Font.Color = toBgr('4B5563')
            }
            if (opt.gridlines === false) {
                try { yAx.HasMajorGridlines = false } catch { /* ignore */ }
            } else if (yAx.MajorGridlines?.Border) {
                try { yAx.MajorGridlines.Border.Color = toBgr('E5E7EB') } catch { /* ignore */ }
            }
        }
    } catch { /* ignore */ }

    const hasSecondary = seriesMeta.some((s) => s.axisGroup === 2)
    if (hasSecondary || opt.y2Title !== undefined || opt.y2Min !== undefined || opt.y2Max !== undefined || opt.y2Format) {
        try {
            const y2Ax = chart.Axes?.(2, 2)
            if (y2Ax) {
                if (opt.y2Title !== undefined) {
                    if (opt.y2Title === false || String(opt.y2Title).trim() === '') y2Ax.HasTitle = false
                    else { y2Ax.HasTitle = true; if (y2Ax.AxisTitle) y2Ax.AxisTitle.Text = String(opt.y2Title) }
                }
                if (opt.y2Min !== undefined && Number.isFinite(Number(opt.y2Min))) y2Ax.MinimumScale = Number(opt.y2Min)
                if (opt.y2Max !== undefined && Number.isFinite(Number(opt.y2Max))) y2Ax.MaximumScale = Number(opt.y2Max)
                if (opt.y2Format && y2Ax.TickLabels) y2Ax.TickLabels.NumberFormat = String(opt.y2Format)
            }
        } catch { /* ignore */ }
    }

    // 6) 数据标签
    if (opt.dataLabels === true) {
        try {
            if (typeof chart.ApplyDataLabels === 'function') chart.ApplyDataLabels()
            if (typeof chart.SeriesCollection === 'function') {
                const sc = chart.SeriesCollection()
                const n = Number(sc?.Count) || 0
                for (let i = 1; i <= n; i++) {
                    const s = sc.Item(i)
                    if (!s) continue
                    s.HasDataLabels = true
                    if (isPieLike && typeof s.DataLabels === 'function') {
                        try {
                            const dl = s.DataLabels()
                            if (dl) {
                                dl.ShowPercentage = true
                                dl.ShowValue = true
                                dl.ShowCategoryName = true
                            }
                        } catch { /* ignore */ }
                    }
                }
            }
        } catch { /* ignore */ }
    } else if (opt.dataLabels === false) {
        try {
            const sc = chart.SeriesCollection?.()
            const n = Number(sc?.Count) || 0
            for (let i = 1; i <= n; i++) {
                const s = sc.Item(i)
                if (s) s.HasDataLabels = false
            }
        } catch { /* ignore */ }
    }
}

/**
 * 深度检视单个图表（回读真实系列、坐标轴、位置与同表重叠情况）。
 */
export function inspectChart(opt = {}) {
    const { wb, ws, item: holder, name: chartName, index, resolvedAcrossSheets } = resolveChartTarget(opt)
    const chart = holder?.Chart
    let title = ''
    let chartType = null
    let hasLegend = null
    const series = []
    try {
        if (chart?.HasTitle && chart?.ChartTitle) title = String(chart.ChartTitle.Text || '')
        chartType = chart?.ChartType ?? null
        hasLegend = chart?.HasLegend ?? null
        const sc = chart?.SeriesCollection?.()
        const cnt = Number(sc?.Count) || 0
        for (let i = 1; i <= cnt; i++) {
            const s = sc.Item(i)
            if (!s) continue
            series.push({
                index: i,
                name: String(s.Name || `Series ${i}`),
                axisGroup: Number(s.AxisGroup) || 1,
                chartType: s.ChartType ?? chartType,
                hasDataLabels: !!s.HasDataLabels
            })
        }
    } catch { /* ignore */ }

    const box = {
        name: chartName,
        left: Number(holder.Left) || 0,
        top: Number(holder.Top) || 0,
        width: Number(holder.Width) || 0,
        height: Number(holder.Height) || 0
    }
    const others = collectChartBoxes(ws, chartName)
    const overlapsWith = others.filter((b) => boxesOverlap(box, b, 2)).map((b) => b.name)

    return {
        sheet: ws.Name,
        ...(resolvedAcrossSheets ? { resolvedAcrossSheets: true } : {}),
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        index,
        name: chartName,
        title,
        chartType,
        hasLegend,
        position: { left: box.left, top: box.top, width: box.width, height: box.height },
        seriesCount: series.length,
        series,
        overlapsWith
    }
}

/**
 * 列出工作表内已有图表。
 */
export function listCharts(opt = {}) {
    const { wb, ws } = resolveSheetAndBook(opt.sheet, opt.book)
    const col = getChartCollection(ws)
    const charts = []
    if (col) {
        const count = Number(col.Count) || 0
        for (let i = 1; i <= count; i++) {
            let item = null
            try { item = col.Item(i) } catch { item = null }
            if (!item) continue
            let title = ''
            let chartType = null
            try {
                if (item.Chart?.HasTitle && item.Chart?.ChartTitle) {
                    title = String(item.Chart.ChartTitle.Text || '')
                }
                chartType = item.Chart?.ChartType ?? null
            } catch { /* ignore */ }
            charts.push({
                index: i,
                name: String(item.Name || `Chart ${i}`),
                title,
                chartType,
                left: Number(item.Left) || 0,
                top: Number(item.Top) || 0,
                width: Number(item.Width) || 0,
                height: Number(item.Height) || 0
            })
        }
    }
    return {
        sheet: ws.Name,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        count: charts.length,
        charts
    }
}

/**
 * 创建图表。
 */
export function createChart(sourceAddress, opt = {}) {
    if (!sourceAddress || !String(sourceAddress).trim()) {
        throw codedError('EARGS', 'create_chart 需要提供源数据区域 address（如 "A1:C8"）', { hint: '请先用 inspect_sheet 确认含表头与数值列的区域地址。' })
    }
    const targetAddr = attachBook(String(sourceAddress).trim(), opt.book)
    const src = range(targetAddr)
    const wb = src.book ? bookByName(src.book) : workbook()
    const targetWs = opt.targetSheet ? sheetOrCreateIn(wb, opt.targetSheet, true) : src.ws
    assertWritable(wb, targetWs)

    const b = rangeBounds(src.r)
    if (b.rows < 2 && b.cols < 2) {
        throw codedError('EARGS', `数据区域「${src.sheetName}!${src.addr}」过小，至少需要 2 行或 2 列才能生成图表`, { hint: '请扩大源数据区域以同时包含分类标签与数值系列。' })
    }

    const typeInfo = resolveChartType(opt.type || 'column')
    const plan = analyzeChartData(src, opt, typeInfo.key)
    const existingCol = getChartCollection(targetWs)
    const existingCount = existingCol ? (Number(existingCol.Count) || 0) : 0
    const pos = resolveChartPosition(targetWs, opt, existingCount, plan)

    let holder = null
    let chart = null
    let firstErr = null

    try {
        if (targetWs.Shapes && typeof targetWs.Shapes.AddChart2 === 'function') {
            holder = targetWs.Shapes.AddChart2(-1, typeInfo.code, pos.left, pos.top, pos.width, pos.height)
            chart = holder?.Chart || null
        }
    } catch (e) {
        firstErr = e
        holder = null
        chart = null
    }

    if (!chart) {
        try {
            const col = getChartCollection(targetWs)
            if (col && typeof col.Add === 'function') {
                holder = col.Add(pos.left, pos.top, pos.width, pos.height)
                chart = holder?.Chart || null
                if (chart) chart.ChartType = typeInfo.code
            }
        } catch (e) {
            if (!firstErr) firstErr = e
        }
    }

    if (!holder || !chart) {
        throw codedError('EUNSUPPORTED', '当前 WPS 宿主环境不支持通过 JSAPI 创建原生图表', {
            hint: firstErr ? String(firstErr?.message || firstErr) : '未找到 Shapes.AddChart2 或 ChartObjects.Add 接口'
        })
    }

    if (opt.name) {
        try { holder.Name = String(opt.name).trim() } catch { /* ignore */ }
    }
    if (typeof opt.title === 'string' && opt.title.trim()) {
        try {
            chart.HasTitle = true
            if (chart.ChartTitle) chart.ChartTitle.Text = opt.title.trim()
        } catch { /* ignore */ }
    } else if (opt.title === false) {
        try { chart.HasTitle = false } catch { /* ignore */ }
    }

    const { bindingMode, seriesMeta } = bindChartSeries(chart, src, plan, opt)
    applyChartPolish(chart, plan, seriesMeta, opt)

    let finalName = String(opt.name || '')
    try { finalName = String(holder.Name || finalName || `Chart ${existingCount + 1}`) } catch { /* ignore */ }

    const warnings = [...plan.warnings]
    if (pos.positionAdjusted) {
        warnings.push(`原位置与同表已有图表重叠，已自动下移到 top=${pos.top}pt`)
    }

    return {
        created: true,
        sheet: targetWs.Name,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        source: `${src.sheetName}!${src.addr}`,
        chartName: finalName,
        chartType: typeInfo.key,
        chartTypeLabel: typeInfo.label,
        title: typeof opt.title === 'string' ? opt.title.trim() : '',
        bindingMode,
        categories: plan.categories,
        series: seriesMeta,
        ...(plan.autoExcludedColumns.length ? { autoExcludedColumns: plan.autoExcludedColumns } : {}),
        ...(warnings.length ? { warnings } : {}),
        ...(plan.layoutTip ? { layoutTip: plan.layoutTip } : {}),
        positionAdjusted: pos.positionAdjusted,
        position: { left: pos.left, top: pos.top, width: pos.width, height: pos.height }
    }
}

/**
 * 修改工作表内已有图表（标题/类型/数据源/数据标签/图例/坐标轴/位置尺寸/名称）。
 */
export function updateChart(opt = {}) {
    const { wb, ws, item: holder, name: previousName, resolvedAcrossSheets } = resolveChartTarget(opt)
    assertWritable(wb, ws)
    const chart = holder?.Chart
    if (!chart) throw codedError('EUNSUPPORTED', `图表「${previousName}」未暴露 Chart 对象`)

    let typeKey = null
    if (opt.type !== undefined && opt.type !== null && String(opt.type).trim()) {
        const typeInfo = resolveChartType(opt.type)
        chart.ChartType = typeInfo.code
        typeKey = typeInfo.key
    }

    let plan = null
    let bindingMode = null
    let seriesMeta = []
    const srcAddr = opt.address || opt.source
    if (srcAddr && String(srcAddr).trim()) {
        const targetAddr = attachBook(String(srcAddr).trim(), opt.book)
        const src = range(targetAddr)
        const b = rangeBounds(src.r)
        if (b.rows < 2 && b.cols < 2) {
            throw codedError('EARGS', `数据区域「${src.sheetName}!${src.addr}」过小，至少需要 2 行或 2 列`, {
                hint: '请扩大源数据区域以包含分类标签与数值系列。'
            })
        }
        plan = analyzeChartData(src, opt, typeKey || 'column')
        const bound = bindChartSeries(chart, src, plan, opt)
        bindingMode = bound.bindingMode
        seriesMeta = bound.seriesMeta
    }

    if (opt.newName && String(opt.newName).trim()) {
        try { holder.Name = String(opt.newName).trim() } catch { /* ignore */ }
    }

    if (typeof opt.title === 'string') {
        try {
            if (opt.title.trim()) {
                chart.HasTitle = true
                if (chart.ChartTitle) chart.ChartTitle.Text = opt.title.trim()
            } else {
                chart.HasTitle = false
            }
        } catch { /* ignore */ }
    } else if (opt.title === false) {
        try { chart.HasTitle = false } catch { /* ignore */ }
    }

    applyChartPolish(chart, plan || { chartTypeKey: typeKey || 'column' }, seriesMeta, {
        ...opt,
        // update 时未显式传 legend/dataLabels 则不覆盖已有开关（除非同时重绑了数据源）
        ...(opt.legend === undefined && !plan ? { legend: chart.HasLegend } : {}),
        // 仅更新标题/位置/图例等时不要重置已有系列配色
        ...(!opt.palette && !opt.colors && !opt.series && !plan ? { skipPalette: true } : {})
    })

    if (opt.anchor) {
        const box = parseAnchorBox(ws, opt.anchor, Number(holder.Width) || 480, Number(holder.Height) || 300)
        if (box) {
            holder.Left = box.left
            holder.Top = box.top
        }
    }
    if (opt.left !== undefined && Number.isFinite(Number(opt.left))) holder.Left = Number(opt.left)
    if (opt.top !== undefined && Number.isFinite(Number(opt.top))) holder.Top = Number(opt.top)
    if (opt.width !== undefined && Number(opt.width) > 40) holder.Width = Math.round(Number(opt.width))
    if (opt.height !== undefined && Number(opt.height) > 40) holder.Height = Math.round(Number(opt.height))

    let finalName = previousName
    try { finalName = String(holder.Name || previousName) } catch { /* ignore */ }
    let finalTitle = ''
    try { if (chart.HasTitle && chart.ChartTitle) finalTitle = String(chart.ChartTitle.Text || '') } catch { /* ignore */ }

    return {
        updated: true,
        sheet: ws.Name,
        ...(resolvedAcrossSheets ? { resolvedAcrossSheets: true } : {}),
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        chartName: finalName,
        ...(previousName !== finalName ? { previousName } : {}),
        chartType: typeKey ?? (chart.ChartType ?? null),
        title: finalTitle,
        ...(bindingMode ? { bindingMode } : {}),
        ...(seriesMeta.length ? { series: seriesMeta } : {}),
        ...(plan?.autoExcludedColumns?.length ? { autoExcludedColumns: plan.autoExcludedColumns } : {}),
        ...(plan?.warnings?.length ? { warnings: plan.warnings } : {}),
        ...(plan?.layoutTip ? { layoutTip: plan.layoutTip } : {}),
        position: {
            left: Number(holder.Left) || 0,
            top: Number(holder.Top) || 0,
            width: Number(holder.Width) || 0,
            height: Number(holder.Height) || 0
        }
    }
}

/**
 * 导出图表为图片文件（PNG / JPG / GIF / BMP）。
 */
export function exportChart(opt = {}) {
    const outputPath = String(opt.outputPath || opt.path || opt.filePath || '').trim()
    if (!outputPath) {
        throw codedError('EARGS', 'manage_chart(export) 需要提供 outputPath（导出图片绝对路径）', {
            hint: '示例：manage_chart({ action: "export", name: "Chart 1", outputPath: "C:\\\\path\\\\chart.png", format: "PNG" })'
        })
    }
    const format = normalizeExportFormat(opt.format, outputPath)
    const { wb, ws, item: holder, name: chartName, resolvedAcrossSheets } = resolveChartTarget(opt)
    const chart = holder?.Chart
    if (!chart || typeof chart.Export !== 'function') {
        throw codedError('EUNSUPPORTED', `当前 WPS 宿主环境不支持 Chart.Export 导出图表「${chartName}」`)
    }
    chart.Export(outputPath, format)
    return {
        exported: true,
        sheet: ws.Name,
        ...(resolvedAcrossSheets ? { resolvedAcrossSheets: true } : {}),
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        chartName,
        outputPath,
        format
    }
}

/**
 * 删除工作表内指定图表（按名称或 1-based 序号）。
 */
export function deleteChart(opt = {}) {
    const { wb, ws, item: target, name: targetName, resolvedAcrossSheets } = resolveChartTarget(opt)
    assertWritable(wb, ws)
    target.Delete()
    return {
        deleted: true,
        sheet: ws.Name,
        ...(resolvedAcrossSheets ? { resolvedAcrossSheets: true } : {}),
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        chartName: targetName
    }
}

/**
 * 统一图表管理工具入口（create / list / inspect / update / delete / export）。
 */
export function manageChart(args = {}) {
    const a = args && typeof args === 'object' ? args : {}
    const action = String(a.action || 'create').trim().toLowerCase()
    if (action === 'list') return listCharts(a)
    if (action === 'inspect') return inspectChart(a)
    if (action === 'update') return updateChart(a)
    if (action === 'export') return exportChart(a)
    if (action === 'delete') return deleteChart(a)
    if (action === 'create') return createChart(a.address || a.source, a)
    throw codedError('EARGS', `未知的图表操作 action="${a.action}"`, {
        hint: '可选：create（创建）、list（列出）、inspect（检视详情）、update（修改）、delete（删除）、export（导出图片）'
    })
}

/* ------------------------------------------------------------------ *
 * 表格图片管理（insert / list / update / delete / export_range）
 * ------------------------------------------------------------------ */

/**
 * 列出工作表内已有图片。
 */
export function listImages(opt = {}) {
    const { wb, ws } = resolveSheetAndBook(opt.sheet, opt.book)
    const list = collectSheetImages(ws)
    const images = list.map((sh, i) => serializeImageShape(sh, i + 1))
    return {
        sheet: ws.Name,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        count: images.length,
        images
    }
}

/**
 * 向工作表插入图片（支持锚点单元格、fitCell 贴合区域、cm/mm/px/pt 单位、停靠模式与自动右侧排布）。
 */
export function insertImage(opt = {}) {
    const filePath = String(opt.path || opt.imagePath || opt.filePath || opt.url || '').trim()
    if (!filePath) {
        throw codedError('EARGS', 'manage_image(insert) 需要提供图片路径 path（本地绝对路径或 URL）', {
            hint: '示例：manage_image({ action: "insert", path: "C:\\\\path\\\\logo.png", anchor: "E2", width: 6, unit: "cm" })'
        })
    }

    const anchorRaw = String(opt.anchor || opt.address || '').trim()
    const parsedAnchor = anchorRaw ? parseTarget(anchorRaw, '') : null
    const wb = (opt.book || parsedAnchor?.book) ? bookByName(opt.book || parsedAnchor?.book) : workbook()
    const wantSheet = opt.targetSheet || opt.sheet || parsedAnchor?.sheetName || ''
    const ws = wantSheet ? sheetIn(wb, wantSheet) : wb.ActiveSheet
    if (!ws) throw codedError('ENOSHEET', `找不到工作表「${wantSheet}」`)
    assertWritable(wb, ws)

    const unit = opt.unit || 'pt'
    const hasExplicitW = opt.width !== undefined && opt.width !== null && opt.width !== ''
    const hasExplicitH = opt.height !== undefined && opt.height !== null && opt.height !== ''
    const explicitW = hasExplicitW ? visualUnitToPt(opt.width, unit, 'width') : null
    const explicitH = hasExplicitH ? visualUnitToPt(opt.height, unit, 'height') : null

    const existingImages = collectSheetImages(ws).length
    const existingCharts = (() => {
        const col = getChartCollection(ws)
        return col ? (Number(col.Count) || 0) : 0
    })()

    let left = 24
    let top = 20
    let wArg = explicitW !== null ? explicitW : -1
    let hArg = explicitH !== null ? explicitH : -1
    const wantFitCell = opt.fitCell === true || opt.fit === true

    if (anchorRaw) {
        const box = parseAnchorBox(ws, anchorRaw)
        if (box) {
            const shouldFit = wantFitCell || (box.isMultiCell && !hasExplicitW && !hasExplicitH)
            if (shouldFit) {
                const pad = Math.max(0, Number(opt.padding ?? 2) || 0)
                left = box.left + pad
                top = box.top + pad
                if (!hasExplicitW) wArg = Math.max(12, box.width - pad * 2)
                if (!hasExplicitH) hArg = Math.max(12, box.height - pad * 2)
            } else {
                left = box.left
                top = box.top
            }
        }
    } else if (opt.left !== undefined || opt.top !== undefined) {
        if (opt.left !== undefined) left = visualCoordToPt(opt.left, unit, 'left')
        if (opt.top !== undefined) top = visualCoordToPt(opt.top, unit, 'top')
    } else {
        let col2 = 0
        try {
            const u = usedBounds(ws)
            col2 = u?.col2 || 0
        } catch { col2 = 0 }
        left = Math.min(920, Math.max(24, col2 * 64 + 24))
        top = 20 + (existingImages + existingCharts) * 180
    }

    let sh = null
    let firstErr = null
    const shapes = getShapeCollection(ws)
    try {
        if (shapes && typeof shapes.AddPicture === 'function') {
            sh = shapes.AddPicture(filePath, opt.linkToFile ? -1 : 0, opt.saveWithDoc === false ? 0 : -1, left, top, wArg, hArg)
        }
    } catch (e) {
        firstErr = e
        sh = null
    }

    if (!sh) {
        try {
            const pics = getPicturesCollection(ws)
            if (pics && typeof pics.Insert === 'function') {
                sh = pics.Insert(filePath)
                if (sh) {
                    sh.Left = left
                    sh.Top = top
                    if (wArg > 0) sh.Width = wArg
                    if (hArg > 0) sh.Height = hArg
                }
            }
        } catch (e) {
            if (!firstErr) firstErr = e
        }
    }

    if (!sh) {
        throw codedError('EUNSUPPORTED', '当前 WPS 宿主环境不支持通过 JSAPI 插入图片', {
            hint: firstErr ? String(firstErr?.message || firstErr) : '未找到 Shapes.AddPicture 或 Pictures.Insert 接口'
        })
    }

    const keepAspect = opt.keepAspect !== false && opt.lockAspect !== false
    try { sh.LockAspectRatio = keepAspect ? -1 : 0 } catch { /* ignore */ }
    const placementCode = resolvePlacement(opt.placement, wantFitCell ? 1 : 2)
    try { sh.Placement = placementCode } catch { /* ignore */ }
    if (opt.name && String(opt.name).trim()) {
        try { sh.Name = String(opt.name).trim() } catch { /* ignore */ }
    }
    if (opt.altText !== undefined) {
        try { sh.AlternativeText = String(opt.altText || '') } catch { /* ignore */ }
    }
    if (opt.rotation !== undefined && Number.isFinite(Number(opt.rotation))) {
        try { sh.Rotation = Number(opt.rotation) } catch { /* ignore */ }
    }

    const imagesCount = collectSheetImages(ws).length
    const finalName = String(sh.Name || `Picture ${imagesCount}`)
    return {
        inserted: true,
        sheet: ws.Name,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        imageName: finalName,
        path: filePath,
        position: {
            left: Number(sh.Left) || left,
            top: Number(sh.Top) || top,
            width: Number(sh.Width) || (wArg > 0 ? wArg : 0),
            height: Number(sh.Height) || (hArg > 0 ? hArg : 0)
        },
        topLeftCell: safeRangeAddr(sh.TopLeftCell),
        placement: PLACEMENT_NAMES[Number(sh.Placement)] || PLACEMENT_NAMES[placementCode] || 'move',
        imagesCount
    }
}

/**
 * 修改工作表内已有图片（位置/锚点/尺寸/等比锁/停靠模式/旋转/替代文字/重命名）。
 */
export function updateImage(opt = {}) {
    const { wb, ws } = resolveSheetAndBook(opt.sheet, opt.book)
    assertWritable(wb, ws)
    const { item: sh, name: previousName } = findImageObject(ws, opt)
    const unit = opt.unit || 'pt'

    if (opt.keepAspect !== undefined || opt.lockAspect !== undefined) {
        const keep = opt.keepAspect !== false && opt.lockAspect !== false
        try { sh.LockAspectRatio = keep ? -1 : 0 } catch { /* ignore */ }
    }

    const anchorRaw = String(opt.anchor || opt.address || '').trim()
    const hasExplicitW = opt.width !== undefined && opt.width !== null && opt.width !== ''
    const hasExplicitH = opt.height !== undefined && opt.height !== null && opt.height !== ''
    const wantFitCell = opt.fitCell === true || opt.fit === true

    if (anchorRaw) {
        const box = parseAnchorBox(ws, anchorRaw, Number(sh.Width) || 240, Number(sh.Height) || 160)
        if (box) {
            const shouldFit = wantFitCell || (box.isMultiCell && !hasExplicitW && !hasExplicitH)
            if (shouldFit) {
                const pad = Math.max(0, Number(opt.padding ?? 2) || 0)
                sh.Left = box.left + pad
                sh.Top = box.top + pad
                if (!hasExplicitW) sh.Width = Math.max(12, box.width - pad * 2)
                if (!hasExplicitH) sh.Height = Math.max(12, box.height - pad * 2)
            } else {
                sh.Left = box.left
                sh.Top = box.top
            }
        }
    }

    if (opt.left !== undefined && opt.left !== null && opt.left !== '') {
        sh.Left = visualCoordToPt(opt.left, unit, 'left')
    }
    if (opt.top !== undefined && opt.top !== null && opt.top !== '') {
        sh.Top = visualCoordToPt(opt.top, unit, 'top')
    }
    if (hasExplicitW) sh.Width = visualUnitToPt(opt.width, unit, 'width')
    if (hasExplicitH) sh.Height = visualUnitToPt(opt.height, unit, 'height')

    if (opt.placement !== undefined) {
        const placementCode = resolvePlacement(opt.placement)
        try { sh.Placement = placementCode } catch { /* ignore */ }
    }
    if (opt.rotation !== undefined && Number.isFinite(Number(opt.rotation))) {
        try { sh.Rotation = Number(opt.rotation) } catch { /* ignore */ }
    }
    if (opt.altText !== undefined) {
        try { sh.AlternativeText = String(opt.altText || '') } catch { /* ignore */ }
    }
    if (opt.newName && String(opt.newName).trim()) {
        try { sh.Name = String(opt.newName).trim() } catch { /* ignore */ }
    }

    const finalName = String(sh.Name || previousName)
    return {
        updated: true,
        sheet: ws.Name,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        imageName: finalName,
        ...(previousName !== finalName ? { previousName } : {}),
        position: {
            left: Number(sh.Left) || 0,
            top: Number(sh.Top) || 0,
            width: Number(sh.Width) || 0,
            height: Number(sh.Height) || 0
        },
        topLeftCell: safeRangeAddr(sh.TopLeftCell),
        placement: PLACEMENT_NAMES[Number(sh.Placement)] || 'move'
    }
}

/**
 * 删除工作表内指定图片（或传 all:true + confirm:true 清空全部图片）。
 */
export function deleteImage(opt = {}) {
    const { wb, ws } = resolveSheetAndBook(opt.sheet, opt.book)
    assertWritable(wb, ws)

    if (opt.all === true) {
        const list = collectSheetImages(ws)
        const names = list.map((sh, i) => String(sh.Name || `Picture ${i + 1}`))
        if (opt.confirm !== true) {
            return {
                dryRun: true,
                confirmRequired: true,
                sheet: ws.Name,
                ...(opt.book ? { book: bookLabel(wb) } : {}),
                count: list.length,
                names,
                hint: '确认删除全部图片请传 confirm:true'
            }
        }
        for (let i = list.length - 1; i >= 0; i--) {
            list[i].Delete()
        }
        return {
            deleted: true,
            sheet: ws.Name,
            ...(opt.book ? { book: bookLabel(wb) } : {}),
            deletedCount: list.length,
            deletedNames: names,
            remainingCount: collectSheetImages(ws).length
        }
    }

    const { item: target, name: targetName } = findImageObject(ws, opt)
    target.Delete()
    return {
        deleted: true,
        sheet: ws.Name,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        imageName: targetName,
        deletedCount: 1,
        remainingCount: collectSheetImages(ws).length
    }
}

/**
 * 将表格指定区域导出为图片（CopyPicture -> 临时 ChartObject -> Paste -> Export -> finally 必删临时图表）。
 */
export function exportRangeImage(opt = {}) {
    const addrRaw = String(opt.address || opt.source || '').trim()
    if (!addrRaw) {
        throw codedError('EARGS', 'manage_image(export_range) 需要提供源区域 address（如 "汇总!A1:E12"）', {
            hint: '示例：manage_image({ action: "export_range", address: "A1:E10", outputPath: "C:\\\\path\\\\table.png" })'
        })
    }
    const outputPath = String(opt.outputPath || opt.path || opt.filePath || '').trim()
    if (!outputPath) {
        throw codedError('EARGS', 'manage_image(export_range) 需要提供 outputPath（导出图片绝对路径）', {
            hint: '示例：outputPath: "C:\\\\path\\\\table.png"'
        })
    }
    const format = normalizeExportFormat(opt.format, outputPath)
    const targetAddr = attachBook(addrRaw, opt.book)
    const src = range(targetAddr)
    const wb = src.book ? bookByName(src.book) : workbook()
    const ws = src.ws

    if (typeof src.r.CopyPicture !== 'function') {
        throw codedError('EUNSUPPORTED', '当前 WPS 宿主环境不支持 Range.CopyPicture 区域截图')
    }
    const col = getChartCollection(ws)
    if (!col || typeof col.Add !== 'function') {
        throw codedError('EUNSUPPORTED', '当前 WPS 宿主环境不支持创建临时图表容器以导出区域图片')
    }

    const b = rangeBounds(src.r)
    const rawW = Number(src.r.Width)
    const rawH = Number(src.r.Height)
    const width = Math.max(40, Math.round(Number.isFinite(rawW) && rawW > 0 ? rawW : b.cols * 64))
    const height = Math.max(40, Math.round(Number.isFinite(rawH) && rawH > 0 ? rawH : b.rows * 20))

    let tempHolder = null
    try {
        src.r.CopyPicture(1, 2)
        tempHolder = col.Add(0, 0, width, height)
        const tempChart = tempHolder?.Chart
        if (!tempChart || typeof tempChart.Paste !== 'function' || typeof tempChart.Export !== 'function') {
            throw codedError('EUNSUPPORTED', '临时图表对象不支持 Paste/Export，无法完成区域导出图片')
        }
        tempChart.Paste()
        tempChart.Export(outputPath, format)
    } finally {
        if (tempHolder) {
            try { tempHolder.Delete() } catch { /* 绝不残留临时图表 */ }
        }
    }

    return {
        exported: true,
        sheet: src.sheetName,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        source: `${src.sheetName}!${src.addr}`,
        outputPath,
        format,
        width,
        height
    }
}

/**
 * 统一表格图片管理工具入口（insert / list / update / delete / export_range）。
 */
export function manageImage(args = {}) {
    const a = args && typeof args === 'object' ? args : {}
    const hasPath = Boolean(a.path || a.imagePath || a.filePath || a.url)
    const action = String(a.action || (hasPath ? 'insert' : 'list')).trim().toLowerCase()
    if (action === 'list') return listImages(a)
    if (action === 'insert') return insertImage(a)
    if (action === 'update') return updateImage(a)
    if (action === 'delete') return deleteImage(a)
    if (action === 'export_range') return exportRangeImage(a)
    throw codedError('EARGS', `未知的图片操作 action="${a.action}"`, {
        hint: '可选：insert（插入）、list（列出）、update（调整）、delete（删除）、export_range（区域导出图片）'
    })
}

function asStrArray(v) {
    if (!v) return []
    if (Array.isArray(v)) return v.map((x) => String(x || '').trim()).filter(Boolean)
    return String(v).split(/[，,]/).map((x) => x.trim()).filter(Boolean)
}

function normalizeValueSpecs(rawValues) {
    const arr = Array.isArray(rawValues) ? rawValues : (rawValues ? [rawValues] : [])
    return arr.map((v) => {
        if (typeof v === 'string') {
            return { column: v.trim(), fn: 'sum', name: '' }
        }
        const col = String(v?.column || v?.field || '').trim()
        const fn = String(v?.fn || v?.agg || 'sum').trim().toLowerCase()
        if (!PIVOT_AGGS[fn]) {
            throw codedError('EARGS', `不支持的数据透视聚合方式：${fn}`, {
                hint: '可选：sum / count / avg / max / min'
            })
        }
        return { column: col, fn: fn === 'average' ? 'avg' : fn, name: String(v?.name || '').trim() }
    }).filter((x) => x.column)
}

function uniqueSheetName(wb, base) {
    const existing = new Set(sheetNames(wb))
    const clean = String(base || '透视表').replace(/[\\/:?*[\]]/g, '_').slice(0, 26)
    if (!existing.has(clean)) return clean
    let idx = 2
    while (existing.has(`${clean}_${idx}`)) idx++
    return `${clean}_${idx}`
}

function computeAgg(list, fn) {
    if (fn === 'count') return list.length
    if (fn === 'sum') {
        if (!list.length) return 0
        const nums = list.map(toNumberish).filter((x) => x !== null && Number.isFinite(x))
        return nums.length ? round3(nums.reduce((a, b) => a + b, 0)) : 0
    }
    if (!list.length) return null
    const nums = list.map(toNumberish).filter((x) => x !== null && Number.isFinite(x))
    if (!nums.length) return null
    if (fn === 'avg') return round3(nums.reduce((a, b) => a + b, 0) / nums.length)
    if (fn === 'max') return round3(Math.max(...nums))
    if (fn === 'min') return round3(Math.min(...nums))
    return null
}

/**
 * 创建数据透视表（支持 WPS 原生透视表 + 自动降级可编辑二维交叉矩阵）。
 */
export function createPivot(sourceAddress, opt = {}) {
    if (!sourceAddress || !String(sourceAddress).trim()) {
        throw codedError('EARGS', 'create_pivot 需要提供源数据区域 address（如 "销售明细!A1:F100"）', { hint: '请传入含表头行与至少 1 行明细数据的连续矩形区域。' })
    }
    const rowFields = asStrArray(opt.rows)
    const colFields = asStrArray(opt.columns)
    const filterFields = asStrArray(opt.filters)
    const valSpecs = normalizeValueSpecs(opt.values)

    if (!rowFields.length && !colFields.length) {
        throw codedError('EARGS', 'create_pivot 至少需要指定 rows 或 columns 维度列', { hint: '示例：rows:["部门"] 或 columns:["季度"]。' })
    }
    if (!valSpecs.length) {
        throw codedError('EARGS', 'create_pivot 需要提供至少一个 values 聚合字段（如 [{column:"销售额", fn:"sum"}]）', { hint: '常用聚合函数 fn：sum / count / avg / max / min。' })
    }

    const mode = String(opt.mode || 'auto').trim().toLowerCase()
    if (!['auto', 'native', 'matrix'].includes(mode)) {
        throw codedError('EARGS', `未知的透视模式 mode="${opt.mode}"`, {
            hint: '可选：auto（自动，原生优先/失败回退矩阵）、native（原生透视表）、matrix（可编辑二维矩阵）'
        })
    }

    const targetAddr = attachBook(String(sourceAddress).trim(), opt.book)
    const src = range(targetAddr)
    const wb = src.book ? bookByName(src.book) : workbook()

    // 先读出表头与明细：必须传 noBudget:true，避免 read() 12KB 字符预算静默截断数据导致透视汇总算错
    const data = read(targetAddr, { maxCells: 50000, noBudget: true })
    const rawGrid = Array.isArray(data?.values) ? data.values : []
    if (data?.truncated || data?.hasMore) {
        throw codedError('ERANGE', `源区域「${src.sheetName}!${src.addr}」超过透视读取上限（已读 ${rawGrid.length} 行，仍有截断），不能基于不完整数据生成透视表`, {
            hint: '请缩小 sourceAddress 范围，或改用 profile_range / mode:"native" 原生透视表。'
        })
    }
    if (rawGrid.length < 2) {
        throw codedError('EARGS', `源区域「${src.sheetName}!${src.addr}」数据不足 2 行（需包含表头和至少 1 行数据）`, { hint: '请先检查区域是否只框到了标题行或空行。' })
    }
    const headers = rawGrid[0].map((h, i) => String(h ?? '').trim() || `列${i + 1}`)
    const colIdx = new Map()
    headers.forEach((h, i) => {
        if (!colIdx.has(h)) colIdx.set(h, i)
    })

    const allCols = [...rowFields, ...colFields, ...filterFields, ...valSpecs.map((v) => v.column)]
    for (const c of allCols) {
        if (!colIdx.has(c)) {
            throw codedError('ENOENT', `在「${src.sheetName}」找不到字段列「${c}」`, {
                hint: `可用列名：${headers.join('、')}`
            })
        }
    }

    // 解析目标工作簿、工作表与落点单元
    let destWb = wb
    let destWs
    let destCell = 'A1'
    if (opt.target && String(opt.target).trim()) {
        const rawTarget = String(opt.target).trim()
        const bareTarget = rawTarget.replace(/^'?\[[^\]]*\]/, '').replace(/'$/, '').trim()
        if (!bareTarget.includes('!') && !/^\$?[A-Za-z]{1,3}\$?\d+$/.test(bareTarget)) {
            const parsed0 = parseTarget(rawTarget, '')
            destWb = parsed0.book ? bookByName(parsed0.book) : wb
            destWs = sheetOrCreateIn(destWb, bareTarget, true)
            destCell = 'A1'
        } else {
            const parsed = parseTarget(rawTarget, '')
            destWb = parsed.book ? bookByName(parsed.book) : wb
            const destName = parsed.sheetName || uniqueSheetName(destWb, `透视_${src.sheetName}`)
            destWs = sheetOrCreateIn(destWb, destName, true)
            destCell = parsed.addr ? parsed.addr.split(':')[0] : 'A1'
        }
    } else {
        const destName = uniqueSheetName(wb, `透视_${src.sheetName}`)
        destWs = sheetOrCreateIn(wb, destName, true)
    }
    assertWritable(destWb, destWs)

    const pivotName = String(opt.name || `透视表_${src.sheetName}`).trim()
    let fallbackReason = ''

    if (mode === 'auto' || mode === 'native') {
        try {
            const caches = typeof wb.PivotCaches === 'function' ? wb.PivotCaches() : wb.PivotCaches
            if (!caches || typeof caches.Create !== 'function') {
                throw new Error('PivotCaches.Create 不可用')
            }
            const cache = caches.Create(1, src.r)
            if (!cache || typeof cache.CreatePivotTable !== 'function') {
                throw new Error('PivotCache.CreatePivotTable 不可用')
            }
            const destRange = destWs.Range(destCell)
            const pt = cache.CreatePivotTable(destRange, pivotName)
            if (!pt || typeof pt.PivotFields !== 'function') {
                throw new Error('CreatePivotTable 未返回有效透视表对象')
            }

            for (const rf of rowFields) {
                const pf = pt.PivotFields(rf)
                if (pf) pf.Orientation = 1
            }
            for (const cf of colFields) {
                const pf = pt.PivotFields(cf)
                if (pf) pf.Orientation = 2
            }
            for (const ff of filterFields) {
                const pf = pt.PivotFields(ff)
                if (pf) pf.Orientation = 3
            }
            for (const v of valSpecs) {
                const pf = pt.PivotFields(v.column)
                const agg = PIVOT_AGGS[v.fn]
                const caption = v.name || `${agg.label}:${v.column}`
                pt.AddDataField(pf, caption, agg.code)
            }
            if (typeof pt.RefreshTable === 'function') pt.RefreshTable()

            return {
                mode: 'native',
                sheet: destWs.Name,
                ...(opt.book ? { book: bookLabel(wb) } : {}),
                address: destCell,
                pivotName,
                source: `${src.sheetName}!${src.addr}`,
                rows: rowFields,
                columns: colFields,
                values: valSpecs,
                filters: filterFields
            }
        } catch (err) {
            if (mode === 'native') {
                throw codedError('EUNSUPPORTED', `原生数据透视表创建失败：${String(err?.message || err)}`, {
                    hint: '可传 mode:"matrix" 直接生成可编辑的二维交叉汇总矩阵。'
                })
            }
            fallbackReason = String(err?.message || err)
        }
    }

    // Matrix 聚合模式（直接写可编辑二维表）
    const filterMap = opt.filterValues && typeof opt.filterValues === 'object' ? opt.filterValues : null
    const dataRows = rawGrid.slice(1).filter((row) => {
        if (!Array.isArray(row) || row.every((x) => x === null || x === undefined || x === '')) return false
        if (filterMap) {
            for (const [fk, fv] of Object.entries(filterMap)) {
                const idx = colIdx.get(fk)
                if (idx !== undefined && String(row[idx] ?? '') !== String(fv)) return false
            }
        }
        return true
    })

    const SEP = '\u0001'
    const rowKeyList = []
    const rowKeySet = new Set()
    const colKeyList = []
    const colKeySet = new Set()
    const buckets = new Map() // `${rk}\u0002${ck}` -> array of rows

    for (const row of dataRows) {
        const rkVals = rowFields.map((f) => String(row[colIdx.get(f)] ?? '（空）'))
        const rk = rkVals.join(SEP)
        if (!rowKeySet.has(rk)) {
            rowKeySet.add(rk)
            rowKeyList.push(rkVals)
        }

        const ckVals = colFields.map((f) => String(row[colIdx.get(f)] ?? '（空）'))
        const ck = ckVals.join(SEP)
        if (colFields.length && !colKeySet.has(ck)) {
            colKeySet.add(ck)
            colKeyList.push(ckVals)
        }

        const bKey = `${rk}\u0002${ck}`
        if (!buckets.has(bKey)) buckets.set(bKey, [])
        buckets.get(bKey).push(row)
    }

    rowKeyList.sort((a, b) => a.join('|').localeCompare(b.join('|'), 'zh-CN'))
    colKeyList.sort((a, b) => a.join('|').localeCompare(b.join('|'), 'zh-CN'))

    const colKeys = colFields.length ? colKeyList : [[]]
    const headerRow = [...rowFields]
    for (const ckVals of colKeys) {
        const prefix = ckVals.length ? `${ckVals.join(' / ')} · ` : ''
        for (const v of valSpecs) {
            headerRow.push(v.name ? `${prefix}${v.name}` : `${prefix}${v.column}(${PIVOT_AGGS[v.fn].label})`)
        }
    }
    if (colFields.length) {
        for (const v of valSpecs) {
            headerRow.push(`行合计 · ${v.name || `${v.column}(${PIVOT_AGGS[v.fn].label})`}`)
        }
    }

    const outGrid = [headerRow]
    for (const rkVals of rowKeyList) {
        const rk = rkVals.join(SEP)
        const line = [...rkVals]
        const allRowRows = []
        for (const ckVals of colKeys) {
            const ck = ckVals.join(SEP)
            const list = buckets.get(`${rk}\u0002${ck}`) || []
            allRowRows.push(...list)
            for (const v of valSpecs) {
                const idx = colIdx.get(v.column)
                line.push(computeAgg(list.map((r) => r[idx]), v.fn))
            }
        }
        if (colFields.length) {
            for (const v of valSpecs) {
                const idx = colIdx.get(v.column)
                line.push(computeAgg(allRowRows.map((r) => r[idx]), v.fn))
            }
        }
        outGrid.push(line)
    }

    // 总计行
    const totalLine = rowFields.length ? ['总计', ...Array(rowFields.length - 1).fill('')] : []
    for (const ckVals of colKeys) {
        const ck = ckVals.join(SEP)
        const colRows = []
        for (const rkVals of rowKeyList) {
            const list = buckets.get(`${rkVals.join(SEP)}\u0002${ck}`) || []
            colRows.push(...list)
        }
        for (const v of valSpecs) {
            const idx = colIdx.get(v.column)
            totalLine.push(computeAgg(colRows.map((r) => r[idx]), v.fn))
        }
    }
    if (colFields.length) {
        for (const v of valSpecs) {
            const idx = colIdx.get(v.column)
            totalLine.push(computeAgg(dataRows.map((r) => r[idx]), v.fn))
        }
    }
    outGrid.push(totalLine)

    const destBookLabel = bookLabel(destWb)
    const fullDest = attachBook(`${destWs.Name}!${destCell}`, destBookLabel)
    const wr = write(fullDest, outGrid, { createSheet: true })

    // 美化表头、总计行与列宽（失败不影响主数据返回）
    try {
        const startR = destWs.Range(destCell)
        const bStart = rangeBounds(startR)
        const hdrEnd = cellRef(bStart.row1, bStart.col1 + headerRow.length - 1)
        const totStart = cellRef(bStart.row1 + outGrid.length - 1, bStart.col1)
        const totEnd = cellRef(bStart.row1 + outGrid.length - 1, bStart.col1 + headerRow.length - 1)
        format(attachBook(`${destWs.Name}!${destCell}:${hdrEnd}`, destBookLabel), {
            bold: true, bgColor: 'F2F2F2', align: 'center', border: 'thin'
        })
        format(attachBook(`${destWs.Name}!${totStart}:${totEnd}`, destBookLabel), {
            bold: true, bgColor: 'F7F9FC', border: 'thin'
        })
        autoFit(wr.address ? attachBook(`${destWs.Name}!${wr.address}`, opt.book) : fullDest, { axis: 'col' })
    } catch { /* 样式失败不阻塞 */ }

    return {
        mode: 'matrix',
        ...(fallbackReason ? { fallbackReason } : {}),
        sheet: destWs.Name,
        ...(opt.book ? { book: bookLabel(wb) } : {}),
        address: wr.address || destCell,
        pivotName,
        source: `${src.sheetName}!${src.addr}`,
        rows: outGrid.length,
        cols: headerRow.length,
        groups: rowKeyList.length,
        rowFields,
        columns: colFields,
        values: valSpecs
    }
}
