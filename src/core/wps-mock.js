/**
 * wps-mock.js —— 浏览器预览用轻量 WPS Mock 适配层
 *
 * 用于在 macOS/Linux (arm64) 或普通浏览器中直接预览和验收 TaskPane 的完整交互
 * （文档状态栏、选区跟随、表格读写、只读/保护拦截、备份与一键回滚）。
 *
 * 通过 URL `?mock=1` 自动挂载，或在预览模式下点击「启用演示工作簿」动态注入。
 */

function colToNum(col) {
    let n = 0
    const s = String(col).toUpperCase()
    for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64)
    return n
}

function numToCol(num) {
    let n = num
    let s = ''
    while (n > 0) {
        const r = (n - 1) % 26
        s = String.fromCharCode(65 + r) + s
        n = Math.floor((n - 1) / 26)
    }
    return s
}

function parseAddr(addr) {
    const clean = String(addr || 'A1').replace(/\$/g, '').trim().toUpperCase()
    const colOnly = /^([A-Z]+):([A-Z]+)$/.exec(clean)
    if (colOnly) {
        return { row1: 1, col1: colToNum(colOnly[1]), row2: 1048576, col2: colToNum(colOnly[2]) }
    }
    const rowOnly = /^(\d+):(\d+)$/.exec(clean)
    if (rowOnly) {
        return { row1: Number(rowOnly[1]), col1: 1, row2: Number(rowOnly[2]), col2: 16384 }
    }
    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(clean)
    if (!m) return { row1: 1, col1: 1, row2: 1, col2: 1 }
    const col1 = colToNum(m[1])
    const row1 = Number(m[2])
    const col2 = m[3] ? colToNum(m[3]) : col1
    const row2 = m[4] ? Number(m[4]) : row1
    return {
        row1: Math.min(row1, row2),
        col1: Math.min(col1, col2),
        row2: Math.max(row1, row2),
        col2: Math.max(col1, col2)
    }
}

function makeRange(sheet, addr) {
    const { row1, col1, row2, col2 } = parseAddr(addr)
    const rows = row2 - row1 + 1
    const cols = col2 - col1 + 1
    const rangeAddr = rows === 1 && cols === 1
        ? `${numToCol(col1)}${row1}`
        : `${numToCol(col1)}${row1}:${numToCol(col2)}${row2}`

    const cell = (r, c) => sheet._cell(r, c)
    const guardWrite = () => {
        if (sheet._wb.ReadOnly) throw new Error('工作簿为只读状态，无法修改')
        if (sheet.ProtectContents) throw new Error(`工作表「${sheet.Name}」已开启保护，无法修改`)
    }

    const r = {
        Row: row1,
        Column: col1,
        Left: (col1 - 1) * 64,
        Top: (row1 - 1) * 20,
        Width: cols * 64,
        Height: rows * 20,
        Rows: { Count: rows },
        Columns: { Count: cols },
        Font: { Bold: false, Size: 11, Color: 0 },
        Interior: { Color: 0xffffff },
        Borders: { LineStyle: 0, Weight: 0, Color: 0 },
        FormatConditions: { Add: () => ({ Interior: {}, Font: {} }), Delete: () => {} },
        HorizontalAlignment: -4131,
        VerticalAlignment: -4108,
        WrapText: false,
        ColumnWidth: 10,
        RowHeight: 18,
        MergeCells: false,
        Address: () => (rows === 1 && cols === 1
            ? `$${numToCol(col1)}$${row1}`
            : `$${numToCol(col1)}$${row1}:$${numToCol(col2)}$${row2}`),
        Item: (ri, ci) => cell(row1 + ri - 1, col1 + ci - 1),
        get Value2() {
            if (rows === 1 && cols === 1) return cell(row1, col1).Value2
            const out = []
            for (let rr = row1; rr <= row2; rr++) {
                const line = []
                for (let cc = col1; cc <= col2; cc++) line.push(cell(rr, cc).Value2)
                out.push(line)
            }
            return out
        },
        set Value2(v) {
            guardWrite()
            if (Array.isArray(v)) {
                for (let i = 0; i < rows; i++) {
                    const rowArr = Array.isArray(v[i]) ? v[i] : [v[i]]
                    for (let j = 0; j < cols; j++) {
                        if (rowArr[j] !== undefined) cell(row1 + i, col1 + j).Value2 = rowArr[j]
                    }
                }
            } else {
                for (let rr = row1; rr <= row2; rr++) {
                    for (let cc = col1; cc <= col2; cc++) cell(rr, cc).Value2 = v
                }
            }
        },
        get Formula() {
            if (rows === 1 && cols === 1) return cell(row1, col1).Formula
            const out = []
            for (let rr = row1; rr <= row2; rr++) {
                const line = []
                for (let cc = col1; cc <= col2; cc++) line.push(cell(rr, cc).Formula)
                out.push(line)
            }
            return out
        },
        set Formula(v) {
            guardWrite()
            if (Array.isArray(v)) {
                for (let i = 0; i < rows; i++) {
                    const rowArr = Array.isArray(v[i]) ? v[i] : [v[i]]
                    for (let j = 0; j < cols; j++) {
                        if (rowArr[j] !== undefined) cell(row1 + i, col1 + j).Formula = rowArr[j]
                    }
                }
            } else {
                for (let rr = row1; rr <= row2; rr++) {
                    for (let cc = col1; cc <= col2; cc++) cell(rr, cc).Formula = v
                }
            }
        },
        ClearContents() {
            guardWrite()
            for (let rr = row1; rr <= row2; rr++) {
                for (let cc = col1; cc <= col2; cc++) {
                    const c = cell(rr, cc)
                    c.Value2 = null
                    c.Formula = ''
                }
            }
        },
        ClearFormats() {
            guardWrite()
        },
        Merge() { guardWrite(); r.MergeCells = true },
        UnMerge() { guardWrite(); r.MergeCells = false },
        Copy(dest) {
            if (!dest) return
            const val = r.Value2
            dest.Value2 = val
        },
        CopyPicture(_appearance, _format) { return true },
        AutoFit() {},
        get EntireRow() { return r },
        get EntireColumn() { return r }
    }
    return r
}

function makeSheet(wb, name, initialGrid) {
    const cells = new Map()
    const key = (r, c) => `${r},${c}`
    const sheet = {
        _wb: wb,
        Name: name,
        ProtectContents: false,
        AutoFilterMode: false,
        _charts: [],
        _images: [],
        _pivots: [],
        _cell(r, c) {
            const k = key(r, c)
            let obj = cells.get(k)
            if (!obj) {
                obj = {
                    _v: null,
                    _f: '',
                    Font: { Bold: false, Size: 11, Color: 0 },
                    Interior: { Color: 0xffffff },
                    NumberFormat: 'General',
                    MergeCells: false,
                    get Value2() { return this._v },
                    set Value2(val) {
                        this._v = val
                        if (typeof val === 'string' && val.startsWith('=')) this._f = val
                        else this._f = ''
                        wb.Saved = false
                    },
                    get Formula() { return this._f || (this._v == null ? '' : String(this._v)) },
                    set Formula(val) {
                        const s = String(val ?? '')
                        this._f = s
                        this._v = s.startsWith('=') ? s : val
                        wb.Saved = false
                    }
                }
                cells.set(k, obj)
            }
            return obj
        },
        Range(addr) { return makeRange(sheet, addr) },
        Cells: {
            Item: (r, c) => sheet._cell(r, c)
        },
        get UsedRange() {
            let maxR = 1
            let maxC = 1
            for (const [k, v] of cells.entries()) {
                if (v._v !== null && v._v !== undefined && v._v !== '') {
                    const [r, c] = k.split(',').map(Number)
                    if (r > maxR) maxR = r
                    if (c > maxC) maxC = c
                }
            }
            return makeRange(sheet, `A1:${numToCol(maxC)}${maxR}`)
        },
        Activate() { wb._activeSheet = sheet },
        Shapes: {
            get Count() { return sheet._charts.length + sheet._images.length },
            Item(i) {
                const all = [...sheet._charts, ...sheet._images]
                if (typeof i === 'number') return all[i - 1]
                return all.find((x) => x.Name === i)
            },
            AddChart2(_style, chartType, left, top, width, height) {
                const idx = sheet._charts.length + 1
                const makeAxis = () => ({
                    HasTitle: false,
                    AxisTitle: { Text: '' },
                    MinimumScale: undefined,
                    MaximumScale: undefined,
                    MajorUnit: undefined,
                    HasMajorGridlines: true,
                    MajorGridlines: { Border: { Color: 0 } },
                    TickLabels: { NumberFormat: 'General', Orientation: 0, Font: { Name: '', Size: 10, Color: 0 } }
                })
                const makeSeries = (name = '') => ({
                    Name: name,
                    XValues: null,
                    Values: null,
                    AxisGroup: 1,
                    ChartType: chartType ?? 51,
                    HasDataLabels: false,
                    Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { ForeColor: { RGB: 0 } } },
                    DataLabels() {
                        this._dl = this._dl || { ShowPercentage: false, ShowValue: false, ShowCategoryName: false }
                        return this._dl
                    },
                    Delete() {
                        const i = seriesList.indexOf(this)
                        if (i >= 0) seriesList.splice(i, 1)
                    }
                })
                const seriesList = [makeSeries('Series 1')]
                const axes = new Map()
                const groups = new Map()
                const item = {
                    Name: `Chart ${idx}`,
                    Type: 3,
                    Left: Number(left) || 0,
                    Top: Number(top) || 0,
                    Width: Number(width) || 480,
                    Height: Number(height) || 300,
                    Chart: {
                        ChartType: chartType ?? 51,
                        _pasted: false,
                        _lastExport: null,
                        HasTitle: false,
                        ChartTitle: { Text: '', Font: { Name: '', Size: 12, Bold: false, Color: 0 } },
                        HasLegend: true,
                        Legend: { Position: -4152, Font: { Name: '', Size: 10, Color: 0 } },
                        ChartArea: { Border: { Color: 0 } },
                        ChartGroups: (i = 1) => {
                            if (!groups.has(i)) groups.set(i, { GapWidth: 150 })
                            return groups.get(i)
                        },
                        Axes: (i, group = 1) => {
                            const k = `${i}:${group}`
                            if (!axes.has(k)) axes.set(k, makeAxis())
                            return axes.get(k)
                        },
                        SeriesCollection: () => ({
                            get Count() { return seriesList.length },
                            Item: (i) => seriesList[i - 1],
                            NewSeries() {
                                const s = makeSeries(`Series ${seriesList.length + 1}`)
                                seriesList.push(s)
                                return s
                            }
                        }),
                        ApplyDataLabels() { seriesList.forEach((s) => { s.HasDataLabels = true }) },
                        SetSourceData() {},
                        Paste() { this._pasted = true; return true },
                        Export(filePath, filterName) {
                            this._lastExport = { filePath, filterName }
                            return true
                        }
                    },
                    Delete() {
                        const pos = sheet._charts.indexOf(item)
                        if (pos >= 0) sheet._charts.splice(pos, 1)
                    }
                }
                sheet._charts.push(item)
                return item
            },
            AddPicture(filePath, linkToFile, _saveWithDoc, left, top, width, height) {
                const idx = sheet._images.length + 1
                const item = {
                    Name: `Picture ${idx}`,
                    Type: linkToFile ? 11 : 13,
                    _isPicture: true,
                    _sourcePath: filePath,
                    Left: Number(left) || 0,
                    Top: Number(top) || 0,
                    Width: Number(width) > 0 ? Number(width) : 240,
                    Height: Number(height) > 0 ? Number(height) : 160,
                    LockAspectRatio: -1,
                    Placement: 2,
                    Rotation: 0,
                    AlternativeText: '',
                    get TopLeftCell() {
                        const col = Math.max(1, Math.floor((Number(item.Left) || 0) / 64) + 1)
                        const row = Math.max(1, Math.floor((Number(item.Top) || 0) / 20) + 1)
                        return makeRange(sheet, `${numToCol(col)}${row}`)
                    },
                    get BottomRightCell() {
                        const col = Math.max(1, Math.floor(((Number(item.Left) || 0) + (Number(item.Width) || 0)) / 64) + 1)
                        const row = Math.max(1, Math.floor(((Number(item.Top) || 0) + (Number(item.Height) || 0)) / 20) + 1)
                        return makeRange(sheet, `${numToCol(col)}${row}`)
                    },
                    Delete() {
                        const pos = sheet._images.indexOf(item)
                        if (pos >= 0) sheet._images.splice(pos, 1)
                    }
                }
                sheet._images.push(item)
                return item
            }
        },
        Pictures() {
            return {
                get Count() { return sheet._images.length },
                Item: (i) => (typeof i === 'number' ? sheet._images[i - 1] : sheet._images.find((p) => p.Name === i)),
                Insert: (filePath) => sheet.Shapes.AddPicture(filePath, 0, -1, 0, 0, -1, -1)
            }
        },
        ChartObjects() {
            return {
                get Count() { return sheet._charts.length },
                Item: (i) => (typeof i === 'number' ? sheet._charts[i - 1] : sheet._charts.find((c) => c.Name === i)),
                Add: (left, top, width, height) => sheet.Shapes.AddChart2(-1, 51, left, top, width, height)
            }
        },
        PivotTables() {
            return {
                get Count() { return sheet._pivots.length },
                Item: (i) => (typeof i === 'number' ? sheet._pivots[i - 1] : sheet._pivots.find((p) => p.Name === i))
            }
        },
        Delete() {
            const idx = wb._sheetList.indexOf(sheet)
            if (idx >= 0 && wb._sheetList.length > 1) {
                wb._sheetList.splice(idx, 1)
                if (wb._activeSheet === sheet) wb._activeSheet = wb._sheetList[0]
            }
        }
    }
    if (Array.isArray(initialGrid)) {
        for (let i = 0; i < initialGrid.length; i++) {
            const row = initialGrid[i] || []
            for (let j = 0; j < row.length; j++) {
                if (row[j] !== undefined && row[j] !== null) {
                    const c = sheet._cell(i + 1, j + 1)
                    const val = row[j]
                    if (typeof val === 'string' && val.startsWith('=')) {
                        c._f = val
                        c._v = typeof row[j] === 'string' ? val : val
                    } else {
                        c._v = val
                    }
                }
            }
        }
    }
    return sheet
}

/**
 * 创建示例演示工作簿。
 */
export function createMockWorkbook(name = '2026春季销售汇总.xlsx') {
    const sheetList = []
    const wb = {
        Name: name,
        FullName: `/mock/${name}`,
        Path: '/mock',
        Saved: true,
        ReadOnly: false,
        _sheetList: sheetList,
        _activeSheet: null,
        Sheets: {
            get Count() { return sheetList.length },
            Item(k) {
                if (typeof k === 'number') return sheetList[k - 1]
                return sheetList.find((s) => s.Name === k)
            },
            Add(before, after, count, type) {
                const baseName = `Sheet${sheetList.length + 1}`
                const ws = makeSheet(wb, baseName)
                sheetList.push(ws)
                wb._activeSheet = ws
                return ws
            }
        },
        get ActiveSheet() { return wb._activeSheet || sheetList[0] },
        PivotCaches() {
            return {
                Create() {
                    return {
                        CreatePivotTable(destRange, pivotName) {
                            const pt = {
                                Name: String(pivotName || 'PivotTable1'),
                                PivotFields: () => ({ Orientation: 0 }),
                                AddDataField() {},
                                RefreshTable() {}
                            }
                            const ws = wb.ActiveSheet
                            if (ws?._pivots) ws._pivots.push(pt)
                            return pt
                        }
                    }
                }
            }
        },
        Activate() {}
    }

    const sales = makeSheet(wb, '销售明细', [
        ['订单号', '部门', '产品名称', '数量', '单价', '销售额'],
        ['SO-1001', '华东区', '智能报表Pro', 12, 1280, 15360],
        ['SO-1002', '华北区', '云协作席位', 25, 420, 10500],
        ['SO-1003', '华东区', '智能报表Pro', 8, 1280, 10240],
        ['SO-1004', '华南区', 'AI公式包', 18, 690, 12420],
        ['SO-1005', '华北区', '智能报表Pro', 15, 1280, 19200]
    ])
    const summary = makeSheet(wb, '部门汇总', [
        ['部门', '订单数', '总销售额'],
        ['华东区', 2, 25600],
        ['华北区', 2, 29700],
        ['华南区', 1, 12420]
    ])
    sheetList.push(sales, summary)
    wb._activeSheet = sales
    return { wb, sheetList }
}

/**
 * 向 window.Application 注入 Mock WPS 对象。
 * @param {object} [options]
 * @returns {object} Mock 控制句柄
 */
export function installMockApplication(options = {}) {
    if (typeof window === 'undefined') return null
    if (window.Application && !window.Application.__isMock && !options.force) {
        return null
    }

    let { wb } = createMockWorkbook(options.name || '2026春季销售汇总.xlsx')
    let isOpen = options.open !== false
    let selAddr = options.selection || 'A1:F6'
    const listeners = new Map()
    const storageMap = new Map()

    const emit = (evName) => {
        const list = listeners.get(evName) || []
        for (const fn of list) {
            try { fn() } catch { /* ignore */ }
        }
    }

    const app = {
        __isMock: true,
        DisplayAlerts: true,
        ScreenUpdating: true,
        Calculation: -4105,
        ActiveWindow: { SplitRow: 0, SplitColumn: 0, FreezePanes: false },
        get Workbooks() {
            return {
                get Count() { return isOpen ? 1 : 0 },
                Item: (k) => (isOpen && (k === 1 || k === wb.Name) ? wb : undefined)
            }
        },
        get ActiveWorkbook() { return isOpen ? wb : null },
        get ActiveSheet() { return isOpen ? wb.ActiveSheet : null },
        get Selection() {
            if (!isOpen || !selAddr) return null
            const r = wb.ActiveSheet.Range(selAddr)
            return r
        },
        Calculate() {},
        CalculateFull() {},
        PluginStorage: {
            getItem: (k) => (storageMap.has(k) ? storageMap.get(k) : null),
            setItem: (k, v) => storageMap.set(k, String(v))
        },
        ApiEvent: {
            AddApiEventListener(ev, fn) {
                if (!listeners.has(ev)) listeners.set(ev, [])
                listeners.get(ev).push(fn)
            }
        }
    }

    const ctrl = {
        app,
        get open() { return isOpen },
        get readOnly() { return !!wb.ReadOnly },
        get sheetProtected() { return !!wb.ActiveSheet?.ProtectContents },
        get selection() { return selAddr },
        setSelection(addr, sheetName) {
            if (sheetName && isOpen) {
                const target = wb.Sheets.Item(sheetName)
                if (target) target.Activate()
            }
            selAddr = addr || ''
            emit('SelectionChange')
        },
        setReadOnly(flag) {
            wb.ReadOnly = !!flag
            emit('WorkbookOpen')
        },
        setProtected(flag) {
            if (wb.ActiveSheet) wb.ActiveSheet.ProtectContents = !!flag
            emit('WorkbookOpen')
        },
        setOpen(flag) {
            isOpen = !!flag
            emit('WorkbookOpen')
        },
        reset() {
            const next = createMockWorkbook(options.name || '2026春季销售汇总.xlsx')
            wb = next.wb
            isOpen = true
            selAddr = 'A1:F6'
            emit('WorkbookOpen')
            emit('SelectionChange')
        }
    }

    window.Application = app
    window.__wpsMock = ctrl
    return ctrl
}

/**
 * 创建示例演示 WPS 文字（Word）文档（完整模拟多节、页眉页脚、书签、表格编辑、批注、修订、图片、超链接、脚注尾注与精确 Range 读写）。
 */
export function createMockWordDocument(name = '2026年第一季度经营分析报告.docx', opt = {}) {
    const paraList = []
    const tblList = []
    const tocList = []
    const breakList = []
    const bookmarkList = []
    const commentList = []
    const revisionList = []
    const shapeList = []
    const hyperlinkList = []
    const footnoteList = []
    const endnoteList = []
    const fieldList = []
    const sectionsList = []
    const ownerApp = opt._app || null
    let doc = null
    const markDirty = () => { if (doc) doc.Saved = false }

    const recomputeOffsets = () => {
        let pos = 0
        for (const p of paraList) {
            p._start = pos
            const len = String(p._text || '').length + 1
            pos += len
            p._end = pos
        }
    }

    const STYLE_CODES = { '-1': '正文', '-2': '标题 1', '-3': '标题 2', '-4': '标题 3', '-5': '标题 4', '-6': '标题 5', '-7': '标题 6' }
    const resolveStyleName = (v) => {
        if (v && typeof v === 'object') return String(v.NameLocal || v.Name || '正文')
        const k = String(v ?? '正文')
        if (STYLE_CODES[k]) return STYLE_CODES[k]
        if (/^Normal$/i.test(k)) return '正文'
        const m = /^Heading\s*([1-9])$/i.exec(k)
        return m ? `标题 ${m[1]}` : k
    }

    const recordRevision = (type, start, end, oldText, newText) => {
        if (!doc || !doc.TrackRevisions) return
        if (oldText === newText) return
        const rev = {
            _id: revisionList.length + 1,
            Type: type, // 1=insert, 2=delete
            Author: 'WPS Agent',
            Date: new Date().toISOString(),
            _start: start,
            _end: end,
            _oldText: oldText,
            _newText: newText,
            get Range() {
                return { Start: rev._start, End: rev._end, Text: type === 2 ? oldText : newText }
            },
            Accept() {
                const idx = revisionList.indexOf(rev)
                if (idx >= 0) revisionList.splice(idx, 1)
            },
            Reject() {
                const idx = revisionList.indexOf(rev)
                if (idx >= 0) {
                    const savedTrack = doc.TrackRevisions
                    doc.TrackRevisions = false
                    try {
                        if (typeof rev._oldText === 'string' && typeof rev._newText === 'string') {
                            replaceSlice(rev._start, rev._start + rev._newText.length, rev._oldText)
                        }
                    } finally {
                        doc.TrackRevisions = savedTrack
                    }
                    revisionList.splice(idx, 1)
                }
            }
        }
        revisionList.push(rev)
    }

    const makeFont = (level = 0) => ({
        Name: '微软雅黑',
        NameFarEast: '微软雅黑',
        NameAscii: '微软雅黑',
        NameOther: '微软雅黑',
        Size: level === 1 ? 18 : (level === 2 ? 14 : 11),
        Bold: level > 0,
        Italic: false,
        Underline: 0,
        StrikeThrough: false,
        Color: 0,
        Subscript: false,
        Superscript: false,
        Spacing: 0,
        HighlightColorIndex: 0
    })

    const makeBorders = () => ({
        Enable: 0,
        _items: {},
        Item(k) {
            if (!this._items[k]) this._items[k] = { LineStyle: 0, LineWidth: 0, Color: 0 }
            return this._items[k]
        }
    })

    const makeShading = () => ({ BackgroundPatternColor: 0xffffff, ForegroundPatternColor: 0 })

    const makePara = (text, style = '正文', level = 0) => {
        const font = makeFont(level)
        const listFormat = {
            ListType: 0, // 0=none, 2=bullet, 3=number
            ListLevelNumber: 1,
            ListString: '',
            ApplyBulletDefault() { this.ListType = 2; this.ListString = '•'; doc.Saved = false },
            ApplyNumberDefault() { this.ListType = 3; this.ListString = '1.'; doc.Saved = false },
            ApplyOutlineNumberDefault() { this.ListType = 4; this.ListString = '1.'; doc.Saved = false },
            RemoveNumbers() { this.ListType = 0; this.ListString = ''; doc.Saved = false }
        }
        const p = {
            _text: String(text ?? ''),
            _style: style,
            _level: level,
            _start: 0,
            _end: 0,
            _spans: [],
            get Style() { return p._style },
            set Style(v) {
                p._style = resolveStyleName(v)
                if (/^(?:正文|Normal)$/i.test(p._style)) { p._level = 0; return }
                const m = /(?:标题|Heading)\s*([1-9])/i.exec(p._style)
                if (m) p._level = Number(m[1])
            },
            Format: {
                Alignment: 0,
                LineSpacingRule: 0,
                LineSpacing: 22,
                FirstLineIndent: level > 0 ? 0 : 21,
                LeftIndent: 0,
                RightIndent: 0,
                SpaceBefore: 0,
                SpaceAfter: 6,
                PageBreakBefore: false,
                KeepWithNext: false,
                KeepTogether: false,
                WidowControl: true,
                Borders: makeBorders(),
                Shading: makeShading(),
                get OutlineLevel() { return p._level > 0 ? p._level : 10 },
                set OutlineLevel(v) { p._level = (v >= 1 && v <= 9) ? v : 0 }
            },
            Range: {
                Font: font,
                ListFormat: listFormat,
                HighlightColorIndex: 0,
                ParagraphFormat: null,
                get Start() { return p._start },
                get End() { return p._end },
                get Text() { return `${p._text}\r` },
                set Text(val) {
                    const old = p._text
                    p._text = String(val ?? '').replace(/[\r\n]+$/g, '')
                    recomputeOffsets()
                    doc.Saved = false
                    recordRevision(p._text.length >= old.length ? 1 : 2, p._start, p._start + p._text.length, old, p._text)
                }
            },
            Delete() {
                const idx = paraList.indexOf(p)
                if (idx >= 0) {
                    const old = p._text
                    const st = p._start
                    paraList.splice(idx, 1)
                    recomputeOffsets()
                    doc.Saved = false
                    recordRevision(2, st, st, old, '')
                }
            }
        }
        p.Range.ParagraphFormat = p.Format
        return p
    }

    const readSlice = (start, end) => {
        if (!paraList.length) return ''
        const total = paraList[paraList.length - 1]._end
        const s = Math.max(0, Math.min(total, Number(start) || 0))
        const e = Math.max(s, Math.min(total, Number(end) || 0))
        if (s === e) return ''
        const full = paraList.map((p) => `${p._text}\r`).join('')
        return full.slice(s, e)
    }

    const replaceSlice = (start, end, replacement) => {
        if (doc.ReadOnly) throw new Error('当前 Word 文档处于只读状态，无法修改')
        const full = paraList.map((p) => `${p._text}\r`).join('')
        const s = Math.max(0, Math.min(full.length, Number(start) || 0))
        const e = Math.max(s, Math.min(full.length, Number(end) || 0))
        const oldText = full.slice(s, e)
        const rep = String(replacement ?? '')

        // Fast single-paragraph update (preserving style/format/font/listFormat!)
        const pIdx = paraList.findIndex((p) => s >= p._start && e <= p._end - 1)
        if (pIdx >= 0 && !/[\r\n]/.test(rep)) {
            const p = paraList[pIdx]
            const relS = s - p._start
            const relE = e - p._start
            p._text = p._text.slice(0, relS) + rep + p._text.slice(relE)
            recomputeOffsets()
            // Adjust bookmarks after edit
            const delta = rep.length - oldText.length
            for (const bm of bookmarkList) {
                if (bm._start >= e) { bm._start += delta; bm._end += delta }
                else if (bm._start <= s && bm._end >= e) { bm._end += delta }
            }
            doc.Saved = false
            recordRevision(rep.length >= oldText.length ? 1 : 2, s, s + rep.length, oldText, rep)
            return
        }

        // Cross-paragraph slice replacement
        const merged = full.slice(0, s) + rep.replace(/\r\n/g, '\r').replace(/\n/g, '\r') + full.slice(e)
        const rawLines = merged.replace(/\r$/, '').split('\r')
        const prevMeta = paraList.map((p) => ({ style: p._style, level: p._level }))
        paraList.length = 0
        for (let i = 0; i < rawLines.length; i++) {
            const meta = prevMeta[i] || { style: '正文', level: 0 }
            paraList.push(makePara(rawLines[i], meta.style, meta.level))
        }
        recomputeOffsets()
        doc.Saved = false
        recordRevision(rep.length >= oldText.length ? 1 : 2, s, s + rep.length, oldText, rep)
    }

    const makeRangeObj = (start, end) => {
        const rng = {
            _start: Math.max(0, Number(start) || 0),
            _end: Math.max(0, Number(end) || 0),
            _font: null,
            _highlight: 0,
            get Start() { return rng._start },
            set Start(v) { rng._start = Math.max(0, Number(v) || 0) },
            get End() { return rng._end },
            set End(v) { rng._end = Math.max(rng._start, Number(v) || 0) },
            get Text() { return readSlice(rng._start, rng._end) },
            set Text(v) {
                const rep = String(v ?? '')
                replaceSlice(rng._start, rng._end, rep)
                rng._end = rng._start + rep.length
            },
            get Font() {
                if (!rng._font) {
                    const hit = paraList.find((p) => rng._start >= p._start && rng._start < p._end)
                    rng._font = hit ? hit.Range.Font : makeFont(0)
                }
                return rng._font
            },
            get ParagraphFormat() {
                const hit = paraList.find((p) => rng._start >= p._start && rng._start < p._end)
                return hit ? hit.Format : null
            },
            get HighlightColorIndex() { return rng._highlight },
            set HighlightColorIndex(v) { rng._highlight = Number(v) || 0 },
            Select() {
                if (ownerApp && ownerApp.__setMockSelectionSpan) {
                    ownerApp.__setMockSelectionSpan(rng._start, rng._end, readSlice(rng._start, rng._end))
                }
            },
            Collapse(dir = 1) {
                if (Number(dir) === 0) rng._start = rng._end
                else rng._end = rng._start
            },
            InsertBreak(code = 7) {
                const n = Number(code) || 7
                breakList.push({ type: n >= 2 && n <= 5 ? 'section' : (n === 8 ? 'column' : (n === 6 ? 'line' : 'page')), code: n, start: rng._start })
                if (n >= 2 && n <= 5) sectionsList.push(makeSection(sectionsList.length + 1))
                doc.Saved = false
            },
            InsertBefore(chunk) {
                const txt = String(chunk || '')
                replaceSlice(rng._start, rng._start, txt)
                rng._end = rng._start + txt.length
            },
            InsertAfter(chunk) {
                const lines = String(chunk || '').replace(/\r+$/g, '').split(/\r?\n|\r/)
                if (rng._end >= (paraList.length ? paraList[paraList.length - 1]._end - 1 : 0)) {
                    for (const line of lines) paraList.push(makePara(line))
                    recomputeOffsets()
                    doc.Saved = false
                } else {
                    const txt = lines.join('\r') + '\r'
                    replaceSlice(rng._end, rng._end, txt)
                }
            },
            Delete() {
                replaceSlice(rng._start, rng._end, '')
                rng._end = rng._start
            },
            Fields: {
                Add(_r, type = 33, text = '') {
                    const f = {
                        Type: Number(type) || 33,
                        Code: { Text: Number(type) === 33 ? ' PAGE ' : (Number(type) === 26 ? ' NUMPAGES ' : String(text || '')) },
                        Result: { Text: Number(type) === 33 ? '1' : (Number(type) === 26 ? '3' : String(text || '')) },
                        Update() { f._updated = (f._updated || 0) + 1 }
                    }
                    fieldList.push(f)
                    doc.Saved = false
                    return f
                }
            }
        }
        return rng
    }

    const makeHeaderFooter = (kind, type) => {
        const hf = {
            _kind: kind,
            _type: type,
            _text: '',
            _fields: [],
            LinkToPrevious: type !== 1 ? true : false,
            PageNumbers: {
                NumberStyle: 0,
                StartingNumber: 1,
                RestartNumberingAtSection: false,
                Add(align = 1, showFirst = true) {
                    const pn = { Alignment: align, ShowFirstPageNumber: !!showFirst }
                    hf._fields.push({ Type: 33, Code: { Text: ' PAGE ' }, Result: { Text: '1' } })
                    doc.Saved = false
                    return pn
                }
            },
            Range: {
                Font: makeFont(0),
                ParagraphFormat: { Alignment: 1, Borders: makeBorders() },
                get Text() { return hf._text },
                set Text(v) {
                    const next = String(v ?? '')
                    if (!next && hf._fields.length) {
                        for (const oldF of hf._fields) {
                            const gi = fieldList.indexOf(oldF)
                            if (gi >= 0) fieldList.splice(gi, 1)
                        }
                        hf._fields.length = 0
                    }
                    hf._text = next
                    doc.Saved = false
                },
                Fields: {
                    get Count() { return hf._fields.length },
                    Item(i) { return hf._fields[i - 1] },
                    Add(_r, fType = 33, text = '') {
                        const t = Number(fType) || 33
                        const label = t === 33 ? '1' : (t === 26 ? '3' : String(text || ''))
                        const f = {
                            Type: t,
                            Code: { Text: t === 33 ? ' PAGE ' : (t === 26 ? ' NUMPAGES ' : String(text || fType)) },
                            Result: { Text: label },
                            Update() {},
                            Delete() {
                                const li = hf._fields.indexOf(f)
                                if (li >= 0) hf._fields.splice(li, 1)
                                const gi = fieldList.indexOf(f)
                                if (gi >= 0) fieldList.splice(gi, 1)
                                doc.Saved = false
                            }
                        }
                        hf._fields.push(f)
                        fieldList.push(f)
                        hf._text = (hf._text ? hf._text : '') + label
                        doc.Saved = false
                        return f
                    }
                }
            }
        }
        return hf
    }

    const makeSection = (index) => {
        const headers = { 1: makeHeaderFooter('header', 1), 2: makeHeaderFooter('header', 2), 3: makeHeaderFooter('header', 3) }
        const footers = { 1: makeHeaderFooter('footer', 1), 2: makeHeaderFooter('footer', 2), 3: makeHeaderFooter('footer', 3) }
        return {
            Index: index,
            PageSetup: {
                Orientation: 0, // 0=portrait, 1=landscape
                PageWidth: 595.28, // A4 pt
                PageHeight: 841.89,
                TopMargin: 72,
                BottomMargin: 72,
                LeftMargin: 90,
                RightMargin: 90,
                Gutter: 0,
                HeaderDistance: 42.5,
                FooterDistance: 49.6,
                DifferentFirstPageHeaderFooter: 0,
                OddAndEvenPagesHeaderFooter: 0,
                MirrorMargins: 0,
                SectionStart: 2,
                TextColumns: {
                    _count: 1,
                    Spacing: 21.25,
                    LineBetween: 0,
                    get Count() { return this._count },
                    SetCount(n) { this._count = Math.max(1, Number(n) || 1); doc.Saved = false }
                },
                LineNumbering: { Active: 0, StartingNumber: 1, CountBy: 1, RestartMode: 0 }
            },
            Headers: (t) => headers[t] || headers[1],
            Footers: (t) => footers[t] || footers[1]
        }
    }
    sectionsList.push(makeSection(1))

    const makeTable = (rows, cols) => {
        const makeCellObj = () => ({
            _text: '',
            _merged: false,
            Font: makeFont(0),
            Shading: makeShading(),
            Borders: makeBorders(),
            VerticalAlignment: 1,
            ParagraphFormat: { Alignment: 0 },
            Width: 100
        })
        const grid = Array.from({ length: rows }, () => Array.from({ length: cols }, () => makeCellObj()))
        const rowHeadingFormats = Array.from({ length: rows }, () => 0)
        const tbl = {
            _deleted: false,
            Style: 'Table Grid',
            Borders: makeBorders(),
            Shading: makeShading(),
            AutoFitBehavior() {},
            get Rows() {
                return {
                    get Count() { return grid.length },
                    get HeadingFormat() {
                        if (!rowHeadingFormats.length) return 0
                        const first = rowHeadingFormats[0]
                        return rowHeadingFormats.every((v) => v === first) ? first : 9999999
                    },
                    set HeadingFormat(v) {
                        const val = v ? -1 : 0
                        for (let i = 0; i < rowHeadingFormats.length; i++) rowHeadingFormats[i] = val
                    },
                    Item(r) {
                        const rowArr = grid[r - 1]
                        if (!rowArr) throw new Error(`表格行越界 (${r})`)
                        return {
                            Height: 20,
                            get HeadingFormat() { return rowHeadingFormats[r - 1] ?? 0 },
                            set HeadingFormat(v) { rowHeadingFormats[r - 1] = v ? -1 : 0 },
                            Delete() {
                                grid.splice(r - 1, 1)
                                rowHeadingFormats.splice(r - 1, 1)
                                doc.Saved = false
                            }
                        }
                    },
                    Add(beforeRow) {
                        const cN = grid[0] ? grid[0].length : cols
                        const newRow = Array.from({ length: cN }, () => makeCellObj())
                        if (beforeRow && typeof beforeRow._idx === 'number') {
                            grid.splice(beforeRow._idx, 0, newRow)
                            rowHeadingFormats.splice(beforeRow._idx, 0, 0)
                        } else {
                            grid.push(newRow)
                            rowHeadingFormats.push(0)
                        }
                        doc.Saved = false
                        return newRow
                    }
                }
            },
            get Columns() {
                return {
                    get Count() { return (grid[0] && grid[0].length) || 0 },
                    Item(c) {
                        return {
                            get Width() { return (grid[0] && grid[0][c - 1] && grid[0][c - 1].Width) || 100 },
                            set Width(v) {
                                for (const row of grid) { if (row[c - 1]) row[c - 1].Width = Number(v) || 0 }
                            },
                            Delete() {
                                for (const row of grid) row.splice(c - 1, 1)
                                doc.Saved = false
                            }
                        }
                    },
                    Add(beforeCol) {
                        const at = beforeCol && typeof beforeCol._idx === 'number' ? beforeCol._idx : ((grid[0] && grid[0].length) || 0)
                        for (const row of grid) row.splice(at, 0, makeCellObj())
                        doc.Saved = false
                    }
                }
            },
            _insertRowAt(idx1Based) {
                const cN = (grid[0] && grid[0].length) || 1
                const newRow = Array.from({ length: cN }, () => makeCellObj())
                const pos = Math.max(0, Math.min(grid.length, idx1Based - 1))
                grid.splice(pos, 0, newRow)
                doc.Saved = false
            },
            _insertColAt(idx1Based) {
                const pos = Math.max(0, Math.min((grid[0] && grid[0].length) || 0, idx1Based - 1))
                for (const row of grid) row.splice(pos, 0, makeCellObj())
                doc.Saved = false
            },
            Cell(r, c) {
                const cell = grid[r - 1] && grid[r - 1][c - 1]
                if (!cell) throw new Error(`表格单元格越界 (${r},${c})`)
                if (cell._merged) throw new Error(`单元格 (${r},${c}) 已被合并`)
                const cellWrap = {
                    Shading: cell.Shading,
                    Borders: cell.Borders,
                    get VerticalAlignment() { return cell.VerticalAlignment },
                    set VerticalAlignment(v) { cell.VerticalAlignment = Number(v) || 0 },
                    get Width() { return cell.Width },
                    set Width(v) { cell.Width = Number(v) || 0 },
                    Range: {
                        Font: cell.Font,
                        ParagraphFormat: cell.ParagraphFormat,
                        get Text() { return `${cell._text}\r\u0007` },
                        set Text(v) { cell._text = String(v ?? '').replace(/[\r\u0007]+$/g, ''); markDirty() }
                    },
                    Merge(otherCell) {
                        if (otherCell && otherCell._ref) {
                            const o = otherCell._ref
                            const mergedTxt = [cell._text, o._text].filter(Boolean).join(' ')
                            cell._text = mergedTxt
                            o._text = ''
                            o._merged = true
                            cell._mergeSpan = (cell._mergeSpan || 1) + 1
                            doc.Saved = false
                        }
                    },
                    Split(numRows = 1, numCols = 1) {
                        if (numRows > 1 || numCols > 1) {
                            // Unmark neighboring merged cells if any, else record split metadata
                            for (const row of grid) {
                                for (const item of row) {
                                    if (item._merged) item._merged = false
                                }
                            }
                            cell._split = { rows: numRows, cols: numCols }
                            doc.Saved = false
                        }
                    },
                    _ref: cell
                }
                return cellWrap
            },
            Delete() {
                const idx = tblList.indexOf(tbl)
                if (idx >= 0) tblList.splice(idx, 1)
                tbl._deleted = true
                doc.Saved = false
            }
        }
        tbl.Borders.Enable = 1
        return tbl
    }

    const seed = opt.empty ? [['']] : (opt.seed || [
        ['2026 年第一季度经营分析报告', '标题 1', 1],
        ['一、总体销售表现概述', '标题 2', 2],
        ['本季度华东、华北与华南三大区域整体业务推进平稳，核心产品线持续放量。各部门围绕大客户交付与渠道续费开展了专项攻坚。', '正文', 0],
        ['二、分区域业务对比', '标题 2', 2],
        ['华北区在大单转化上表现突出，华东区复购订单占比稳步提升；华南区新品推广初见成效，但仍需加快交付节奏。', '正文', 0],
        ['', '正文', 0],
        ['', '正文', 0],
        ['三、下阶段重点改进建议', '标题 2', 2],
        ['建议结合销售明细表的数据结果，对重点区域进行资源倾斜并补充阶段性复盘。', '正文', 0]
    ])
    for (const row of seed) paraList.push(makePara(row[0], row[1] || '正文', row[2] || 0))
    recomputeOffsets()

    if (!opt.empty && !opt.noDemoTable) {
        const demoTbl = makeTable(4, 3)
        const demoRows = [
            ['部门', '订单数', '总销售额'],
            ['华东区', '2', '25600'],
            ['华北区', '2', '29700'],
            ['华南区', '1', '12420']
        ]
        demoRows.forEach((row, ri) => row.forEach((v, ci) => { demoTbl.Cell(ri + 1, ci + 1).Range.Text = v }))
        tblList.push(demoTbl)
    }

    doc = {
        Name: name,
        FullName: opt.fullName || `/mock/${name}`,
        Path: '/mock',
        Saved: true,
        ReadOnly: !!opt.readOnly,
        TrackRevisions: false,
        _breaks: breakList,
        _tocs: tocList,
        _bookmarks: bookmarkList,
        _comments: commentList,
        _revisions: revisionList,
        _shapes: shapeList,
        _hyperlinks: hyperlinkList,
        _footnotes: footnoteList,
        _endnotes: endnoteList,
        _fields: fieldList,
        _sections: sectionsList,
        _exports: [],
        Styles: {
            Item(k) {
                const nm = resolveStyleName(k)
                return { Name: nm, NameLocal: nm }
            }
        },
        Sections: {
            get Count() { return sectionsList.length },
            Item(i) { return sectionsList[i - 1] }
        },
        get PageSetup() { return sectionsList[0].PageSetup },
        Fields: {
            get Count() { return fieldList.length },
            Item(i) { return fieldList[i - 1] },
            Update() {
                for (const f of fieldList) { if (f.Update) f.Update() }
                for (const t of tocList) { if (t.Update) t.Update() }
                return fieldList.length
            }
        },
        TablesOfContents: {
            get Count() { return tocList.length },
            Item(i) { return tocList[i - 1] },
            Add(rng, useHeadingStyles = true, upper = 1, lower = 3, useFields = true) {
                const wantMat = !!opt.materializeToc
                const syncTocEntries = (tocObj, anchorStart = null) => {
                    if (!wantMat) return
                    const u = Number(tocObj.UpperHeadingLevel) || 1
                    const l = Number(tocObj.LowerHeadingLevel) || 3
                    // 找到旧目录条目所在位置并原地替换，避免重复追加
                    let insertIdx = -1
                    const oldIndices = []
                    for (let k = 0; k < paraList.length; k++) {
                        if (paraList[k]._tocOwner === tocObj) {
                            if (insertIdx < 0) insertIdx = k
                            oldIndices.push(k)
                        }
                    }
                    for (let k = oldIndices.length - 1; k >= 0; k--) paraList.splice(oldIndices[k], 1)
                    if (insertIdx < 0) {
                        const pos = anchorStart !== null ? anchorStart : Number(tocObj.Range?.Start ?? 0)
                        const hit = paraList.findIndex((p) => p._start >= pos)
                        insertIdx = hit >= 0 ? hit : paraList.length
                    }
                    const headings = paraList.filter((p) => !p._inTable && !p._tocOwner && p._level >= u && p._level <= l && p._text.trim())
                    const newParas = headings.map((h) => {
                        const np = makePara(`${h._text.trim()}\t1`, `目录 ${h._level}`, 0)
                        np._tocOwner = tocObj
                        return np
                    })
                    if (newParas.length) {
                        paraList.splice(insertIdx, 0, ...newParas)
                        recomputeOffsets()
                        tocObj.Range = { Start: newParas[0]._start, End: newParas[newParas.length - 1]._end }
                    } else {
                        recomputeOffsets()
                        const off = paraList[Math.min(insertIdx, paraList.length - 1)]?._start ?? 0
                        tocObj.Range = { Start: off, End: off }
                    }
                }
                const toc = {
                    Range: rng ? { Start: Number(rng.Start) || 0, End: Number(rng.End) || 0 } : { Start: 0, End: 0 },
                    UseHeadingStyles: !!useHeadingStyles,
                    UpperHeadingLevel: Number(upper) || 1,
                    LowerHeadingLevel: Number(lower) || 3,
                    UseFields: !!useFields,
                    IncludePageNumbers: true,
                    RightAlignPageNumbers: true,
                    UseHyperlinks: true,
                    TabLeader: 1,
                    _updated: 1,
                    Update() {
                        toc._updated += 1
                        syncTocEntries(toc)
                        doc.Saved = false
                    },
                    Delete() {
                        if (wantMat) {
                            for (let k = paraList.length - 1; k >= 0; k--) {
                                if (paraList[k]._tocOwner === toc) paraList.splice(k, 1)
                            }
                            recomputeOffsets()
                        }
                        const idx = tocList.indexOf(toc)
                        if (idx >= 0) tocList.splice(idx, 1)
                        doc.Saved = false
                    }
                }
                tocList.push(toc)
                if (wantMat) syncTocEntries(toc, rng ? Number(rng.Start) || 0 : 0)
                doc.Saved = false
                return toc
            }
        },
        Bookmarks: {
            get Count() { return bookmarkList.length },
            Exists(nm) { return bookmarkList.some((b) => b.Name === String(nm)) },
            Item(k) {
                if (typeof k === 'number') return bookmarkList[k - 1]
                return bookmarkList.find((b) => b.Name === String(k))
            },
            Add(nm, rng) {
                const existingIdx = bookmarkList.findIndex((b) => b.Name === String(nm))
                const bm = {
                    Name: String(nm),
                    _start: rng ? Number(rng.Start) || 0 : 0,
                    _end: rng ? Number(rng.End) || 0 : 0,
                    get Start() { return bm._start },
                    get End() { return bm._end },
                    get Range() { return makeRangeObj(bm._start, bm._end) },
                    Delete() {
                        const i = bookmarkList.indexOf(bm)
                        if (i >= 0) bookmarkList.splice(i, 1)
                        doc.Saved = false
                    }
                }
                if (existingIdx >= 0) bookmarkList[existingIdx] = bm
                else bookmarkList.push(bm)
                doc.Saved = false
                return bm
            }
        },
        InlineShapes: {
            get Count() { return shapeList.length },
            Item(i) { return shapeList[i - 1] },
            AddPicture(fileName, linkToFile = false, saveWithDoc = true, rng = null) {
                const sh = {
                    _fileName: String(fileName || ''),
                    _linkToFile: !!linkToFile,
                    _saveWithDoc: !!saveWithDoc,
                    Width: 320,
                    Height: 180,
                    LockAspectRatio: -1,
                    AlternativeText: '',
                    Range: rng || makeRangeObj(0, 0),
                    Delete() {
                        const i = shapeList.indexOf(sh)
                        if (i >= 0) shapeList.splice(i, 1)
                        doc.Saved = false
                    }
                }
                shapeList.push(sh)
                doc.Saved = false
                return sh
            }
        },
        Hyperlinks: {
            get Count() { return hyperlinkList.length },
            Item(i) { return hyperlinkList[i - 1] },
            Add(anchor, address = '', subAddress = '', screenTip = '', textToDisplay = '') {
                const disp = String(textToDisplay || address || subAddress || '')
                if (anchor && typeof anchor.Text !== 'undefined' && disp) {
                    anchor.Text = disp
                }
                const hl = {
                    Address: String(address || ''),
                    SubAddress: String(subAddress || ''),
                    ScreenTip: String(screenTip || ''),
                    TextToDisplay: disp,
                    Range: anchor || makeRangeObj(0, 0),
                    Delete() {
                        const i = hyperlinkList.indexOf(hl)
                        if (i >= 0) hyperlinkList.splice(i, 1)
                        doc.Saved = false
                    }
                }
                hyperlinkList.push(hl)
                doc.Saved = false
                return hl
            }
        },
        Footnotes: {
            get Count() { return footnoteList.length },
            Item(i) { return footnoteList[i - 1] },
            Add(rng, _ref, text = '') {
                const fn = {
                    Index: footnoteList.length + 1,
                    _text: String(text || ''),
                    _start: rng ? Number(rng.Start) || 0 : 0,
                    Range: {
                        get Text() { return fn._text },
                        set Text(v) { fn._text = String(v ?? ''); doc.Saved = false }
                    },
                    Reference: makeRangeObj(rng ? rng.Start : 0, rng ? rng.End : 0),
                    Delete() {
                        const i = footnoteList.indexOf(fn)
                        if (i >= 0) footnoteList.splice(i, 1)
                        doc.Saved = false
                    }
                }
                footnoteList.push(fn)
                doc.Saved = false
                return fn
            }
        },
        Endnotes: {
            get Count() { return endnoteList.length },
            Item(i) { return endnoteList[i - 1] },
            Add(rng, _ref, text = '') {
                const en = {
                    Index: endnoteList.length + 1,
                    _text: String(text || ''),
                    _start: rng ? Number(rng.Start) || 0 : 0,
                    Range: {
                        get Text() { return en._text },
                        set Text(v) { en._text = String(v ?? ''); doc.Saved = false }
                    },
                    Reference: makeRangeObj(rng ? rng.Start : 0, rng ? rng.End : 0),
                    Delete() {
                        const i = endnoteList.indexOf(en)
                        if (i >= 0) endnoteList.splice(i, 1)
                        doc.Saved = false
                    }
                }
                endnoteList.push(en)
                doc.Saved = false
                return en
            }
        },
        Comments: {
            get Count() { return commentList.length },
            Item(i) { return commentList[i - 1] },
            Add(rng, text = '') {
                const replies = []
                const cm = {
                    Index: commentList.length + 1,
                    Author: 'WPS Agent',
                    Initial: 'A',
                    Date: new Date().toISOString(),
                    Done: false,
                    _text: String(text || ''),
                    Scope: rng || makeRangeObj(0, 0),
                    Range: {
                        get Text() { return cm._text },
                        set Text(v) { cm._text = String(v ?? ''); doc.Saved = false }
                    },
                    Replies: {
                        get Count() { return replies.length },
                        Item(i) { return replies[i - 1] },
                        Add(replyText) {
                            const rep = { Author: 'WPS Agent', Text: String(replyText || ''), Date: new Date().toISOString() }
                            replies.push(rep)
                            doc.Saved = false
                            return rep
                        }
                    },
                    Delete() {
                        const i = commentList.indexOf(cm)
                        if (i >= 0) commentList.splice(i, 1)
                        doc.Saved = false
                    }
                }
                commentList.push(cm)
                doc.Saved = false
                return cm
            }
        },
        Revisions: {
            get Count() { return revisionList.length },
            Item(i) { return revisionList[i - 1] }
        },
        AcceptAllRevisions() {
            const c = revisionList.length
            revisionList.length = 0
            doc.Saved = false
            return c
        },
        RejectAllRevisions() {
            const savedTrack = doc.TrackRevisions
            doc.TrackRevisions = false
            try {
                for (let i = revisionList.length - 1; i >= 0; i--) {
                    const rev = revisionList[i]
                    if (typeof rev._oldText === 'string' && typeof rev._newText === 'string') {
                        replaceSlice(rev._start, rev._start + rev._newText.length, rev._oldText)
                    }
                }
            } finally {
                doc.TrackRevisions = savedTrack
            }
            revisionList.length = 0
            doc.Saved = false
        },
        _insertBreak(opt = {}) {
            const code = Number(opt.code ?? 7)
            const entry = {
                type: opt.type || (code >= 2 && code <= 5 ? 'section' : 'page'),
                code,
                paraIndex: opt.paraIndex ?? null,
                position: opt.position || 'after'
            }
            breakList.push(entry)
            if (code >= 2 && code <= 5) sectionsList.push(makeSection(sectionsList.length + 1))
            doc.Saved = false
            return entry
        },
        Paragraphs: {
            get Count() { return paraList.length },
            Item(i) { return paraList[i - 1] }
        },
        Tables: {
            get Count() { return tblList.length },
            Item(i) { return tblList[i - 1] },
            Add(_rng, rows, cols) {
                if (doc.ReadOnly) throw new Error('文档为只读状态，无法创建表格')
                const t = makeTable(Number(rows) || 2, Number(cols) || 2)
                tblList.push(t)
                doc.Saved = false
                return t
            }
        },
        Content: {
            get Start() { return 0 },
            get End() { return paraList.length ? paraList[paraList.length - 1]._end : 0 },
            get Text() { return paraList.map((p) => p._text).join('\r') },
            set Text(v) {
                if (doc.ReadOnly) throw new Error('文档为只读状态，无法修改')
                paraList.length = 0
                if (v) {
                    for (const line of String(v).split(/\r?\n|\r/)) paraList.push(makePara(line))
                }
                recomputeOffsets()
                doc.Saved = false
            }
        },
        Range(start, end) {
            return makeRangeObj(start, end)
        },
        ComputeStatistics(statType) {
            const totalChars = paraList.reduce((s, p) => s + p._text.replace(/\s+/g, '').length, 0)
            if (Number(statType) === 2) return Math.max(1, Math.ceil(totalChars / 700))
            return totalChars
        },
        Activate() {
            if (ownerApp && ownerApp.__setActiveDoc) ownerApp.__setActiveDoc(doc)
        },
        Save() {
            if (doc.ReadOnly) throw new Error('当前 Word 文档处于只读状态，无法保存')
            doc.Saved = true
        },
        SaveAs2(fp) {
            const path = String(fp || doc.FullName)
            doc.FullName = path
            doc.Name = path.split(/[\\/]/).pop() || doc.Name
            doc.Saved = true
        },
        ExportAsFixedFormat(fp, format = 17) {
            doc._exports.push({ filePath: String(fp), format: Number(format) })
        },
        Close() {
            if (ownerApp && ownerApp.__closeDoc) ownerApp.__closeDoc(doc)
        },
        _insertParagraphs(lines, opt = {}) {
            if (doc.ReadOnly) throw new Error('当前 Word 文档处于只读状态，无法修改')
            const pos = String(opt.position || 'end').toLowerCase()
            const style = opt.style || (opt.level ? `标题 ${opt.level}` : '正文')
            const lvl = Number(opt.level) || 0
            const created = lines.map((l) => makePara(l, style, lvl))
            if (pos === 'start') {
                paraList.unshift(...created)
            } else if ((pos === 'after' || pos === 'before') && Number.isFinite(Number(opt.paraIndex))) {
                const idx = Math.floor(Number(opt.paraIndex)) - 1
                const insertAt = pos === 'before' ? Math.max(0, idx) : Math.min(paraList.length, idx + 1)
                paraList.splice(insertAt, 0, ...created)
            } else {
                paraList.push(...created)
            }
            recomputeOffsets()
            doc.Saved = false
            return created.length
        },
        _restoreParagraphs(items) {
            if (doc.ReadOnly) throw new Error('当前 Word 文档处于只读状态，无法还原')
            paraList.length = 0
            for (const it of items || []) {
                const st = it.style || '正文'
                let lv = Number(it.level) || 0
                if (!lv && !/^(?:正文|Normal)$/i.test(st)) {
                    const mLv = /(?:标题|Heading)\s*([1-9])/i.exec(st)
                    if (mLv) lv = Number(mLv[1])
                }
                const p = makePara(it.text || '', st, lv)
                if (Number(it.listTypeCode) > 0 && p.Range && p.Range.ListFormat) {
                    p.Range.ListFormat.ListType = Number(it.listTypeCode)
                    p.Range.ListFormat.ListString = Number(it.listTypeCode) === 2 ? '•' : '1.'
                }
                paraList.push(p)
            }
            recomputeOffsets()
            doc.Saved = false
        },
        _restoreTables(tablesSnap) {
            if (!Array.isArray(tablesSnap)) return
            tblList.length = 0
            for (const snap of tablesSnap) {
                const t = makeTable(snap.rows || 1, snap.cols || 1)
                for (let r = 0; r < (snap.data || []).length; r++) {
                    for (let c = 0; c < (snap.data[r] || []).length; c++) {
                        if (snap.data[r][c] !== null && snap.data[r][c] !== undefined) {
                            t.Cell(r + 1, c + 1).Range.Text = String(snap.data[r][c])
                        }
                    }
                }
                tblList.push(t)
            }
            doc.Saved = false
        }
    }

    return { doc, paraList, tblList }
}

/**
 * 向 window.Application 注入 Mock WPS 文字（Word）对象。
 */
export function installMockWordApplication(options = {}) {
    if (typeof window === 'undefined') return null
    if (window.Application && !window.Application.__isMock && !options.force) {
        return null
    }

    const docList = []
    let activeDocRef = null
    let isOpen = options.open !== false
    let selText = ''
    let selSpan = null
    const listeners = new Map()
    const storageMap = new Map()

    const emit = (evName) => {
        for (const fn of (listeners.get(evName) || [])) {
            try { fn() } catch { /* ignore */ }
        }
    }

    const app = {
        __isMock: true,
        __hostType: 'wps',
        __setActiveDoc(d) {
            if (d && docList.includes(d)) {
                activeDocRef = d
                isOpen = true
                emit('DocumentOpen')
            }
        },
        __closeDoc(d) {
            const idx = docList.indexOf(d)
            if (idx >= 0) docList.splice(idx, 1)
            if (activeDocRef === d) {
                activeDocRef = docList[0] || null
                isOpen = !!activeDocRef
            }
            emit('DocumentOpen')
        },
        __setMockSelectionSpan(s, e, text) {
            selSpan = { start: s, end: e }
            selText = text || ''
            emit('SelectionChange')
        },
        get Documents() {
            return {
                get Count() { return isOpen ? docList.length : 0 },
                Item: (k) => {
                    if (!isOpen) return undefined
                    if (typeof k === 'number') return docList[k - 1]
                    return docList.find((d) => d.Name === k || d.FullName === k)
                },
                Add() {
                    const nm = `文档${docList.length + 1}.docx`
                    const created = createMockWordDocument(nm, { empty: true, _app: app })
                    docList.push(created.doc)
                    activeDocRef = created.doc
                    isOpen = true
                    emit('DocumentOpen')
                    return created.doc
                },
                Open(filePath, _conf, readOnly = false) {
                    const fp = String(filePath || '')
                    const nm = fp.split(/[\\/]/).pop() || '已打开文档.docx'
                    const existing = docList.find((d) => d.FullName === fp || d.Name === nm)
                    if (existing) { activeDocRef = existing; isOpen = true; return existing }
                    const created = createMockWordDocument(nm, { fullName: fp, readOnly: !!readOnly, _app: app })
                    docList.push(created.doc)
                    activeDocRef = created.doc
                    isOpen = true
                    emit('DocumentOpen')
                    return created.doc
                }
            }
        },
        get ActiveDocument() { return isOpen ? activeDocRef : null },
        get Selection() {
            const doc = isOpen ? activeDocRef : null
            if (!doc) return null
            if (selSpan) {
                return {
                    Text: selText,
                    Start: selSpan.start,
                    End: selSpan.end,
                    Range: doc.Range(selSpan.start, selSpan.end)
                }
            }
            const hit = selText ? Array.from({ length: doc.Paragraphs.Count }, (_, k) => doc.Paragraphs.Item(k + 1)).find((p) => p._text.includes(selText)) : null
            const off = hit ? hit._text.indexOf(selText) : 0
            const st = hit ? hit._start + Math.max(0, off) : 0
            return {
                Text: selText,
                Start: st,
                End: st + selText.length,
                Range: doc.Range(st, st + selText.length)
            }
        },
        PluginStorage: {
            getItem: (k) => (storageMap.has(k) ? storageMap.get(k) : null),
            setItem: (k, v) => storageMap.set(k, String(v))
        },
        ApiEvent: {
            AddApiEventListener(ev, fn) {
                if (!listeners.has(ev)) listeners.set(ev, [])
                listeners.get(ev).push(fn)
            }
        }
    }

    const first = createMockWordDocument(options.name || '2026年第一季度经营分析报告.docx', { _app: app, materializeToc: !!options.materializeToc })
    docList.push(first.doc)
    activeDocRef = first.doc
    selText = options.selection !== undefined ? options.selection : (first.paraList[2] ? first.paraList[2]._text : '')

    const ctrl = {
        app,
        kind: 'word',
        get open() { return isOpen && !!activeDocRef },
        get readOnly() { return !!(activeDocRef && activeDocRef.ReadOnly) },
        get selection() { return selText },
        get documents() { return docList },
        setSelection(textOrPara, span) {
            const doc = activeDocRef
            if (!doc) return
            selSpan = null
            if (typeof textOrPara === 'number' && doc.Paragraphs.Item(textOrPara)) {
                const p = doc.Paragraphs.Item(textOrPara)
                selText = span && span.text !== undefined ? span.text : p._text
                if (span && Number.isFinite(span.offset)) {
                    const st = p._start + span.offset
                    selSpan = { start: st, end: st + selText.length }
                }
            } else {
                selText = String(textOrPara || '')
                if (span && Number.isFinite(span.start)) selSpan = { start: span.start, end: span.end !== undefined ? span.end : (span.start + selText.length) }
            }
            emit('SelectionChange')
        },
        setReadOnly(flag) {
            if (activeDocRef) activeDocRef.ReadOnly = !!flag
            emit('DocumentOpen')
        },
        setOpen(flag) {
            isOpen = !!flag
            if (isOpen && !activeDocRef && docList.length) activeDocRef = docList[0]
            emit('DocumentOpen')
        },
        reset() {
            const next = createMockWordDocument(options.name || '2026年第一季度经营分析报告.docx', { _app: app })
            docList.length = 0
            docList.push(next.doc)
            activeDocRef = next.doc
            isOpen = true
            selSpan = null
            selText = next.paraList[2] ? next.paraList[2]._text : ''
            emit('DocumentOpen')
            emit('SelectionChange')
        }
    }

    window.Application = app
    window.__wpsMock = ctrl
    return ctrl
}
