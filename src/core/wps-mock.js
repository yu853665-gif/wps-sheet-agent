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
