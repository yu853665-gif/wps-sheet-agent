/**
 * fakewps.js —— 共享的 WPS 表格对象模型（测试用）
 *
 * 为什么单独抽出来：
 * 早前 selftest 与 e2e 各维护一份假对象，结果 e2e 那份的 Sheets.Item()
 * 不管传什么名字都返回第一张表，导致「工作表不存在」这条错误路径
 * 永远测不到 —— 真实 bug 就是这样逃过测试的。两份合一后不会再漂移。
 *
 * 对齐要点（都来自官方 wps-jsapi 的 lib.et.d.ts）：
 *   - EtRange 没有 RowEnd / ColumnEnd，只有 Rows.Count / Columns.Count
 *   - Item() 返回稳定引用
 *   - Sort(Key1, Order1, Key2, Type, Order2, Key3, Order3, Header)
 *   - Insert / Delete 作用在 EntireRow / EntireColumn 上
 */

class FakeRange {
    constructor(sheet, addr, hits, hitIdx) {
        this.sheet = sheet
        this.addr = addr
        /** Find 的命中集合与当前位置：用来支持 `.Next` 逐个取匹配 */
        if (Array.isArray(hits)) {
            this._hits = hits
            this._hitIdx = hitIdx || 0
        }
        // 支持整列 A:A 与整行 1:1 —— 真实 WPS 支持，假对象不支持就测不出边界问题
        let m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(addr)
        if (!m) {
            const colOnly = /^([A-Z]+):([A-Z]+)$/.exec(addr)
            const rowOnly = /^(\d+):(\d+)$/.exec(addr)
            if (colOnly) {
                this.col1 = colToNum(colOnly[1])
                this.col2 = colToNum(colOnly[2])
                this.row1 = 1
                this.row2 = 1048576
                m = null
            } else if (rowOnly) {
                this.row1 = Number(rowOnly[1])
                this.row2 = Number(rowOnly[2])
                this.col1 = 1
                this.col2 = 16384
                m = null
            } else {
                throw new Error(`假对象不支持的地址：${addr}`)
            }
        }
        if (m) {
            this.col1 = colToNum(m[1])
            this.row1 = Number(m[2])
            this.col2 = m[3] ? colToNum(m[3]) : this.col1
            this.row2 = m[4] ? Number(m[4]) : this.row1
        }
        this.Font = sheet._style('font')
        this.Interior = sheet._style('interior')
        Object.defineProperty(this, 'NumberFormat', {
            configurable: true,
            get: () => sheet._numFmt.get(`${this.row1},${this.col1}`) ?? 'General',
            set: (v) => {
                for (let r = this.row1; r <= Math.min(this.row2, this.row1 + 5000); r++) {
                    for (let c = this.col1; c <= Math.min(this.col2, this.col1 + 100); c++) {
                        sheet._numFmt.set(`${r},${c}`, String(v))
                    }
                }
            }
        })
        this.HorizontalAlignment = -4131
        this.VerticalAlignment = -4108
        this.WrapText = false
        this.ColumnWidth = 8.43
        this.RowHeight = 15
        this._cleared = 0
        // 边框 / 条件格式 都是**区域级格式**，必须存在工作表上：
        // 真实 WPS 里对同一个地址再取一次 Range，设置依然在；假对象若存在 Range
        // 实例上，第二次 range() 就看不到了 —— 这类"假对象语义漂移"会让测试失真。
        this.Borders = sheet._formatState(addr, 'border', () => ({ LineStyle: 0, Weight: 0, Color: 0 }))
        this.FormatConditions = sheet._formatState(addr, 'cf', () => ({
            _rules: [],
            Add(type, operator, f1, f2) {
                const rule = {
                    type, operator, formula1: f1, formula2: f2,
                    Interior: { Color: 0 }, Font: { Color: 0, Bold: false }
                }
                this._rules.push(rule)
                return rule
            },
            Delete() { this._rules = [] }
        }))
    }

    /** 自动筛选（对齐 EtRange.AutoFilter：省略参数 = 首行加下拉按钮）。 */
    AutoFilter(field, criteria1, operator) {
        if (field === undefined) {
            this.sheet._filterInfo = { addr: this.addr, filters: [] }
            return true
        }
        const info = this.sheet._filterInfo && this.sheet._filterInfo.addr === this.addr
            ? this.sheet._filterInfo
            : { addr: this.addr, filters: [] }
        this.sheet._filterInfo = info
        while (info.filters.length < field) info.filters.push({ On: false })
        info.filters[field - 1] = { On: true, Criteria1: criteria1, Operator: operator }

        /*
         * 真机上筛选会把不匹配的行隐藏起来 —— 这不是「要不要模拟」的问题：
         * 读取侧判断可见性的整条链路（SpecialCells / Rows.Hidden）都依赖它，
         * 假对象不隐藏，测试就永远测不到「把隐藏行一起算进去」这个事故。
         * 这里只做等值比较，够用且不会假装支持高级筛选。
         */
        for (let r = this.row1 + 1; r <= this.row2; r++) {
            const v = this.sheet._cell(r, this.col1 + field - 1).Value2
            if (String(v ?? '') === String(criteria1 ?? '')) this.sheet._hiddenRows.delete(r)
            else this.sheet._hiddenRows.add(r)
        }
        return true
    }

    /**
     * 可见单元格（xlCellTypeVisible = 12）。
     *
     * 真机语义：返回多块区域的合集；整块都不可见时抛错（调用方必须 try）。
     * 只实现 12 —— 其他类型（末格 11 等）在假环境里没有调用方，抛错更诚实。
     */
    SpecialCells(type) {
        if (type !== 12) throw new Error(`SpecialCells: 假对象未实现类型 ${type}`)
        const areas = []
        let start = null
        for (let r = this.row1; r <= this.row2; r++) {
            const hidden = this.sheet._hiddenRows.has(r)
            if (!hidden && start === null) start = r
            if (hidden && start !== null) { areas.push([start, r - 1]); start = null }
        }
        if (start !== null) areas.push([start, this.row2])
        if (!areas.length) throw new Error('SpecialCells: 没有可见单元格')

        const self = this
        return {
            get Address() { return self.addr },
            Areas: {
                get Count() { return areas.length },
                Item(i) {
                    const [a, b] = areas[i - 1] || []
                    if (!a) throw new Error(`Areas.Item 越界：${i}`)
                    return new FakeRange(self.sheet, a === b
                        ? `${colToName(self.col1)}${a}`
                        : `${colToName(self.col1)}${a}:${colToName(self.col2)}${b}`)
                }
            }
        }
    }

    /**
     * 取单元格（稳定引用）。
     */
    Item(row, col) {
        return this.sheet._cell(row, col)
    }

    /**
     * 区域级赋值。对齐真实 WPS 语义：
     *  - 标量写入整个区域（每格同值）
     *  - 二维数组按行列展开
     */
    set Formula(v) { this._writeAll(v, 'Formula') }
    get Formula() {
        // 记录整块读取搬了多少格：真实 WPS 这是跨进程开销，必须能被测试断言
        this.sheet._bulkCells = (this.sheet._bulkCells || 0) + (this.row2 - this.row1 + 1) * (this.col2 - this.col1 + 1)
        return this._readAll('Formula')
    }

    set Value2(v) { this._writeAll(v, 'Value2') }

    get Value2() {
        this.sheet._bulkCells = (this.sheet._bulkCells || 0) + (this.row2 - this.row1 + 1) * (this.col2 - this.col1 + 1)
        return this._readAll('Value2')
    }

    /**
     * 区域显示文本。
     *
     * ⚠ 真机限制：多格区域的 Range.Text 拿不到错误文本，只有单格可靠。
     * 假对象必须照抄这条「缺陷」，否则 sheet.js 里逐格补读 Text 的实现
     * 会被假象覆盖 —— 测试全绿、真机却一片 null。这不是偷懒，是保真。
     */
    get Text() {
        if (this.row1 !== this.row2 || this.col1 !== this.col2) {
            // 多格：真实 WPS 只给普通显示文本，错误格是空串
            const out = []
            for (let r = this.row1; r <= Math.min(this.row2, this.row1 + 5000); r++) {
                const row = []
                for (let c = this.col1; c <= Math.min(this.col2, this.col1 + 200); c++) {
                    const rec = this.sheet.cells.get(`${r},${c}`)
                    const isErr = rec && !rec.text && rec.formula && String(rec.formula).startsWith('=')
                        && this.sheet._evaluate && (evalFormula(rec.formula, this.sheet) || {}).error
                    row.push(isErr ? '' : this.sheet._cell(r, c).Text)
                }
                out.push(row)
            }
            return out.length === 1 ? out[0] : out
        }
        return this.sheet._cell(this.row1, this.col1).Text
    }

    /** 整块写。 */
    _writeAll(v, prop) {
        // 整列/整行（百万格）在假对象里不能真循环 —— 只会让测试卡住。
        // 真实调用方（sheet.js）写入前都会把矩阵归一化成实际要写的尺寸，
        // 走到这里的超大区域只可能是「标量填满整列」这种用法，取左上角即可。
        const area = (this.row2 - this.row1 + 1) * (this.col2 - this.col1 + 1)
        const huge = area > 200000
        if (huge) this.sheet._hugeWrites = (this.sheet._hugeWrites || 0) + 1

        /*
         * 数组：按数组自己的形状铺开，与行列数无关。
         * 标量：正常区域铺满；超大区域只取左上角（百万格真循环会卡死测试）。
         * 这两件事原来在 huge 分支内外各写一遍，改一处忘一处就会让两边行为漂移。
         */
        if (Array.isArray(v)) {
            const rows = Array.isArray(v[0]) ? v : [v]
            rows.forEach((row, i) => {
                const arr = Array.isArray(row) ? row : [row]
                arr.forEach((val, j) => {
                    this.sheet._cell(this.row1 + i, this.col1 + j)[prop] = val
                })
            })
            return
        }
        if (huge) {
            this.sheet._cell(this.row1, this.col1)[prop] = v
            return
        }
        for (let r = this.row1; r <= this.row2; r++) {
            for (let c = this.col1; c <= this.col2; c++) {
                this.sheet._cell(r, c)[prop] = v
            }
        }
    }

    /** 整块读：单格返回标量，多格返回二维数组。 */
    _readAll(prop) {
        if (this.row1 === this.row2 && this.col1 === this.col2) {
            return this.sheet._cell(this.row1, this.col1)[prop]
        }
        // 同上：整列直读在假对象里会卡死，只取头部若干行
        const maxRow = Math.min(this.row2, this.row1 + 5000)
        const out = []
        for (let r = this.row1; r <= maxRow; r++) {
            const row = []
            for (let c = this.col1; c <= Math.min(this.col2, this.col1 + 200); c++) {
                row.push(this.sheet._cell(r, c)[prop])
            }
            out.push(row)
        }
        return out
    }

    /** 区域地址（真实 WPS 返回带 $ 的形式）。 */
    Address() {
        const a = `$${colToName(this.col1)}$${this.row1}`
        if (this.row1 === this.row2 && this.col1 === this.col2) return a
        return `${a}:$${colToName(this.col2)}$${this.row2}`
    }

    get Row() { return this.row1 }
    get Column() { return this.col1 }
    /** 行数 / 列数（真实 WPS 用 Rows.Count / Columns.Count，**没有 RowEnd**）。 */
    get Rows() { return { Count: this.row2 - this.row1 + 1 } }
    get Columns() { return { Count: this.col2 - this.col1 + 1 } }
    get Count() { return (this.row2 - this.row1 + 1) * (this.col2 - this.col1 + 1) }

    ClearContents() {
        this._cleared++
        // 真要清掉数据：整列（百万格）只清有内容的行，否则测试会卡死
        const maxRow = Math.min(this.row2, this.row1 + 100000)
        for (const key of [...this.sheet.cells.keys()]) {
            const [r, c] = key.split(',').map(Number)
            if (r >= this.row1 && r <= maxRow && c >= this.col1 && c <= this.col2) {
                this.sheet.cells.delete(key)
            }
        }
    }
    ClearFormats() { this._cleared++ }
    Merge() { this.sheet._merged.push(this.addr) }
    UnMerge() { this.sheet._merged = this.sheet._merged.filter((a) => a !== this.addr) }
    /**
     * 等价于 Direction 方向的「区域内最后一个非空格」。
     *
     * 以前是 `return new FakeRange(this.sheet, 'A1')` 的桩 —— 于是两件事从没被测过：
     * lastRow/lastColumn 永远返回 1、locate_extent 永远是 A1。
     * 真实语义：从本区域边界出发，沿方向找到最后一个有内容的格子；
     * 没有内容时返回边界所在的那一格（Excel 也是这样）。
     *
     * 实现直接遍历 cells（O(单元格数)）。第一版按行扫到 1048576，
     * 在 1 万行的表上要 265ms，纯属自找。
     *
     * Direction：1=xlToLeft 2=xlToRight 3=xlUp 4=xlDown
     */
    End(Direction) {
        const dir = Number(Direction) || 4
        const vertical = dir === 4 || dir === 3
        let best = null
        for (const key of this.sheet.cells.keys()) {
            const [r, c] = key.split(',').map(Number)
            if (vertical) {
                if (c < this.col1 || c > this.col2 || r < this.row1) continue
            } else if (r < this.row1 || r > this.row2 || c < this.col1) continue

            const rec = this.sheet.cells.get(key)
            if (!rec) continue
            if (rec.value === undefined && rec.formula === undefined) continue

            const n = vertical ? r : c
            if (best === null) best = n
            else if (dir === 4 || dir === 2) { if (n > best) best = n }
            else if (n < best) best = n
        }
        if (vertical) {
            return new FakeRange(this.sheet, `${colToName(this.col1)}${best === null ? this.row1 : best}`)
        }
        return new FakeRange(this.sheet, `${colToName(best === null ? this.col1 : best)}${this.row1}`)
    }

    /**
     * 查找匹配的单元格。
     *
     * 以前 `Find() { return null }` 是桩 —— find_cells 的匹配路径在测试里
     * 从来没跑过，只测到了「找不到」这条分支。真实语义：区域内按值包含匹配，
     * LookAt=1 时整串相等，MatchCase 控制大小写。
     *
     * 公式格的「计算值」这里拿不到（假对象没有计算引擎），
     * 只有文本公式（`'=A1`）能按原样匹配 —— 与真机差异记在这里。
     */
    Find(What, After, LookIn, LookAt, SearchOrder, SearchDirection, MatchCase) {
        const needle = String(What ?? '')
        if (!needle) return null
        const exact = Number(LookAt) === 1          // xlWhole
        const caseSensitive = !!MatchCase
        const hits = []

        for (const key of this.sheet.cells.keys()) {
            const [r, c] = key.split(',').map(Number)
            if (r < this.row1 || r > this.row2 || c < this.col1 || c > this.col2) continue
            const rec = this.sheet.cells.get(key)
            if (!rec) continue
            const v = rec.value !== undefined ? rec.value : (rec.text ? rec.formula : undefined)
            if (v === undefined || v === null) continue
            const hay = String(v)
            const a = caseSensitive ? hay : hay.toLowerCase()
            const b = caseSensitive ? needle : needle.toLowerCase()
            if (exact ? a === b : a.includes(b)) hits.push({ r, c })
        }
        if (!hits.length) return null
        hits.sort((x, y) => (x.r - y.r) || (x.c - y.c))
        return new FakeRange(this.sheet, `${colToName(hits[0].c)}${hits[0].r}`, hits, 0)
    }

    /** Find 的下一个匹配（对应 Range.Next）；没有更多时返回 null。 */
    get Next() {
        if (!Array.isArray(this._hits)) return null
        const i = (this._hitIdx || 0) + 1
        if (i >= this._hits.length) return null
        const h = this._hits[i]
        return new FakeRange(this.sheet, `${colToName(h.c)}${h.r}`, this._hits, i)
    }
    Activate() { this.sheet._active = true }
    Select() { this.sheet._selected = this.addr }

    /** 行/列整体：标记后由 Insert/Delete/AutoFit 区分处理。 */
    get EntireRow() {
        const r = new FakeRange(this.sheet, `${colToName(this.col1)}${this.row1}:${colToName(this.col1)}${this.row2}`)
        r._entire = 'row'
        return r
    }

    get EntireColumn() {
        const r = new FakeRange(this.sheet, `${colToName(this.col1)}${this.row1}:${colToName(this.col2)}${this.row2}`)
        r._entire = 'col'
        return r
    }

    /**
     * 排序（真正重排单元格内容）。
     * 参数顺序对齐 EtRange.Sort：Key1, Order1, Key2, Type, Order2, Key3, Order3, Header
     */
    Sort(Key1, Order1, Key2, Type, Order2, Key3, Order3, Header) {
        const colOf = (k, fallback) => (k && typeof k === 'object' ? k.col1 : fallback)
        const specs = [{ col: colOf(Key1, this.col1), order: Order1 || 1 }]
        if (Key2) specs.push({ col: colOf(Key2, this.col1), order: Order2 || 1 })
        if (Key3) specs.push({ col: colOf(Key3, this.col1), order: Order3 || 1 })

        const withHeader = Header === 1
        const start = withHeader ? this.row1 + 1 : this.row1
        const rows = []
        for (let r = start; r <= this.row2; r++) {
            const vals = []
            for (let c = this.col1; c <= this.col2; c++) vals.push(this.sheet._cell(r, c).Value2)
            rows.push(vals)
        }

        const asNum = (v) => {
            if (v === null || v === undefined || v === '') return null
            const n = Number(v)
            return Number.isFinite(n) ? n : null
        }
        rows.sort((a, b) => {
            for (const sp of specs) {
                const i = sp.col - this.col1
                const x = asNum(a[i])
                const y = asNum(b[i])
                const d = (x !== null && y !== null)
                    ? x - y
                    : String(a[i] ?? '').localeCompare(String(b[i] ?? ''))
                if (d) return sp.order === 2 ? -d : d
            }
            return 0
        })

        rows.forEach((vals, i) => {
            vals.forEach((v, j) => { this.sheet._cell(start + i, this.col1 + j).Value2 = v })
        })

        this.sheet._lastSort = { specs, withHeader, rows: rows.length }
    }

    /** 插入整行/整列（把下方或右侧内容整体推移）。 */
    Insert(Shift) {
        const isRow = (this._entire || 'row') === 'row'
        const from = isRow ? this.row1 : this.col1
        const span = (isRow ? this.row2 - this.row1 : this.col2 - this.col1) + 1
        this._shiftAxis(isRow, from, 0, span)
        this.sheet._inserted = (this.sheet._inserted || 0) + span
    }

    /** 删除整行/整列（把下方或右侧内容整体前移）。 */
    Delete(Shift) {
        const isRow = (this._entire || 'row') === 'row'
        const from = isRow ? this.row1 : this.col1
        const to = isRow ? this.row2 : this.col2
        const span = to - from + 1
        this._shiftAxis(isRow, from, to, -span)
        this.sheet._deleted = (this.sheet._deleted || 0) + span
    }

    /**
     * 行/列整体位移：插入与删除共用同一副骨架。
     *
     * 两者的差别只有「区间内是丢掉还是保留」：
     * 插入时 dropTo = 0（没有要丢的），整段从 from 起后移；
     * 删除时 dropTo = to，from..to 直接消失，后面的前移。
     *
     * @param {boolean} isRow 按行还是按列
     * @param {number} from 起始位置（含）
     * @param {number} dropTo 删除区间的结束位置（插入传 0）
     * @param {number} delta 位移量（正=后移，负=前移）
     */
    _shiftAxis(isRow, from, dropTo, delta) {
        const ws = this.sheet
        const next = new Map()
        for (const [k, v] of ws.cells.entries()) {
            const [r, c] = k.split(',').map(Number)
            const pos = isRow ? r : c
            if (pos < from) { next.set(k, v); continue }
            if (delta < 0 && pos <= dropTo) continue
            next.set(isRow ? `${r + delta},${c}` : `${r},${c + delta}`, v)
        }
        ws.cells = next
        ws._cellCache = new Map()
    }

    /**
     * 复制到目标区域。
     *
     * 必须连公式一起搬：只搬 Value2 会把备份变成「值快照」，
     * 而真实 WPS 的 Range.Copy 是连公式、格式一起复制的。
     * 早期这里只写 Value2，于是「备份里还能看到公式」这条断言永远不过。
     */
    Copy(Destination) {
        if (!Destination || typeof Destination !== 'object') {
            this.sheet._clipboard = this.addr
            return
        }
        const dRow = Destination.row1
        const dCol = Destination.col1
        for (let r = this.row1; r <= this.row2; r++) {
            for (let c = this.col1; c <= this.col2; c++) {
                const rec = this.sheet.cells.get(`${r},${c}`)
                const key = `${dRow + (r - this.row1)},${dCol + (c - this.col1)}`
                if (!rec) {
                    Destination.sheet.cells.delete(key)
                    continue
                }
                Destination.sheet.cells.set(key, { ...rec })
            }
        }
        Destination.sheet._cellCache.clear()
        this.sheet._copied = (this.sheet._copied || 0) + 1
    }

    /** 自适应行高/列宽（记录调用次数供断言）。 */
    AutoFit() {
        this.sheet._autofit = (this.sheet._autofit || 0) + 1
    }
}

/** 构造一个最小可用的假单元格。 */
class FakeCell {
    constructor(sheet, row, col) {
        this.sheet = sheet
        this.row = row
        this.col = col
        this.Font = { Bold: false, Italic: false, Size: 11, Name: '', Color: 0 }
        this.Interior = { Color: 0 }
    }

    _key() { return `${this.row},${this.col}` }

    /**
     * 真实 WPS/Excel 语义：常量单元格的 .Formula 返回**它自己的值**（如 "90"），
     * 不是空串。只有空格子才是空串。
     *
     * 这条不照抄会出真问题：sheet.js 的 read(formula:true) 靠它判断「读到了什么」，
     * 返回空串会被判成「整区空白」，于是模型认为「刚写完就没了」，
     * 接着 clear + 重写一遍 —— 实测里白烧两轮，而且看上去像写入失败。
     */
    get Formula() {
        const rec = this.sheet.cells.get(this._key())
        if (!rec) return ''
        if (rec.formula !== undefined && rec.formula !== null) return rec.formula
        if (rec.value === undefined || rec.value === null) return ''
        return rec.value
    }
    set Formula(v) {
        const text = String(v)
        /*
         * 文本格式（NumberFormat='@'）下写 = 开头的内容，WPS 会把它当文本存下来：
         * 公式不算、Value2 读回的就是这串公式原文。
         * 「写错公式只得到 0 或空」的真实来源之一，假对象必须照抄。
         */
        if (this.sheet._numFmt && this.sheet._numFmt.get(this._key()) === '@' && text.startsWith('=')) {
            this.sheet.cells.set(this._key(), { formula: text, value: text, text: true })
            return
        }
        // 前导单引号在 Excel/WPS 里表示「强制文本」，引号本身不存进单元格。
        // 必须打 text 标记：否则 "=1+1" 会被当成真公式去求值，
        // 而它本该是一个以 = 开头的普通字符串。
        if (text.startsWith("'")) {
            const plain = text.slice(1)
            this.sheet.cells.set(this._key(), { formula: plain, value: plain, text: true })
            return
        }
        const cur = this.sheet.cells.get(this._key()) || {}
        this.sheet.cells.set(this._key(), { ...cur, formula: text, value: undefined, text: false })
    }

    get Value2() {
        const rec = this.sheet.cells.get(this._key())
        if (!rec) return undefined
        if (this.sheet._evaluate && !rec.text && rec.formula && String(rec.formula).startsWith('=')) {
            const r = evalFormula(rec.formula, this.sheet)
            // 真实 WPS：错误格的 Value2 读回 null，文本只在 Text 里
            if (r && r.error) return null
            return r && r.value !== undefined ? r.value : null
        }
        return rec.value
    }

    /**
     * 显示文本。
     *
     * 真实 WPS 里错误格的 Value2 是 null，错误文本只有 Text 能看到 ——
     * 这正是「#DIV/0! 读回 null」那个缺陷的根源。假对象必须照这个语义实现，
     * 否则 sheet.js 里补读 Text 的逻辑在测试中永远不会被走到。
     */
    get Text() {
        const rec = this.sheet.cells.get(this._key())
        if (!rec) return ''
        if (this.sheet._evaluate && !rec.text && rec.formula && String(rec.formula).startsWith('=')) {
            const r = evalFormula(rec.formula, this.sheet)
            if (r && r.error) return r.error
            if (r && r.value !== undefined) return toDisplay(r.value)
        }
        return toDisplay(rec.value)
    }
    set Value2(v) {
        const cur = this.sheet.cells.get(this._key()) || {}
        this.sheet.cells.set(this._key(), { ...cur, value: v, formula: undefined })
    }


    ClearContents() { this.sheet.cells.delete(this._key()) }
}

/** 列名转列号。 */
function colToNum(s) {
    let n = 0
    for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64)
    return n
}

/** 值 -> 显示文本（布尔按 WPS 惯例显示 TRUE/FALSE）。 */
function toDisplay(v) {
    if (v === null || v === undefined) return ''
    if (v === true) return 'TRUE'
    if (v === false) return 'FALSE'
    return String(v)
}

/**
 * 极简公式求值器 —— 只做测试需要的那点事。
 *
 * 目的不是还原一个完整的公式引擎，而是让「错误值读回」「布尔序列化」
 * 这两条修复能在假环境里被真实断言：
 *   =1/0      -> { error: '#DIV/0!' }
 *   =1+1      -> { value: 2 }
 *   =A1>15    -> { value: true }
 *   =A1+B1*2  -> 四则与括号
 *   =SUM(A1:A3) / =AVERAGE(...) / =COUNT(...)
 *
 * 不认识的写法返回 {}（既无 value 也无 error），上层按「未算出」处理。
 *
 * @param {string} formula 以 = 开头的公式
 * @param {object} sheet 工作表（支持跨表时用 Sheet!A1 形式）
 * @returns {{value?:*, error?:string}}
 */
/**
 * 按顶层逗号拆参数。
 *
 * 不能用 `split(',')`：`IF(A1>3,"A",IF(A1>2,"B","C"))` 会被拆成 4 段，
 * 嵌套 IF 直接算错。这里跟踪括号深度和引号状态，只拆最外层。
 */
function splitArgs(s) {
    const out = []
    let depth = 0
    let inStr = false
    let cur = ''
    for (let i = 0; i < s.length; i++) {
        const ch = s[i]
        if (ch === '"') {
            // Excel 里 "" 是转义的双引号，不改变字符串状态
            if (inStr && s[i + 1] === '"') { cur += '""'; i++; continue }
            inStr = !inStr
            cur += ch
            continue
        }
        if (!inStr) {
            if (ch === '(') depth++
            else if (ch === ')') depth--
            else if (ch === ',' && depth === 0) { out.push(cur); cur = ''; continue }
        }
        cur += ch
    }
    out.push(cur)
    return out.map((x) => x.trim())
}

function evalFormula(formula, sheet, depth = 0) {
    if (depth > 24) return { error: '#VALUE!' }
    const src = String(formula).replace(/^=/, '').trim()
    if (!src) return {}

    /** 取引用值：支持 A1、$A$1、Sheet!A1。 */
    const refValue = (token) => {
        const m = /^(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))?!\$?([A-Z]+)\$?(\d+)$/.exec(token)
            || /^\$?([A-Z]+)\$?(\d+)$/.exec(token)
        if (!m) return { missing: true }
        let targetSheet = sheet
        let colName
        let rowNum
        if (m.length === 5) {
            const [, quoted, plain, c, r] = m
            colName = c
            rowNum = Number(r)
            const sn = quoted || plain
            if (sn && sn !== sheet.Name) {
                targetSheet = sheet._registry ? sheet._registry.find((x) => x.Name === sn) : null
                if (!targetSheet) return { missing: true }
            }
        } else {
            colName = m[1]
            rowNum = Number(m[2])
        }
        const cell = targetSheet._cell(rowNum, colToNum(colName))
        const rec = targetSheet.cells.get(cell._key())
        if (!rec) return { value: 0 }
        if (rec.formula && String(rec.formula).startsWith('=')) {
            const inner = evalFormula(rec.formula, targetSheet, depth + 1)
            if (inner.error) return { error: inner.error }
            return { value: inner.value ?? 0 }
        }
        if (rec.value === null || rec.value === undefined) return { value: 0 }
        return { value: rec.value }
    }

    // 函数式：SUM/AVERAGE/COUNT/MIN/MAX(区域或逗号列表)
    const fn = /^(SUM|AVERAGE|COUNT|MIN|MAX)\((.*)\)$/i.exec(src)
    if (fn) {
        const name = fn[1].toUpperCase()
        const args = splitArgs(fn[2]).filter(Boolean)
        const nums = []
        for (const a of args) {
            /*
             * 区域参数：支持 A1:B2 与 表名!A1:B2（含 '带空格 的表'!）。
             * 广播写入的块内公式就是 =SUM({sheet}!D3:D6) → =SUM(行管!D3:D6)，
             * 不支持跨表区域会让这类任务在假对象上全算成 #DIV/0!，
             * 测试就永远对不上真机。
             */
            const range = /^(?:(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(a)
            if (range) {
                const wantSheet = range[1] || range[2]
                let targetSheet = sheet
                if (wantSheet && wantSheet !== sheet.Name) {
                    targetSheet = sheet._registry ? sheet._registry.find((x) => x.Name === wantSheet) : null
                    if (!targetSheet) return { error: '#REF!' }
                }
                const c1 = colToNum(range[3])
                const r1 = Number(range[4])
                const c2 = colToNum(range[5])
                const r2 = Number(range[6])
                for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
                    for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
                        const cell = targetSheet._cell(r, c)
                        const rec = targetSheet.cells.get(cell._key())
                        if (!rec) continue
                        let v = rec.value
                        if (rec.formula && String(rec.formula).startsWith('=')) {
                            const inner = evalFormula(rec.formula, targetSheet, depth + 1)
                            if (inner.error) return { error: inner.error }
                            v = inner.value
                        }
                        const n = Number(v)
                        if (v !== '' && v !== null && v !== undefined && Number.isFinite(n)) nums.push(n)
                    }
                }
                continue
            }
            const ref = refValue(a)
            if (ref.error) return { error: ref.error }
            const n = Number(ref.value)
            if (Number.isFinite(n)) nums.push(n)
        }
        if (name === 'COUNT') return { value: nums.length }
        if (!nums.length) return { error: '#DIV/0!' }
        if (name === 'SUM') return { value: nums.reduce((a, b) => a + b, 0) }
        if (name === 'AVERAGE') return { value: nums.reduce((a, b) => a + b, 0) / nums.length }
        if (name === 'MIN') return { value: Math.min(...nums) }
        return { value: Math.max(...nums) }
    }

    /*
     * IF 条件分支。
     *
     * 真机支持它，假对象以前完全没有 —— `=IF(E2>=3.5,"A",IF(E2>=3,"B","C"))`
     * 会掉进下面的比较式：左边解成 "IF(E2"、右边解成 `3.5,"A",IF(...))`，
     * 两边都取不到数，于是 `undefined >= undefined` 得到 false。
     * 模型看到整列 FALSE，认定「公式算错了」，接着换 IFS/LOOKUP/UPPER 疯狂重试
     * （实测 18 次调用 88 秒还没交卷），而真正的问题是求值器缺这个分支。
     */
    const ifm = /^IF\(([\s\S]*)\)$/i.exec(src)
    if (ifm) {
        const parts = splitArgs(ifm[1])
        if (parts.length < 2) return { error: '#VALUE!' }
        const cond = evalFormula('=' + parts[0], sheet, depth + 1)
        if (cond.error) return { error: cond.error }
        const truthy = cond.value === true ||
            (typeof cond.value === 'number' && cond.value !== 0) ||
            (typeof cond.value === 'string' && cond.value !== '')
        // 省略第三参数时，条件为假返回 FALSE（Excel 语义）
        if (!truthy && parts.length < 3) return { value: false }
        const branch = truthy ? parts[1] : parts[2]
        if (branch === undefined || branch === '') return { value: false }
        return evalFormula('=' + branch, sheet, depth + 1)
    }

    /*
     * 区域引用 -> { sheet, c1, r1, c2, r2 }。
     * VLOOKUP/INDEX/MATCH 都要按矩形扫描，和上面单格 refValue 是两套坐标。
     */
    const parseBox = (token) => {
        const t = String(token == null ? '' : token).trim().replace(/\$/g, '')
        const m = /^(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))?!([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(t)
            || /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(t)
        if (!m) return null
        let targetSheet = sheet
        let c1, r1, c2, r2
        if (m.length === 7) {
            const [, quoted, plain, ca, ra, cb, rb] = m
            const sn = quoted || plain
            if (sn && sn !== sheet.Name) {
                targetSheet = sheet._registry ? sheet._registry.find((x) => x.Name === sn) : null
                if (!targetSheet) return null
            }
            c1 = colToNum(ca.toUpperCase()); r1 = Number(ra)
            c2 = colToNum(cb.toUpperCase()); r2 = Number(rb)
        } else {
            c1 = colToNum(m[1].toUpperCase()); r1 = Number(m[2])
            c2 = colToNum(m[3].toUpperCase()); r2 = Number(m[4])
        }
        return { sheet: targetSheet, c1, r1, c2, r2 }
    }

    /** 取一格的有效值（公式先求值），供批量扫描用 */
    const cellVal = (targetSheet, row, col) => {
        const cell = targetSheet._cell(row, col)
        const rec = targetSheet.cells.get(cell._key())
        if (!rec) return null
        if (rec.formula && String(rec.formula).startsWith('=')) {
            const inner = evalFormula(rec.formula, targetSheet, depth + 1)
            if (inner.error) return inner.error
            return inner.value === undefined ? null : inner.value
        }
        return rec.value === undefined ? null : rec.value
    }

    /*
     * IFERROR：VLOOKUP 找不到时模型几乎总用它兜底。
     * 不支持它会让整条公式返回 #NAME?，模型误判「环境不支持 VLOOKUP」——
     * 实测它因此放弃公式、改成 80 行静态写入，还如实告诉用户「该环境不支持 VLOOKUP」。
     */
    const ife = /^IFERROR\(([\s\S]*)\)$/i.exec(src)
    if (ife) {
        const parts = splitArgs(ife[1])
        if (parts.length < 2) return { error: '#VALUE!' }
        const v = evalFormula('=' + parts[0], sheet, depth + 1)
        if (!v.error) return v
        return evalFormula('=' + parts[1], sheet, depth + 1)
    }

    /*
     * VLOOKUP(lookup, table, colIndex, [exact])。
     *
     * 第 4 参数省略时 Excel 默认「近似匹配」，但模型写它时几乎都是想精确匹配，
     * 这里仍按 Excel 语义实现（TRUE=近似，取不超过查找值的最大项）：
     * 语义一致才不会让模型在真机上得到和测试里不同的答案。
     */
    const vl = /^VLOOKUP\(([\s\S]*)\)$/i.exec(src)
    if (vl) {
        const parts = splitArgs(vl[1])
        if (parts.length < 3) return { error: '#VALUE!' }
        const lookup = evalFormula('=' + parts[0], sheet, depth + 1)
        if (lookup.error) return { error: lookup.error }
        const box = parseBox(parts[1])
        if (!box) return { error: '#REF!' }
        const idxRes = evalFormula('=' + parts[2], sheet, depth + 1)
        const colIdx = Number(idxRes.value)
        if (!Number.isFinite(colIdx) || colIdx < 1) return { error: '#VALUE!' }
        const outCol = box.c1 + colIdx - 1
        if (outCol > box.c2) return { error: '#REF!' }
        let approx = true
        if (parts.length > 3) {
            const f = evalFormula('=' + parts[3], sheet, depth + 1)
            const v = f.value
            approx = !(v === false || v === 0 || v === 'FALSE' || v === '0')
        }
        const norm = (v) => (v === null || v === undefined ? '' : String(v).trim())
        const want = lookup.value
        let hit = null
        let bestRow = null
        let bestNum = null
        for (let r = box.r1; r <= box.r2; r++) {
            const v = cellVal(box.sheet, r, box.c1)
            if (v === null || v === '') continue
            if (approx) {
                if (typeof v === 'number' && typeof want === 'number' && v <= want) {
                    if (bestNum === null || v > bestNum) { bestNum = v; bestRow = r }
                }
            } else if (norm(v) === norm(want) ||
                (typeof v === 'number' && typeof want === 'number' && v === want)) {
                hit = r
                break
            }
        }
        if (approx) hit = bestRow
        if (hit === null) return { error: '#N/A' }
        const out = cellVal(box.sheet, hit, outCol)
        if (typeof out === 'string' && out.startsWith('#')) return { error: out }
        return { value: out === null ? 0 : out }
    }

    /* MATCH(value, range, [type])：返回区域内第几个（1 基） */
    const mt = /^MATCH\(([\s\S]*)\)$/i.exec(src)
    if (mt) {
        const parts = splitArgs(mt[1])
        if (parts.length < 2) return { error: '#VALUE!' }
        const lookup = evalFormula('=' + parts[0], sheet, depth + 1)
        if (lookup.error) return { error: lookup.error }
        const box = parseBox(parts[1])
        if (!box) return { error: '#N/A' }
        const norm = (v) => (v === null || v === undefined ? '' : String(v).trim())
        const single = box.c1 === box.c2
        const from = single ? box.r1 : box.c1
        const to = single ? box.r2 : box.c2
        for (let i = from; i <= to; i++) {
            const v = cellVal(box.sheet, single ? i : box.r1, single ? box.c1 : i)
            if (norm(v) === norm(lookup.value) ||
                (typeof v === 'number' && typeof lookup.value === 'number' && v === lookup.value)) {
                return { value: i - from + 1 }
            }
        }
        return { error: '#N/A' }
    }

    /* INDEX(range, row, [col])：区域内第 row 行、第 col 列（1 基） */
    const ix = /^INDEX\(([\s\S]*)\)$/i.exec(src)
    if (ix) {
        const parts = splitArgs(ix[1])
        if (parts.length < 2) return { error: '#VALUE!' }
        const box = parseBox(parts[0])
        if (!box) return { error: '#REF!' }
        /*
         * 行列参数里的错误必须往上传，不能 Number(undefined)||1 兜成第 1 行。
         * =INDEX(区域, MATCH(找不到)) 曾因此在假对象里「成功」返回第一行 ——
         * 模型看到的是「值不对」而不是 #N/A，于是去找别的错。
         */
        const rowRes = evalFormula('=' + parts[1], sheet, depth + 1)
        if (rowRes.error) return { error: rowRes.error }
        const rowOff = Number(rowRes.value) || 1
        let colOff = 1
        if (parts.length > 2) {
            const colRes = evalFormula('=' + parts[2], sheet, depth + 1)
            if (colRes.error) return { error: colRes.error }
            colOff = Number(colRes.value) || 1
        }
        const row = box.r1 + rowOff - 1
        const col = box.c1 + colOff - 1
        if (row > box.r2 || col > box.c2) return { error: '#REF!' }
        const out = cellVal(box.sheet, row, col)
        if (typeof out === 'string' && out.startsWith('#')) return { error: out }
        return { value: out === null ? 0 : out }
    }

    /*
     * 不认识的函数一律 #NAME?。
     *
     * 以前这类表达式会掉进算术分支，算出 false 或空对象 —— 模型看到的是
     * 「值不对」，于是不停换写法。真实 WPS 给的是 #NAME?，它会立刻明白
     * 「这个环境不认识该函数」，并换一条不依赖它的路。
     * 静默错的答案比明确的报错危险得多。
     */
    if (/^[A-Z][A-Z0-9.]*\([\s\S]*\)$/i.test(src)) return { error: '#NAME?' }

    // 比较式：左边 > 右边
    const cmp = /^(.+?)(>=|<=|<>|>|<|=)(.+)$/.exec(src)
    if (cmp && !/[<>]=?[^=]/.test(cmp[1])) {
        const left = evalArith(cmp[1].trim())
        const right = evalArith(cmp[3].trim())
        if (left.error) return { error: left.error }
        if (right.error) return { error: right.error }
        const a = left.value
        const b = right.value
        switch (cmp[2]) {
            case '>': return { value: a > b }
            case '<': return { value: a < b }
            case '>=': return { value: a >= b }
            case '<=': return { value: a <= b }
            case '<>': return { value: a !== b }
            default: return { value: a === b }
        }
    }

    function evalArith(expr) {
        /*
         * 字符串连接 &。
         *
         * 模型写 VLOOKUP 时习惯用 `$A2&""` 把数值型学号转成文本再匹配
         * （学号存成文本、查找值是数字时口径不一致）。以前 `&` 不被认识，
         * 整个参数解成空对象，VLOOKUP 必然 #N/A，模型就只能放弃公式改静态写值。
         */
        if (expr.includes('&')) {
            const segs = expr.split('&')
            let out = ''
            for (const seg of segs) {
                const t = seg.trim()
                if (!t) continue
                const part = evalArith(t)
                if (part.error) return { error: part.error }
                out += part.value === null || part.value === undefined ? '' : String(part.value)
            }
            return { value: out }
        }
        // 单个引用
        if (/^\$?[A-Z]+\$?\d+$/.test(expr) || /!/.test(expr)) return refValue(expr.replace(/\$/g, ''))
        // 纯数字/字符串字面量
        if (/^-?\d+(\.\d+)?$/.test(expr)) return { value: Number(expr) }
        if (/^".*"$/.test(expr)) return { value: expr.slice(1, -1) }
        if (expr === 'TRUE') return { value: true }
        if (expr === 'FALSE') return { value: false }

        // 四则：把引用替换成数字后再算
        let py = expr
        const tokens = expr.match(/\$?[A-Z]+\$?\d+/g) || []
        for (const t of tokens) {
            const r = refValue(t.replace(/\$/g, ''))
            if (r.error) return { error: r.error }
            const n = Number(r.value)
            if (!Number.isFinite(n)) return { error: '#VALUE!' }
            py = py.split(t).join(`(${n})`)
        }
        if (!/^[\d\s+\-*/().]+$/.test(py)) return {}
        try {
            // 除零检查：分母为 0 直接给 #DIV/0!
            const parts = py.split('/')
            for (let i = 1; i < parts.length; i++) {
                const seg = parts[i].trim()
                if (/^\(?0\)?$/.test(seg) || seg === '0') return { error: '#DIV/0!' }
            }
            // eslint-disable-next-line no-new-func
            const v = Function(`"use strict";return (${py})`)()
            if (!Number.isFinite(v)) return { error: '#DIV/0!' }
            return { value: v }
        } catch {
            return { error: '#VALUE!' }
        }
    }

    return evalArith(src)
}

/** 列号转列名（1 -> A）。 */
function colToName(n) {
    let v = Number(n)
    let s = ''
    while (v > 0) {
        const m = (v - 1) % 26
        s = String.fromCharCode(65 + m) + s
        v = Math.floor((v - 1) / 26)
    }
    return s || 'A'
}

/** 构造行对象：`ws.Rows(2).Hidden = true` / `ws.Rows("2:5").Hidden`。 */
function makeRowRange(ws, spec) {
    let r1
    let r2
    if (typeof spec === 'number') {
        r1 = r2 = spec
    } else {
        const m = /^\$?(\d+)(?::\$?(\d+))?$/.exec(String(spec ?? '').replace(/\s/g, ''))
        if (!m) throw new Error(`无法解析行号：${spec}`)
        r1 = Number(m[1])
        r2 = Number(m[2] || m[1])
    }
    return {
        get Row() { return r1 },
        get Count() { return r2 - r1 + 1 },
        get Rows() { return { Count: r2 - r1 + 1 } },
        get Hidden() {
            for (let r = r1; r <= r2; r++) if (!ws._hiddenRows.has(r)) return false
            return true
        },
        set Hidden(v) {
            for (let r = r1; r <= r2; r++) {
                if (v) ws._hiddenRows.add(r)
                else ws._hiddenRows.delete(r)
            }
        }
    }
}

/** 构造 AutoFilter 视图：Mode / FilterMode / Filters（与真实对象同名同义）。 */
function makeAutoFilter(ws) {
    const info = ws._filterInfo || {}
    const filters = Array.isArray(info.filters) ? info.filters : []
    return {
        get Mode() { return 1 },
        get FilterMode() { return filters.some((f) => f && f.On) },
        get Range() { return new FakeRange(ws, info.addr || 'A1') },
        Filters: {
            get Count() { return filters.length },
            Item(i) { return filters[i - 1] || { On: false } }
        }
    }
}

/** 构造一个最小可用的假工作表。 */
function makeSheet(name, registry, state) {
    const ws = {
        Name: name,
        cells: new Map(),
        _merged: [],
        _cellCache: new Map(),
        _styleCache: {},
        _fmtStates: new Map(),
        /** 隐藏行（筛选或手动隐藏都落在这里）。 */
        _hiddenRows: new Set(),
        /** 单元格数字格式：`@` = 文本。 */
        _numFmt: new Map(),
        /** 当前筛选：{ addr, filters:[{On,Criteria1,Operator}] } */
        _filterInfo: null,
        Range(addr) { return new FakeRange(ws, addr) },

        /** 行集合：`ws.Rows(2)`、`ws.Rows("2:5")`。 */
        Rows(spec) { return makeRowRange(ws, spec) },

        get AutoFilterMode() { return !!ws._filterInfo },
        set AutoFilterMode(v) {
            if (!v) {
                ws._filterInfo = null
                // 取消筛选会恢复所有行（Excel / WPS 一致）
                ws._hiddenRows.clear()
            }
        },

        get AutoFilter() { return ws._filterInfo ? makeAutoFilter(ws) : undefined },

        /** 稳定引用的单元格。 */
        _cell(row, col) {
            const k = `${row},${col}`
            if (!ws._cellCache.has(k)) ws._cellCache.set(k, new FakeCell(ws, row, col))
            return ws._cellCache.get(k)
        },

        /** 已用区域（真实 WPS 的 UsedRange 运行时是 Range）。 */
        get UsedRange() {
            const keys = [...ws.cells.keys()]
            if (!keys.length) return new FakeRange(ws, 'A1')
            let r1 = Infinity; let r2 = 0; let c1 = Infinity; let c2 = 0
            for (const k of keys) {
                const [r, c] = k.split(',').map(Number)
                if (r < r1) r1 = r
                if (r > r2) r2 = r
                if (c < c1) c1 = c
                if (c > c2) c2 = c
            }
            return new FakeRange(ws, `${colToName(c1)}${r1}:${colToName(c2)}${r2}`)
        },

        /** 激活工作表：真实 WPS 里这会改变工作簿的 ActiveSheet。 */
        Activate() {
            ws._active = true
            if (state) state.active = ws
        },

        /** 删除工作表（对齐 EtWorksheet.Delete 语义）。 */
        Delete() {
            if (!registry) return
            const i = registry.indexOf(ws)
            if (i >= 0) registry.splice(i, 1)
        },

        /** 区域级格式状态（边框/条件格式），按地址共享，第二次取 Range 仍可见。 */
        _formatState(addr, kind, create) {
            const key = `${kind}:${addr}`
            if (!ws._fmtStates.has(key)) ws._fmtStates.set(key, create())
            return ws._fmtStates.get(key)
        },

        /** 稳定引用的样式对象（Font / Interior）。 */
        _style(kind) {
            if (!ws._styleCache[kind]) {
                ws._styleCache[kind] = kind === 'font'
                    ? { Bold: false, Italic: false, Size: 11, Name: '', Color: 0 }
                    : { Color: 0 }
            }
            return ws._styleCache[kind]
        }
    }
    return ws
}

export { FakeRange, FakeCell, colToNum, colToName, makeSheet }

/**
 * 构造一套完整的假运行环境。
 *
 * @param {object} [opt]
 * @param {string[]} [opt.sheetNames] 初始工作表，第一个为活动表
 * @param {string} [opt.docName] 文档名
 * @param {Array<{name:string, sheetNames:string[], evaluate?:boolean}>} [opt.workbooks]
 *        多工作簿模式：第一个为活动簿。给了这个就忽略 sheetNames/docName。
 * @returns {{window:object, app:object, wb:object, sheets:object, registry:Array,
 *            sheet:Function, first:object, books:Array, useBook:Function}}
 */
export function makeWpsApp(opt = {}) {
    /*
     * 多工作簿。
     *
     * 以前假环境只有一本工作簿 —— 于是「跨簿读写」整条路径从来没被验证过，
     * 而真实 WPS 里同时开着好几个表是常态。
     * 每个簿有自己的工作表集合、活动表和选区，互不干扰。
     */
    const specs = Array.isArray(opt.workbooks) && opt.workbooks.length
        ? opt.workbooks.map((b) => ({
            name: b.name || b.docName || '测试.xlsx',
            sheetNames: Array.isArray(b.sheetNames) && b.sheetNames.length ? b.sheetNames.slice() : ['Sheet1'],
            evaluate: !!b.evaluate
        }))
        : [{
            name: opt.docName || '测试.xlsx',
            sheetNames: Array.isArray(opt.sheetNames) && opt.sheetNames.length ? opt.sheetNames.slice() : ['Sheet1'],
            evaluate: !!opt.evaluate
        }]

    const bookList = []
    let activeBook = null

    const makeBook = (spec) => {
        const all = []
        // 活动表与选区都是「每个簿一份」：真实 WPS 里切换工作簿，选区也跟着走
        const state = { active: null, selAddr: 'A1' }
        for (const n of spec.sheetNames) all.push(makeSheet(n, all, state))
        // 公式求值默认关闭：既有用例依赖「公式写完读回是空」，
        // 打开会改变它们的前提。新用例显式传 evaluate:true 打开。
        if (spec.evaluate) {
            for (const s of all) {
                s._evaluate = true
                s._registry = all
            }
        }
        state.active = all[0]

        const sheets = {
            get Count() { return all.length },
            Item: (k) => (typeof k === 'number' ? all[k - 1] : all.find((x) => x.Name === k)),
            /** 新增工作表：名字按真实 WPS 的习惯递增，避免重名；并置为新活动表。 */
            Add(Before, After, Count) {
                const n = Count || 1
                let created = null
                for (let i = 0; i < n; i++) {
                    let idx = all.length + 1
                    while (all.some((x) => x.Name === `Sheet${idx}`)) idx++
                    created = makeSheet(`Sheet${idx}`, all, state)
                    all.push(created)
                }
                state.active = created
                return created
            }
        }

        const wb = {
            Name: spec.name,
            FullName: `C:/tmp/${spec.name}`,
            Path: 'C:/tmp',
            Saved: true,
            Sheets: sheets,
            get ActiveSheet() { return state.active },
            /** 切换活动簿：真实 WPS 里点一下标签页就是这个效果 */
            Activate() {
                activeBook = entry
                return true
            }
        }
        const entry = { wb, all, state, sheets, name: spec.name }
        return entry
    }

    for (const spec of specs) bookList.push(makeBook(spec))
    activeBook = bookList[0]

    const wb = activeBook.wb
    const all = activeBook.all
    const state = activeBook.state
    const sheets = activeBook.sheets

    /*
     * 每次调用都造一个**新的**包装对象，不是返回内部引用。
     * 真实 WPS 的 Item(i) 就是这个脾气（=== 恒 false），
     * 照抄它才能暴露「用 === 判断是不是当前簿」的 bug。
     */
    const wrapBook = (b) => ({
        get Name() { return b.Name },
        get FullName() { return b.FullName },
        get Path() { return b.Path },
        get Saved() { return b.Saved },
        set Saved(v) { b.Saved = v },
        get Sheets() { return b.Sheets },
        get ActiveSheet() { return b.ActiveSheet },
        Activate() { return b.Activate() }
    })

    const app = {
        DisplayAlerts: true,
        /*
         * 真实 WPS 里 `Workbooks.Item(i)` 和 `ActiveWorkbook` 每次都返回**新的包装对象**：
         * `Item(1) === Item(1)` 为 false。假对象也必须照抄这个脾气，
         * 否则用 `===` 判断「是不是当前簿」的代码在测试里永远通过、到真机全错。
         */
        get Workbooks() {
            return {
                get Count() { return bookList.length },
                Item: (k) => {
                    const entry = typeof k === 'number'
                        ? bookList[k - 1]
                        : bookList.find((b) => b.name === k)
                    return entry ? wrapBook(entry.wb) : undefined
                }
            }
        },
        /** 同上：每次给一个新的包装对象，不是内部那个引用 */
        get ActiveWorkbook() { return wrapBook(activeBook.wb) },
        get ActiveSheet() { return activeBook.state.active },
        get Selection() {
            // 多区域（如 A1:B2,D1:E2）真实 Address() 带逗号；这里只按首区域取尺寸，
            // 够用来验证「多区域不预读值」的分支。
            const bk = activeBook
            const raw = String(bk.state.selAddr || 'A1').toUpperCase()
            const first = raw.split(',')[0]
            const r = new FakeRange(bk.state.active, first)
            return {
                Address: () => raw.split(',').map((a) => {
                    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(a)
                    return m ? `$${m[1]}$${m[2]}${m[3] ? `:$${m[3]}$${m[4]}` : ''}` : a
                }).join(','),
                Row: r.row1,
                Column: r.col1,
                Rows: { Count: r.row2 - r.row1 + 1 },
                Columns: { Count: r.col2 - r.col1 + 1 },
                get Value2() { return new FakeRange(bk.state.active, first).Value2 }
            }
        },
        ActiveWindow: { SplitRow: 0, SplitColumn: 0, FreezePanes: false },
        Calculate() { this._calc = true },
        CalculateFull() { this._calc = 'full' },
        Evaluate(expr) { return { expr } },
        PluginStorage: {
            _d: {},
            getItem(k) { return this._d[k] },
            setItem(k, v) { this._d[k] = v }
        },
        CreateTaskPane() { return { ID: 'tp1' } },
        GetTaskPane() { return { ID: 'tp1', Visible: true } }
    }

    return {
        window: { Application: app },
        app,
        wb,
        sheets,
        registry: all,
        state,
        /** 按名字取表（找不到返回 undefined，与真实语义一致）。 */
        sheet: (name) => all.find((x) => x.Name === name),
        /** 设置「用户选中的区域」，默认 A1；支持 A1:C3 与 A1:B2,D1:E2。 */
        setSelection: (addr = 'A1') => {
            state.selAddr = String(addr).replace(/\$/g, '').toUpperCase() || 'A1'
            return state.selAddr
        },
        first: all[0],
        /** 多簿测试用：全簿清单、按名字/序号取簿、切换活动簿 */
        books: bookList,
        book: (k) => (typeof k === 'number' ? bookList[k - 1] : bookList.find((b) => b.name === k)),
        useBook: (k) => {
            const b = typeof k === 'number' ? bookList[k - 1] : bookList.find((x) => x.name === k)
            if (!b) throw new Error(`没有这个工作簿：${k}`)
            b.wb.Activate()
            return b
        }
    }
}
