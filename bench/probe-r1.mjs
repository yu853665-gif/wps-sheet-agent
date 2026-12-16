/**
 * probe-r1.mjs —— 真实用户视角实测：多工作簿下的「目标定位与歧义」
 *
 * 只做证据采集：全部以 run.__run('工具名', 参数) 调用，
 * 每条断言都回 api.read(...) 看真实落点，不只看返回值。
 *
 * 运行：node bench/probe-r1.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'

const store = new Map()
const wps = makeWpsApp({
    workbooks: [
        { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
        { name: '学院A.xlsx', sheetNames: ['行管', '环工', '汇总'], evaluate: true },
        { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
    ]
})
globalThis.window = wps.window
globalThis.window.localStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => store.set(k, String(v))
}

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

const clip = (v, n = 700) => {
    const s = typeof v === 'string' ? v : JSON.stringify(v)
    return s.length > n ? `${s.slice(0, n)}…(截断)` : s
}
const log = (label, v) => console.log(`\n--- ${label}\n${clip(v)}`)
const rb = (addr) => {
    try { return api.read(addr).values } catch (e) { return `读回失败：${e.message}` }
}

const steps = []
const step = async (name, fn) => {
    try {
        const r = await fn()
        steps.push({ name, ok: true })
        log(`OK  ${name}`, r)
        return r
    } catch (e) {
        steps.push({ name, ok: false, err: String(e.message || e) })
        log(`ERR ${name}`, String(e.message || e))
        return null
    }
}

/* ================= 种子：三本簿的同名表放不同内容，方便看落点 ================= */
api.write('[总表.xlsx]汇总!A1:B2', [['总表汇总A1', '总表汇总B1'], ['总表汇总A2', '总表汇总B2']])
api.write('[学院A.xlsx]汇总!A1:B2', [['学院A汇总A1', '学院A汇总B1'], ['学院A汇总A2', '学院A汇总B2']])
api.write('[学院A.xlsx]行管!A1:D3', [['序号', '姓名', '状态', '人数'], [1, 'a', '在', 3], [2, 'b', '走', 5]])
api.write('[学院B.xlsx]思政!A1:D3', [['序号', '姓名', '状态', '人数'], [1, 'd', '在', 2], [2, 'e', '在', 4]])
api.write('[总表.xlsx]说明!A1', [['说明表']])

console.log('三簿种子完成；活动簿 = 总表.xlsx，活动表 = 汇总')

/* ================= 场景 1：同名表裸表名 ================= */
const w1 = await step('1 裸表名 write 汇总!A1（总表/学院A 都有汇总）', () => run.__run('write_range', {
    address: '汇总!A1', value: [['裸表名写入']]
}))
log('1 回读：总表.汇总!A1 / 学院A.汇总!A1', {
    总表: rb('[总表.xlsx]汇总!A1')[0][0],
    学院A: rb('[学院A.xlsx]汇总!A1')[0][0],
    返回里的book字段: w1?.book,
    ambiguousSheet: w1?.ambiguousSheet
})

const r1 = await step('2 裸表名 read 汇总!A1', () => run.__run('read_range', { address: '汇总!A1:B1' }))
log('2 读到的是哪本的内容', { 值: r1?.values, book: r1?.book, ambiguousSheet: r1?.ambiguousSheet })

/* ================= 场景 2：book 参数写法大全 ================= */
const variants = [
    '学院A',
    '学院A.xlsx',
    'C:/tmp/学院A.xlsx',
    'c:/TMP/学院A.XLSX',
    ' 学院A ',
    'C:\\tmp\\学院A.xlsx',
    'D:/数据/学院A.xlsx',
    '学院甲'
]
for (const [i, bk] of variants.entries()) {
    const r = await step(`3.${i + 1} book=${JSON.stringify(bk)} 读 A1:D1`, () => run.__run('read_range', {
        address: 'A1:D1', book: bk
    }))
    log(`3.${i + 1} 结果`, r ? { book: r.book, sheet: r.sheet, 首行: r.values?.[0] } : '见上条 ERR')
}

/* ================= 场景 3：只给 book 不给 address ================= */
await step('4.1 read_range({book:"学院A"}) 无 address', () => run.__run('read_range', { book: '学院A' }))
await step('4.2 read_range({}) 无任何参数（单簿直觉）', () => run.__run('read_range', {}))
const s4 = await step('4.3 read_range({address:"B1", book:"学院A"}) 没写表名', () => run.__run('read_range', {
    address: 'B1', book: '学院A'
}))
log('4.3 落在哪张表', { sheet: s4?.sheet, book: s4?.book, value: s4?.values?.[0]?.[0], 学院A汇总B1: rb('[学院A.xlsx]汇总!B1')[0][0] })

/* ================= 场景 4：跨簿读只存在于别的簿的表 ================= */
await step('5.1 读 思政!A1:C2（思政只在学院B）', () => run.__run('read_range', { address: '思政!A1:C2' }))
await step('5.2 读 思政!A1:C2 + book:"总表"', () => run.__run('read_range', { address: '思政!A1:C2', book: '总表' }))

/* ================= 场景 5：address 簿前缀 与 book 参数冲突 ================= */
const c1 = await step('6.1 write address=[学院A.xlsx]汇总!A2 book=总表（冲突）', () => run.__run('write_range', {
    address: '[学院A.xlsx]汇总!A2', book: '总表', value: [['冲突：book说是总表']]
}))
log('6.1 落点回读', {
    总表A2: rb('[总表.xlsx]汇总!A2')[0][0],
    学院AA2: rb('[学院A.xlsx]汇总!A2')[0][0],
    返回book: c1?.book, 返回sheet: c1?.sheet
})

const c2 = await step('6.2 write address=[学院B.xlsx]思政!E1 book=学院A（冲突）', () => run.__run('write_range', {
    address: '[学院B.xlsx]思政!E1', book: '学院A', value: [['冲突2']]
}))
log('6.2 落点回读', {
    学院B_E1: rb('[学院B.xlsx]思政!E1')[0][0],
    学院A_行管_E1: rb('[学院A.xlsx]行管!E1')[0][0],
    返回book: c2?.book
})

const c3 = await step('6.3 read address=[学院B.xlsx]思政!A1 book=总表（冲突）', () => run.__run('read_range', {
    address: '[学院B.xlsx]思政!A1:D1', book: '总表'
}))
log('6.3 读到哪本', { book: c3?.book, sheet: c3?.sheet, 首行: c3?.values?.[0] })

/* ================= 场景 6：跨簿写大字块，返回里还有没有 book ================= */
const b6 = await step('7 跨簿写 6 格（[学院A.xlsx]汇总!D1:F2）', () => run.__run('write_range', {
    address: '[学院A.xlsx]汇总!D1:F2',
    value: [['d1', 'e1', 'f1'], ['d2', 'e2', 'f2']]
}))
log('7 返回字段', { book: b6?.book, notActiveBook: b6?.notActiveBook, bookWarning: b6?.bookWarning })
const b6b = await step('7b 跨簿写 4 格（[学院A.xlsx]汇总!D4:E5）对比', () => run.__run('write_range', {
    address: '[学院A.xlsx]汇总!D4:E5', value: [['d4', 'e4'], ['d5', 'e5']]
}))
log('7b 返回字段', { book: b6b?.book, notActiveBook: b6b?.notActiveBook })

/* ================= 场景 7：连续跨簿写，状态残留 ================= */
await step('8.1 先写 学院A.行管!H1', () => run.__run('write_range', {
    address: 'H1', book: '学院A', value: [['第一次跨簿']]
}))
await step('8.2 紧接着裸表名写 汇总!C1', () => run.__run('write_range', {
    address: '汇总!C1', value: [['第二次未指定簿']]
}))
log('8 回读两次落点', {
    学院A_行管_H1: rb('[学院A.xlsx]行管!H1')[0][0],
    总表_汇总_C1: rb('[总表.xlsx]汇总!C1')[0][0],
    学院A_汇总_C1: rb('[学院A.xlsx]汇总!C1')[0][0]
})

/* ================= 场景 8：跨簿复制 / 导出 的落点与 to 可核对性 ================= */
const cp1 = await step('9.1 copy_range to 裸表名 汇总!A5', () => run.__run('copy_range', {
    from: '[学院A.xlsx]行管!A1:D2', to: '汇总!A5', onlyValues: true
}))
log('9.1 返回 to + 两本簿落点', {
    to: cp1?.to, targetBook: cp1?.targetBook,
    总表A5: rb('[总表.xlsx]汇总!A5'),
    学院AA5: rb('[学院A.xlsx]汇总!A5')
})

const cp2 = await step('9.2 copy_range to [学院A.xlsx]汇总!A8', () => run.__run('copy_range', {
    from: '[学院B.xlsx]思政!A1:D2', to: '[学院A.xlsx]汇总!A8', onlyValues: true
}))
log('9.2 返回 to + 落点', { to: cp2?.to, targetBook: cp2?.targetBook, 学院AA8: rb('[学院A.xlsx]汇总!A8') })

const cp3 = await step('9.3 copy_range 学院A.汇总 → to 裸表名 汇总!A12（同名表跨簿）', () => run.__run('copy_range', {
    from: '[学院A.xlsx]汇总!A1:B2', to: '汇总!A12', onlyValues: true
}))
log('9.3 是否落到总表.汇总', {
    to: cp3?.to, targetBook: cp3?.targetBook,
    总表A12: rb('[总表.xlsx]汇总!A12'),
    学院AA12: rb('[学院A.xlsx]汇总!A12')
})

const flt = await step('10 filter_to_sheet source=学院A.行管 target=裸名 汇总', () => run.__run('filter_to_sheet', {
    source: '[学院A.xlsx]行管!A1:D3', filter: 'C2="在"', target: '汇总'
}))
log('10 返回 + 落点', {
    target: flt?.target, source: flt?.source,
    总表A1: rb('[总表.xlsx]汇总!A1'),
    学院AA1: rb('[学院A.xlsx]汇总!A1'),
    targetBackup: flt?.targetBackup?.sheet
})

/* ================= 场景 9：manage_sheet 跨簿 ================= */
const ls = await step('11.1 manage_sheet list book=学院A', () => run.__run('manage_sheet', {
    action: 'list', book: '学院A'
}))
log('11.1 返回', { book: ls?.book, sheets: ls?.sheets, activeSheet: ls?.activeSheet })

const add = await step('11.2 manage_sheet add name=思政分析 book=学院B', () => run.__run('manage_sheet', {
    action: 'add', name: '思政分析', book: '学院B'
}))
const inBook = (bk, sn) => { try { return !!wps.book(bk).wb.Sheets.Item(sn) } catch { return false } }
log('11.2 返回 + 两本簿是否被误建', {
    book: add?.book, name: add?.name,
    学院B有思政分析: inBook('学院B.xlsx', '思政分析'),
    总表有思政分析: inBook('总表.xlsx', '思政分析'),
    学院A有思政分析: inBook('学院A.xlsx', '思政分析')
})

/* ================= 场景 10：list_blocks / spec 的 book 写法一致性 ================= */
await step('12.1 写块（学院A.行管 K1:K2）', () => run.__run('write_range', {
    address: 'K1:K2', book: '学院A', value: [['块1'], ['块2']]
}))
const lb1 = await step('12.2 list_blocks book="学院A.xlsx"', () => run.__run('list_blocks', { book: '学院A.xlsx' }))
const lb2 = await step('12.3 list_blocks book="学院A"（不带扩展名）', () => run.__run('list_blocks', { book: '学院A' }))
log('12 两种写法的块数', {
    '学院A.xlsx': lb1?.blocks?.length, '学院A': lb2?.blocks?.length,
    学院A的返回: clip(lb2, 300)
})

await step('13.1 spec define 总表.口径X v1', () => run.__run('spec', {
    action: 'define', name: '口径X', spec: { groupBy: '状态', columns: ['状态'] }
}))
await step('13.2 spec define 学院A.口径X（另一本簿，列不同）', () => run.__run('spec', {
    action: 'define', name: '[学院A.xlsx]口径X',
    spec: { groupBy: '状态', aggs: [{ column: '人数', fn: 'sum', as: '合计' }], columns: ['状态', '合计'] }
}))
const g1 = await step('13.3 spec get name=口径X book=学院A（book 是否被采纳）', () => run.__run('spec', {
    action: 'get', name: '口径X', book: '学院A'
}))
log('13.3 返回（columns 若是 ["状态"] 说明拿到的是总表的）', {
    book: g1?.book, specFrom: g1?.specFrom, columns: g1?.columns, otherCopies: g1?.otherCopies
})
const g2 = await step('13.4 spec get name=[学院A.xlsx]口径X（显式写法对照）', () => run.__run('spec', {
    action: 'get', name: '[学院A.xlsx]口径X'
}))
log('13.4 返回', { book: g2?.book, specFrom: g2?.specFrom, columns: g2?.columns })

/* ================= 场景 11：写公式引用别的簿（已开 / 未开） ================= */
const f1 = await step('14.1 写公式引用已开的 学院A', () => run.__run('write_range', {
    address: '[总表.xlsx]说明!B1', value: [['=SUM([学院A.xlsx]行管!D2:D3)']]
}))
log('14.1 externalRefs', f1?.externalRefs)
const f2 = await step('14.2 写公式引用未开的 没开.xlsx', () => run.__run('write_range', {
    address: '[总表.xlsx]说明!B2', value: [['=SUM([没开.xlsx]Sheet1!A1)']]
}))
log('14.2 externalRefs', f2?.externalRefs)

/* ================= 场景 12：广播 + book / 裸表名歧义 ================= */
const bc1 = await step('15.1 write sheets=["汇总"] 无 book（两本都有汇总）', () => run.__run('write_range', {
    address: 'G1', sheets: ['汇总'], value: [['广播裸名']]
}))
log('15.1 顶层歧义 + 各表落点', {
    ambiguousSheets: bc1?.ambiguousSheets,
    perSheetBook: bc1?.perSheet?.map((x) => x.book),
    总表G1: rb('[总表.xlsx]汇总!G1')[0]?.[0],
    学院AG1: rb('[学院A.xlsx]汇总!G1')[0]?.[0]
})
const bc2 = await step('15.2 write sheets=["汇总"] book=学院A', () => run.__run('write_range', {
    address: 'I1', sheets: ['汇总'], book: '学院A', value: [['广播指名']]
}))
log('15.2 落点', { perSheet: bc2?.perSheet, 学院AI1: rb('[学院A.xlsx]汇总!I1')[0]?.[0], 总表I1: rb('[总表.xlsx]汇总!I1')[0]?.[0] })

const bc3 = await step('15.3 write sheets=["[学院B.xlsx]思政"] book=学院A（冲突）', () => run.__run('write_range', {
    address: 'J1', sheets: ['[学院B.xlsx]思政'], book: '学院A', value: [['sheets前缀赢?']]
}))
log('15.3 落点 + returns', {
    perSheet: bc3?.perSheet,
    学院B_J1: rb('[学院B.xlsx]思政!J1')[0]?.[0],
    学院A_行管_J1: rb('[学院A.xlsx]行管!J1')[0]?.[0]
})

console.log('\n=== 汇总 ===')
console.log(JSON.stringify(steps, null, 2))
