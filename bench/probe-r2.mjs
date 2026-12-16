/**
 * probe-r2.mjs —— 真实用户视角实测：口径（spec）跨工作簿会不会让人算错还不自知
 *
 * 规则：只以 run.__run('工具名', 参数) 调用；每条结论都用 api.read / api.getSpec 回读。
 * 源码快照：src/core/sheet.js md5 b319acc07880bca78c0551e026040cff（2026-12-09 15:21）
 * 运行：node bench/probe-r2.mjs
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

const clip = (v, n = 1000) => {
    const s = typeof v === 'string' ? v : JSON.stringify(v)
    return s && s.length > n ? `${s.slice(0, n)}…(截断)` : s
}
const log = (label, v) => console.log(`\n--- ${label}\n${clip(v)}`)
const rb = (addr, opt) => {
    try { const r = api.read(addr, opt); return r && r.values } catch (e) { return `读回失败：${e.message}` }
}
const rbF = (addr) => rb(addr, { formula: true })

let n = 0
const steps = []
const step = async (name, fn) => {
    n++
    try {
        const r = await fn()
        steps.push({ i: n, name, ok: true })
        log(`${n} OK  ${name}`, r)
        return r
    } catch (e) {
        steps.push({ i: n, name, ok: false, code: e && e.code, err: String(e && e.message || e) })
        log(`${n} ERR ${name} [${e && e.code || ''}]`, String(e && e.message || e))
        return null
    }
}
/* 每组行数：口径里必须写成显式 count 聚合，否则 columns 校验不过 —— 本身是一处坑 */
const CNT = (col, as = '行数') => [{ column: col, fn: 'count', as }]

/* ================= 种子 ================= */
api.write('[总表.xlsx]汇总!A1:B2', [['总表汇总A1', '占位'], ['总表汇总A2', '占位']])
api.write('[总表.xlsx]说明!A1', [['说明表']])
api.write('[学院A.xlsx]汇总!A1:B2', [['学院A汇总A1', '占位'], ['学院A汇总A2', '占位']])
api.write('[学院A.xlsx]行管!A1:D3', [['序号', '姓名', '状态', '人数'], [1, '张三', '在', 3], [2, '李四', '走', 5]])
api.write('[学院A.xlsx]环工!A1:D3', [['序号', '姓名', '状态', '人数'], [1, '王五', '在', 2], [2, '赵六', '在', 4]])
api.write('[学院B.xlsx]思政!A1:D3', [['序号', '姓名', '状态', '人数'], [1, '钱七', '在', 2], [2, '孙八', '在', 4]])
console.log('种子完成；活动簿=总表.xlsx 活动表=汇总')

/* ===== 场景 1：总表定义口径 → 学院A 两张表套用 ===== */
await step('1.1 总表 define 去向结构 v1（block 带 {sheet}，out:J1）', () => run.__run('spec', {
    action: 'define', name: '去向结构',
    spec: {
        groupBy: '状态',
        aggs: [{ column: '人数', fn: 'sum', as: '合计' }],
        columns: ['状态', '合计'],
        out: 'J1', unit: '人', note: '按状态汇总人数',
        block: [
            ['状态', '合计', '备注'],
            ['在', '=SUM({sheet}!D2:D3)', '本表'],
            ['走', '=SUM({sheet}!D2:D3)', '本表'],
            ['合计', '=SUM(B3:B4)', '']
        ]
    }
}))
const a1 = await step('1.2 analyze_sheet 学院A 行管+环工（spec，无 out）', () => run.__run('analyze_sheet', {
    sheets: ['行管', '环工'], spec: '去向结构', book: '学院A'
}))
log('1.2 回读：学院A.行管!J1 / 学院A.环工!J1 / 总表.汇总!J1', {
    行管J: rb('[学院A.xlsx]行管!J1:L4'),
    环工J: rb('[学院A.xlsx]环工!J1:L4'),
    总表汇总J: rb('[总表.xlsx]汇总!J1:L4'),
    results: a1?.results?.map((x) => ({ book: x.book, sheet: x.sheet, out: x.out }))
})

/* ===== 场景 2：out 的簿归属 ===== */
await step('2.1 总表 define 汇总口径（out:"汇总!A1"，不带簿）', () => run.__run('spec', {
    action: 'define', name: '汇总口径',
    spec: { groupBy: '状态', aggs: [{ column: '人数', fn: 'sum', as: '合计' }], columns: ['状态', '合计'], out: '汇总!A1' }
}))
const s2 = await step('2.2 analyze_sheet 学院A.行管（spec 自带 out:"汇总!A1"）', () => run.__run('analyze_sheet', {
    sheets: ['行管'], spec: '汇总口径', book: '学院A'
}))
log('2.2 返回 out / 回读 总表.汇总 与 学院A.汇总', {
    返回out: s2?.out, 返回spec: s2?.spec, overwritten: s2?.overwritten,
    总表汇总A1: rb('[总表.xlsx]汇总!A1:C4'),
    学院A汇总A1: rb('[学院A.xlsx]汇总!A1:C4')
})
const s2b = await step('2.3 同上但 out:"[学院A.xlsx]汇总!F1"', () => run.__run('analyze_sheet', {
    sheets: ['环工'], spec: '汇总口径', book: '学院A', out: '[学院A.xlsx]汇总!F1'
}))
log('2.3 回读两本簿 F1', {
    返回out: s2b?.out,
    学院A汇总F1: rb('[学院A.xlsx]汇总!F1:H4'),
    总表汇总F1: rb('[总表.xlsx]汇总!F1:H4')
})
const s2c = await step('2.4 混合两簿 sheets:[A.行管,B.思政] spec 自带 out:"汇总!A1" 不给 book', () => run.__run('analyze_sheet', {
    sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], spec: '汇总口径'
}))
log('2.4 汇总落到哪本簿 + 返回能否核对', {
    返回out: s2c?.out, results: s2c?.results?.map((x) => ({ book: x.book, sheet: x.sheet })),
    总表汇总A1: rb('[总表.xlsx]汇总!A1:C5'),
    学院A汇总A1: rb('[学院A.xlsx]汇总!A1:C5')
})

/* ===== 场景 5（先做，避免后面改版本破坏 block）：write_range({spec}) 的 {sheet} ===== */
const w3a = await step('3.1 write_range 单表 spec（address:"N1", book:"学院A"）', () => run.__run('write_range', {
    address: 'N1', spec: '去向结构', book: '学院A'
}))
log('3.1 返回告警 + 学院A.行管!N1 公式回读', {
    specApplied: w3a?.specApplied, book: w3a?.book, warning: w3a?.warning, formulaErrors: w3a?.formulaErrors,
    公式: rbF('[学院A.xlsx]行管!N1:P4')
})
const w3b = await step('3.2 write_range 同簿广播 sheets:[行管,环工] P1', () => run.__run('write_range', {
    sheets: ['行管', '环工'], address: 'P1', spec: '去向结构', book: '学院A'
}))
log('3.2 两表公式回读', {
    行管P: rbF('[学院A.xlsx]行管!P1:R4'),
    环工P: rbF('[学院A.xlsx]环工!P1:R4')
})
const w3c = await step('3.3 write_range 混合多簿 sheets:[行管,[学院B.xlsx]思政] R1', () => run.__run('write_range', {
    sheets: ['行管', '[学院B.xlsx]思政'], address: 'R1', spec: '去向结构', book: '学院A'
}))
log('3.3 跨簿公式回读（[簿]表 还是裸表名）', {
    学院A行管R: rbF('[学院A.xlsx]行管!R1:T4'),
    学院B思政R: rbF('[学院B.xlsx]思政!R1:T4'),
    perSheet: w3c?.perSheet?.map((x) => ({ book: x.book, sheet: x.sheet, ext: x.externalRefs }))
})
await step('3.4 write_range 同时给 spec + value（应报错）', () => run.__run('write_range', {
    address: 'Z1', spec: '去向结构', value: [['手写']], book: '学院A'
}))
const w3d = await step('3.5 write_range 单表 spec 写到列表头完全不同的「说明」表', () => run.__run('write_range', {
    address: '[总表.xlsx]说明!A1', spec: '去向结构'
}))
log('3.5 是否核对「实际表头 == 口径输出列」', {
    ok: w3d?.ok, warning: w3d?.warning, specApplied: w3d?.specApplied,
    说明A1: rb('[总表.xlsx]说明!A1:C4')
})

/* ===== 场景 3：同名口径两本簿各一版（分组列不同）===== */
await step('4.1 学院A define 去向结构（groupBy 姓名）', () => run.__run('spec', {
    action: 'define', name: '去向结构', book: '学院A',
    spec: { groupBy: '姓名', aggs: CNT('姓名'), columns: ['姓名', '行数'] }
}))
const g4a = await step('4.2 spec get 去向结构 不带 book（活动簿=总表）', () => run.__run('spec', { action: 'get', name: '去向结构' }))
const g4b = await step('4.3 spec get 去向结构 book:"学院A"', () => run.__run('spec', { action: 'get', name: '去向结构', book: '学院A' }))
log('4.2/4.3 拿到的分组列', {
    不带book: { 分组列: g4a?.groupBy, version: g4a?.version, otherCopies: g4a?.otherCopies, note: g4a?.otherCopiesNote },
    带book: { 分组列: g4b?.groupBy, version: g4b?.version, book: g4b?.book, specFrom: g4b?.specFrom }
})
const a4 = await step('4.4 analyze_sheet 学院A.行管 spec=去向结构 book=学院A out:M1', () => run.__run('analyze_sheet', {
    sheets: ['行管'], spec: '去向结构', book: '学院A', out: 'M1'
}))
log('4.4 实际用了哪版口径（回读 M1 表头）+ 返回说明', {
    M1: rb('[学院A.xlsx]行管!M1:N4'),
    返回spec: a4?.spec, specFrom: a4?.specFrom,
    其他副本: a4?.specOtherCopies, 其他副本提示: a4?.specOtherCopiesNote
})
const a4b = await step('4.5 显式 spec="[学院A.xlsx]去向结构" out:M6', () => run.__run('analyze_sheet', {
    sheets: ['行管'], spec: '[学院A.xlsx]去向结构', book: '学院A', out: 'M6'
}))
log('4.5 显式写法是否换版（回读 M6 表头）', { M6: rb('[学院A.xlsx]行管!M6:N10'), 返回spec: a4b?.spec, specFrom: a4b?.specFrom })

/* ===== 场景 8：list "*" 版本冲突 & 只在他簿的口径 ===== */
const l5 = await step('5.1 spec list book:"*"（总表 v1/状态 与 学院A v1/姓名，版本号相同内容不同）', () => run.__run('spec', {
    action: 'list', book: '*'
}))
log('5.1 是否提示同名不同内容', {
    books: l5?.books, total: l5?.total,
    versionConflicts: l5?.versionConflicts, versionNote: l5?.versionNote,
    specs: l5?.specs
})
await step('5.2 学院A 把 去向结构 升到 v2（columns 改 3 列）', () => run.__run('spec', {
    action: 'define', name: '去向结构', book: '学院A',
    spec: {
        groupBy: '姓名', aggs: [{ column: '姓名', fn: 'count', as: '行数' }, { column: '人数', fn: 'sum', as: '合计' }],
        columns: ['姓名', '行数', '合计']
    }
}))
const l5b = await step('5.3 再 list book:"*"', () => run.__run('spec', { action: 'list', book: '*' }))
log('5.3 升版本后是否报冲突', { versionConflicts: l5b?.versionConflicts, specs: l5b?.specs })

await step('5.4 学院B define 仅在B', () => run.__run('spec', {
    action: 'define', name: '仅在B', book: '学院B', spec: { groupBy: '状态', aggs: CNT('状态'), columns: ['状态', '行数'] }
}))
const g5 = await step('5.5 spec get 仅在B（活动簿总表没有）', () => run.__run('spec', { action: 'get', name: '仅在B' }))
log('5.5 是否自动采用他簿 + 回报来源', { book: g5?.book, specFrom: g5?.specFrom, groupBy: g5?.groupBy })
await step('5.6 学院A define 双簿口径', () => run.__run('spec', {
    action: 'define', name: '双簿口径', book: '学院A', spec: { groupBy: '状态', aggs: CNT('状态'), columns: ['状态', '行数'] }
}))
await step('5.7 学院B define 双簿口径（分组列不同）', () => run.__run('spec', {
    action: 'define', name: '双簿口径', book: '学院B', spec: { groupBy: '姓名', aggs: CNT('姓名'), columns: ['姓名', '行数'] }
}))
await step('5.8 spec get 双簿口径（本簿无、两本他簿都有）', () => run.__run('spec', { action: 'get', name: '双簿口径' }))

/* ===== 场景 4：口径版本号 ===== */
await step('6.1 define 版本口径 v1（带 block）', () => run.__run('spec', {
    action: 'define', name: '版本口径',
    spec: {
        groupBy: '状态', aggs: [{ column: '人数', fn: 'sum', as: '合计' }],
        columns: ['状态', '合计'], out: 'V1',
        block: [['状态', '合计'], ['在', '=SUM(D2:D3)'], ['走', '=SUM(D2:D3)']]
    }
}))
await step('6.2 define 版本口径 v2（加一列，没再传 block）', () => run.__run('spec', {
    action: 'define', name: '版本口径',
    spec: {
        groupBy: '状态',
        aggs: [{ column: '人数', fn: 'sum', as: '合计' }, { column: '姓名', fn: 'count', as: '笔数' }],
        columns: ['状态', '合计', '笔数'], out: 'V1'
    }
}))
const g6 = await step('6.3 spec get 版本口径', () => run.__run('spec', { action: 'get', name: '版本口径' }))
log('6.3 v2 的 block 是否被静默丢掉', { version: g6?.version, columns: g6?.columns, block: g6?.block })
await step('6.4 用 v2 口径 write_range({spec})', () => run.__run('write_range', {
    address: 'V1', spec: '版本口径', book: '学院A'
}))
await step('6.5 内容原样再 define 一次', () => run.__run('spec', {
    action: 'define', name: '版本口径',
    spec: {
        groupBy: '状态',
        aggs: [{ column: '人数', fn: 'sum', as: '合计' }, { column: '姓名', fn: 'count', as: '笔数' }],
        columns: ['状态', '合计', '笔数'], out: 'V1'
    }
}))
const l6 = await step('6.6 list 版本口径', () => run.__run('spec', { action: 'list' }))
log('6.6 三次 define 后版本号', l6?.specs?.filter((s) => s.name === '版本口径'))

/* ===== 场景 6/7：口径里的 address / header / out 跨簿套用 ===== */
await step('7.1 define 区域口径（address 指向 总表.汇总!A1:B2，out:T1）', () => run.__run('spec', {
    action: 'define', name: '区域口径',
    spec: { groupBy: '状态', aggs: CNT('状态'), columns: ['状态', '行数'], address: '[总表.xlsx]汇总!A1:B2', out: 'T1' }
}))
const a7 = await step('7.2 analyze_sheet 学院A.行管 spec=区域口径 book=学院A', () => run.__run('analyze_sheet', {
    sheets: ['行管'], spec: '区域口径', book: '学院A'
}))
log('7.2 address 的簿/表部分被怎么处理', {
    返回: a7 ? { failed: a7.failed, out: a7.out, summary: a7.summary } : null,
    学院A行管T1: rb('[学院A.xlsx]行管!T1:U4'),
    总表汇总T1: rb('[总表.xlsx]汇总!T1:U4')
})
await step('7.3 define 表头口径（header:2）', () => run.__run('spec', {
    action: 'define', name: '表头口径',
    spec: { groupBy: '状态', aggs: CNT('状态'), columns: ['状态', '行数'], header: 2, out: 'X1' }
}))
const a7b = await step('7.4 analyze_sheet 学院A.行管 spec=表头口径', () => run.__run('analyze_sheet', {
    sheets: ['行管'], spec: '表头口径', book: '学院A'
}))
log('7.4 header 是否原样套到目标簿', { failed: a7b?.failed, summary: a7b?.summary })

/* ===== 场景 9：aggs 列在目标簿不存在 ===== */
await step('8.1 define 人数口径（aggs 人数）', () => run.__run('spec', {
    action: 'define', name: '人数口径',
    spec: { groupBy: '状态', aggs: [{ column: '人数', fn: 'sum', as: '合计' }], columns: ['状态', '合计'], out: 'U1' }
}))
await step('8.2 学院B.思政 把 D1「人数」改成「人数A」', () => run.__run('write_range', {
    address: '[学院B.xlsx]思政!D1', value: [['人数A']]
}))
const a8 = await step('8.3 analyze_sheet 学院B.思政 spec=人数口径', () => run.__run('analyze_sheet', {
    sheets: ['思政'], spec: '人数口径', book: '学院B'
}))
log('8.3 报错是否点明口径列问题', { failed: a8?.failed, failedNote: a8?.failedNote })
await step('8.4 恢复 D1「人数」', () => run.__run('write_range', {
    address: '[学院B.xlsx]思政!D1', value: [['人数']]
}))

/* ===== 场景 10：口径块写回同一张表后，再 analyze 会不会把自己的块当数据 ===== */
log('9.0 学院B.思政 当前整表内容（A1:T4，R1:T4 是 3.3 用口径写进去的块）', rb('[学院B.xlsx]思政!A1:T4'))
const a90 = await step('9.0a analyze_sheet 学院B.思政 spec=汇总口径（不给 address=整表）', () => run.__run('analyze_sheet', {
    sheets: ['思政'], spec: '汇总口径', book: '学院B', out: 'AF1'
}))
const a91 = await step('9.0b 同一张表，显式 address:"A1:D3" 对照', () => run.__run('analyze_sheet', {
    sheets: ['思政'], spec: '汇总口径', book: '学院B', address: 'A1:D3', out: 'AI1'
}))
log('9.0 整表 vs 显式区域：行数/组数/结果', {
    整表: { rows: a90?.totalRows, groups: a90?.totalGroups, summary: a90?.summary, table: a90?.table },
    显式: { rows: a91?.totalRows, groups: a91?.totalGroups, summary: a91?.summary, table: a91?.table },
    AF1: rb('[学院B.xlsx]思政!AF1:AH5'),
    AI1: rb('[学院B.xlsx]思政!AI1:AK5')
})

/* ===== 场景 11：多本簿的表 + 一个 spec 堆叠 ===== */
const a10 = await step('9.1 analyze_sheet [A.行管]+[B.思政] spec=去向结构 out=[总表]汇总!W1（address A1:D3）', () => run.__run('analyze_sheet', {
    sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], spec: '去向结构', address: 'A1:D3', out: '[总表.xlsx]汇总!W1'
}))
log('9.1 堆叠首列是否带簿名、分组是否串', {
    返回out: a10?.out, results: a10?.results?.map((x) => ({ book: x.book, sheet: x.sheet })),
    总表汇总W: rb('[总表.xlsx]汇总!W1:Z8'),
    学院A汇总W: rb('[学院A.xlsx]汇总!W1:Z8')
})

/* ===== 场景 11：book 指向不存在的簿 ===== */
await step('10.1 define name="[不存在.xlsx]幽灵口径"', () => run.__run('spec', {
    action: 'define', name: '[不存在.xlsx]幽灵口径',
    spec: { groupBy: '状态', aggs: CNT('状态'), columns: ['状态', '行数'] }
}))
await step('10.2 spec get 幽灵口径 book:"不存在"', () => run.__run('spec', { action: 'get', name: '幽灵口径', book: '不存在' }))
await step('10.3 analyze_sheet 学院A.行管 spec=去向结构 book:"不存在.xlsx"', () => run.__run('analyze_sheet', {
    sheets: ['行管'], spec: '去向结构', book: '不存在.xlsx'
}))
await step('10.4 define name 带 [总表] 前缀 + book="学院A"（冲突）', () => run.__run('spec', {
    action: 'define', name: '[总表.xlsx]冲突口径', book: '学院A',
    spec: { groupBy: '状态', aggs: CNT('状态'), columns: ['状态', '行数'] }
}))

/* ===== 场景 12：连续 define 同名、book 不同 → 覆盖当前簿还是跨簿 ===== */
const t11 = await step('11.1 学院B define 去向结构 (book:"学院B")', () => run.__run('spec', {
    action: 'define', name: '去向结构', book: '学院B',
    spec: { groupBy: '状态', aggs: [{ column: '人数', fn: 'sum', as: '合计' }], columns: ['状态', '合计'] }
}))
const t11b = await step('11.2 再一次 学院B define 去向结构（加列）', () => run.__run('spec', {
    action: 'define', name: '去向结构', book: '学院B',
    spec: {
        groupBy: '状态', aggs: [{ column: '人数', fn: 'sum', as: '合计' }, { column: '姓名', fn: 'count', as: '笔数' }],
        columns: ['状态', '合计', '笔数']
    }
}))
log('11 三本簿 _口径 表实际内容（总表是否被跨簿覆盖）', {
    两次返回: [{ action: t11?.action, version: t11?.version }, { action: t11b?.action, version: t11b?.version }],
    总表口径表: rb('[总表.xlsx]_口径!A1:F12'),
    学院A口径表: rb('[学院A.xlsx]_口径!A1:F12'),
    学院B口径表: rb('[学院B.xlsx]_口径!A1:F12')
})
const g11 = await step('11.3 spec get 去向结构 不带 book（活动簿总表）', () => run.__run('spec', { action: 'get', name: '去向结构' }))
const g11b = await step('11.4 spec get 去向结构 book="学院B"', () => run.__run('spec', { action: 'get', name: '去向结构', book: '学院B' }))
log('11.3/11.4 各自拿到哪一版', {
    总表版: { groupBy: g11?.groupBy, version: g11?.version, columns: g11?.columns, otherCopies: g11?.otherCopies, note: g11?.otherCopiesNote },
    学院B版: { groupBy: g11b?.groupBy, version: g11b?.version, columns: g11b?.columns, specFrom: g11b?.specFrom }
})

const lLast = await step('12 spec list book:"*" 收尾', () => run.__run('spec', { action: 'list', book: '*' }))
log('12 最终版本全景', { specs: lLast?.specs, versionConflicts: lLast?.versionConflicts, versionNote: lLast?.versionNote })

console.log('\n=== 汇总 ===')
console.log(JSON.stringify(steps, null, 2))
