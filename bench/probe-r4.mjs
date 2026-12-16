/**
 * probe-r4.mjs —— 「跨簿搬运 / 就地改表」落点与核对破坏性实测
 *
 * 只测一件事：把数据从一本簿搬到另一本簿、或就地改表时，
 *   落点对不对、能不能核对、失败会不会留脏。
 *
 * 规则：只改 bench/ 下文件；以 run.__run('工具名', 参数) 的姿势调用；
 *       每条结论都有 api 回读佐证，不看返回值下结论。
 *
 * 运行：node bench/probe-r4.mjs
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
    getItem: (k) => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: (k) => store.delete(k),
    clear: () => store.clear()
}

const api = (await import('../src/core/sheet.js')).default
const { createToolRunner } = await import('../src/core/tools.js')
const run = createToolRunner(api)

/* ---------------- 输出助手 ---------------- */
const P = []                       // 证据收集
const rec = (tag, data) => { P.push({ tag, data }); console.log(`\n### ${tag}\n` + JSON.stringify(data, null, 2).slice(0, 1400)) }
const sec = (t) => console.log(`\n\n========== ${t} ==========`)
/** 安全调用：返回 {ok, r} 或 {ok:false, err} */
const call = async (name, args) => {
    try { return { ok: true, r: await run.__run(name, args) } }
    catch (e) { return { ok: false, err: String(e && e.message || e).slice(0, 400) } }
}
/** 回读一个区域的值（二维数组），失败返回错误串 */
const read = async (address) => {
    try { const r = await run.__run('read_range', { address }); return r.values }
    catch (e) { return 'ERR:' + String(e && e.message || e).slice(0, 160) }
}
/** 某本簿当前表清单（含备份表，用 allSheets 更全） */
const sheetsOf = (book) => {
    try {
        const info = api.workbookInfo()
        const list = info.books || []
        const norm = (s) => String(s || '').replace(/\.xlsx$/i, '')
        const b = list.find((x) => norm(x.name) === norm(book))
        return b ? b.sheets : { NOTFOUND: book, have: list.map((x) => x.name) }
    } catch (e) { return 'ERR:' + String(e && e.message || e).slice(0, 120) }
}
/** 活动簿名 + 活动表（用于 freeze / 活动簿漂移核对） */
const active = () => { try { const i = api.workbookInfo(); return { book: i.name, sheet: i.activeSheet } } catch (e) { return { err: String(e) } } }

/* ============================================================
 * 0. 种子数据：三本簿都铺上可核对的数据
 * ============================================================ */
sec('0) 种子数据')
/* 学院A!行管：A1:D5，含数字列 D 便于 SUM / 排序 */
await call('write_range', { address: '[学院A.xlsx]行管!A1', value: [
    ['序号', '姓名', '状态', '人数'],
    [1, '甲', '在', 3],
    [2, '乙', '走', 5],
    [3, '丙', '在', 7],
    [4, '丁', '走', 2]
] })
/* 学院A!环工：另造数据 */
await call('write_range', { address: '[学院A.xlsx]环工!A1', value: [
    ['序号', '姓名', '状态', '人数'],
    [9, '戊', '在', 11]
] })
/* 学院A!汇总：放一个跨表 SUM 引用 行管!D2:D5（用于删行 #REF 观察） */
await call('set_formula', { address: '[学院A.xlsx]汇总!A1', formula: '=SUM(行管!D2:D5)' })
/* 总表!汇总：有同名「汇总」表，先写一点内容 */
await call('write_range', { address: '[总表.xlsx]汇总!A1', value: [['总表-汇总-原有'], ['别被覆盖']] })
/* 学院B!思政：目标表，先写点源数据供 copy 源 */
await call('write_range', { address: '[学院B.xlsx]思政!A1', value: [
    ['学号', '姓名'], [101, 'aa'], [102, 'bb']
] })

rec('种子回读 学院A!行管!A1:D5', await read('[学院A.xlsx]行管!A1:D5'))
rec('种子回读 学院A!汇总!A1（SUM 值）', await read('[学院A.xlsx]汇总!A1'))
rec('种子回读 总表!汇总!A1:A2', await read('[总表.xlsx]汇总!A1:A2'))
rec('活动簿（起点）', active())

/* ============================================================
 * 1. copy_range 跨簿：onlyValues true / false，目标表不存在
 * ============================================================ */
sec('1) copy_range 跨簿')
/* 1a onlyValues:true → 思政!F1（思政已存在） */
const c1 = await call('copy_range', {
    from: '[学院A.xlsx]行管!A1:D5', to: '[学院B.xlsx]思政!F1', onlyValues: true
})
rec('1a copy_range onlyValues:true 返回', c1)
rec('1a 回读 学院B!思政!F1:I5（落点核对）', await read('[学院B.xlsx]思政!F1:I5'))

/* 1b onlyValues:false（连格式一起搬）→ 思政!L1 */
const c2 = await call('copy_range', {
    from: '[学院A.xlsx]行管!A1:D5', to: '[学院B.xlsx]思政!L1', onlyValues: false
})
rec('1b copy_range onlyValues:false 返回', c2)
rec('1b 回读 学院B!思政!L1:O5', await read('[学院B.xlsx]思政!L1:O5'))

/* 1c 目标表不存在且不传 createSheet → 应报错，且给出候选/提示 */
const c3 = await call('copy_range', {
    from: '[学院A.xlsx]行管!A1:D5', to: '[学院B.xlsx]不存在表!A1', onlyValues: true
})
rec('1c 目标表不存在 copy_range 返回', c3)
rec('1c 失败后 学院B 是否被凭空建出「不存在表」', await sheetsOf('学院B'))

/* ============================================================
 * 2. copy_range 目标只写裸表名「汇总!A1」，两本簿都有汇总
 * ============================================================ */
sec('2) copy_range 裸表名 汇总!A1（两本簿都有汇总）')
/* 记录写入前 两本簿的 汇总!A1 */
const beforeA = await read('[学院A.xlsx]汇总!A1')
const beforeZ = await read('[总表.xlsx]汇总!A1')
const c4 = await call('copy_range', {
    from: '[学院A.xlsx]行管!A1:D2', to: '汇总!A1', onlyValues: true
})
rec('2 裸表名 copy_range 返回（看 to/targetBook/ambiguousSheet）', c4)
rec('2 学院A!汇总!A1 之前/之后', { before: beforeA, after: await read('[学院A.xlsx]汇总!A1') })
rec('2 总表!汇总!A1 之前/之后（是否被误写）', { before: beforeZ, after: await read('[总表.xlsx]汇总!A1') })

/* ============================================================
 * 3. paste_values 跨簿，返回能否看出写到哪
 * ============================================================ */
sec('3) paste_values 跨簿')
const pv = await call('paste_values', {
    address: '[学院A.xlsx]行管!A1:D3', to: '[学院B.xlsx]思政!H1'
})
rec('3 paste_values 返回（看 wroteTo）', pv)
rec('3 回读 学院B!思政!H1:K3', await read('[学院B.xlsx]思政!H1:K3'))

/* ============================================================
 * 4. filter_to_sheet 跨簿 + 目标已有内容：备份落在哪本簿
 * ============================================================ */
sec('4) filter_to_sheet 跨簿 + 目标已有内容')
/* 目标 [学院B.xlsx]思政!P1 先写点东西，制造「已有内容需备份」 */
await call('write_range', { address: '[学院B.xlsx]思政!P1', value: [['旧值1', '旧值2'], ['old', 'x']] })
const ft1 = await call('filter_to_sheet', {
    source: '[学院A.xlsx]行管!A1:D5', filter: 'C2="在"', target: '[学院B.xlsx]思政!P1'
})
rec('4 filter_to_sheet 返回（看 targetBackup.sheet 落在哪本簿）', ft1)
rec('4 回读 学院B!思政!P1:Q3（筛选结果）', await read('[学院B.xlsx]思政!P1:Q3'))
rec('4 学院A 表清单（备份是否误建到学院A）', await sheetsOf('学院A'))
rec('4 学院B 表清单（备份应在学院B）', await sheetsOf('学院B'))
/* 备份表名若在返回里，回读它确认原内容可恢复 */
const bkName = ft1.ok && ft1.r && ft1.r.targetBackup && ft1.r.targetBackup.sheet
if (bkName) {
    rec(`4 回读备份表「${bkName}」A1:B2（原内容能否恢复）`, await read(`[学院B.xlsx]${bkName}!A1:B2`))
}

/* ============================================================
 * 5. filter_to_sheet createSheet:false 且目标不存在 → 报错是否给候选
 * ============================================================ */
sec('5) filter_to_sheet createSheet:false 目标不存在')
const ft2 = await call('filter_to_sheet', {
    source: '[学院A.xlsx]行管!A1:D5', filter: 'C2="在"',
    target: '[学院B.xlsx]真不存在的表', createSheet: false
})
rec('5 filter_to_sheet createSheet:false 目标不存在 返回', ft2)

/* 5b 冒烟：目标写成 [簿]表名（不带 !），且 createSheet 默认 true —— 会不会建错表 */
const ft2b = await call('filter_to_sheet', {
    source: '[学院A.xlsx]环工!A1:D2', filter: 'C2="在"',
    target: '[学院B.xlsx]筛选结果XYZ'
})
rec('5b filter_to_sheet target="[学院B.xlsx]筛选结果XYZ"（无!，createSheet默认true）返回', ft2b)
rec('5b 学院B 表清单（是否新建了名为「筛选结果XYZ」还是别的表）', sheetsOf('学院B'))
rec('5b 学院B!思政!A1:B3（源表若被误建的表影响）', await read('[学院B.xlsx]思政!A1:B3'))

/* ============================================================
 * 6. sort_range 跨簿 native:true / 默认 JS：公式固化？返回有 book？备份落哪？
 * ============================================================ */
sec('6) sort_range 跨簿')
/* 在 学院B!思政!T1 造一个带公式的块：T列值 + U列公式 */
await call('write_range', { address: '[学院B.xlsx]思政!T1', value: [
    ['k', 'v', 'f'], [3, 'c', null], [1, 'a', null], [2, 'b', null]
] })
await call('set_formula', { address: '[学院B.xlsx]思政!V2', formula: '=T2*10' })
await call('fill_formula', { address: '[学院B.xlsx]思政!V2:V4', template: '=T{row}*10' })
rec('6 排序前 学院B!思政!T1:V4（含公式列 V）', await read('[学院B.xlsx]思政!T1:V4'))

/* 6a 默认 JS 排序 */
const s1 = await call('sort_range', { address: '[学院B.xlsx]思政!T1:V4', column: 'T' })
rec('6a sort_range 默认(JS) 返回（看 book / backup / formulasFrozen）', s1)
rec('6a 排序后 学院B!思政!T1:V4', await read('[学院B.xlsx]思政!T1:V4'))
rec('6a 排序后 公式列 V 是否还被识别为公式', await run.__run('read_range', { address: '[学院B.xlsx]思政!T2:V4', formula: true }).then((r) => r.values).catch((e) => String(e)))

/* 重置块，测 native */
await call('write_range', { address: '[学院B.xlsx]思政!X1', value: [
    ['k', 'v'], [3, 'c'], [1, 'a'], [2, 'b']
] })
const s2 = await call('sort_range', { address: '[学院B.xlsx]思政!X1:Y4', column: 'X', native: true })
rec('6b sort_range native:true 返回（看 book / backup）', s2)
rec('6b 排序后 学院B!思政!X1:Y4', await read('[学院B.xlsx]思政!X1:Y4'))
rec('6b 学院A 表清单（备份是否误建到活动簿学院A）', await sheetsOf('学院A'))
rec('6b 学院B 表清单', await sheetsOf('学院B'))

/* ============================================================
 * 7. sort_range header:false / 多键 / desc；排序键列不存在
 * ============================================================ */
sec('7) sort_range header:false / 多键 / desc / 键不存在')
/* 隔离区：用 CA..CC 段，左右留空列，避免 contiguousBlock 把相邻列并进来 */
await call('write_range', { address: '[学院B.xlsx]思政!CA1', value: [
    ['g1', 2, 30], ['g2', 1, 20], ['g1', 1, 10], ['g2', 2, 40]
] })
const s3 = await call('sort_range', {
    address: '[学院B.xlsx]思政!CA1:CC4', header: false,
    keys: [{ column: 1, order: 'asc' }, { column: 2, order: 'desc' }]
})
rec('7a sort_range header:false + 双键 返回', s3)
rec('7a 回读 学院B!思政!CA1:CC4（应为 CA= g1 组在前, 次键 CB desc）', await read('[学院B.xlsx]思政!CA1:CC4'))

const s4 = await call('sort_range', { address: '[学院B.xlsx]思政!CA1:CC4', header: false, column: 'CC', order: 'desc' })
rec('7b sort_range desc 单键 返回', s4)
rec('7b 回读 学院B!思政!CA1:CC4', await read('[学院B.xlsx]思政!CA1:CC4'))

/* 键列不存在（写一个不存在的列字母 CZ） */
const s5 = await call('sort_range', { address: '[学院B.xlsx]思政!CA1:CC4', header: false, column: 'CZ' })
rec('7c 排序键列 CZ 不存在 返回', s5)

/* ============================================================
 * 8. shift_rows 跨簿 插入/删除；删行后跨表 SUM 是否 #REF
 * ============================================================ */
sec('8) shift_rows 跨簿')
rec('8 删除前 学院A!汇总!A1（SUM 行管!D2:D5）', await read('[学院A.xlsx]汇总!A1'))
rec('8 删除前 学院A!行管!A1:D5', await read('[学院A.xlsx]行管!A1:D5'))
const sh1 = await call('insert_delete', { address: '[学院A.xlsx]行管!A5', action: 'delete', axis: 'row', count: 1 })
rec('8a shift_rows 删 行管 第5行 返回（看 book）', sh1)
rec('8a 删除后 学院A!行管!A1:D5', await read('[学院A.xlsx]行管!A1:D5'))
const sumAfter = await read('[学院A.xlsx]汇总!A1')
const sumFormula = await run.__run('read_range', { address: '[学院A.xlsx]汇总!A1', formula: true }).then((r) => r.values).catch((e) => String(e))
rec('8a 删除后 学院A!汇总!A1 值 与 公式原文（是否 #REF / 是否静默错值）', { value: sumAfter, formula: sumFormula })

/* 插入行 */
const sh2 = await call('insert_delete', { address: '[学院A.xlsx]行管!A2', action: 'insert', axis: 'row', count: 1 })
rec('8b shift_rows 插入 行管 第2行 返回', sh2)
rec('8b 插入后 学院A!行管!A1:D6（空行插入后原数据下移）', await read('[学院A.xlsx]行管!A1:D6'))
rec('8b 插入后 学院A!汇总!A1（跨表 SUM 是否又静默变化）', await read('[学院A.xlsx]汇总!A1'))

/* ============================================================
 * 9. replace 跨簿：整列 A:G 收缩 / skipFormulas / 大小写 / 替换为空
 * ============================================================ */
sec('9) replace 跨簿')
/* 学院A!环工 造点文本 */
await call('write_range', { address: '[学院A.xlsx]环工!A1', value: [
    ['状态', '标记'], ['在', 'OK'], ['走', 'ok'], ['在岗', 'OK']
] })
const rp1 = await call('replace_cells', { address: '[学院A.xlsx]环工!A:G', what: '在', to: 'X' })
rec('9a replace 整列 A:G 收缩 返回（看 clippedTo）', rp1)
rec('9a 回读 学院A!环工!A1:B4', await read('[学院A.xlsx]环工!A1:B4'))

/* 大小写敏感 */
const rp2 = await call('replace_cells', { address: '[学院A.xlsx]环工!B1:B4', what: 'ok', to: 'ZZ', matchCase: true })
rec('9b replace matchCase:true 返回', rp2)
rec('9b 回读 学院A!环工!B1:B4（只大/小写之一被换）', await read('[学院A.xlsx]环工!B1:B4'))

/* 替换成空串 */
const rp3 = await call('replace_cells', { address: '[学院A.xlsx]环工!B1:B4', what: 'OK', to: '' })
rec('9c replace 替换成空串 返回', rp3)
rec('9c 回读 学院A!环工!B1:B4', await read('[学院A.xlsx]环工!B1:B4'))

/* ============================================================
 * 10. remove_duplicates 跨簿：dryRun / 多列 key
 * ============================================================ */
sec('10) remove_duplicates 跨簿')
await call('write_range', { address: '[学院B.xlsx]思政!AC1', value: [
    ['名', '组'], ['a', 'g1'], ['a', 'g1'], ['b', 'g2'], ['a', 'g2']
] })
/* 10a dryRun:true（注意：schema 未声明 dryRun） */
const rd0 = await call('remove_duplicates', { address: '[学院B.xlsx]思政!AC1:AD5', dryRun: true })
rec('10a remove_duplicates dryRun:true 返回', rd0)
rec('10a dryRun 后 学院B!思政!AC1:AD5（是否真被改动）', await read('[学院B.xlsx]思政!AC1:AD5'))

/* 10b 实际执行：按两列 key 去重 */
const rd1 = await call('remove_duplicates', { address: '[学院B.xlsx]思政!AC1:AD5', columns: [1, 2] })
rec('10b remove_duplicates 双键执行 返回（看 book/removed/backup）', rd1)
rec('10b 执行后 学院B!思政!AC1:AD5', await read('[学院B.xlsx]思政!AC1:AD5'))
rec('10b 学院A 表清单（备份是否误建到活动簿）', await sheetsOf('学院A'))

/* ============================================================
 * 11. format / merge_cells / auto_fit 跨簿：book 字段 & 误作用活动簿同名表
 * ============================================================ */
sec('11) format / merge_cells / auto_fit 跨簿')
const fm = await call('format_range', { address: '[学院B.xlsx]思政!A1', format: { bold: true, bgColor: 'FFFF00' } })
rec('11a format_range 跨簿 返回（看 book）', fm)
const mrg = await call('merge_cells', { address: '[学院B.xlsx]思政!AC8:AD8' })
rec('11b merge_cells 跨簿 返回（看 book）', mrg)
const af = await call('auto_fit', { address: '[学院B.xlsx]思政!A:O', axis: 'col' })
rec('11c auto_fit 跨簿 返回（看 book）', af)
/* 确认没有误作用到 学院A 的同名表：学院B!思政 A1 加粗，学院A 无同名思政，改查 总表!汇总 是否被误加粗 */
const fmtProbe = async (addr) => {
    try { const i = await run.__run('inspect_sheet', { address: addr }); return 'ok' } catch { return 'n/a' }
}
rec('11 活动簿（format 后是否被切走）', active())

/* ============================================================
 * 12. freeze_panes 跨簿：会不会把视图切到另一本簿
 * ============================================================ */
sec('12) freeze_panes 跨簿')
const beforeFreeze = active()
const fz = await call('freeze_panes', { target: 'row', sheet: '思政' })
const afterFreeze = active()
rec('12 freeze_panes 跨簿 返回', fz)
rec('12 冻结前/后 活动簿+活动表（是否切走）', { before: beforeFreeze, after: afterFreeze })

/* 12b 换一种写法：sheet 传 [簿]表名，看是否认得跨簿 */
const fz2 = await call('freeze_panes', { target: 'row', sheet: '[学院B.xlsx]思政' })
rec('12b freeze_panes sheet="[学院B.xlsx]思政" 返回', fz2)
const fz3 = await call('freeze_panes', { target: '[学院B.xlsx]思政!B2' })
rec('12b2 freeze_panes target="[学院B.xlsx]思政!B2" 返回', fz3)

/* ============================================================
 * 13. batch 3 步跨簿，第 2 步故意失败：第 1 步是否留改动 / 有无回滚
 * ============================================================ */
sec('13) batch 3 步跨簿，第 2 步失败')
/* 先记录 AE1 原始 */
await call('write_range', { address: '[学院B.xlsx]思政!AE1', value: [['原始']] })
const bRun = await call('batch', {
    operations: [
        { tool: 'write_range', args: { address: '[学院B.xlsx]思政!AE1', value: [['第1步写了']] } },
        { tool: 'sort_range', args: { address: '[学院B.xlsx]不存在的表!A1:B2', column: 'A' } },
        { tool: 'write_range', args: { address: '[学院B.xlsx]思政!AE2', value: [['第3步']] } }
    ]
})
rec('13 batch 返回（第2步失败，怎么看第1步/第3步）', bRun)
rec('13 失败后 学院B!思政!AE1:AE2（第1步改动是否残留）', await read('[学院B.xlsx]思政!AE1:AE2'))

/* 13b 同一 batch 带 transaction:true，验证是否有回滚 */
await call('write_range', { address: '[学院B.xlsx]思政!AF1', value: [['事务前']] })
const bRun2 = await call('batch', {
    transaction: true,
    operations: [
        { tool: 'write_range', args: { address: '[学院B.xlsx]思政!AF1', value: [['事务第1步']] } },
        { tool: 'write_range', args: { address: '[学院B.xlsx]不存在的表!A1', value: [[1]] } }
    ]
})
rec('13b batch transaction:true 第2步失败 返回（看 rolledBack）', bRun2)
rec('13b 失败后 学院B!思政!AF1（是否回滚为「事务前」）', await read('[学院B.xlsx]思政!AF1'))

/* ============================================================
 * 14. write_range({backup:true}) 跨簿覆盖：备份建在哪本簿
 * ============================================================ */
sec('14) write_range backup:true 跨簿覆盖')
/* 目标 [学院B.xlsx]思政!AH1 先有内容 */
await call('write_range', { address: '[学院B.xlsx]思政!AH1', value: [['待覆盖', 1], [2, 3]] })
const wr = await call('write_range', { address: '[学院B.xlsx]思政!AH1', value: [['新值']], backup: true })
rec('14 write_range backup:true 跨簿 返回（看 backup.sheet 落在哪本簿）', wr)
rec('14 学院A 表清单（活动簿是否有备份）', await sheetsOf('学院A'))
rec('14 学院B 表清单（目标簿是否有备份）', await sheetsOf('学院B'))
const wbkName = wr.ok && wr.r && wr.r.backup && wr.r.backup.sheet
if (wbkName) {
    /* 备份名所在簿未知：两本都试读 */
    const inA = await read(`[学院A.xlsx]${wbkName}!A1:B2`)
    const inB = await read(`[学院B.xlsx]${wbkName}!A1:B2`)
    rec(`14 备份表「${wbkName}」在学院A 的读回`, inA)
    rec(`14 备份表「${wbkName}」在学院B 的读回`, inB)
}
/* 14b 真实覆盖：不传 backup（工具也不认），看旧值是否直接丢失、有没有任何备份表 */
const before14 = await read('[学院B.xlsx]思政!AH1:B2')
const wr2 = await call('write_range', { address: '[学院B.xlsx]思政!AH1', value: [['覆盖后']] })
const after14 = await read('[学院B.xlsx]思政!AH1:B2')
rec('14b write_range 跨簿覆盖（无 backup 参数）返回', wr2)
rec('14b 覆盖前/后 学院B!思政!AH1:B2（旧值是否可恢复）', { before: before14, after: after14 })
rec('14b 两本簿表清单（是否有任何 _备份_ 表）', { 学院A: sheetsOf('学院A'), 学院B: sheetsOf('学院B') })

console.log('\n\n========== 结束 ==========')
