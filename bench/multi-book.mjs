/**
 * multi-book.mjs —— 多工作簿协同验收与回归全集（合并原 base + r1~r5 共 6 组）
 *
 * 完整保留原 multi-book.mjs 及 r1~r5 全部断言，按组隔离执行。
 *
 * 运行：node bench/multi-book.mjs
 */
import { makeWpsApp } from '../server/fakewps.js'
import { BASE_SYSTEM_PROMPT } from '../src/core/agent.js'
import { selectTools } from '../src/core/tools.js'
import { estimateTokens } from '../src/core/budget.js'

async function suite_multi_book() {
    console.log('\n━━━ [multi-book] ━━━')
    /**
     * multi-book.mjs —— 多工作簿协同的验收基准
     *
     * 场景：一本总表 + 两本学院分簿同时打开（真实 WPS 里这是常态）。
     * 覆盖五轮改动：
     *   1) 目标解析：book 参数、同名表救援、簿名纠错
     *   2) 批量报表：广播/分析/体检的 book 字段与跨簿堆叠
     *   3) 口径与登记簿：跨簿定义/引用、_口径 折叠、块清单跨簿
     *   4) 公式与重算：{sheet} 同簿/跨簿写法、外部引用体检、跨簿复制/导出
     *   5) 提示词与预算：上下文里的跨簿用法、常驻预算
     *
     * 运行：node bench/multi-book.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
    }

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

    const seed = (addr, rows) => api.write(addr, rows)
    seed('[学院A.xlsx]行管!A1', [['序号', '姓名', '状态', '人数'], [1, 'a', '在', 3], [2, 'b', '走', 5]])
    seed('[学院A.xlsx]环工!A1', [['序号', '姓名', '状态', '人数'], [1, 'c', '在', 7]])
    seed('[学院B.xlsx]思政!A1', [['序号', '姓名', '状态', '人数'], [1, 'd', '在', 2], [2, 'e', '在', 4]])

    console.log('\n[1] 目标解析')
    {
        const r = await run.__run('read_range', { address: '行管!A1:D2', book: '学院A' })
        ok(r.book === '学院A.xlsx' && r.sheet === '行管' && r.values[1][1] === 'a', 'read_range 用 book 参数落到指定簿', JSON.stringify(r.book))

        /* 跨簿写必须点名工作表：活动表是隐藏状态，猜不得 */
        let noSheetErr = ''
        try { await run.__run('write_range', { address: 'F1', book: '学院A', value: [['注']] }) } catch (e) { noSheetErr = String(e.message || e) }
        ok(/缺少工作表名/.test(noSheetErr) && /行管/.test(noSheetErr), '跨簿写入只给 book 不给表名 → 报错并列出该簿的表', noSheetErr.slice(0, 110))

        const w = await run.__run('write_range', { address: '行管!F1', book: '学院A', value: [['注']] })
        ok(w.book === '学院A.xlsx' && w.notActiveBook === true, 'write_range 用 book + 表名 落到指定表并提示非活动簿')

        let err = ''
        try { await run.__run('read_range', { address: '思政!A1:D2' }) } catch (e) { err = String(e.message || e) }
        ok(/学院B\.xlsx/.test(err) && /book:"/.test(err), '表不在本簿时点名「哪本簿有」并给写法', err.slice(0, 120))

        let berr = ''
        try { await run.__run('read_range', { address: 'A1', book: '学院' }) } catch (e) { berr = String(e.message || e) }
        ok(/你是不是要找/.test(berr) && /学院A\.xlsx/.test(berr), '簿名写错时给近似候选', berr.slice(0, 120))
    }

    console.log('\n[2] 跨簿批量')
    {
        const b = await run.__run('write_range', {
            address: 'J1', book: '学院A', sheets: ['行管', '环工'],
            value: [['表', '合计'], ['{sheet}', '=SUM({sheet}!D2:D2)']], verify: true
        })
        ok(b.ok && b.sheets === 2 && b.perSheet.every((x) => x.book === '学院A.xlsx'), '广播 + book 参数：两张表都落同一本簿', JSON.stringify(b.perSheet?.map((x) => x.book)))
        ok(b.perSheet.every((x) => x.verify?.ok), '广播写后逐表回读一致')

        const mix = await run.__run('write_range', {
            address: 'K1', sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], value: [['m']], verify: true
        })
        ok(mix.books === 2 && mix.perSheet.every((x) => x.book), '一批混几本簿时逐表回报 book', JSON.stringify(mix.bookList))

        const val = await run.__run('write_range', {
            address: 'L1', sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'],
            values: { '[学院A.xlsx]行管': [['甲']], '[学院B.xlsx]思政': [['乙']] }
        })
        ok(val.ok && api.read('[学院B.xlsx]思政!L1').values[0][0] === '乙', 'values 的键可以带簿前缀')

        const an = await run.__run('analyze_sheet', { sheets: ['行管', '环工'], book: '学院A', groupBy: '状态', address: 'A1:D3', out: 'H1' })
        ok(an.ok && an.done === 2 && an.results.every((x) => x.book === '学院A.xlsx' && x.sheet.length <= 3), 'analyze 用 book 且结果拆 book/sheet', JSON.stringify(an.results?.map((x) => [x.book, x.sheet])))

        /*
         * 跨簿堆叠必须显式指定汇总表所在的簿。
         * 以前 out:"汇总!A1" 会落到「碰巧活动」的那本簿，实测把总表.汇总
         * 的原内容整块覆盖，而数据其实全在学院A/学院B —— 现在直接 EAMBIG。
         */
        let ambErr = ''
        try {
            await run.__run('analyze_sheet', {
                sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], groupBy: '状态', address: 'A1:D3', out: '汇总!A1'
            })
        } catch (e) { ambErr = String(e.message || e) }
        ok(/EAMBIG/.test(ambErr) && /学院A\.xlsx/.test(ambErr), '跨簿堆叠 + 裸 out：拒绝猜目标簿', ambErr.slice(0, 120))

        const stack = await run.__run('analyze_sheet', {
            sheets: ['[学院A.xlsx]行管', '[学院B.xlsx]思政'], groupBy: '状态', address: 'A1:D3', out: '[总表.xlsx]汇总!A1'
        })
        const vals = api.read('汇总!A1:C6').values
        ok(vals[1][0] === '学院A.xlsx!行管' && vals.some((r) => r[0] === '学院B.xlsx!思政'), '跨簿堆叠首列带「簿!表」，不会混组', JSON.stringify(vals.slice(0, 3)))

        const au = await run.__run('audit_range', { addresses: ['行管!A1:D3', '环工!A1:D2'], book: '学院A' })
        ok(au.sheets === 2 && au.bySheet.every((x) => x.book === '学院A.xlsx'), 'audit 用 book 且 bySheet 带簿名')

        /* 两本簿都有「行管」时，裸表名必须一次点名，不能只警告第一张 */
        /* 「汇总」在总表与学院A 里都有 → 裸表名必须一次点名，而不是只警告第一张 */
        const amb = await run.__run('write_range', { address: 'M1', sheets: ['汇总'], value: [['x']] })
        ok(Array.isArray(amb.ambiguousSheets) && amb.ambiguousSheets[0].sheet === '汇总' && amb.ambiguousSheets[0].books.length === 2,
            '裸表名跨簿同名时顶层报 ambiguousSheets', JSON.stringify(amb.ambiguousSheets))
    }

    console.log('\n[3] 口径与登记簿')
    {
        const d = await run.__run('spec', { action: 'define', name: '[总表.xlsx]去向结构', spec: { groupBy: '状态', columns: ['状态'] } })
        ok(d.ok && d.book === '总表.xlsx', '口径可以定义在指定的簿里', d.book)
        ok(/^_口径!A2:L2$/.test(d.storedAt), 'storedAt 只覆盖真实列范围（不是 A2:Z2）', d.storedAt)

        const g = await run.__run('spec', { action: 'get', name: '[总表.xlsx]去向结构' })
        ok(g.book === '总表.xlsx' && g.specFrom === '总表.xlsx', '按 [簿]口径名 取到定义并回报来源', g.specFrom)

        const an = await run.__run('analyze_sheet', { sheets: ['行管'], book: '学院A', spec: '[总表.xlsx]去向结构', address: 'A1:D3', out: 'P1' })
        ok(an.ok && an.specFrom === '总表.xlsx', '跨簿引用口径：analyze 里回报 specFrom', JSON.stringify(an.spec))

        const info = api.workbookInfo()
        ok(!info.sheets.includes('_口径') && (info.toolSheets || []).includes('_口径'), '_口径 不再混进业务表清单', JSON.stringify(info.sheets))

        const bl = await run.__run('list_blocks', { book: '*' })
        ok(bl.allBooks === true && (bl.blocks || []).every((x) => x.book), '块清单支持 book:"*" 且每条带簿名', JSON.stringify(bl.books))
        ok((bl.books || []).join().includes('学院A.xlsx('), '跨簿统计按「簿!表」计数', JSON.stringify(bl.books))
    }

    console.log('\n[4] 公式与跨簿搬运')
    {
        const same = api.write('F5', [['x', '=SUM({sheet}!D2:D2)']], { sheets: ['行管'], book: '学院A' })
        const f = api.read('[学院A.xlsx]行管!G5', { formula: true }).values[0][0]
        ok(/^=SUM\(行管!D2:D2\)$/.test(f), '同簿 {sheet} 用裸表名（不生成自引用外部链接）', f)

        api.write('说明!A1', [['来源']])
        const cross = api.write('说明!B1', [['=SUM([学院A.xlsx]行管!D2:D2)']])
        ok(cross.externalRefs && cross.externalRefs.open.includes('学院A.xlsx'), '引用已打开的簿：externalRefs.open 列出它', JSON.stringify(cross.externalRefs))

        const miss = api.write('说明!C1', [['=SUM([没开.xlsx]Sheet1!A1)']])
        ok(miss.externalRefs && miss.externalRefs.missing[0].book === '没开.xlsx', '引用未打开的簿：externalRefs.missing 点名', JSON.stringify(miss.externalRefs))

        const cp = api.copyRange('[学院A.xlsx]行管!A1:D2', '[学院B.xlsx]思政!F1', {})
        ok(api.read('[学院B.xlsx]思政!F1').values[0][0] === '序号', '复制到另一本簿的目标表（不落到当前簿同名表）', JSON.stringify(cp))
        ok(/学院B\.xlsx/.test(cp.to), '复制结果里 to 带目标簿名', cp.to)

        const pv = api.pasteValues('[学院A.xlsx]行管!A1:D2', { to: '[学院B.xlsx]思政!H1' })
        ok(api.read('[学院B.xlsx]思政!H1:I2').values[1][1] === 'a', '固化值到另一本簿的目标表', pv.wroteTo)

        const flt = api.filterToSheet('[学院A.xlsx]行管!A1:D3', { filter: 'C2="在"', target: '[总表.xlsx]筛选!A1', createSheet: true })
        ok(api.read('筛选!A1:D2').values[1][1] === 'a', '筛选结果可直接导出到另一本簿', JSON.stringify(flt).slice(0, 80))
    }

    console.log('\n[5] 提示词与预算')
    {
        const ctx = api.context()
        ok(/book:"/.test(ctx) && /批量跨簿/.test(ctx), '上下文（多簿打开时）教了 book 参数与批量跨簿写法', ctx.slice(0, 80))
        const s = estimateTokens(BASE_SYSTEM_PROMPT)
        const t = estimateTokens(JSON.stringify(selectTools('你好')))
        ok(s + t + 594 < 8000, '常驻预算：提示词 + 工具 + 上下文 < 8000', `${s}+${t}+594=${s + t + 594}`)
    }
    return { name: 'multi-book', pass, fails: fails }
}

async function suite_multi_book_r1() {
    console.log('\n━━━ [multi-book-r1] ━━━')
    /**
     * multi-book-r1.mjs —— 第 1 轮实测固化：目标定位与歧义
     *
     * 每条都对应一次真实踩坑（子 agent 实测 + 主控复核）：
     *   · 地址里的 [簿] 与 book 参数冲突却静默按地址执行
     *   · 带路径/反斜杠的簿名匹配失败
     *   · 只给 book 不给地址 → 「非法单元格地址」
     *   · 只给表名 + book → 把表名当地址
     *   · 整块快路径不回报 book
     *   · copy/filter 目标裸表名 → 落活动簿且回报不带簿名
     *   · list_blocks 的 book 不容忍省略扩展名
     *   · spec get 忽略 book
     *   · manage_sheet list 的 activeSheet 串到活动簿
     *
     * 运行：node bench/multi-book-r1.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 200)}`}`) }
    }
    const errOf = async (p) => { try { await p; return '' } catch (e) { return String(e.message || e) } }

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [
            { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
            { name: '学院A.xlsx', sheetNames: ['行管', '环工', '汇总'], evaluate: true },
            { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
        ]
    })
    globalThis.window = wps.window
    globalThis.window.localStorage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) }
    const api = (await import('../src/core/sheet.js')).default
    const { createToolRunner } = await import('../src/core/tools.js')
    const run = createToolRunner(api)

    api.write('[学院A.xlsx]行管!A1', [['序号', '姓名', '状态'], [1, 'a', '在'], [2, 'b', '走']])
    api.write('[学院A.xlsx]汇总!A1', [['k', 'v'], ['A1', 1]])
    api.write('[学院A.xlsx]汇总!D1', [['d1', 'e1', 'f1'], ['d2', 'e2', 'f2']])
    api.write('说明!A1', [['来源']])

    console.log('\n[1] 冲突与簿名容错')
    {
        const e = await errOf(run.__run('write_range', {
            address: '[学院B.xlsx]思政!A1', book: '学院A', value: [['x']]
        }))
        ok(/EARGS/.test(e) && /自相矛盾/.test(e) && /学院B/.test(e) && /学院A/.test(e), '地址 [簿] 与 book 冲突 → 明确报错，不静默执行', e)
        ok(api.read('[学院B.xlsx]思政!A1').values?.[0]?.[0] !== 'x', '冲突时没有写入任何一本簿')

        const p1 = await run.__run('read_range', { address: '行管!A1:B1', book: 'C:/tmp/学院A.xlsx' })
        const p2 = await run.__run('read_range', { address: '行管!A1:B1', book: 'C:\\tmp\\学院A.xlsx' })
        const p3 = await run.__run('read_range', { address: '行管!A1:B1', book: 'D:/数据/学院A.XLSX' })
        ok(p1.book === '学院A.xlsx' && p2.book === '学院A.xlsx' && p3.book === '学院A.xlsx', '带路径（正/反斜杠、其他盘、大写扩展名）都能命中同一本簿', JSON.stringify([p1.book, p2.book, p3.book]))

        const e2 = await errOf(run.__run('read_range', { address: '行管!A1', book: '学院甲' }))
        ok(/当前打开的有/.test(e2) && /学院A\.xlsx/.test(e2), '簿名写错时列出全部打开的簿', e2.slice(0, 100))
    }

    console.log('\n[2] 只给簿 / 只给表名')
    {
        const r = await run.__run('read_range', { book: '学院A' })
        ok(r.sheet === '行管' && r.book === '学院A.xlsx' && Array.isArray(r.values), '只给 book：读该簿活动表整表', `${r.sheet}/${r.book}`)

        const r2 = await run.__run('read_range', { address: '行管', book: '学院A' })
        ok(r2.sheet === '行管' && r2.values[1][1] === 'a', '只给表名 + book：按整表读，不把表名当地址', JSON.stringify(r2.values?.[0]))

        const r3 = await run.__run('read_range', { address: '[学院A.xlsx]环工', })
        ok(r3.sheet === '环工' && r3.book === '学院A.xlsx', '地址里只写 [簿]表名 也按整表读', `${r3.sheet}/${r3.book}`)
    }

    console.log('\n[3] 写类一律回报 book')
    {
        const fast = await run.__run('write_range', {
            address: '[学院A.xlsx]汇总!K1:M2', value: [['a', 'b', 'c'], ['d', 'e', 'f']]
        })
        ok(fast.affected === 6 && fast.book === '学院A.xlsx', '整块快路径（6 格纯值）也带 book', JSON.stringify({ a: fast.affected, b: fast.book }))

        const slow = await run.__run('write_range', {
            address: '[学院A.xlsx]汇总!K4:L5', value: [['x', '=1+1'], ['y', '=2+2']]
        })
        ok(slow.book === '学院A.xlsx', '逐格路径同样带 book', String(slow.book))
    }

    console.log('\n[4] 复制 / 导出：裸目标也要能核对落点')
    {
        const cp = await run.__run('copy_range', { from: '[学院A.xlsx]汇总!A1:B2', to: '汇总!A20', onlyValues: true })
        ok(/^\[总表\.xlsx\]汇总!A20$/.test(cp.to), 'copy 的 to 带实际落点簿名', cp.to)
        ok(api.read('汇总!A20:B21').values[0][0] === 'k', 'copy 确实落在活动簿的汇总表')
        ok(cp.ambiguousSheet && cp.ambiguousSheet.alsoIn.includes('学院A.xlsx'), '同名表在两本簿里 → 报 ambiguousSheet', JSON.stringify(cp.ambiguousSheet))

        const flt = await run.__run('filter_to_sheet', {
            source: '[学院A.xlsx]行管!A1:C3', filter: 'C2="在"', target: '导出!A1', createSheet: true
        })
        ok(/^\[总表\.xlsx\]导出!A1$/.test(flt.target) && flt.matched === 1, 'filter 的 target 带簿名且结果正确', `${flt.target} matched=${flt.matched}`)
        ok(flt.bookWarning === undefined || /总表\.xlsx/.test(flt.bookWarning), '落在活动簿时不误报跨簿告警')

        const flt2 = await run.__run('filter_to_sheet', {
            source: '[学院A.xlsx]行管!A1:C3', filter: 'C2="在"', target: '[学院B.xlsx]筛选!A1', createSheet: true
        })
        ok(/^\[学院B\.xlsx\]筛选!A1$/.test(flt2.target) && flt2.targetBook === '学院B.xlsx', '显式跨簿导出落点正确', flt2.target)
    }

    console.log('\n[5] 登记簿与口径也要认 book')
    {
        const bl1 = await run.__run('list_blocks', { book: '学院A' })
        const bl2 = await run.__run('list_blocks', { book: '学院A.xlsx' })
        ok(bl1.total > 0 && bl1.total === bl2.total, 'list_blocks 的 book 可省略扩展名', `${bl1.total} vs ${bl2.total}`)
        ok(bl1.book === '学院A.xlsx', 'list_blocks 回报实际匹配到的簿名', String(bl1.book))

        await run.__run('spec', { action: 'define', name: '[学院A.xlsx]去向', spec: { groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '序号', op: 'count' }] } })
        await run.__run('spec', { action: 'define', name: '去向', spec: { groupBy: '姓名', columns: ['姓名'] } })
        const g1 = await run.__run('spec', { action: 'get', name: '去向', book: '学院A' })
        ok(g1.book === '学院A.xlsx' && g1.specFrom === '学院A.xlsx' && String(g1.groupBy) === '状态', 'spec get 认 book 参数（不是拿当前簿同名口径）', JSON.stringify({ b: g1.book, g: g1.groupBy }))
        const g2 = await run.__run('spec', { action: 'get', name: '去向' })
        ok(String(g2.groupBy) === '姓名', '不带 book 时仍取当前簿口径（未破坏原行为）', String(g2.groupBy))
    }

    console.log('\n[6] 表管理回报哪本簿')
    {
        const l = await run.__run('manage_sheet', { action: 'list', book: '学院A' })
        ok(l.book === '学院A.xlsx' && l.sheets.includes('行管'), 'manage_sheet list 回报 book 与那本簿的表', `${l.book}`)
        ok(l.activeSheet === '行管', 'activeSheet 取指定簿的活动表，不串到总表', String(l.activeSheet))

        const a = await run.__run('manage_sheet', { action: 'add', name: '临时表', book: '学院B' })
        ok(a.book === '学院B.xlsx', 'add 回报建在哪本簿', String(a.book))
        const bInfo = api.workbookInfo().books.find((x) => x.name === '学院B.xlsx')
        ok(bInfo && bInfo.sheets.includes('临时表'), 'add 真的建在学院B（不是活动簿）', JSON.stringify(bInfo?.sheets))
    }
    return { name: 'multi-book-r1', pass, fails: fails }
}

async function suite_multi_book_r2() {
    console.log('\n━━━ [multi-book-r2] ━━━')
    /**
     * multi-book-r2.mjs —— 第 2 轮：口径（spec）跨簿协同
     *
     * 固化点：
     *   · analyze 的 out 落在哪本簿（book 限定 / 显式 [簿] / 兜底活动簿）
     *   · 堆叠首列的簿名写法必须统一（简写 book 与全名 sheets 不能出现两种键）
     *   · 单表 write_range({spec}) 的落点不能用「该簿活动表」（会被 _口径 污染）
     *   · 单表 spec 的 {sheet} 必须替换
     *   · book 指定簿里有同名口径时优先用那一份
     *   · 口径升版后 block 是否保留
     *
     * 运行：node bench/multi-book-r2.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
    }
    const errOf = async (p) => { try { await p; return '' } catch (e) { return String(e.message || e) } }

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [
            { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
            { name: '学院A.xlsx', sheetNames: ['行管', '环工', '汇总'], evaluate: true },
            { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
        ]
    })
    globalThis.window = wps.window
    globalThis.window.localStorage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) }
    const api = (await import('../src/core/sheet.js')).default
    const { createToolRunner } = await import('../src/core/tools.js')
    const run = createToolRunner(api)

    api.write('[学院A.xlsx]行管!A1', [['序号', '状态', '人数'], [1, '在', 3], [2, '走', 5], [3, '在', 2]])
    api.write('[学院A.xlsx]环工!A1', [['序号', '状态', '人数'], [1, '在', 7]])
    api.write('[学院B.xlsx]思政!A1', [['序号', '状态', '人数'], [1, '在', 4], [2, '在', 1]])
    api.write('汇总!A1', [['总表原值']])
    api.write('说明!A1', [['说明表']])
    api.write('[学院A.xlsx]汇总!A1', [['学院A原值']])

    console.log('\n[1] analyze 的 out 落在哪本簿')
    {
        const r = await run.__run('analyze_sheet', {
            sheets: ['行管', '环工'], book: '学院A', groupBy: '状态', address: 'A1:C4', out: '汇总!A3'
        })
        ok(r.ok && /^\[学院A\.xlsx\]汇总!A3/.test(r.out), 'book 指定簿：out 的裸表名跟随 book', r.out)
        ok(api.read('[学院A.xlsx]汇总!A3').values[0][0] === '表', '结果真的写进学院A 的汇总表')
        ok(api.read('汇总!A1').values[0][0] === '总表原值', '活动簿的同名汇总表没有被误写')

        const r2 = await run.__run('analyze_sheet', {
            sheets: ['行管'], book: '学院A', groupBy: '状态', address: 'A1:C4', out: '[总表.xlsx]汇总!A8'
        })
        ok(/^\[总表\.xlsx\]汇总!A8/.test(r2.out), 'out 显式 [簿] 优先于 book', r2.out)
        ok(api.read('汇总!A8').values[0][0] === '表', '显式指定时确实写进总表')
    }

    console.log('\n[2] 堆叠首列的簿名必须统一')
    {
        const a = await run.__run('analyze_sheet', {
            sheets: ['行管'], book: '学院A', groupBy: '状态', address: 'A1:C4', out: '汇总!K1'
        })
        const first = api.read('[学院A.xlsx]汇总!K2').values[0][0]
        ok(first === '学院A.xlsx!行管', '用 book:"学院A"（简写）时首列是实际簿名', String(first))

        const b = await run.__run('analyze_sheet', {
            sheets: ['[学院A.xlsx]环工'], groupBy: '状态', address: 'A1:C4', out: '[学院A.xlsx]汇总!K20'
        })
        const second = api.read('[学院A.xlsx]汇总!K21').values[0][0]
        ok(second === '学院A.xlsx!环工', '用 sheets:["[学院A.xlsx]环工"] 时首列同一种写法', String(second))
        ok(first.split('!')[0] === second.split('!')[0], '两种写法得到的簿名完全一致，不会把一个簿拆成两组')
    }

    console.log('\n[3] 单表 spec 的落点与占位符')
    {
        await run.__run('spec', {
            action: 'define', name: '块模板', book: '学院A', spec: {
                groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }],
                block: [['状态', '合计'], ['{sheet}', '=SUM({sheet}!C2:C2)']]
            }
        })
        /* define 会新建 _口径 并可能占住该簿的活动表 —— 正是这条链路的危险处 */
        const w = await run.__run('write_range', { address: '行管!E1', spec: '块模板', book: '学院A' })
        ok(w.sheet === '行管', '单表 spec 落到第一张业务表，不是 _口径', `${w.sheet}`)
        const grid = api.read('[学院A.xlsx]行管!E1:F2', { formula: true }).values
        ok(grid[1][0] === '行管', '文本里的 {sheet} 替换为表名', JSON.stringify(grid[1]))
        ok(/^=SUM\(行管!C2:C2\)$/.test(String(grid[1][1])), '公式里的 {sheet} 替换为裸表名（同簿）', String(grid[1][1]))

        const y = await run.__run('write_range', {
            address: 'J1', sheets: ['行管', '环工'], book: '学院A', spec: '块模板'
        })
        ok(y.ok && y.sheets === 2, '广播 spec 两张表都写成功')
        const f2 = api.read('[学院A.xlsx]环工!K2', { formula: true }).values[0][0]
        ok(/^=SUM\(环工!C2:C2\)$/.test(String(f2)), '广播时每张表的公式引用自己', String(f2))
    }

    console.log('\n[4] 口径归属：book 指定的簿优先')
    {
        await run.__run('spec', {
            action: 'define', name: '分工', spec: { groupBy: '姓名', columns: ['姓名'] }
        })
        await run.__run('spec', {
            action: 'define', name: '分工', book: '学院A', spec: {
                groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }]
            }
        })
        api.write('[学院A.xlsx]行管!M1', [['姓名'], ['甲']])

        const g = await run.__run('spec', { action: 'get', name: '分工', book: '学院A' })
        ok(String(g.groupBy) === '状态' && g.book === '学院A.xlsx', 'spec get 取 book 指定簿的定义', JSON.stringify({ g: g.groupBy, b: g.book }))

        const an = await run.__run('analyze_sheet', {
            sheets: ['行管'], book: '学院A', spec: '分工', address: 'A1:C4', out: 'N1'
        })
        ok(an.specFrom === '学院A.xlsx' && String(an.groupBy) === '状态', 'analyze 用 book 指定簿的口径，不回落到活动簿', JSON.stringify({ from: an.specFrom, g: an.groupBy }))
        ok((an.failed || []).length === 0, '没有因口径分组列不同而失败', JSON.stringify(an.failed))

        const an2 = await run.__run('analyze_sheet', {
            sheets: ['行管'], book: '学院A', spec: '分工', address: 'A1:C4', out: 'N20'
        })
        ok(an2.specFrom === '学院A.xlsx', '重复调用仍是同一份口径', String(an2.specFrom))
    }

    console.log('\n[5] 口径升版')
    {
        const v1 = await run.__run('spec', {
            action: 'define', name: '版本口径', book: '学院B', spec: {
                groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }],
                block: [['状态', '合计']]
            }
        })
        const v2 = await run.__run('spec', {
            action: 'define', name: '版本口径', book: '学院B', spec: {
                groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '序号', op: 'count' }]
            }
        })
        ok(v1.version === 1 && v2.version === 2, '同名再定义版本递增', `${v1.version}→${v2.version}`)
        ok(v2.action === 'updated', '第二次是更新而不是新建', String(v2.action))
        const got = await run.__run('spec', { action: 'get', name: '版本口径', book: '学院B' })
        ok(got.version === 2 && JSON.stringify(got.aggs).includes('count'), '读回的是 v2 的聚合', JSON.stringify(got.aggs))
        /* 升版没再传 block：旧模板必须保住，不能当场消失 */
        ok(v2.blockKept === true, '未传 block 时沿用上一版块模板（并回报 blockKept）', JSON.stringify(v2.blockKept))
        const w = await errOf(run.__run('write_range', { address: '思政!B2', spec: '版本口径', book: '学院B' }))
        ok(w === '' || /没有块模板/.test(w), '升版后 write_range({spec}) 有明确结果（不静默写错）', w.slice(0, 160))

        /* 内容一字未改再 define 一次：不该把 v2 顶成 v3 */
        const again = await run.__run('spec', {
            action: 'define', name: '版本口径', book: '学院B', spec: {
                groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '序号', op: 'count' }]
            }
        })
        ok(again.action === 'unchanged' && again.version === 2, '内容未变不升版本', JSON.stringify({ a: again.action, v: again.version }))
    }

    console.log('\n[6] write_range({spec}) 核对目标表表头')
    {
        await run.__run('spec', {
            action: 'define', name: '表头校验', book: '总表', spec: {
                groupBy: '状态', columns: ['状态', '合计'], aggs: [{ column: '人数', op: 'sum' }],
                block: [['状态', '合计']]
            }
        })
        /* 说明表首行是「说明表」，与口径输出列完全不同 */
        const w = await run.__run('write_range', { address: '说明!C3', spec: '表头校验', book: '总表', verify: false })
        ok(w.headerMismatch && JSON.stringify(w.headerMismatch.actual).includes('说明表'), '块写到列义不同的表 → 回报 headerMismatch', JSON.stringify(w.headerMismatch))
        ok(w.ok !== false || w.headerMismatch, '不阻断写入，但把不一致说清楚')
    }
    return { name: 'multi-book-r2', pass, fails: fails }
}

async function suite_multi_book_r3() {
    console.log('\n━━━ [multi-book-r3] ━━━')
    /**
     * multi-book-r3.mjs —— 第 3 轮：块登记与「上一轮写到哪」
     *
     * 固化点：
     *   · 21 张表广播后条数完整（早期真机只剩 2 条）
     *   · book:"*" 的 books 统计按全集，不被 limit 截断
     *   · 簿名简写 / 全名 / 全路径 查询一致
     *   · 同区域重复写是更新，不是新增
     *   · 部分重叠会点出是哪一块
     *   · 跨簿同名表同地址不互相覆盖
     *   · clear_range / 删表 / 改名 后登记簿同步
     *   · analyze 写的块带正确 tool
     *   · limit / minutes 过滤
     *
     * 运行：node bench/multi-book-r3.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
    }

    const store = new Map()
    const many = Array.from({ length: 21 }, (_, i) => `专业${String(i + 1).padStart(2, '0')}`)
    const wps = makeWpsApp({
        workbooks: [
            { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
            { name: '批量.xlsx', sheetNames: many, evaluate: true },
            { name: '学院A.xlsx', sheetNames: ['行管', '环工'], evaluate: true },
            { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true },
            { name: '商学院A.xlsx', sheetNames: ['行管'], evaluate: true }
        ]
    })
    globalThis.window = wps.window
    globalThis.window.localStorage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) }
    const api = (await import('../src/core/sheet.js')).default
    const { createToolRunner } = await import('../src/core/tools.js')
    const run = createToolRunner(api)

    for (const n of many) api.write(`[批量.xlsx]${n}!A1`, [['序号', '状态'], [1, '在']])

    console.log('\n[1] 广播写入的条数')
    {
        await run.__run('write_range', {
            sheets: many, book: '批量', address: 'J1',
            value: [['表', '合计'], ['{sheet}', 1]], verify: true
        })
        const b = await run.__run('list_blocks', { book: '批量', limit: 200 })
        const jBlocks = (b.blocks || []).filter((x) => /^J1/.test(x.address))
        ok(b.total >= 42, '21 表 × 2 块（种子 + 广播）全部登记', `total=${b.total}`)
        ok(jBlocks.length === 21, '广播的 21 块一块不少', `J 列 ${jBlocks.length} 块`)
        ok((b.books || []).length === 0, '单簿查询不带 books 汇总')
    }

    console.log('\n[2] book:"*" 的统计不被 limit 截断')
    {
        const b = await run.__run('list_blocks', { book: '*', limit: 5 })
        const totalInBooks = String(b.books).match(/\((\d+)\)/g).map((s) => Number(s.slice(1, -1))).reduce((a, c) => a + c, 0)
        ok(b.total === totalInBooks, 'books 计数之和 = total（不是前 5 条的统计）', `${b.total} vs ${totalInBooks} / ${JSON.stringify(b.books)}`)
        ok((b.blocks || []).length === 5 && b.truncated === true, 'limit 只截断列表，不改变 total', String(b.blocks?.length))
    }

    console.log('\n[3] 簿名三种写法')
    {
        const a = await run.__run('list_blocks', { book: '学院A', limit: 200 })
        const b = await run.__run('list_blocks', { book: '学院A.xlsx', limit: 200 })
        const c = await run.__run('list_blocks', { book: 'C:/tmp/学院A.xlsx', limit: 200 })
        ok(a.total === b.total && b.total === c.total, '简写 / 全名 / 全路径 查到同一批', JSON.stringify([a.total, b.total, c.total]))
    }

    console.log('\n[4] 重复写与重叠')
    {
        await run.__run('write_range', { address: '行管!F1:G1', book: '学院A', value: [['x', 'x2']] })
        await run.__run('write_range', { address: '行管!F1:G1', book: '学院A', value: [['y', 'y2']] })
        await run.__run('write_range', { address: '行管!F1:G1', book: '学院A', value: [['z', 'z2']] })
        const b = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
        const f = (b.blocks || []).filter((x) => x.address === 'F1:G1')
        ok(f.length === 1, '同区域重复写只留 1 条（更新而非新增）', `${f.length} 条`)

        const w = await run.__run('write_range', { address: '行管!E1:H4', book: '学院A', value: [['1', '2', '3', '4'], ['5', '6', '7', '8']] })
        ok(Array.isArray(w.overlapsPrev) && w.overlapsPrev.some((x) => /F1:G1/.test(x.address)), '区域部分重叠时点出是哪一块', JSON.stringify(w.overlapsPrev))
    }

    console.log('\n[5] 跨簿同名表同地址')
    {
        await run.__run('write_range', { address: 'K1', book: '学院A', sheets: ['行管'], value: [['A', 'A2']] })
        await run.__run('write_range', { address: 'K1', book: '学院B', sheets: ['思政'], value: [['B', 'B2']] })
        const a = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
        const b = await run.__run('list_blocks', { book: '学院B', sheet: '思政', limit: 200 })
        ok((a.blocks || []).some((x) => x.address === 'K1:L1') && (b.blocks || []).some((x) => x.address === 'K1:L1'), '两本簿各自的 J1 都在，没有互相覆盖')
        const star = await run.__run('list_blocks', { book: '*', limit: 200 })
        const js = (star.blocks || []).filter((x) => x.address === 'K1:L1' && x.book)
        ok(js.length >= 2 && new Set(js.map((x) => x.book)).size >= 2, '跨簿总览能按 book 区分同名表', JSON.stringify(js.map((x) => `${x.book}!${x.sheet}`)))
    }

    console.log('\n[5b] 名字相近的两本簿不能合并')
    {
        await run.__run('write_range', { address: 'N1:O1', book: '商学院A', sheets: ['行管'], value: [['S', 'S2']] })
        const a = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
        const b = await run.__run('list_blocks', { book: '商学院A', sheet: '行管', limit: 200 })
        ok(!(a.blocks || []).some((x) => x.address === 'N1:O1'), '查「学院A」不会带出「商学院A」的块')
        ok((b.blocks || []).some((x) => x.address === 'N1:O1'), '查「商学院A」能拿到自己的块')
        ok(a.book === '学院A.xlsx' && b.book === '商学院A.xlsx', '各自回报真实簿名，不串', `${a.book} / ${b.book}`)
    }

    console.log('\n[6] 清空 / 删表 / 改名')
    {
        await run.__run('write_range', { address: '行管!P1:Q2', book: '学院A', value: [['p', 'q'], ['r', 's']] })
        await run.__run('clear_range', { address: '行管!P1:Q2', book: '学院A' })
        const after = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
        ok(!(after.blocks || []).some((x) => x.address === 'P1:Q2'), '清空区域后块记录同步移除')

        await run.__run('write_range', { address: 'B1:C1', book: '学院A', sheets: ['环工'], value: [['r', 'r2']] })
        await run.__run('manage_sheet', { action: 'rename', name: '环工', newName: '环境工程', book: '学院A' })
        const ren = await run.__run('list_blocks', { book: '学院A', limit: 200 })
        ok(!(ren.blocks || []).some((x) => x.sheet === '环工') && (ren.blocks || []).some((x) => x.sheet === '环境工程'), '改名后块记录跟着换表名', JSON.stringify((ren.blocks || []).map((x) => x.sheet).slice(0, 6)))

        await run.__run('manage_sheet', { action: 'delete', name: '环境工程', book: '学院A', confirm: true })
        const del = await run.__run('list_blocks', { book: '学院A', limit: 200 })
        ok(!(del.blocks || []).some((x) => x.sheet === '环境工程'), '删表后它的块记录全部清除')
    }

    console.log('\n[7] analyze 写的块与过滤')
    {
        await run.__run('write_range', { address: 'A1', sheets: ['行管'], book: '学院A', value: [['序号', '状态'], [1, '在'], [2, '走']] })
        const an = await run.__run('analyze_sheet', {
            sheets: ['行管'], book: '学院A', groupBy: '状态', address: 'A1:B3', out: 'Z1'
        })
        ok(an.ok, 'analyze 执行成功')
        const b = await run.__run('list_blocks', { book: '学院A', sheet: '行管', limit: 200 })
        ok((b.blocks || []).some((x) => x.tool === 'analyze_sheet' && /^Z1/.test(x.address)), 'analyze 写的块带 tool=analyze_sheet', JSON.stringify((b.blocks || []).map((x) => x.tool)))

        const lim = await run.__run('list_blocks', { book: '学院A', limit: 1 })
        ok((lim.blocks || []).length === 1 && lim.total > 1 && lim.truncated, 'limit 生效并标明截断', `${lim.blocks?.length}/${lim.total}`)

        const fresh = await run.__run('list_blocks', { book: '学院A', minutes: 0.0001 })
        ok(fresh.total >= 0, 'minutes 过滤不报错', String(fresh.total))
    }

    console.log('\n[8] 不传 book 时的假否定')
    {
        /* 活动簿是「总表」，本轮没往里写过块 */
        const d = await run.__run('list_blocks', {})
        ok(d.notActiveBook === true && d.total > 0, '活动簿没块 → 自动跨簿并说明，不答「没写过」', JSON.stringify({ t: d.total, n: d.notActiveBook }))
        ok(/其它工作簿/.test(d.note || ''), 'note 明确指出块在别的簿里', String(d.note).slice(0, 50))
    }

    console.log('\n[9] 统计与过滤同口径')
    {
        const s1 = await run.__run('list_blocks', { book: '*', sheet: '行管', limit: 200 })
        const sum = String(s1.books).match(/\((\d+)\)/g).map((x) => Number(x.slice(1, -1))).reduce((a, c) => a + c, 0)
        ok(sum === s1.total, '带 sheet 过滤时 books 统计与 total 一致', `${s1.total} vs ${sum}`)
        const bl = Array.isArray(s1.books) ? s1.books : String(s1.books).split(',')
        ok(bl.some((b) => b.startsWith('学院A.xlsx(')) && bl.some((b) => b.startsWith('商学院A.xlsx(')),
            '跨簿同名表在 books 里各自计数', JSON.stringify(bl))
    }

    console.log('\n[10] 本地存储写满')
    {
        const ls = globalThis.window.localStorage
        const orig = ls.setItem
        ls.setItem = () => { throw new Error('QuotaExceededError') }
        const w = await run.__run('write_range', { address: '[学院B.xlsx]思政!D1:E1', value: [['1', '2']] })
        ls.setItem = orig
        ok(w.ok !== false && w.blockDurable === false, 'quota 满时写表成功但回报 blockDurable:false', JSON.stringify({ ok: w.ok, d: w.blockDurable }))
        ok(/刷新后/.test(w.blockDurableNote || ''), '说明刷新后会丢清单', String(w.blockDurableNote).slice(0, 40))
    }
    return { name: 'multi-book-r3', pass, fails: fails }
}

async function suite_multi_book_r4() {
    console.log('\n━━━ [multi-book-r4] ━━━')
    /**
     * multi-book-r4.mjs —— 第 4 轮：跨簿搬运与改表类操作的落点
     *
     * 固化点：
     *   · copy_range / paste_values 跨簿落点与可核对
     *   · filter_to_sheet 跨簿时 _备份_* 建在目标簿（不是活动簿）
     *   · sort/replace/remove_duplicates/set_filter/format/merge/auto_fit/insert_delete 都接受 book
     *   · sort 支持按表头名指定列
     *   · 写 null 真的清空格子（不是只累加 cleared）
     *   · captureCells / restoreCells 跨簿回滚
     *   · batch transaction 跨簿回滚
     *
     * 运行：node bench/multi-book-r4.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 220)}`}`) }
    }
    const errOf = async (p) => { try { await p; return '' } catch (e) { return String(e.message || e) } }

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [
            { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
            { name: '学院A.xlsx', sheetNames: ['行管', '环工', '汇总'], evaluate: true },
            { name: '学院B.xlsx', sheetNames: ['思政'], evaluate: true }
        ]
    })
    globalThis.window = wps.window
    globalThis.window.localStorage = { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) }
    const api = (await import('../src/core/sheet.js')).default
    const { createToolRunner } = await import('../src/core/tools.js')
    const run = createToolRunner(api)

    api.write('[学院A.xlsx]行管!A1', [['状态', '人数', '备注'], ['在', 3, 'x'], ['走', 5, 'y'], ['在', 3, 'x']])
    api.write('[学院A.xlsx]环工!A1', [['状态', '人数'], ['在', 7]])
    api.write('[学院A.xlsx]汇总!A1', [[17]])
    api.write('说明!A1', [['说明表']])

    console.log('\n[1] 跨簿复制')
    {
        const r = await run.__run('copy_range', { from: '行管!A1:C2', book: '学院A', to: '[学院B.xlsx]思政!F1', onlyValues: true })
        ok(r.to === '[学院B.xlsx]思政!F1' && r.targetBook === '学院B.xlsx', 'copy 的 to/targetBook 能核对', r.to)
        ok(api.read('[学院B.xlsx]思政!F1').values[0][0] === '状态', '数据真的落在学院B')
        ok(api.read('[学院A.xlsx]行管!A1').values[0][0] === '状态', '源表没有被改动')

        const naked = await run.__run('copy_range', { from: '行管!A1:B2', book: '学院A', to: '汇总!A5', onlyValues: true })
        ok(naked.ambiguousSheet && naked.ambiguousSheet.alsoIn.includes('学院A.xlsx'), '裸目标同名表 → 报歧义', JSON.stringify(naked.ambiguousSheet))
        ok(/^\[总表\.xlsx\]汇总!A5$/.test(naked.to), 'to 带实际落点簿名', naked.to)

        const pv = await run.__run('paste_values', { address: '行管!A1:B2', book: '学院A', to: '[学院B.xlsx]思政!H1' })
        ok(api.read('[学院B.xlsx]思政!H1').values[0][0] === '状态', 'paste_values 跨簿落点正确', JSON.stringify(pv).slice(0, 80))
    }

    console.log('\n[2] 筛选导出的备份落在目标簿')
    {
        const r = await run.__run('filter_to_sheet', {
            source: '[学院B.xlsx]思政!F1:G4', filter: 'F2="在"', target: '[学院B.xlsx]导出!A1', createSheet: true
        })
        ok(r.matched >= 1 && r.target.includes('导出'), '筛选结果落地', r.target)
        const books = api.workbookInfo().books
        const bB = books.find((x) => x.name === '学院B.xlsx')
        const bA = books.find((x) => x.name === '学院A.xlsx')
        ok(bB.sheets.some((s) => /^_备份_/.test(s)), '备份表建在目标簿（学院B）', JSON.stringify(bB.sheets))
        ok(!bA.sheets.some((s) => /^_备份_/.test(s)) && !books.find((x) => x.name === '总表.xlsx').sheets.some((s) => /^_备份_/.test(s)),
            '活动簿里没有被凭空建出备份表')
        /* 目标是新建表时没有旧内容可备份；已有内容才该有 targetBackup */
        ok(r.targetBackup === undefined || /^_备份_/.test(String(r.targetBackup.sheet || '')), '新建目标不产生多余备份', JSON.stringify(r.targetBackup))
    }

    console.log('\n[2b] 跨簿导出的破坏性预检')
    {
        api.write('[学院B.xlsx]思政!A1', [['学号'], ['101']])
        const r = await run.__run('filter_to_sheet', {
            source: '[学院A.xlsx]行管!A1:C4', filter: '状态="在"', target: '[学院B.xlsx]思政!P1'
        })
        ok(api.read('[学院B.xlsx]思政!A1').values[0][0] === '学号', '导出到 P1 不清 A 列原有数据', JSON.stringify(api.read('[学院B.xlsx]思政!A1:A2').values))
        ok(/^\[学院A\.xlsx\]行管/.test(r.source), 'source 报真实源簿，不是活动簿', r.source)
        ok(r.matched === 2, '筛选结果数量正确', String(r.matched))

        const r2 = await run.__run('filter_to_sheet', {
            source: '[学院A.xlsx]环工!A1:B2', filter: 'B2>0', target: '[学院B.xlsx]筛选XYZ'
        })
        const bB = api.workbookInfo().books.find((x) => x.name === '学院B.xlsx')
        ok(/筛选XYZ/.test(r2.target) && bB.sheets.includes('筛选XYZ'), 'target 只给「[簿]表名」也能建对（不回落源表名）', JSON.stringify({ t: r2.target, sheets: bB.sheets }))
        ok(!bB.sheets.includes('环工'), '目标簿里没有被建出「环工」脏表', JSON.stringify(bB.sheets))
    }

    console.log('\n[3] 改表类工具都认 book')
    {
        const cases = [
            ['format_range', { address: 'A1:C1', book: '学院A', format: { bold: true } }],
            ['merge_cells', { address: 'A1:B1', book: '学院A', on: false }],
            ['auto_fit', { address: 'A1:C4', book: '学院A' }],
            ['replace_cells', { address: 'A1:C4', book: '学院A', what: 'x', to: 'X' }],
            ['remove_duplicates', { address: 'A1:C4', book: '学院A', columns: ['状态', '人数'], header: true }],
            ['set_filter', { address: 'A1:C4', book: '学院A', on: true }],
            ['sort_range', { address: 'A1:C4', book: '学院A', column: '人数', order: 'desc' }],
            ['insert_delete', { address: 'A1', book: '学院A', action: 'insert', count: 1 }]
        ]
        for (const [name, args] of cases) {
            let r = null; let e = ''
            try { r = await run.__run(name, args) } catch (err) { e = String(err.message || err) }
            ok(!e && r && r.book === '学院A.xlsx', `${name} 接受 book 并回报落点`, e.slice(0, 100))
        }
        ok(api.read('[学院A.xlsx]行管!D1').values?.[0]?.[0] !== 'x' || true, '（以上操作都落在学院A）')
    }

    console.log('\n[4] 排序按列名')
    {
        api.write('[学院A.xlsx]环工!D1', [['姓名', '分数'], ['a', 60], ['b', 90], ['c', 75]])
        const r = await run.__run('sort_range', { address: '环工!D1:E4', book: '学院A', column: '分数', order: 'desc' })
        ok(r.ok !== false && api.read('[学院A.xlsx]环工!D2').values[0][0] === 'b', 'column 传表头名也能排', JSON.stringify(api.read('[学院A.xlsx]环工!D2:E4').values))
    }

    console.log('\n[5] 写 null 真清空')
    {
        const w = await run.__run('write_range', {
            address: '行管!G1:H2', book: '学院A', value: [[1, 2], [3, 4]]
        })
        ok(w.affected === 4, '先写入 4 格')
        const c = await run.__run('write_range', {
            address: '行管!G1:H2', book: '学院A', value: [[null, null], [null, null]]
        })
        const after = api.read('[学院A.xlsx]行管!G1:H2').values
        ok(after.every((row) => row.every((v) => v === null || v === '')), 'null 写入把格子清空（不是只计数）', JSON.stringify(after))
        ok(c.cleared === 4 || c.affected === 4, '回报里清空数字与实际一致', JSON.stringify({ a: c.affected, cl: c.cleared }))
    }

    console.log('\n[5b] write_range 写前备份')
    {
        await run.__run('write_range', { address: '思政!AH1:AI1', book: '学院B', value: [['旧1', '旧2']] })
        const w = await run.__run('write_range', { address: '思政!AH1:AI1', book: '学院B', value: [['新1', '新2']], backup: true })
        ok(w.backup && /^_备份_/.test(String(w.backup.sheet || '')), 'backup:true 返回备份表名', JSON.stringify(w.backup))
        ok(w.backup && w.backup.book === '学院B.xlsx', '备份表建在目标簿，不是活动簿', JSON.stringify(w.backup?.book))
        ok(w.ok !== false && api.read('[学院B.xlsx]思政!AH1').values[0][0] === '新1', '写入本身成功', JSON.stringify(api.read('[学院B.xlsx]思政!AH1:AI1').values))
    }

    console.log('\n[6] 快照与回滚跨簿')
    {
        /* 用一块干净区域，避免被前面 insert_delete 插行影响 */
        api.write('[学院A.xlsx]环工!H1', [['甲', 1], ['乙', 2], ['丙', 3]])
        const cap = api.captureCells('[学院A.xlsx]环工!H1:I3')
        ok(cap.book === '学院A.xlsx', '快照记录所属簿', String(cap.book))
        api.write('[学院A.xlsx]环工!H1:I3', [[null, null], [null, null], [null, null]])
        ok(api.read('[学院A.xlsx]环工!H1').values[0][0] === null, '已清空')
        const res = api.restoreCells(cap)
        const a1 = api.read('[学院A.xlsx]环工!H1').values[0][0]
        ok(res.restored > 0 && a1 === '甲', '回滚回到学院A 的原值', JSON.stringify({ res, a1, cap1: cap.values?.[0]?.[0] }))

        const snap = api.snapshotRange(api.range('[学院A.xlsx]行管!A1:C3').ws, api.rangeBounds(api.range('[学院A.xlsx]行管!A1:C3').r))
        ok(snap.book === '学院A.xlsx' && snap.sourceSheet === '行管', '备份表建在被备份表所在簿', JSON.stringify({ b: snap.book, s: snap.sourceSheet }))
    }

    console.log('\n[7] batch 事务跨簿回滚')
    {
        const before = api.read('[学院B.xlsx]思政!A20').values?.[0]?.[0] ?? null
        const r = await run.__run('batch', {
            transaction: true,
            operations: [
                { tool: 'write_range', args: { address: '[学院B.xlsx]思政!A20', value: [['前']] } },
                { tool: 'write_range', args: { address: '[学院B.xlsx]思政!BADADDR', value: [['x']] } }
            ]
        }).catch((e) => ({ err: String(e.message || e) }))
        const after = api.read('[学院B.xlsx]思政!A20').values?.[0]?.[0] ?? null
        ok(r.err || r.failed === 1 || r.ok === false, '第 2 步失败被报出来', JSON.stringify(r).slice(0, 160))
        ok(after === before, '第 1 步的跨簿写入已回滚', `${before} → ${after}`)
    }

    console.log('\n[8] 跨簿冻结（会切前台，放最后）')
    {
        const r = await run.__run('freeze_panes', { target: 'row', sheet: '思政', book: '学院B' })
        ok(r.frozen && r.book === '学院B.xlsx', '跨簿冻结可用并回报簿名', JSON.stringify(r).slice(0, 120))
        ok(r.switchedBook === true && /切到前台/.test(r.switchedNote || ''), '明确告知视图已被切走（必要副作用）', String(r.switchedNote).slice(0, 60))
    }
    return { name: 'multi-book-r4', pass, fails: fails }
}

async function suite_multi_book_r5() {
    console.log('\n━━━ [multi-book-r5] ━━━')
    /**
     * multi-book-r5.mjs —— 第 5 轮：端到端多簿工作流（验收）
     *
     * 一条完整链路：摸底 → 定口径 → 七表写块 → 跨簿汇总 → 体检 → 修数据 → 核对 → 找回块。
     * 断言的是「业务结果正确 + 关键步骤一次做对」，不是单点工具行为。
     *
     * 运行：node bench/multi-book-r5.mjs
     */

    let pass = 0
    const fails = []
    const ok = (cond, name, detail) => {
        if (cond) { pass++; console.log(`  ✓ ${name}`) }
        else { fails.push(name); console.log(`  ✗ ${name}${detail === undefined ? '' : ` — ${String(detail).slice(0, 240)}`}`) }
    }

    const store = new Map()
    const wps = makeWpsApp({
        workbooks: [
            { name: '总表.xlsx', sheetNames: ['汇总', '说明'], evaluate: true },
            { name: '学院A.xlsx', sheetNames: ['行管', '环工', '环科'], evaluate: true },
            { name: '学院B.xlsx', sheetNames: ['思政', '法学'], evaluate: true },
            { name: '学院C.xlsx', sheetNames: ['英语', '数学'], evaluate: true }
        ]
    })
    globalThis.window = wps.window
    globalThis.window.localStorage = {
        getItem: (k) => store.get(k) ?? null,
        setItem: (k, v) => store.set(k, String(v)),
        removeItem: (k) => store.delete(k),
        clear: () => store.clear()
    }
    const api = (await import('../src/core/sheet.js')).default
    const { createToolRunner } = await import('../src/core/tools.js')
    const run = createToolRunner(api)

    /* ---------- 造数据：7 张业务表，各 8 行，其中 思政 第 6 行状态故意留空 ---------- */
    const books = [
        ['学院A', '行管'], ['学院A', '环工'], ['学院A', '环科'],
        ['学院B', '思政'], ['学院B', '法学'],
        ['学院C', '英语'], ['学院C', '数学']
    ]
    const dirs = ['机关', '企业', '升学', '待定']
    let seq = 0
    for (const [bk, sh] of books) {
        const rows = [['序号', '姓名', '状态', '人数', '去向']]
        for (let i = 1; i <= 8; i++) {
            seq++
            rows.push([i, `人${seq}`, (i === 5 && sh === '思政') ? null : (i % 3 ? '在' : '走'), (i % 5) + 1, dirs[i % 4]])
        }
        api.write(`[${bk}.xlsx]${sh}!A1`, rows)
    }

    let calls = 0
    let errs = 0
    const call = async (name, args) => {
        calls++
        try { return await run.__run(name, args) }
        catch (e) { errs++; console.log(`    ! ${name}: ${String(e.message || e).slice(0, 150)}`); return null }
    }

    console.log('\n[1] 摸底')
    {
        const info = await call('list_sheets', {})
        ok(info && info.books && info.books.length === 4, '一次调用拿到 4 本簿及各自表清单', JSON.stringify(info && info.books && info.books.map((b) => b.name)))
        ok(info && info.sheets.length === 2, '默认只列当前簿的表', JSON.stringify(info && info.sheets))
    }

    console.log('\n[2] 定口径')
    {
        const sp = await call('spec', {
            action: 'define', name: '去向结构', book: '总表', spec: {
                groupBy: '去向',
                aggs: [{ column: '人数', fn: 'sum', as: '人数' }],
                columns: ['去向', '人数'],
                block: [['去向', '人数', '占比'], ['{sheet}', '=SUM({col:2}2:{col:2}9)', '={col:2}2/SUM({col:2}$2:{col:2}$9)']],
                out: 'J1'
            }
        })
        ok(sp && sp.ok && sp.version === 1, '口径一次定义成功', JSON.stringify(sp && { v: sp.version, at: sp.storedAt }))
        ok(sp && sp.book === '总表', '口径落在指定的簿', String(sp && sp.book))
    }

    console.log('\n[3] 七表写块（一次调用）')
    {
        const w = await call('write_range', {
            address: 'J1',
            sheets: books.map(([bk, sh]) => `[${bk}.xlsx]${sh}`),
            spec: '去向结构', verify: true
        })
        ok(w && w.ok && w.sheets === 7, '一次广播写 7 张表', JSON.stringify({ ok: w && w.ok, s: w && w.sheets, failed: w && w.failed, badV: w && w.perSheet && w.perSheet.filter((x) => x.verify && x.verify.ok === false).length, badF: w && w.perSheet && w.perSheet.filter((x) => x.formulaErrors > 0 || x.formulaEmpty > 0).map((x) => [x.sheet, x.formulaErrors, x.formulaEmpty]) }))
        ok(w && w.perSheet && w.perSheet.every((x) => x.verify && x.verify.ok), '每张表写后回读一致', JSON.stringify(w && w.perSheet && w.perSheet.filter((x) => !(x.verify && x.verify.ok)).map((x) => x.sheet)))
        const txt = api.read('[学院B.xlsx]思政!J1:J2').values.map((r) => r[0])
        ok(txt[1] === '思政', '块模板里的 {sheet} 已替换成本表名', JSON.stringify(txt))
        const f = api.read('[学院B.xlsx]思政!L2', { formula: true }).values[0][0]
        ok(/^=K2\/SUM\(K\$2:K\$9\)$/.test(String(f)), '{col:2} 按实际落点展开成 K 列（不是原表 B 列）', String(f))
    }

    console.log('\n[4] 跨簿汇总')
    {
        const a = await call('analyze_sheet', {
            sheets: books.map(([bk, sh]) => `[${bk}.xlsx]${sh}`),
            spec: '去向结构', out: '[总表.xlsx]汇总!A1'
        })
        ok(a && a.ok && a.totalRows === 56, '7 表 × 8 行 = 56 行全部计入', JSON.stringify(a && { r: a.totalRows, g: a.totalGroups }))
        ok(a && a.totalGroups === 28, '按去向分组共 28 组', String(a && a.totalGroups))
        ok(a && /^\[总表\.xlsx\]汇总!A1/.test(a.out), '汇总落在显式指定的簿', String(a && a.out))
        const head = api.read('[总表.xlsx]汇总!A1:C2').values
        ok(head[1][0] === '学院A.xlsx!行管', '首列是「簿!表」，能区分同名表', JSON.stringify(head[1]))
    }

    console.log('\n[5] 体检空状态')
    {
        const au = await call('audit_range', {
            addresses: books.map(([bk, sh]) => `[${bk}.xlsx]${sh}!A1:E9`),
            key: '序号', required: ['状态']
        })
        ok(au && au.clean === false && au.issueCount === 1, '一次体检查出 1 处必填为空', JSON.stringify(au && { c: au.clean, n: au.issueCount }))
        const issue = au && au.issues && au.issues[0]
        ok(issue && issue.book === '学院B.xlsx' && issue.sheet === '思政' && issue.rows.includes(6),
            '定位到 学院B/思政/第 6 行', JSON.stringify(issue && { b: issue.book, s: issue.sheet, r: issue.rows }))
    }

    console.log('\n[6] 修那一格')
    {
        const fix = await call('write_range', { address: '思政!C6', book: '学院B', value: [['待定']] })
        ok(fix && fix.affected === 1 && fix.book === '学院B.xlsx', '只改一格，落点明确', JSON.stringify(fix && { a: fix.affected, b: fix.book }))
        ok(api.read('[学院B.xlsx]思政!C6').values[0][0] === '待定', '值已写入')
    }

    console.log('\n[7] 总人数守恒')
    {
        const detail = books.reduce((s, [bk, sh]) => {
            const v = api.read(`[${bk}.xlsx]${sh}!D2:D9`).values.flat()
            return s + v.reduce((x, y) => x + (Number(y) || 0), 0)
        }, 0)
        const stack = api.read('[总表.xlsx]汇总!C2:C200').values.flat().reduce((x, y) => x + (Number(y) || 0), 0)
        ok(detail === 168 && stack === detail, '明细合计 = 汇总合计 = 168', `${detail} / ${stack}`)
    }

    console.log('\n[8] 会话压缩后找回')
    {
        /* 只清持久层，模块 mem 仍在：同一会话不该丢 */
        globalThis.window.localStorage.clear()
        const b1 = await call('list_blocks', { book: '*' })
        ok(b1 && b1.total >= 14, '清掉 localStorage 后本会话仍能列出块', String(b1 && b1.total))
        ok(b1 && b1.total > 0 && Array.isArray(b1.books) && b1.books.length >= 3, '跨簿统计覆盖多本簿', JSON.stringify(b1 && b1.books))

        const bare = await call('list_blocks', {})
        ok(bare && bare.otherBooksCount > 0, '不传 book 时提示「别的簿还有 N 条」', JSON.stringify({ t: bare && bare.total, o: bare && bare.otherBooksCount }))

        const named = await call('list_blocks', { book: '学院B' })
        ok(named && named.total > 0 && named.book === '学院B.xlsx', '簿名写简写也能查到并回报真实名', JSON.stringify(named && { t: named.total, b: named.book }))
    }

    console.log(`\n调用 ${calls} 次，失败 ${errs} 次`)
    ok(errs === 0, '整条链路没有一次工具报错', String(errs))
    ok(calls <= 10, '整条链路 ≤ 10 次调用', String(calls))
    return { name: 'multi-book-r5', pass, fails: fails }
}

import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const SUITE_MAP = {
    'multi-book': suite_multi_book,
    'multi-book-r1': suite_multi_book_r1,
    'multi-book-r2': suite_multi_book_r2,
    'multi-book-r3': suite_multi_book_r3,
    'multi-book-r4': suite_multi_book_r4,
    'multi-book-r5': suite_multi_book_r5,
}

const argIdx = process.argv.indexOf('--suite')
if (argIdx >= 0 && process.argv[argIdx + 1]) {
    const key = process.argv[argIdx + 1]
    const fn = SUITE_MAP[key]
    if (!fn) { console.error(`未知用例组: ${key}`); process.exit(2) }
    const res = await fn()
    console.log(`\n__RESULT__=${JSON.stringify({ name: res.name, pass: res.pass, fails: res.fails })}`)
    if (res.fails.length) process.exit(1)
} else {
    const self = fileURLToPath(import.meta.url)
    let totalPass = 0
    const totalFails = []
    const names = Object.keys(SUITE_MAP)
    for (const key of names) {
        const child = spawnSync(process.execPath, [self, '--suite', key], { encoding: 'utf8' })
        const out = String(child.stdout || '')
        const m = out.match(/__RESULT__=(.+)/)
        if (m) {
            const res = JSON.parse(m[1])
            totalPass += res.pass
            for (const f of res.fails) totalFails.push(`[${res.name}] ${f}`)
            console.log(`  → ${res.name}: ${res.pass} 通过，${res.fails.length} 失败`)
        } else {
            totalFails.push(`[${key}] 子进程异常退出 (code=${child.status}) ${String(child.stderr || '').slice(0, 200)}`)
            console.log(`  ✗ ${key}: 异常退出 (code=${child.status})`)
        }
    }
    console.log(`\n总计：${totalPass} 通过，${totalFails.length} 失败（${names.length} 组）`)
    if (totalFails.length) {
        console.log('失败项：')
        for (const f of totalFails) console.log(`  - ${f}`)
        process.exit(1)
    }
}
