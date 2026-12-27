/**
 * real.mjs —— 真机验收脚本
 *
 * 和 selftest / e2e 的区别：那两套跑在假对象上，验证的是「逻辑对不对」；
 * 这套直接打当前打开的 WPS 表格（经本地服务 → WebSocket 桥 → JSAPI），
 * 验证的是「WPS 到底认不认」。真机上出过的问题（整列读 4 秒、删表弹框卡死、
 * 冻结冻错表、表头被写成 JSON 文本）都只有在这里才测得出来。
 *
 * 用前先确保：WPS 里打开了「表格 Agent」面板，本地服务在跑。
 *   node tests/real.mjs
 *
 * 会在工作簿里建一张 __自测__ 表，跑完自动删掉（删除时 WPS 会弹确认框，点确定即可）。
 */

const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'
const S = '__自测__'
const S2 = '__自测副本__'

let pass = 0
let fail = 0
const slow = []

const check = (name, ok, detail = '') => {
    if (ok) { pass++; console.log(`  ✓ ${name}`) }
    else { fail++; console.log(`  ✗ ${name}${detail ? ` — ${detail}` : ''}`) }
}

async function api(path, body, method = 'POST') {
    const t0 = Date.now()
    const res = await fetch(BASE + path, {
        method,
        headers: { 'Content-Type': 'application/json' },
        body: method === 'GET' ? undefined : JSON.stringify(body || {})
    })
    const ms = Date.now() - t0
    let json
    try { json = await res.json() } catch { json = { error: '响应不是 JSON' } }
    if (ms > 400) slow.push({ path, ms })
    return { status: res.status, ok: json.ok !== false && res.status < 400, ...json, ms }
}

const expectError = (r, re) => !r.ok && re.test(String(r.error || ''))

async function main() {
    console.log('\n[0] 连接')

    const health = await api('/health', null, 'GET')
    check('本地服务在跑', health.ok, JSON.stringify(health).slice(0, 160))
    const cid = health.clients > 0 ? health.clientStates?.[0]?.id : ''
    check('加载项已连接', !!cid, `clients=${health.clients}`)
    if (!cid) {
        console.log('\n没有连接的加载项，后面的真机测试无法进行。请在 WPS 里打开「表格 Agent」面板。')
        process.exit(1)
    }
    console.log(`  文档：${health.clientStates[0].document}`)
    console.log(`  表：${health.clientStates[0].sheets.join('、')}`)

    console.log('\n[1] 环境诊断')
    const probe = await api('/api/probe')
    if (probe.ok) {
        const p = probe.result || {}
        console.log(`  DisplayAlerts: ${JSON.stringify(p.displayAlerts)}`)
        console.log(`  耗时: ${JSON.stringify(p.timing)}`)
        check('probe 可用', !!p.caps, JSON.stringify(p).slice(0, 200))
        // 注意：Range("A:A") 本身不慢（1ms），慢的是对它取 Value2。
        // 展开的意义在 [6] 里用真实读取耗时验证，这里只看能力位。
        check('UsedRange 可读（用于裁剪数据区）', !!p.timing?.usedRange?.value,
            JSON.stringify(p.timing?.usedRange))
        check('删除工作表可以静默（DisplayAlerts 可写）', p.displayAlerts?.writable === true,
            `writable=${p.displayAlerts?.writable} → 不可写时走「先返回后删除」降级路径`)
    } else {
        console.log(`  probe 不可用（加载项还是旧代码？）：${probe.error}`)
    }

    console.log('\n[2] 建表与活动表')
    // 先清场：同名残留直接删
    await api('/api/sheet', { action: 'delete', name: S })
    await api('/api/sheet', { action: 'delete', name: S2 })

    const sheetsBefore = await api('/api/sheets', null, 'GET')
    const activeBefore = sheetsBefore.result?.activeSheet
    const add = await api('/api/sheet', { action: 'add', name: S })
    check('新建工作表成功', add.ok && add.result?.name === S, JSON.stringify(add).slice(0, 200))
    check('新建表不抢走活动表（曾导致冻结冻错表）', add.result?.activeSheet === activeBefore,
        `active=${add.result?.activeSheet} 期望=${activeBefore}`)

    console.log('\n[3] 写入与读取')
    const w1 = await api('/api/write', { address: `${S}!A1:C1`, value: [['姓名', '分数', '备注']] })
    check('二维表头写入', w1.ok, JSON.stringify(w1).slice(0, 200))
    await api('/api/write', {
        address: `${S}!A2:C4`,
        value: [['张三', 88, '一班'], ['李四', 59, '二班'], ['王五', 72, '一班']]
    })
    const r1 = await api('/api/read', { address: `${S}!A1:C4` })
    check('读回结构与内容一致', r1.ok && r1.result?.rows === 4 && r1.result?.cols === 3 &&
        r1.result?.values?.[1]?.[0] === '张三' && r1.result?.values?.[2]?.[1] === 59,
        JSON.stringify(r1.result?.values || r1.error).slice(0, 240))

    console.log('\n[4] 公式')
    const ff = await api('/api/fill-formula', { address: `${S}!D2:D4`, template: '=IF(B2>=60,"及格","不及格")' })
    check('批量填公式', ff.ok, JSON.stringify(ff).slice(0, 160))
    const rf = await api('/api/read', { address: `${S}!D2:D4`, formula: true })
    check('公式按行相对平移', rf.result?.values?.[2]?.[0] === '=IF(B4>=60,"及格","不及格")',
        JSON.stringify(rf.result?.values))
    const rv = await api('/api/read', { address: `${S}!D2:D4` })
    check('公式计算值正确（59→不及格）', rv.result?.values?.[1]?.[0] === '不及格',
        JSON.stringify(rv.result?.values))

    console.log('\n[5] 格式与结构')
    const fmt = await api('/api/format', {
        address: `${S}!A1:D1`,
        format: { bold: true, bgColor: 'DDEBF7', align: 'center', columnWidth: 12 }
    })
    check('表头格式', fmt.ok, JSON.stringify(fmt).slice(0, 160))
    const af = await api('/api/autofit', { address: `${S}!A1:D4`, axis: 'col' })
    check('自适应列宽', af.ok, JSON.stringify(af).slice(0, 160))

    const sort = await api('/api/sort', { address: `${S}!A1:D4`, column: 'B', order: 'desc' })
    check('降序排序', sort.ok, JSON.stringify(sort).slice(0, 160))
    const afterSort = await api('/api/read', { address: `${S}!A2:A4` })
    check('排序后第一行是最高分', afterSort.result?.values?.[0]?.[0] === '张三',
        JSON.stringify(afterSort.result?.values))

    const ins = await api('/api/insert-delete', { address: `${S}!A2`, action: 'insert', axis: 'row' })
    check('插入整行', ins.ok, JSON.stringify(ins).slice(0, 160))
    const del = await api('/api/insert-delete', { address: `${S}!A2`, action: 'delete', axis: 'row' })
    check('删除整行', del.ok, JSON.stringify(del).slice(0, 160))

    const mg = await api('/api/merge', { address: `${S}!F1:G1`, on: true })
    check('合并区域', mg.ok, JSON.stringify(mg).slice(0, 160))
    const um = await api('/api/merge', { address: `${S}!F1:G1`, on: false })
    check('取消合并', um.ok, JSON.stringify(um).slice(0, 160))
    const single = await api('/api/merge', { address: `${S}!F1`, on: true })
    check('合并单格不再报错（真机允许）', single.ok, JSON.stringify(single).slice(0, 200))
    await api('/api/merge', { address: `${S}!F1`, on: false })

    console.log('\n[6] 整列读取性能（真机上曾是 4.2 秒）')
    const t0 = Date.now()
    const col = await api('/api/read', { address: `${S}!A:A` })
    const colMs = Date.now() - t0
    check('整列读取 500ms 内返回', col.ok && colMs < 500, `${colMs}ms ${JSON.stringify(col).slice(0, 120)}`)
    check('整列地址被展开（不是原样丢给 Range）', /^A1:A\d+$/.test(String(col.result?.address || '')),
        String(col.result?.address))
    const explicit = await api('/api/read', { address: `${S}!A1:A1000` })
    const explicitHead = (explicit.result?.values || []).slice(0, col.result?.rows || 0)
    check('整列读取内容与显式区域前几行一致',
        JSON.stringify(col.result?.values) === JSON.stringify(explicitHead),
        `A:A ${JSON.stringify(col.result?.values)} vs head ${JSON.stringify(explicitHead)}`)
    check('整列读取裁掉了尾部空白行', (col.result?.rows || 0) === 4,
        `rows=${col.result?.rows}（应为 表头+3 行数据）`)

    const autoRead = await api('/api/read', {})
    check('空地址读整表', autoRead.ok && Array.isArray(autoRead.result?.values), JSON.stringify(autoRead).slice(0, 160))

    console.log('\n[7] 错误路径')
    /*
     * 数组样子的 JSON 文本 / 一维数组写给单格：
     * 早期一律报错，现在按「强结构化 + 按数组形状扩区」处理 ——
     * 报错换成静默扩区，但必须回 expandedFrom，让人知道地址被改了。
     */
    const badJson = await api('/api/write', { address: `${S}!H1`, value: '["序号","姓名","分数"]' })
    check('单格写 JSON 文本会结构化成数组并扩区',
        badJson.ok && !!badJson.result?.expandedFrom && badJson.result?.written?.cols === 3,
        JSON.stringify(badJson).slice(0, 220))
    const badArray = await api('/api/write', { address: `${S}!H1`, value: ['a', 'b', 'c'] })
    check('一维数组写给单格时横向扩区',
        badArray.ok && !!badArray.result?.expandedFrom && badArray.result?.written?.cols === 3,
        JSON.stringify(badArray).slice(0, 220))
    const noSheet = await api('/api/read', { address: '不存在的表!A1' })
    check('不存在的表给出可用表名', expectError(noSheet, /工作表不存在/) && /Sheet1/.test(String(noSheet.error)),
        String(noSheet.error).slice(0, 200))
    // 报错里不能再罗列 _备份_*：那会把模型引向过程产物
    check('报错里的表清单已折叠备份',
        !/_备份_/.test(String(noSheet.error)) || /已折叠/.test(String(noSheet.error)),
        String(noSheet.error).slice(0, 240))
    const badAddr = await api('/api/read', { address: '###' })
    check('非法地址报错而不是静默返回空', !badAddr.ok, JSON.stringify(badAddr).slice(0, 160))

    console.log('\n[8] 冻结窗格')
    const fz = await api('/api/freeze', { target: 'row', sheet: S })
    check('冻结指定表', fz.ok && fz.result?.sheet === S, JSON.stringify(fz).slice(0, 200))
    check('冻结行数为 1', fz.result?.splitRow === 1, JSON.stringify(fz.result))
    const fzNone = await api('/api/freeze', { target: 'none', sheet: S })
    check('取消冻结', fzNone.ok, JSON.stringify(fzNone).slice(0, 120))

    console.log('\n[9] 跨表复制与批处理')
    const cp = await api('/api/copy', { from: `${S}!A1:D4`, to: `${S2}!A1`, createSheet: true })
    check('跨表复制并建表', cp.ok, JSON.stringify(cp).slice(0, 200))
    const cpRead = await api('/api/read', { address: `${S2}!A1:A2` })
    check('副本内容正确', cpRead.result?.values?.[0]?.[0] === '姓名', JSON.stringify(cpRead.result?.values))

    const batch = await api('/api/batch', {
        operations: [
            { path: '/api/write', body: { address: `${S}!J1:J3`, value: [['一'], ['二'], ['三']] } },
            { path: '/api/read', body: { address: `${S}!J1:J3` } }
        ]
    })
    check('batch 串行执行', batch.ok && batch.result?.executed === 2, JSON.stringify(batch).slice(0, 200))
    check('一维数组按竖区域竖直写入', batch.result?.results?.[1]?.result?.values?.[2]?.[0] === '三',
        JSON.stringify(batch.result?.results?.[1]?.result?.values))

    console.log('\n[10] 清洗与版式（替换 / 去重 / 边框 / 条件格式 / 筛选）')
    await api('/api/sheet', { action: 'delete', name: '__清洗__' })
    await api('/api/sheet', { action: 'add', name: '__清洗__' })
    const C = '__清洗__'
    await api('/api/write', {
        address: `${C}!A1:C6`,
        value: [
            ['姓名', '城市', '状态'],
            ['张三', '北京', '已签约'],
            ['李四', '北京', '待定'],
            ['张三', '北京', '已签约'],
            ['王五', '上海', '已签约'],
            ['赵六', '上海', '已签约']
        ]
    })
    const rp = await api('/api/replace', { address: `${C}!C2:C6`, what: '已签约', to: '签约' })
    check('替换：返回命中处数', rp.ok && rp.result?.replaced === 4, JSON.stringify(rp).slice(0, 160))
    const rpRead = await api('/api/read', { address: `${C}!C2` })
    check('替换：内容已改', rpRead.result?.values?.[0]?.[0] === '签约', JSON.stringify(rpRead.result?.values))

    const dd = await api('/api/dedupe', { address: `${C}!A1:C6`, columns: ['A', 'B'] })
    check('去重：按两列删掉 1 行', dd.ok && dd.result?.removed === 1, JSON.stringify(dd).slice(0, 160))

    const flt = await api('/api/filter', { address: `${C}!A1:C5`, on: true })
    check('筛选：可打开', flt.ok && flt.result?.filter === true, JSON.stringify(flt).slice(0, 160))
    const fltOff = await api('/api/filter', { address: `${C}!A1:C5`, on: false })
    check('筛选：可关闭', fltOff.ok && fltOff.result?.filter === false, JSON.stringify(fltOff).slice(0, 160))

    const bd = await api('/api/format', {
        address: `${C}!A1:C5`,
        format: { border: { style: 'thin', color: '808080' }, conditional: { type: 'equal', value: '待定', bgColor: 'FFF2CC' } }
    })
    check('边框与条件格式一并设置',
        bd.ok && bd.result?.border === 'thin' && bd.result?.conditional?.rules === 1,
        JSON.stringify(bd).slice(0, 200))

    // 整行染色只能靠公式型条件格式（真机上模型最先尝试的就是这种）
    const cfFormula = await api('/api/format', {
        address: `${C}!A2:C5`,
        format: { conditional: { type: 'formula', formula: '$B2="北京"', bgColor: 'FFC7CE' } }
    })
    check('公式型条件格式（整行染色）', cfFormula.ok && cfFormula.result?.conditional?.rules === 1,
        JSON.stringify(cfFormula).slice(0, 200))
    const cfClear = await api('/api/format', { address: `${C}!A2:C5`, format: { conditional: 'clear' } })
    check('条件格式可清除', cfClear.ok && cfClear.result?.conditional?.rules === 0,
        JSON.stringify(cfClear).slice(0, 160))

    // 表名尾巴带中文标点也要能读（模型写过「__清洗__。」）
    const punctRead = await api('/api/read', { address: `${C}。!A1` })
    check('表名带中文句号仍可定位', punctRead.ok && punctRead.result?.values?.[0]?.[0] === '姓名',
        JSON.stringify(punctRead).slice(0, 160))

    console.log('\n[10] 清理')
    const clean = await api('/api/clear', { address: `${S}!A1:J20` })
    check('清空测试数据', clean.ok, JSON.stringify(clean).slice(0, 160))
    /*
     * 删表要带 confirm:true。
     * 不带的话 manage_sheet 只回 needsConfirm（还没删），
     * 但 REST 的 ok 仍是 true —— 曾经因此「测试通过、表还在」。
     */
    const needConfirm = await api('/api/sheet', { action: 'delete', name: S2 }, 'POST')
    check('不带 confirm 时明确回「尚未删除」',
        needConfirm.ok && needConfirm.result?.needsConfirm === true && needConfirm.result?.deleted === false,
        JSON.stringify(needConfirm).slice(0, 200))

    const delOne = await api('/api/sheet', { action: 'delete', name: S2, confirm: true, backup: false }, 'POST')
    check('删除工作表立即返回（不再 15 秒超时）', delOne.ok && delOne.ms < 3000,
        `${delOne.ms} ${JSON.stringify(delOne).slice(0, 200)}`)
    if (delOne.result?.deferred) {
        console.log('  ⚠ WPS 会弹「确认删除」对话框，点是即可；这是 WPS 的限制，本次已改为先返回结果。')
    }
    const sheetsAfter = await api('/api/sheets', null, 'GET')
    check('副本表已消失', !(sheetsAfter.result?.allSheets || []).includes(S2),
        JSON.stringify(sheetsAfter.result?.allSheets))

    const delThree = await api('/api/sheet', { action: 'delete', name: '__清洗__', confirm: true, backup: false })
    check('删除清洗测试表', delThree.ok && delThree.result?.deleted === '__清洗__', JSON.stringify(delThree).slice(0, 160))

    const delTwo = await api('/api/sheet', { action: 'delete', name: S, confirm: true, backup: false })
    check('删除主测试表', delTwo.ok && delTwo.result?.deleted === S, JSON.stringify(delTwo).slice(0, 160))

    // 排序/去重会留下 _备份_*：真机验收跑完必须清干净，否则用户表里全是噪音
    const cleanBk = await api('/api/cleanup-backups', { keep: 0, dryRun: false })
    check('清理本次产生的备份表', cleanBk.ok, JSON.stringify(cleanBk).slice(0, 200))

    // 汇总
    console.log('\n' + '='.repeat(46))
    console.log(`  通过 ${pass} 项，失败 ${fail} 项`)
    if (slow.length) {
        console.log('  慢请求（>400ms）：' + slow.map((x) => `${x.path} ${x.ms}ms`).join('，'))
    }
    console.log('='.repeat(46))
    process.exit(fail ? 1 : 0)
}

main().catch((e) => {
    console.error('\n[real] 中断：', e?.message || e)
    process.exit(1)
})
