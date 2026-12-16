/**
 * bench/trace.mjs —— 过程容器的摘要文案回归
 *
 * 这一行字是每次任务都会被看到的东西，错了很显眼：
 *   · 「思考 0 轮」这种没有信息量的 0 不该出现；
 *   · 59.6 秒不能写成 0m60s；
 *   · 有失败的一段不能折上 —— 否则要连点两次才看得到原因。
 */
import { fmtSec, traceMetaText, traceSealedOpen, traceTitle, traceDotClass } from '../src/ui/trace.js'

let pass = 0
const fails = []
function ok(cond, name, extra) {
    if (cond) { pass++ } else { fails.push(`${name}${extra ? ` → ${extra}` : ''}`) }
}

/* ---------------- 1. 秒数 ---------------- */
{
    ok(fmtSec(0) === '0.0s', '0 秒写成 0.0s', fmtSec(0))
    ok(fmtSec(1.84) === '1.8s', '一位小数', fmtSec(1.84))
    ok(fmtSec(6.4) === '6.4s', '6.4s', fmtSec(6.4))
    ok(fmtSec(9.9) === '9.9s', '9.9 仍是小数', fmtSec(9.9))
    // 9.95 起取整：再显示一位小数会出现「10.0s」这种不整齐的读数
    ok(fmtSec(9.95) === '10s', '9.95 进位成 10s', fmtSec(9.95))
    ok(fmtSec(47.3) === '47s', '一分钟内取整', fmtSec(47.3))
    ok(fmtSec(60) === '1m', '整分钟', fmtSec(60))
    ok(fmtSec(75) === '1m15s', '一分钟以上用 m:ss', fmtSec(75))
    ok(fmtSec(119.6) === '2m', '59.6 秒舍入成整分，不写成 1m60s', fmtSec(119.6))
    ok(fmtSec(125) === '2m05s', '秒补零', fmtSec(125))
    ok(fmtSec(-3) === '0.0s', '负数不会变成负时长', fmtSec(-3))
    ok(fmtSec('12') === '12s', '字符串也认', fmtSec('12'))
    ok(fmtSec(undefined) === '0.0s', 'undefined 不抛', fmtSec(undefined))
}

/* ---------------- 2. 摘要文案 ---------------- */
{
    ok(traceMetaText({}) === '0.0s', '刚建容器只有时长', traceMetaText({}))
    // 一段只读了两次表的过程，不该出现「思考 0 轮」
    ok(traceMetaText({ steps: 2, seconds: 0.6 }) === '2 步 · 0.6s', '思考 0 轮不出现', traceMetaText({ steps: 2, seconds: 0.6 }))
    const full = traceMetaText({ steps: 9, thinks: 3, seconds: 6.4 })
    ok(full === '9 步 · 思考 3 轮 · 6.4s', '完整摘要', full)
    const bad = traceMetaText({ steps: 9, thinks: 3, seconds: 6.4, fails: 1 })
    ok(bad === '9 步 · 思考 3 轮 · 6.4s · 1 处失败', '失败放在最后', bad)
    // 失败数不是布尔：两处失败要分开数，用户才知道有几处
    ok(traceMetaText({ fails: 2, seconds: 1 }).includes('2 处失败'), '两处失败', traceMetaText({ fails: 2, seconds: 1 }))
    ok(traceMetaText().length > 0, '空参数不抛', traceMetaText())

    // 进行中用短文案：300px 里标题要写下工具名，右半边不能太长
    const live = traceMetaText({ steps: 18, thinks: 1, fails: 1, seconds: 42.6, compact: true })
    ok(live === '18 步 · 43s · 1 失败', '进行中不开思考轮数、失败用短写法', live)
    ok(!live.includes('思考'), '进行中不写思考轮数', live)
    // 结束后要恢复完整信息
    ok(traceMetaText({ steps: 18, thinks: 1, fails: 1, seconds: 42.6 }) === '18 步 · 思考 1 轮 · 43s · 1 处失败',
        '收尾后信息完整', traceMetaText({ steps: 18, thinks: 1, fails: 1, seconds: 42.6 }))
}

/* ---------------- 3. 折叠判定 ---------------- */
{
    ok(traceSealedOpen(0) === false, '没有失败就折上')
    ok(traceSealedOpen(1) === true, '有失败保持展开')
    ok(traceSealedOpen('2') === true, '字符串计数也认')
    ok(traceSealedOpen(-1) === false, '负数当没有失败')
    ok(traceSealedOpen() === false, '不传当 0')
}

/* ---------------- 4. 标题与状态点 ---------------- */
{
    ok(traceTitle({ live: true, lastTool: 'read_range' }) === 'read_range', '进行中显示当前工具名（不带前缀）', traceTitle({ live: true, lastTool: 'read_range' }))
    ok(traceTitle({ live: true }) === '正在思考…', '没有工具时是思考中', traceTitle({ live: true }))
    ok(traceTitle({ live: false }) === '过程', '结束后叫「过程」', traceTitle({}))
    ok(traceTitle({ fails: 1 }) === '过程（有失败）', '有失败要标出来', traceTitle({ fails: 1 }))
    // 失败但还在跑：标题仍报当前工具，否则会误以为已经停了
    ok(traceTitle({ live: true, fails: 1, lastTool: 'write_range' }) === 'write_range',
        '进行中优先于失败标记', traceTitle({ live: true, fails: 1, lastTool: 'write_range' }))

    ok(traceDotClass({ live: true }) === 'tg-dot live', '进行中蓝点')
    ok(traceDotClass({ fails: 1 }) === 'tg-dot bad', '失败红点优先于灰')
    ok(traceDotClass({}) === 'tg-dot', '结束后的灰点')
    // 失败但还在跑：点应该是红的（已经在出错，别等结束才提示）
    ok(traceDotClass({ live: true, fails: 1 }) === 'tg-dot bad', '失败红点优先于进行中')
}

/* ---------------- 结果 ---------------- */
const total = pass + fails.length
if (fails.length) {
    console.log(`\n✗ ${fails.length}/${total} 条未通过：`)
    for (const f of fails) console.log(`  · ${f}`)
    process.exit(1)
} else {
    console.log(`\n✓ 结果：${pass}/${total} 条通过`)
}
