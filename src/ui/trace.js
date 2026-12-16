/**
 * 过程容器的纯逻辑：一段过程折成一行，这一行写什么、什么时候不折。
 *
 * 单独成模块的两个理由：
 *   ① 这行字是用户每次任务都要看的东西，值得有回归（bench/trace.mjs）；
 *   ② 预览页 import 同一份实现，设计稿与真实渲染才不会慢慢跑偏
 *      （之前手写过一份假 meta，改了一边忘了另一边）。
 */

/**
 * 秒数。10 秒内保留一位小数（读数在跳，说明还在跑），
 * 之后取整（没人关心 47.3 秒），超过一分钟用 m:ss。
 */
export function fmtSec(sec) {
    const s = Math.max(0, Number(sec) || 0)
    if (s < 9.95) return `${s.toFixed(1)}s`
    if (s < 59.95) return `${Math.round(s)}s`
    const m = Math.floor(s / 60)
    const r = Math.round(s - m * 60)
    // 59.6 秒会被舍入成 60，别写成 0m60s；整分钟也不写 1m00s
    if (r === 60) return `${m + 1}m`
    if (r === 0) return `${m}m`
    return `${m}m${String(r).padStart(2, '0')}s`
}

/**
 * 摘要右半边：`9 步 · 思考 3 轮 · 6.4s · 1 处失败`。
 *
 * 步数与思考轮数只在非零时出现 —— 一段只读了两次表的过程不该写成
 * 「2 步 · 思考 0 轮」，那个 0 没有任何信息量。时长永远有，它是「还在跑」的证据。
 */
export function traceMetaText({ steps = 0, thinks = 0, fails = 0, seconds = 0, compact = false } = {}) {
    const bits = []
    if (steps > 0) bits.push(`${steps} 步`)
    /*
     * 进行中用短文案。
     *
     * 300px 的面板里，标题要写下当前工具名，右半边再摆
     * 「18 步 · 思考 1 轮 · 43s · 1 处失败」，两边一起被挤成省略号，
     * 结果最关键的那个工具名先看不见了。进行中只留「步数 · 秒数 · 失败数」；
     * 思考轮数这类统计等收尾时再说。
     */
    if (!compact && thinks > 0) bits.push(`思考 ${thinks} 轮`)
    bits.push(fmtSec(seconds))
    if (fails > 0) bits.push(compact ? `${fails} 失败` : `${fails} 处失败`)
    return bits.join(' · ')
}

/**
 * 一段过程结束时，时间线要不要保持展开。
 *
 * 有失败就展开：错误卡片自己已经自动展开了，容器再折上，
 * 用户得先点开容器、再点开那张卡 —— 两步才看得到原因。
 */
export function traceSealedOpen(fails = 0) {
    return Number(fails) > 0
}

/**
 * 那一行的标题：进行中报当前工具名，结束后说它是「过程」。
 *
 * 进行中不再写「正在执行 xxx」：呼吸的蓝点 + 在跳的秒数已经说明它在跑，
 * 前缀只是把工具名挤没了。窄面板里一字之差就是省略号。
 */
export function traceTitle({ fails = 0, live = false, lastTool = '' } = {}) {
    if (live) return lastTool || '正在思考…'
    return fails ? '过程（有失败）' : '过程'
}

/** 状态点：进行中蓝（呼吸）、有失败红、正常灰。 */
export function traceDotClass({ fails = 0, live = false } = {}) {
    if (fails > 0) return 'tg-dot bad'
    return live ? 'tg-dot live' : 'tg-dot'
}
