/**
 * probe-template.mjs —— 子 agent 实测骨架（复制成 probe-r1.mjs … probe-r5.mjs 再用）
 *
 * 规则：
 *  1) 只允许改 bench/ 下的文件，禁止改 src/ 与 server/。
 *  2) 以「真实用户/上层 agent」的姿势调用工具：run.__run('工具名', 参数)。
 *  3) 目标是找坑，不是找通过：报错含糊、静默写错簿、必须多轮试错都算 bug。
 *
 * 运行：node bench/probe-rN.mjs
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

/* ===== 场景开始 ===== */
const log = (label, v) => console.log(`\n### ${label}\n` + JSON.stringify(v, null, 2).slice(0, 1200))

const steps = []
const step = async (name, fn) => {
    try {
        const r = await fn()
        steps.push({ name, ok: true })
        log(`OK  ${name}`, r)
    } catch (e) {
        steps.push({ name, ok: false, err: String(e.message || e) })
        log(`ERR ${name}`, String(e.message || e))
    }
}

await step('1 写种子数据', () => run.__run('write_range', {
    address: '[学院A.xlsx]行管!A1',
    value: [['序号', '姓名', '状态', '人数'], [1, 'a', '在', 3], [2, 'b', '走', 5]]
}))

await step('2 两本簿都有「汇总」，裸表名写哪儿', () => run.__run('write_range', {
    address: '汇总!A1', value: [['试写']]
}))

/* ===== 场景结束 ===== */

console.log('\n=== 汇总 ===')
console.log(JSON.stringify(steps, null, 2))
