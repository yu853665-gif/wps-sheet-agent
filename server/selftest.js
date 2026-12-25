/**
 * selftest.js —— 核心逻辑自检总入口
 *
 * 按领域拆分为 tests/unit/*.mjs，支持全量运行或按套件过滤：
 *   node server/selftest.js                # 跑全部 5 组单元测试
 *   node server/selftest.js --only visual  # 仅跑文件名含 visual 的套件
 */

import { readFileSync } from 'node:fs'
import { estimateTokens, ContextBudget, truncateToolResult, TARGET_LIMIT } from '../src/core/budget.js'
import { matchSkills, renderSkills } from '../src/core/skills.js'
import {
    selectTools, TOOL_SCHEMAS, TOOL_NAMES, createToolRunner,
    isReadOnlyTool, isMutatingCall, isDestructiveCall
} from '../src/core/tools.js'
import { evaluate } from '../src/core/calc.js'
import { makeWpsApp } from './fakewps.js'

let pass = 0
let fail = 0

/** 十六进制 RGB -> BGR 数值（与 sheet.js 内部一致，用于断言颜色）。 */
const toBgrTest = (hex) => {
    const v = String(hex).replace('#', '')
    const r = parseInt(v.slice(0, 2), 16)
    const g = parseInt(v.slice(2, 4), 16)
    const b = parseInt(v.slice(4, 6), 16)
    return (b << 16) | (g << 8) | r
}

/** 断言。 */
function check(name, cond, detail) {
    if (cond) {
        pass++
        console.log(`  ✓ ${name}`)
    } else {
        fail++
        console.log(`  ✗ ${name}${detail ? ` — ${detail}` : ''}`)
    }
}

const bootWps = makeWpsApp({ sheetNames: ['Sheet1', '汇总'], docName: '测试.xlsx' })
globalThis.window = bootWps.window
const sheetApi = (await import('../src/core/sheet.js')).default
const { SheetAgent, BASE_SYSTEM_PROMPT } = await import('../src/core/agent.js')

const ctx = {
    check, makeWpsApp, toBgrTest, readFileSync,
    estimateTokens, ContextBudget, truncateToolResult, TARGET_LIMIT,
    matchSkills, renderSkills, selectTools, TOOL_SCHEMAS, TOOL_NAMES,
    createToolRunner, isReadOnlyTool, isMutatingCall, isDestructiveCall,
    evaluate, SheetAgent, BASE_SYSTEM_PROMPT, sheetApi
}

const SUITES = [
    '01-sheet-core.mjs',
    '02-sheet-advanced.mjs',
    '03-visual-and-word.mjs',
    '04-agent-tx-small-model.mjs',
    '05-harness-audit-latest.mjs'
]

const onlyIdx = process.argv.indexOf('--only')
const onlyFilter = onlyIdx >= 0 ? String(process.argv[onlyIdx + 1] || '').toLowerCase() : ''

for (const name of SUITES) {
    if (onlyFilter && !name.toLowerCase().includes(onlyFilter)) continue
    const mod = await import(`../tests/unit/${name}`)
    await mod.run(ctx)
}

console.log('\n' + '='.repeat(46))
console.log(`  通过 ${pass} 项，失败 ${fail} 项`)
console.log('='.repeat(46) + '\n')
process.exit(fail === 0 ? 0 : 1)
