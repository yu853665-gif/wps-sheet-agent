/**
 * tail.js —— 打印日志最后 N 行
 *
 * 为什么单独写一个：
 *   bat 里想看日志尾部只能靠 `powershell Get-Content -Tail`，
 *   而在部分环境里 PowerShell 被安全策略限制、或被重定向到别处，
 *   出错时反而看不到任何线索（最需要日志的时候偏偏没有）。
 *   用 node 读，路径含中文也不会有编码问题。
 *
 * 用法：node server/tail.js [--lines 15] [--file <path>]
 */

import { readFileSync, existsSync } from 'node:fs'
import { LOG_FILE } from './paths.js'

function arg(name, fallback) {
    const i = process.argv.indexOf(name)
    if (i >= 0 && process.argv[i + 1]) return process.argv[i + 1]
    return fallback
}

const lines = Math.max(1, Number(arg('--lines', '15')) || 15)
const file = arg('--file', LOG_FILE)

if (!existsSync(file)) {
    console.log(`[tail] log not found: ${file}`)
    process.exit(0)
}

try {
    const all = readFileSync(file, 'utf8').split(/\r?\n/)
    // 末尾常有一个空行，先丢掉再取 N 行
    while (all.length && all[all.length - 1] === '') all.pop()
    const from = Math.max(0, all.length - lines)
    console.log(`[tail] ${file} (last ${all.length - from} of ${all.length} lines)`)
    console.log(all.slice(from).join('\n'))
} catch (e) {
    console.log(`[tail] failed to read: ${e.message}`)
}
