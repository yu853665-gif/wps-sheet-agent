/**
 * open-wps.js —— 启动 WPS 表格
 *
 * 定位本机 WPS 表格可执行文件并启动。
 * 找不到时给出明确提示，不静默失败。
 *
 * 用法：node server/open-wps.js
 */

import { spawn } from 'node:child_process'
import { existsSync, readdirSync } from 'node:fs'
import { join } from 'node:path'

if (process.platform !== 'win32') {
    console.log('[open-wps] Non-Windows platform detected; please open WPS Spreadsheet manually or preview UI in browser (?mock=1).')
    process.exit(0)
}

/** 动态收集 Windows 下 WPS 常见安装根目录（无硬编码盘符）。 */
function wpsRoots() {
    const roots = []
    const bases = [
        process.env['ProgramFiles(x86)'],
        process.env.ProgramFiles,
        process.env.LOCALAPPDATA ? join(process.env.LOCALAPPDATA, 'Kingsoft') : ''
    ].filter(Boolean)
    for (const b of bases) {
        roots.push(join(b, 'Kingsoft', 'WPS Office'))
        roots.push(join(b, 'Kingsoft', 'office6'))
        roots.push(join(b, 'WPS Office'))
    }
    return [...new Set(roots)]
}

/**
 * 收集所有候选的 et.exe 路径。
 * @returns {string[]}
 */
function candidates() {
    const out = []
    for (const root of wpsRoots()) {
        if (!existsSync(root)) continue
        const direct = join(root, 'et.exe')
        if (existsSync(direct)) out.push(direct)
        try {
            for (const d of readdirSync(root)) {
                if (!/^\d+\./.test(d)) continue
                const p = join(root, d, 'office6', 'et.exe')
                if (existsSync(p)) out.push(p)
            }
        } catch { /* ignore */ }
    }
    return out
}

const list = candidates()

if (!list.length) {
    console.warn('[open-wps] WPS Spreadsheet executable (et.exe) not found')
    console.warn('[open-wps] Please open WPS Spreadsheet manually.')
    process.exit(0)
}

// 优先用版本号最高的
const target = list.sort().reverse()[0]
console.log(`[open-wps] Starting: ${target}`)

try {
    spawn(target, [], { detached: true, stdio: 'ignore' }).unref()
    console.log('[open-wps] Started. If WPS was already open, fully exit it first to load the addon.')
} catch (e) {
    console.warn(`[open-wps] Failed to start: ${e.message}`)
    console.warn('[open-wps] Please open WPS Spreadsheet manually.')
}
