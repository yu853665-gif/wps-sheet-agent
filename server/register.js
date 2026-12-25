/**
 * register.js —— 把加载项注册到 WPS
 *
 * 生成 %APPDATA%\kingsoft\wps\jsaddons\publish.xml，
 * 让 WPS 从本地 HTTP 服务加载加载项。
 *
 * 为什么用 http:// 而不是本地目录：
 *   离线插件以 file:// 加载时，浏览器同源策略会拦截 ES 模块的 import，
 *   也会拒绝连接 WebSocket（origin 为 null）。走 http:// 可一次性解决，
 *   并且让加载项与 REST API 同源。
 *
 * 用法：
 *   node server/register.js              # 注册到默认地址 127.0.0.1:8787
 *   node server/register.js --port 9000
 *   node server/register.js --uninstall  # 移除注册
 */

import { writeFileSync, existsSync, mkdirSync, unlinkSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { spawn } from 'node:child_process'
import { LOG_DIR } from './paths.js'

const __dirname = dirname(fileURLToPath(import.meta.url))

/** 插件标识（表格插件 + 文字插件共用同一个本地服务地址）。 */
const PLUGIN_NAME = 'WpsSheetAgent'
const WORD_PLUGIN_NAME = 'WpsWordAgent'
const PLUGIN_TYPE = 'et'

/** 解析参数。 */
function parseArgs(argv) {
    const out = { port: 8787, host: '127.0.0.1', uninstall: false, launch: false, onlyEt: false, onlyWps: false }
    for (let i = 2; i < argv.length; i++) {
        const a = argv[i]
        if (a === '--port' || a === '-p') out.port = Number(argv[++i])
        else if (a === '--host') out.host = argv[++i]
        else if (a === '--uninstall' || a === '-u') out.uninstall = true
        else if (a === '--launch' || a === '-l') out.launch = true
        else if (a === '--only-et') out.onlyEt = true
        else if (a === '--only-wps') out.onlyWps = true
    }
    return out
}

const args = parseArgs(process.argv)

/** publish.xml 所在目录（= 加载项注册目录，与日志同处）。 */
const jsaddonsDir = LOG_DIR
const publishXml = join(jsaddonsDir, 'publish.xml')
// 与 publish.xml 同时写入的第二份注册文件。必须在 --uninstall 分支之前声明：
// 早版本把它声明在分支之后，--uninstall 一跑就是
// 「ReferenceError: Cannot access 'jspluginsXml' before initialization」，一条都删不掉。
const jspluginsXml = join(jsaddonsDir, 'jsplugins.xml')

if (args.uninstall) {
    let removed = false
    for (const f of [publishXml, jspluginsXml]) {
        if (existsSync(f)) {
            unlinkSync(f)
            console.log(`[register] Removed: ${f}`)
            removed = true
        }
    }
    if (!removed) console.log('[register] No registration file found, nothing to remove')
    process.exit(0)
}

if (!existsSync(jsaddonsDir)) {
    mkdirSync(jsaddonsDir, { recursive: true })
    console.log(`[register] Created directory: ${jsaddonsDir}`)
}

/**
 * 注册内容。
 * url 指向本地服务的根路径，服务端会托管加载项的静态资源。
 * 末尾保留斜杠，WPS 拼接 "ribbon.xml" 时不会丢分隔符。
 */
const regNodes = []
if (!args.onlyWps) {
    regNodes.push(`    <jspluginonline name="${PLUGIN_NAME}" type="${PLUGIN_TYPE}" url="http://${args.host}:${args.port}/" debug="" enable="enable_dev" install="null" customDomain=""/>`)
}
if (!args.onlyEt) {
    regNodes.push(`    <jspluginonline name="${WORD_PLUGIN_NAME}" type="wps" url="http://${args.host}:${args.port}/" debug="" enable="enable_dev" install="null" customDomain=""/>`)
}
const xml = `<?xml version="1.0" encoding="UTF-8"?>
<jsplugins>
${regNodes.join('\n')}
</jsplugins>
`

writeFileSync(publishXml, xml, 'utf8')

/**
 * 同步写一份 jsplugins.xml（xml 模式的注册文件）。
 *
 * WPS 的两种加载项注册方式：
 *   - publish.xml    —— 推荐方式
 *   - jsplugins.xml  —— 即时生效，且部分版本读取此文件
 * 两份都写，任一被读取都能注册成功。
 */
writeFileSync(jspluginsXml, xml, 'utf8')

console.log('[register] Addon registered')
console.log(`  publish.xml   : ${publishXml}`)
console.log(`  jsplugins.xml : ${jspluginsXml}`)
console.log(`  Load URL     : http://${args.host}:${args.port}/`)
console.log('')
console.log('  1. Start the service : node server/daemon.js start')
console.log('  2. Fully exit WPS Office, then reopen it to see the tab')

/* 可选：直接唤起 WPS 表格（仅 Windows） */
if (args.launch) {
    if (process.platform !== 'win32') {
        console.log('\n  [register] Non-Windows platform: skip launching et.exe.')
    } else {
        const candidates = []
        const roots = []
        for (const base of [process.env['ProgramFiles(x86)'], process.env.ProgramFiles, process.env.LOCALAPPDATA].filter(Boolean)) {
            roots.push(join(base, 'Kingsoft', 'WPS Office'))
            roots.push(join(base, 'WPS Office'))
        }
        try {
            const { readdirSync } = await import('node:fs')
            for (const root of [...new Set(roots)]) {
                if (!existsSync(root)) continue
                candidates.push(join(root, 'office6', 'et.exe'))
                for (const d of readdirSync(root)) {
                    if (/^\d+\./.test(d)) {
                        candidates.push(join(root, d, 'office6', 'et.exe'))
                    }
                }
            }
        } catch { /* ignore */ }

        const target = candidates.find((p) => existsSync(p))
        if (target) {
            console.log(`\n  Starting WPS Spreadsheet: ${target}`)
            try {
                spawn(target, [], { detached: true, stdio: 'ignore' }).unref()
                console.log('  Started. If WPS was already open, fully exit it first to load the addon.')
            } catch (e) {
                console.warn(`  Failed to start: ${e.message}. Please open WPS manually.`)
            }
        } else {
            console.warn('  et.exe not found. Please open WPS Spreadsheet manually.')
        }
    }
}
