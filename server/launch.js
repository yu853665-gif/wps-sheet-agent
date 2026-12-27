/**
 * launch.js —— 以完全脱离的方式启动服务（单实例安全）
 *
 * 为什么要这一步：
 *   加载项页面由本地服务提供，服务必须在任何时候都在运行。
 *
 *   注意一个 Windows 编码陷阱：
 *   cmd.exe 按系统 ANSI 代码页（中文系统为 GBK）读取 .bat 文件与路径，
 *   而部分用户目录含中文，经 cmd 传递时会被误解码成乱码，
 *   导致后续操作指向不存在的目录。
 *
 *   因此这里不经过 cmd.exe，直接用 Node spawn 启动 watchdog.js：
 *   路径由 Node 以 UTF-16 语义传递，不存在编码问题。
 *
 *   单实例保护：若已有存活的 watchdog，不再重复拉起、也不覆写 SUP_PID_FILE，
 *   避免连续执行 launch/start 导致 PID 文件被秒退实例污染。
 *
 * 用法：node server/launch.js [--port 8787]
 */

import { spawn } from 'node:child_process'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { existsSync, mkdirSync, openSync, closeSync, unlinkSync } from 'node:fs'
import { LOG_DIR, LOG_FILE, STOP_FLAG, SUP_PID_FILE, LOCK_FILE, resolvePort, resolveHost } from './paths.js'
import { readPid, isPidAlive as isAlive } from './utils.js'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = join(__dirname, '..')

const PORT = resolvePort()
const HOST = resolveHost()

if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })

// 清掉「用户主动停止」闸门：能走到 launch 就说明现在就是要它跑
try {
    if (existsSync(STOP_FLAG)) unlinkSync(STOP_FLAG)
} catch { /* ignore */ }

// 已有存活 watchdog 时直接复用，绝不覆写 PID 文件或拉起第二个实例
const existingSup = readPid(SUP_PID_FILE) || readPid(LOCK_FILE)
if (isAlive(existingSup)) {
    console.log(`[launch] Watchdog already running, PID ${existingSup} (no duplicate spawned)`)
    console.log(`[launch] URL  : http://127.0.0.1:${PORT}/`)
    console.log(`[launch] Log  : ${LOG_FILE}`)
    process.exit(0)
}

// detached + windowsHide：进程脱离当前进程组，
// 关闭终端或宿主回收都不会带走它。
// 启动的是 watchdog.js 而不是 server.js：它看住 server，挂了立刻拉起、
// 卡死也会重启。PID 文件由 watchdog 在抢到单实例锁后自己原子写入。
const fd = openSync(LOG_FILE, 'a')
const child = spawn(process.execPath, [join(__dirname, 'watchdog.js'), '--port', String(PORT), '--host', HOST], {
    detached: true,
    stdio: ['ignore', fd, fd],
    windowsHide: true,
    cwd: ROOT,
    env: { ...process.env }
})
child.unref()
// Windows 上必须等 'spawn' 事件之后再关句柄：
// 否则子进程可能因没继承到 stdio 而秒退（exit code=5 = ERROR_ACCESS_DENIED），
// 表现就是「服务刚启动就没了，日志一行都没有」。
child.on('spawn', () => { try { closeSync(fd) } catch { /* ignore */ } })
child.on('error', () => { try { closeSync(fd) } catch { /* ignore */ } })

console.log(`[launch] Service started (watchdog), PID ${child.pid}`)
console.log(`[launch] URL  : http://127.0.0.1:${PORT}/`)
console.log(`[launch] Log  : ${LOG_FILE}`)
console.log('[launch] The service runs independently of this session.')
