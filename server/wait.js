/**
 * wait.js —— 等本地服务真正开始应答
 *
 * 为什么要单独一步：
 * `daemon start` 只保证“进程起来了”，不等于“端口在listen”。
 * 以前 start.bat 接着就去注册、开 WPS，WPS 打开瞬间去拉加载项页面时
 * 服务可能还没就绪，于是页签空白、面板不连——看起来像“插件坏了”。
 *
 * 用法：node server/wait.js [--port 8787] [--timeout 15000]
 * 退出码：0 就绪，1 超时
 */

import { existsSync, readFileSync } from 'node:fs'
import { PID_FILE, resolvePort } from './paths.js'

function arg(name, fallback) {
    const i = process.argv.indexOf(name)
    if (i >= 0 && process.argv[i + 1]) return process.argv[i + 1]
    return fallback
}

const PORT = resolvePort()
const TIMEOUT = Number(arg('--timeout', 15000))

function readPid() {
    if (!existsSync(PID_FILE)) return 0
    try {
        const pid = Number(readFileSync(PID_FILE, 'utf8').trim())
        return pid > 0 ? pid : 0
    } catch {
        return 0
    }
}

/**
 * 进程「死透了」的判定。
 *
 * 只认「本次等待期间新写进来的 pid」。pid 文件在 start.bat 里几乎总是过期的：
 * 它先 stop 旧服务（旧 pid 留在文件里），再启动新服务，而新服务要listen 成功
 * 才会写自己的 pid —— 中间这零点几秒，文件里躺着一个已经不存在的进程号。
 * 早版本据此直接判「服务启动前就退出了」并返回 1，start.bat 跟着报错退出，
 * 可服务其实几百毫秒后就起来了（真机：等待脚本报失败，/health 却是好的）。
 */
const pidAtStart = readPid()
function diedDuringWait() {
    const pid = readPid()
    if (!(pid > 0) || pid === pidAtStart) return false
    try {
        process.kill(pid, 0)
        return false
    } catch {
        return true
    }
}

async function main() {
    const started = Date.now()
    while (Date.now() - started < TIMEOUT) {
        try {
            const res = await fetch(`http://127.0.0.1:${PORT}/health`, {
                signal: AbortSignal.timeout(1500)
            })
            if (res.ok) {
                const info = await res.json()
                console.log(`[wait] ready after ${Date.now() - started}ms (clients=${info.clients})`)
                return 0
            }
        } catch { /* 还没起来 */ }

        if (diedDuringWait()) {
            console.error('[wait] service process exited before listening')
            return 1
        }
        await new Promise((r) => setTimeout(r, 300))
    }
    console.error(`[wait] timeout after ${TIMEOUT}ms`)
    return 1
}

main().then((code) => process.exit(code))
