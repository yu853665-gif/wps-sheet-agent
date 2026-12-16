/**
 * daemon.js —— 启动/管理本地服务守护进程
 *
 * WPS 加载加载项时需要访问 http://127.0.0.1:8787/，服务不在则页签不显示。
 * 因此服务必须独立于任何终端会话常驻运行。
 *
 * 用法：
 *   node server/daemon.js start     启动（已在运行则忽略）
 *   node server/daemon.js stop      停止
 *   node server/daemon.js status    查看状态
 *   node server/daemon.js restart   重启
 *
 * 进程用 detached 启动，完全脱离当前终端与父进程，
 * 关闭命令行窗口不会影响服务。
 */

import { spawnSync } from 'node:child_process'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { existsSync, writeFileSync, readFileSync, unlinkSync, mkdirSync } from 'node:fs'
import { LOG_DIR, LOG_FILE, PID_FILE, SUP_PID_FILE, STOP_FLAG, resolvePort } from './paths.js'

const __dirname = dirname(fileURLToPath(import.meta.url))
const SERVER = join(__dirname, 'server.js')

const PORT = resolvePort()

/** 读取 pid 文件里的进程号（文件不存在/内容损坏都返回 null）。 */
function readPid(file) {
    if (!existsSync(file)) return null
    try {
        const pid = Number(readFileSync(file, 'utf8').trim())
        return pid > 0 ? pid : null
    } catch {
        return null
    }
}

/** 检查进程是否存活。 */
function isAlive(pid) {
    if (!pid) return false
    try {
        process.kill(pid, 0)
        return true
    } catch {
        return false
    }
}

/** 异步检查服务是否在响应。 */
async function probe() {
    try {
        const res = await fetch(`http://127.0.0.1:${PORT}/health`, {
            signal: AbortSignal.timeout(2000)
        })
        return res.ok
    } catch {
        return false
    }
}

/** 启动服务。 */
function start() {
    if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })

    // 统一走 launch.js：它处理了 Windows 下 cmd.exe 的 ANSI 编码问题
    const res = spawnSync(process.execPath, [join(__dirname, 'launch.js'), '--port', String(PORT)], {
        stdio: 'inherit',
        cwd: join(__dirname, '..')
    })
    if (res.status !== 0) {
        console.error('[daemon] Failed to launch the service.')
        process.exitCode = 1
    }
}

/**
 * 结束一棵进程树。
 *
 * Windows 上 process.kill() 只能干掉单个 PID，而且 server 是看门狗的子进程：
 * 只杀看门狗会留下孤儿 server 占着 8787 端口，下次启动直接 EADDRINUSE。
 * 所以这里用 taskkill /T 连子进程一起收掉。
 */
function killTree(pid) {
    if (!pid) return
    if (process.platform === 'win32') {
        spawnSync('taskkill', ['/PID', String(pid), '/T', '/F'], { stdio: 'ignore' })
        return
    }
    try { process.kill(pid, 'SIGTERM') } catch { /* ignore */ }
}

/**
 * 找出「真正在监听这个端口」的进程。
 *
 * 为什么需要：PID 文件可能过期或被覆盖（某个刚起来就退出的进程写了一次），
 * 此时 daemon stop 会去杀一个不存在的 pid，而真正占着 8787 的进程继续跑 ——
 * 用户看到的就是「点了停止，服务还在」。以端口为准最稳。
 */
function findPortPids(port) {
    const pids = new Set()
    try {
        if (process.platform === 'win32') {
            const r = spawnSync('netstat', ['-ano'], { encoding: 'utf8', windowsHide: true, timeout: 8000 })
            for (const line of String(r.stdout || '').split(/\r?\n/)) {
                if (!/LISTENING/i.test(line)) continue
                if (!new RegExp(':' + port + '\\s').test(line)) continue
                const pid = Number(line.trim().split(/\s+/).pop())
                if (pid > 0) pids.add(pid)
            }
        } else {
            const r = spawnSync('lsof', ['-ti', `:${port}`], { encoding: 'utf8', timeout: 5000 })
            for (const line of String(r.stdout || '').split(/\r?\n/)) {
                const pid = Number(line.trim())
                if (pid > 0) pids.add(pid)
            }
        }
    } catch { /* 端口探测不可用就算了 */ }
    return [...pids]
}

/**
 * 停止服务（看门狗 + 子进程）。
 *
 * 必须先立闸门 agent-stopped.flag 再杀进程：watchdog 每 3 秒探一次端口，
 * server 每 20 秒探一次看门狗。若直接杀，另一个会立刻把它复活 ——
 * 用户点了「停止」，服务几秒后又自己起来，非常吓人。
 */
function stop() {
    try { writeFileSync(STOP_FLAG, new Date().toISOString(), 'utf8') } catch { /* ignore */ }
    const sup = readPid(SUP_PID_FILE)
    const child = readPid(PID_FILE)
    let stopped = false

    if (sup && isAlive(sup)) {
        killTree(sup)
        stopped = true
    }
    if (child && isAlive(child)) {
        killTree(child)
        stopped = true
    }
    // 兜底：PID 文件可能过期，直接按端口找真正在服务的进程
    for (const pid of findPortPids(PORT)) {
        if (pid === process.pid) continue
        killTree(pid)
        stopped = true
    }

    console.log(stopped ? `[daemon] Service stopped (watchdog ${sup ?? '-'}, server ${child ?? '-'})` : '[daemon] Service is not running')
    for (const f of [PID_FILE, SUP_PID_FILE]) {
        if (existsSync(f)) {
            try { unlinkSync(f) } catch { /* ignore */ }
        }
    }
}

const cmd = process.argv.slice(2).find((a) => !a.startsWith('--')) || 'start'

/** 启动前清掉闸门，否则看门狗一起来就把自己关掉。 */
function clearStopFlag() {
    if (existsSync(STOP_FLAG)) {
        try { unlinkSync(STOP_FLAG) } catch { /* ignore */ }
    }
}

if (cmd === 'start') {
    clearStopFlag()
    const sup = readPid(SUP_PID_FILE)
    const pid = readPid(PID_FILE)
    if ((sup && isAlive(sup)) || (pid && isAlive(pid))) {
        console.log(`[daemon] Service already running (watchdog ${sup ?? '-'}, server ${pid ?? '-'})`)
        // 进程活着不代表端口在应答（可能卡死），交给 watchdog 探活处理
        probe().then((ok) => {
            if (!ok) console.log('[daemon] Warning: process alive but not responding; watchdog should restart it shortly.')
        })
    } else {
        start()
    }
} else if (cmd === 'stop') {
    stop()
} else if (cmd === 'restart') {
    stop()
    setTimeout(() => { clearStopFlag(); start() }, 600)
} else if (cmd === 'status') {
    const pid = readPid(PID_FILE)
    const alive = isAlive(pid)
    const sup = readPid(SUP_PID_FILE)
    console.log(`[daemon] PID file : ${PID_FILE}`)
    console.log(`[daemon] Watchdog : ${sup ?? 'none'} ${sup && isAlive(sup) ? '(alive)' : ''}`)
    console.log(`[daemon] Server   : ${pid ?? 'none'}`)
    console.log(`[daemon] Alive    : ${alive ? 'yes' : 'no'}`)
    probe().then(ok => {
        console.log(`[daemon] Responding: ${ok ? 'yes' : 'no'}`)
        console.log(`[daemon] Log      : ${LOG_FILE}`)
    })
} else {
    console.log('[daemon] Usage: node server/daemon.js [start|stop|restart|status]')
}
