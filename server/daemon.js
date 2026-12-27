/**
 * daemon.js —— 启动/管理本地服务守护进程（单实例防重复 + 孤儿清理）
 *
 * WPS 加载加载项时需要访问 http://127.0.0.1:8787/，服务不在则页签不显示。
 * 因此服务必须独立于任何终端会话常驻运行。
 *
 * 用法：
 *   node server/daemon.js start     启动（已在健康运行则直接复用，绝不开多份）
 *   node server/daemon.js stop      彻底停止（清看门狗 + 服务 + 孤儿进程，并等待端口释放）
 *   node server/daemon.js restart   先彻底停止再拉起新实例，并等到 /health 就绪
 *   node server/daemon.js status    查看运行状态、进程数、端口健康与日志路径
 *
 * 进程用 detached 启动，完全脱离当前终端与父进程，
 * 关闭命令行窗口不会影响服务。
 */

import { spawnSync } from 'node:child_process'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { existsSync, openSync, closeSync, writeSync, writeFileSync, readFileSync, unlinkSync, mkdirSync } from 'node:fs'
import { LOG_DIR, LOG_FILE, PID_FILE, SUP_PID_FILE, LOCK_FILE, START_LOCK_FILE, STOP_FLAG, resolvePort } from './paths.js'
import { readPid as readPidNum, isPidAlive, probeHealth as probePortHealth } from './utils.js'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = join(__dirname, '..')
const PORT = resolvePort()
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))

const readPid = (file) => readPidNum(file) || null
const isAlive = isPidAlive
const probeHealth = (timeout = 2000) => probePortHealth(PORT, timeout)

/** 等待 /health 应答。 */
async function waitUntilHealthy(timeoutMs = 15000) {
    const deadline = Date.now() + timeoutMs
    while (Date.now() < deadline) {
        const h = await probeHealth(1500)
        if (h && h.ok) return h
        await sleep(300)
    }
    return null
}

/**
 * 结束一棵进程树。
 * Windows 上用 taskkill /T 连子进程一起收掉，防止留下孤儿占端口。
 */
function killTree(pid) {
    if (!pid || pid === process.pid) return
    if (process.platform === 'win32') {
        spawnSync('taskkill', ['/PID', String(pid), '/T', '/F'], { stdio: 'ignore', windowsHide: true })
        return
    }
    try { process.kill(pid, 'SIGTERM') } catch { /* ignore */ }
}

/**
 * 找出「真正在监听这个端口」的进程。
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
 * 扫描当前系统中属于「本项目 + 同端口」的所有 watchdog.js / server.js 进程。
 *
 * 为什么必须扫命令行：
 *   watchdog 本身不监听端口；如果历史上 PID 文件被覆盖或残留了多个看门狗，
 *   仅凭 PID 文件 + 端口扫描根本找不到孤儿 watchdog。
 *   只匹配命令行同时包含本项目路径和对应脚本名的进程，绝不误杀其他 Node 程序。
 */
function findProjectProcesses(port) {
    const out = []
    const rootNorm = ROOT.replace(/\//g, '\\').toLowerCase()
    const parsePort = (cmd) => {
        const m = /--port\s+(\d+)/i.exec(cmd)
        return m ? Number(m[1]) : 8787
    }
    const classify = (pid, cmd) => {
        if (!pid || pid === process.pid) return
        const norm = String(cmd || '').replace(/\//g, '\\').toLowerCase()
        const isWatchdog = norm.includes('\\server\\watchdog.js')
        const isServer = norm.includes('\\server\\server.js')
        if (!isWatchdog && !isServer) return
        // 限定本项目目录，或（无绝对路径时）匹配相对路径 server\watchdog.js / server\server.js
        const sameProject = norm.includes(rootNorm) || !/[a-z]:\\/.test(norm)
        if (!sameProject) return
        const p = parsePort(cmd)
        if (p !== port) return
        out.push({ pid, role: isWatchdog ? 'watchdog' : 'server', port: p })
    }

    try {
        if (process.platform === 'win32') {
            const ps = 'Get-CimInstance Win32_Process -Filter "Name=\'node.exe\'" | ForEach-Object { "$($_.ProcessId)`t$($_.CommandLine)" }'
            const r = spawnSync('powershell', ['-NoProfile', '-Command', ps], {
                encoding: 'utf8',
                windowsHide: true,
                timeout: 8000
            })
            if (r.status === 0 && r.stdout) {
                for (const line of r.stdout.split(/\r?\n/)) {
                    const tab = line.indexOf('\t')
                    if (tab <= 0) continue
                    const pid = Number(line.slice(0, tab).trim())
                    const cmd = line.slice(tab + 1)
                    classify(pid, cmd)
                }
            }
        } else {
            const r = spawnSync('ps', ['-eo', 'pid=,args='], { encoding: 'utf8', timeout: 5000 })
            if (r.status === 0 && r.stdout) {
                for (const line of r.stdout.split(/\r?\n/)) {
                    const m = /^\s*(\d+)\s+(.*)$/.exec(line)
                    if (m) classify(Number(m[1]), m[2])
                }
            }
        }
    } catch { /* 扫描失败时退回 PID 文件 + 端口兜底 */ }
    return out
}

/** 跨进程短锁：防止手快连续双击 start.bat 并发起两份服务。 */
async function withStartLock(fn) {
    if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })
    const deadline = Date.now() + 10000
    let acquired = false
    while (Date.now() < deadline) {
        try {
            const fd = openSync(START_LOCK_FILE, 'wx')
            try { writeSync(fd, `${process.pid}|${Date.now()}`) } finally { closeSync(fd) }
            acquired = true
            break
        } catch (err) {
            if (!err || err.code !== 'EEXIST') break
            let stale = false
            try {
                const raw = readFileSync(START_LOCK_FILE, 'utf8').trim()
                const [pidStr, tsStr] = raw.split('|')
                const pid = Number(pidStr)
                const ts = Number(tsStr) || 0
                if (!isAlive(pid) || (ts > 0 && Date.now() - ts > 25000)) stale = true
            } catch {
                stale = true
            }
            if (stale) {
                try { unlinkSync(START_LOCK_FILE) } catch { /* ignore */ }
                continue
            }
            await sleep(250)
        }
    }
    try {
        return await fn()
    } finally {
        if (acquired) {
            try { unlinkSync(START_LOCK_FILE) } catch { /* ignore */ }
        }
    }
}

/** 启动前清掉闸门，否则看门狗一起来就把自己关掉。 */
function clearStopFlag() {
    if (existsSync(STOP_FLAG)) {
        try { unlinkSync(STOP_FLAG) } catch { /* ignore */ }
    }
}

/** 调用 launch.js 拉起看门狗。 */
function spawnViaLaunch() {
    if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })
    const res = spawnSync(process.execPath, [join(__dirname, 'launch.js'), '--port', String(PORT)], {
        stdio: 'inherit',
        cwd: ROOT
    })
    return res.status === 0
}

/**
 * 彻底停止服务（看门狗 + 服务 + 同端口孤儿进程），并等待端口真正释放。
 *
 * 必须先立闸门 agent-stopped.flag 再杀进程：watchdog 每 3 秒探一次端口，
 * server 每 20 秒探一次看门狗。若直接杀，另一个会立刻把它复活。
 */
async function stop(opt = {}) {
    if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })
    try { writeFileSync(STOP_FLAG, new Date().toISOString(), 'utf8') } catch { /* ignore */ }

    const sup = readPid(SUP_PID_FILE)
    const child = readPid(PID_FILE)
    const lockPid = readPid(LOCK_FILE)
    const targets = new Set()
    for (const p of [sup, child, lockPid]) {
        if (p && p !== process.pid && isAlive(p)) targets.add(p)
    }
    const projPids = new Set(findProjectProcesses(PORT).map((proc) => proc.pid))
    for (const pid of projPids) {
        if (pid !== process.pid) targets.add(pid)
    }
    // 仅终止能确认归属本项目的进程，绝不无条件杀占端口的无关进程
    const foreignPortPids = findPortPids(PORT).filter((p) => p !== process.pid && !targets.has(p))
    if (foreignPortPids.length && !opt.quiet) {
        console.warn(`[daemon] Skipping unrelated process(es) listening on port ${PORT}: ${foreignPortPids.join(', ')}`)
    }

    for (const pid of targets) killTree(pid)

    // 等待本项目相关进程彻底退出，避免紧接着 restart 撞 EADDRINUSE
    let remaining = []
    const deadline = Date.now() + 4500
    let retried = false
    while (Date.now() < deadline) {
        const projLeft = findProjectProcesses(PORT).map((x) => x.pid).filter((p) => p !== process.pid)
        remaining = [...new Set(projLeft)]
        if (remaining.length === 0) break
        if (!retried && Date.now() > deadline - 2500) {
            retried = true
            for (const pid of remaining) killTree(pid)
        }
        await sleep(150)
    }

    for (const f of [PID_FILE, SUP_PID_FILE, LOCK_FILE]) {
        if (existsSync(f)) {
            try { unlinkSync(f) } catch { /* ignore */ }
        }
    }

    const stopped = targets.size > 0
    if (!opt.quiet) {
        if (stopped) {
            console.log(`[daemon] Service stopped (${targets.size} process${targets.size > 1 ? 'es' : ''} terminated; remaining: ${remaining.length})`)
        } else {
            console.log('[daemon] Service is not running')
        }
        if (remaining.length) {
            console.warn(`[daemon] Warning: processes still alive on port ${PORT}: ${remaining.join(', ')}`)
        }
    }
    return { stopped, killedCount: targets.size, remaining }
}

/** 幂等启动服务：已在健康运行则直接复用并清理多余副本，绝不开多份服务。 */
async function start() {
    return withStartLock(async () => {
        clearStopFlag()

        const procs = findProjectProcesses(PORT)
        const watchdogs = procs.filter((p) => p.role === 'watchdog')
        const servers = procs.filter((p) => p.role === 'server')

        // 若历史上存在多个重复 watchdog，先清理多余副本，只留主看门狗
        if (watchdogs.length > 1) {
            const primary = readPid(SUP_PID_FILE) || watchdogs[0].pid
            const extras = watchdogs.filter((w) => w.pid !== primary)
            for (const ex of extras) killTree(ex.pid)
            console.log(`[daemon] Cleaned ${extras.length} duplicate watchdog process(es)`)
        }

        const health = await probeHealth(1500)
        const aliveSup = readPid(SUP_PID_FILE)
        const hasWatchdog = isAlive(aliveSup) || watchdogs.length > 0

        if (health && health.ok) {
            if (!hasWatchdog) {
                console.log(`[daemon] Server already healthy (pid ${health.pid}), starting watchdog to guard it...`)
                spawnViaLaunch()
            } else {
                const wPid = isAlive(aliveSup) ? aliveSup : (watchdogs[0]?.pid ?? '-')
                console.log(`[daemon] Service already running (watchdog ${wPid}, server ${health.pid}, port ${PORT}) -- no duplicate started`)
            }
            return true
        }

        // 端口无应答但存在僵死/残余进程：先清理干净再启动
        if (procs.length > 0 || findPortPids(PORT).length > 0) {
            console.log('[daemon] Found unresponsive/stale service process -- cleaning up before start...')
            await stop({ quiet: true })
            clearStopFlag()
        }

        if (!spawnViaLaunch()) {
            console.error('[daemon] Failed to launch the service.')
            process.exitCode = 1
            return false
        }

        const ready = await waitUntilHealthy(15000)
        if (!ready) {
            console.error(`[daemon] Service started but did not respond on http://127.0.0.1:${PORT}/health within 15s.`)
            process.exitCode = 1
            return false
        }
        const supAfter = readPid(SUP_PID_FILE)
        console.log(`[daemon] Service ready (watchdog ${supAfter ?? '-'}, server ${ready.pid ?? '-'}, port ${PORT})`)
        return true
    })
}

/** 干净重启：先彻底清场，再启动唯一新实例并确认就绪。 */
async function restart() {
    return withStartLock(async () => {
        console.log(`[daemon] Restarting service on port ${PORT}...`)
        await stop({ quiet: false })
        clearStopFlag()
        if (!spawnViaLaunch()) {
            console.error('[daemon] Failed to launch the service after stop.')
            process.exitCode = 1
            return false
        }
        const ready = await waitUntilHealthy(15000)
        if (!ready) {
            console.error(`[daemon] Service did not respond on http://127.0.0.1:${PORT}/health after restart.`)
            process.exitCode = 1
            return false
        }
        const supAfter = readPid(SUP_PID_FILE)
        console.log(`[daemon] Service restarted (watchdog ${supAfter ?? '-'}, server ${ready.pid ?? '-'}, port ${PORT})`)
        return true
    })
}

/** 清晰展示当前单实例状态。 */
async function status() {
    const pid = readPid(PID_FILE)
    const sup = readPid(SUP_PID_FILE)
    const procs = findProjectProcesses(PORT)
    const watchdogs = procs.filter((p) => p.role === 'watchdog')
    const servers = procs.filter((p) => p.role === 'server')
    const portPids = findPortPids(PORT)
    const health = await probeHealth(2000)
    const stoppedFlag = existsSync(STOP_FLAG)

    console.log(`[daemon] Port       : ${PORT}`)
    console.log(`[daemon] State      : ${health && health.ok ? 'RUNNING' : (stoppedFlag ? 'STOPPED (manual stop flag active)' : 'OFFLINE')}`)
    console.log(`[daemon] Watchdog   : ${watchdogs.length ? watchdogs.map((w) => w.pid).join(', ') : (sup && isAlive(sup) ? sup : 'none')} (count=${watchdogs.length || (sup && isAlive(sup) ? 1 : 0)})`)
    console.log(`[daemon] Server     : ${servers.length ? servers.map((s) => s.pid).join(', ') : (pid && isAlive(pid) ? pid : 'none')} (count=${servers.length || (pid && isAlive(pid) ? 1 : 0)})`)
    if (watchdogs.length > 1 || servers.length > 1) {
        console.log('[daemon] WARNING    : Duplicate instances detected! Run "restart.bat" or "stop.bat" to clean up.')
    }
    console.log(`[daemon] Port PIDs  : ${portPids.length ? portPids.join(', ') : 'none'}`)
    console.log(`[daemon] Responding : ${health && health.ok ? `yes (uptime=${health.uptime}s, clients=${health.clients ?? 0})` : 'no'}`)
    console.log(`[daemon] Console    : http://127.0.0.1:${PORT}/admin`)
    console.log(`[daemon] PID file   : ${PID_FILE}`)
    console.log(`[daemon] Log        : ${LOG_FILE}`)
}

const cmd = process.argv.slice(2).find((a) => !a.startsWith('--')) || 'start'

if (cmd === 'start') {
    await start()
} else if (cmd === 'stop') {
    await stop()
} else if (cmd === 'restart') {
    await restart()
} else if (cmd === 'status') {
    await status()
} else {
    console.log('[daemon] Usage: node server/daemon.js [start|stop|restart|status] [--port 8787]')
}
