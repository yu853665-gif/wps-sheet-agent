/**
 * watchdog.js —— 服务看门狗（负责「确保活着」，而不是「我拥有它」）
 *
 * 为什么需要这一层：
 * 本地服务承担两件要命的事 —— 给 WPS 提供加载项页面、给外部 API 提供桥接。
 * 它一旦退出，WPS 页签空白、API 全挂，而用户完全不知道发生了什么
 * （日志里连一行错误都没有：进程是被外部杀掉的，不是抛异常）。
 *
 * 设计要点（这条是踩过坑才定下来的）：
 *   看门狗不看「我拉起的那个子进程是否活着」，而是看「端口是否真的在应答」。
 *   原因是服务可能被别人先启动了（计划任务、启动项、手动 start.bat），
 *   此时看门狗没有子进程，但服务是健康的 —— 早期版本会因此又起一个，
 *   撞端口后反复重启。
 *
 *   所以循环只有三句语义：
 *     1. /health 通 → 什么都不做（不管是誰启动的）；
 *     2. 连续 3 次不通 → 认为卡死，杀掉 PID 文件里那个再拉起；
 *     3. 不通且没有活着的 server → 拉起一个。
 *
 * 与 server.js 的互活：
 *   server 每 20 秒检查一次本文件的 PID 是否还活着，没了就重新拉起。
 *   于是「看门狗被杀」与「server 被杀」互为兜底，任一存活即可自愈。
 *
 * 刹车：
 *   daemon stop 会写 agent-stopped.flag。看到它就说再见，不再重启任何东西 ——
 *   否则用户点了「停止」，几秒后服务又自己起来，非常吓人。
 *
 * 用法：node server/watchdog.js [--port 8787]
 */

import { spawn } from 'node:child_process'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import net from 'node:net'
import { existsSync, mkdirSync, openSync, closeSync, writeFileSync, writeSync, renameSync, unlinkSync } from 'node:fs'
import { LOG_DIR, LOG_FILE, PID_FILE, SUP_PID_FILE, LOCK_FILE, STOP_FLAG, resolvePort, resolveHost } from './paths.js'
import { readPid, isPidAlive as pidAlive, healthOk as checkPortHealth } from './utils.js'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = join(__dirname, '..')
const SERVER = join(__dirname, 'server.js')

const PORT = resolvePort()
const HOST = resolveHost()

if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })

/** 带时间戳写日志（看门狗事件与 server 输出写同一份文件）。 */
const fd = openSync(LOG_FILE, 'a')
const log = (msg) => {
    // 只写文件：本进程 stdout 通常也被重定向到同一份日志，
    // 再 process.stdout.write 一次会让每行出现两遍（排查时极易误判）。
    const line = `[watchdog ${new Date().toISOString().slice(11, 19)}] ${msg}\n`
    try { writeSync(fd, line) } catch { /* ignore */ }
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms))

/* ------------------------------------------------------------------ *
 * 单实例保护
 *
 * 计划任务、启动项、server 的互活逻辑都可能触发启动本文件 —— 三路同时
 * 起两个看门狗的话，谁先谁后无所谓，但多一个进程白占资源，日志也会双写。
 * 因此启动时若已有存活的看门狗，本次直接退出。
 * ------------------------------------------------------------------ */
/*
 * 停止闸门要在写 pid 文件之前看。
 * 定时启动（登录项、start.bat、别的看门狗）都可能在用户 --stop 之后再来一次：
 * 那时起来的看门狗必须原地退出，而且不能把自己的 pid 写进去 ——
 * 否则状态查询会看到一个活不过一秒的「看门狗」，daemon stop 也会杀错对象。
 */
if (existsSync(STOP_FLAG)) {
    log('boot: stop flag present (service was stopped on purpose) — this instance exits')
    process.exit(0)
}

/*
 * 记下是谁把自己拉起来的。排查「服务整个消失」时这一行是唯一线索：
 * 看门狗与 server 被硬杀（任务管理器结束进程树、终端被连带回收）时，
 * 日志里不会有任何退出记录，只能从下一次启动的 ppid 反推来源。
 */
log(`boot: spawned by ppid=${process.ppid}, node=${process.version}, pid=${process.pid}`)
log('boot: checking for an existing watchdog')

/** 原子获取看门狗单实例锁，避免并发启动产生多个 watchdog。 */
function acquireWatchdogLock() {
    for (let attempt = 0; attempt < 3; attempt++) {
        try {
            const lfd = openSync(LOCK_FILE, 'wx')
            try { writeSync(lfd, String(process.pid)) } finally { closeSync(lfd) }
            return true
        } catch (err) {
            if (!err || err.code !== 'EEXIST') return true
            const holder = readPid(LOCK_FILE)
            if (holder && holder !== process.pid && pidAlive(holder)) {
                log(`lock held by alive watchdog (pid ${holder}) — this instance exits`)
                return false
            }
            // 陈旧锁（原进程已退出）：清理后重试一次原子抢锁
            try { unlinkSync(LOCK_FILE) } catch { /* ignore */ }
        }
    }
    return false
}

function releaseWatchdogLock() {
    try {
        if (readPid(LOCK_FILE) === process.pid) unlinkSync(LOCK_FILE)
    } catch { /* ignore */ }
}

const existing = readPid(SUP_PID_FILE)
if (existing && existing !== process.pid && pidAlive(existing)) {
    log(`another watchdog is alive (pid ${existing}) — this instance exits`)
    process.exit(0)
}
if (!acquireWatchdogLock()) {
    process.exit(0)
}
try { writeFileSync(SUP_PID_FILE + '.tmp', String(process.pid), 'utf8'); renameSync(SUP_PID_FILE + '.tmp', SUP_PID_FILE) } catch { /* ignore */ }

log(`watchdog pid=${process.pid}, watching port ${PORT}`)

let stopping = false
let fails = 0
let spawns = 0
let lastSpawnAt = 0

const healthOk = (timeout = 4000) => checkPortHealth(PORT, timeout)

/**
 * 端口是否还在监听。
 *
 * 为什么需要它：/health 超时 ≠ 服务死了。
 * 服务正忙的时候（读 5000 行、填 5000 个公式），Node 的事件循环会被占住，
 * /health 迟迟不回 —— 早版本据此判定「卡死」并 SIGTERM 掉进程，
 * 于是「正在干活的表格」被自己人杀掉（真机上表现为：操作做到一半，整个服务没了）。
 *
 * 端口还在监听 = 进程活着，只是忙；这时绝不能杀，要给它时间。
 */
function portListening(timeout = 1500) {
    return new Promise((resolve) => {
        let done = false
        const finish = (v) => {
            if (done) return
            done = true
            try { sock.destroy() } catch { /* ignore */ }
            resolve(v)
        }
        const sock = net.connect({ host: '127.0.0.1', port: PORT })
        sock.setTimeout(timeout)
        sock.on('connect', () => finish(true))
        sock.on('timeout', () => finish(false))
        sock.on('error', () => finish(false))
    })
}

function spawnServer() {
    lastSpawnAt = Date.now()
    spawns++
    // 关键：把失败计数清零，给新进程一个「启动宽限期」。
    // 不清零的话，之前累计的 fails 会在下一次探活立刻触发「卡死→杀掉」，
    // 新进程还没 listen 完就被自己人干掉 —— 日志里只剩一行行 spawn，
    // 连 server 的启动横幅都看不到，非常难查（真机上就是这样）。
    fails = 0
    const out = openSync(LOG_FILE, 'a')
    // 子进程的 stderr 单独留一份：真机上出现过「spawn 了但一行输出都没有、
    // 几秒后进程就没了」—— 分不清是启动即崩还是被谁杀掉。分开写便于定位。
    let errFd = out
    try { errFd = openSync(join(LOG_DIR, 'agent-spawn.err.log'), 'a') } catch { errFd = out }
    // detached：让 server 成为独立进程，而不是「看门狗的子进程」。
    // 真机上验证过：把看门狗硬杀（TerminateProcess）后，它的子进程会跟着消失，
    // 日志里连一行退出记录都没有。detached 之后两者互不影响，
    // 再配合 server.js 里的 ensureGuardian 互相拉起，才叫真正的双向保险。
    const child = spawn(process.execPath, [SERVER, '--port', String(PORT), '--host', HOST], {
        cwd: ROOT,
        stdio: ['ignore', out, errFd],
        windowsHide: true,
        detached: true,
        env: { ...process.env }
    })
    child.unref()
    /*
     * ⚠ 句柄必须等 'spawn' 事件之后再关。
     *
     * Node 文档明确写着：Windows 上用文件描述符当 stdio 时，
     * 必须在 'spawn' 事件之后关闭，否则子进程可能起不来。
     * 早版本在 spawn() 之后立刻 closeSync(out) —— 竞态窗口很小，
     * 大多数时候没事，偶尔就把子进程掐死在「还没继承完句柄」的那一瞬，
     * 表现为服务毫无征兆地消失、看门狗反复 spawn 全部 exit code=5
     * （5 = Windows 的 ERROR_ACCESS_DENIED）。
     */
    child.on('spawn', () => {
        try { closeSync(out) } catch { /* ignore */ }
        if (errFd !== out) {
            try { closeSync(errFd) } catch { /* ignore */ }
        }
    })
    child.on('error', (e) => {
        try { closeSync(out) } catch { /* ignore */ }
        if (errFd !== out) {
            try { closeSync(errFd) } catch { /* ignore */ }
        }
        log(`spawn server failed: ${e.message}`)
    })
    child.on('exit', (code, signal) => log(`spawned server pid=${child.pid} exited (code=${code}, signal=${signal})`))
    // ⚠ 不要在这里写 PID_FILE。
    // server 自己 listen 成功后才会写，那才是「真正在服务的进程」。
    // 早版本在这里先写了一次，结果：spawn 出一个立刻死掉的子进程时，
    // 它把正在服务的那个 pid 覆盖成了自己的 —— 之后 daemon stop 杀错进程、
    // 看门狗的卡死判定也盯着一个死 pid，非常隐蔽。
    // 不再为本子进程的 exit 事件单独重启：统一由下面的 tick 按「端口是否应答」
    // 判断。否则「子进程退出」与「探活失败」会各重启一次，撞端口。
    log(`server spawned, pid=${child.pid}, port=${PORT} (spawn #${spawns})`)
}

let ticking = false

async function tick() {
    if (stopping || ticking) return
    ticking = true
    try {
        // 用户主动停止 → 不再复活任何东西
        if (existsSync(STOP_FLAG)) {
            log('stop flag detected — shutting down')
            stop('stop flag')
            return
        }

        if (await healthOk()) {
            if (fails) log(`server is answering again (after ${fails} failed probes)`)
            fails = 0
            return
        }

        fails++
        const pid = readPid(PID_FILE)
        let alive = pidAlive(pid)

        /*
         * 先问端口：还在监听就说明进程活着，只是正忙。
         * 这时候绝对不能杀 —— 用户正在表格上操作，杀掉等于把活干到一半掀桌子。
         * 只有端口都没了（进程真死/僵死）才按原节奏清理。
         */
        const listening = await portListening()
        const killAfter = listening ? 15 : 3   // 端口还在 → 给 45 秒；端口没了 → 9 秒

        if (fails >= killAfter && alive) {
            log(`no response for ${fails} probes (port ${listening ? 'listening' : 'closed'}) — killing pid=${pid}`)
            try { process.kill(pid) } catch { /* ignore */ }
            await sleep(600)
            alive = false
            fails = 2
        }

        // 起得太密会撞端口：4 秒内只尝试一次
        if (Date.now() - lastSpawnAt < 4000) return
        // 刚启动还没 listen 完，再给它时间
        if (alive && fails < 3) return

        spawnServer()
    } finally {
        ticking = false
    }
}

function stop(reason) {
    if (stopping) return
    stopping = true
    log(`shutting down (${reason})`)
    // 不动 server：它是独立进程，daemon stop 会自己收掉。
    // 若确实需要连服务一起停，由 daemon.js 按 PID 文件处理。
    setTimeout(() => process.exit(0), 200)
}

process.on('SIGTERM', () => stop('SIGTERM'))
process.on('SIGINT', () => stop('SIGINT'))
process.on('uncaughtException', (e) => log(`uncaughtException: ${e?.stack || e}`))
process.on('unhandledRejection', (e) => log(`unhandledRejection: ${e?.stack || e}`))
process.on('exit', (code) => {
    releaseWatchdogLock()
    log(`watchdog exiting, code=${code}`)
})

// 先探一次：服务已由别处启动时，本进程只做监控，不重复拉起
tick()
setInterval(tick, 3000)
