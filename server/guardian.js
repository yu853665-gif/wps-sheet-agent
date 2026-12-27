/**
 * guardian.js —— server ↔ watchdog 双向自愈守护模块
 */

import { spawn } from 'node:child_process'
import { closeSync, existsSync, openSync, readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const __dirname = dirname(fileURLToPath(import.meta.url))

function pidAlive(pid) {
    if (!pid || pid <= 0) return false
    try {
        process.kill(pid, 0)
        return true
    } catch {
        return false
    }
}

/**
 * 创建看门狗双向守护器。
 * @param {object} opt
 * @param {string} opt.logDir
 * @param {string} opt.logFile
 * @param {string} opt.supPidFile
 * @param {string} opt.stopFlag
 * @param {string} opt.projectRoot
 * @param {() => number} opt.getPort
 * @param {() => string} opt.getHost
 * @param {() => string} opt.getToken
 */
export function createGuardian({ logDir, logFile, supPidFile, stopFlag, projectRoot, getPort, getHost, getToken }) {
    let guardFails = 0
    let lastGuardTry = 0
    let timer = null

    function ensureGuardian() {
        if (existsSync(stopFlag)) return
        if (!existsSync(logDir)) return

        let pid = 0
        try {
            pid = Number(readFileSync(supPidFile, 'utf8').trim()) || 0
        } catch {
            pid = 0
        }
        if (pidAlive(pid)) {
            guardFails = 0
            lastGuardTry = 0
            return
        }
        if (guardFails >= 5 && Date.now() - lastGuardTry < 60000) return
        lastGuardTry = Date.now()
        try {
            const out = openSync(logFile, 'a')
            let errFd = out
            try { errFd = openSync(join(logDir, 'agent-spawn.err.log'), 'a') } catch { errFd = out }
            const tok = typeof getToken === 'function' ? String(getToken() || '') : ''
            const child = spawn(process.execPath, [join(__dirname, 'watchdog.js'), '--port', String(getPort()), '--host', String(getHost())], {
                detached: true,
                stdio: ['ignore', out, errFd],
                windowsHide: true,
                cwd: projectRoot,
                env: { ...process.env, ...(tok ? { WPS_AGENT_TOKEN: tok } : {}) }
            })
            child.unref()
            const closeFds = () => {
                try { closeSync(out) } catch { /* ignore */ }
                if (errFd !== out) {
                    try { closeSync(errFd) } catch { /* ignore */ }
                }
            }
            child.on('spawn', closeFds)
            child.on('error', closeFds)
            console.log(`[guard] watchdog was missing — restarted (pid ${child.pid})`)
            setTimeout(() => {
                if (!pidAlive(child.pid)) {
                    guardFails++
                    console.warn(`[guard] watchdog pid ${child.pid} exited immediately (fail #${guardFails}) — will retry`)
                } else {
                    guardFails = 0
                }
            }, 2500).unref()
        } catch (e) {
            guardFails++
            console.warn(`[guard] failed to restart watchdog: ${e.message}`)
        }
    }

    function start(intervalMs = 20000) {
        if (timer) return timer
        timer = setInterval(ensureGuardian, intervalMs)
        timer.unref()
        return timer
    }

    return { ensureGuardian, start }
}
