/**
 * paths.js —— 运行时路径与端口的唯一出处
 *
 * 为什么单独一份：
 *   `agent-server.log` / `agent-server.pid` / `agent-watchdog.pid` /
 *   `agent-stopped.flag` 这四个文件名原先在 server.js、daemon.js、watchdog.js、
 *   install-task.js、launch.js、tail.js 里各写了一遍，端口解析也复制了四份。
 *   任何一处改动（换目录、改文件名）都会让两个进程指向不同的文件 ——
 *   表现成「服务明明活着，daemon stop 却说没在跑」这类极难排查的现象。
 *
 *   这里只放常量与纯函数，不 import 任何本项目的模块，避免出现循环依赖。
 */

import { join } from 'node:path'
import { homedir } from 'node:os'

/**
 * WPS 加载项注册目录，日志与 PID 都落在这里（便于用户自己找）。
 * 跨平台适配：Windows 走 %APPDATA%\kingsoft\wps\jsaddons；
 * macOS / Linux（开发预览环境）回落到系统标准应用数据目录。
 */
function resolveLogDir() {
    if (process.platform === 'win32') {
        const base = process.env.APPDATA || join(homedir(), 'AppData', 'Roaming')
        return join(base, 'kingsoft', 'wps', 'jsaddons')
    }
    if (process.platform === 'darwin') {
        return join(homedir(), 'Library', 'Application Support', 'wps-sheet-agent')
    }
    const xdg = process.env.XDG_DATA_HOME || join(homedir(), '.local', 'share')
    return join(xdg, 'wps-sheet-agent')
}

export const LOG_DIR = resolveLogDir()

/** 服务日志：watchdog、server、launch 写的是同一份。 */
export const LOG_FILE = join(LOG_DIR, 'agent-server.log')

/** 真正干活的 server 进程 PID（watchdog 写）。 */
export const PID_FILE = join(LOG_DIR, 'agent-server.pid')

/** 看门狗自己的 PID（daemon/install-task 据此结束整棵进程树）。 */
export const SUP_PID_FILE = join(LOG_DIR, 'agent-watchdog.pid')

/** 看门狗单实例互斥锁（防止并发启动产生多个 watchdog）。 */
export const LOCK_FILE = join(LOG_DIR, 'agent-watchdog.lock')

/** 启动/重启操作互斥锁（防止连续双击 start.bat 并发起多份服务）。 */
export const START_LOCK_FILE = join(LOG_DIR, 'agent-start.lock')

/** 「用户主动停止」的闸门：存在时 watchdog 不再拉起任何东西。 */
export const STOP_FLAG = join(LOG_DIR, 'agent-stopped.flag')

/** 默认自动生成的本地服务随机 Bearer Token 文件。 */
export const TOKEN_FILE = join(LOG_DIR, 'agent-token')

/**
 * 解析端口：`--port` > 环境变量 `WPS_AGENT_PORT` > 8787。
 *
 * @param {string[]} [argv] 默认 process.argv
 * @returns {number} 端口
 */
export function resolvePort(argv = process.argv) {
    const i = argv.indexOf('--port')
    const fromArg = i >= 0 ? Number(argv[i + 1]) : NaN
    if (Number.isFinite(fromArg) && fromArg > 0) return fromArg
    const fromEnv = Number(process.env.WPS_AGENT_PORT)
    return Number.isFinite(fromEnv) && fromEnv > 0 ? fromEnv : 8787
}

/**
 * 解析监听地址：`--host` > 环境变量 `WPS_AGENT_HOST` > 127.0.0.1。
 *
 * @param {string[]} [argv] 默认 process.argv
 * @returns {string} host
 */
export function resolveHost(argv = process.argv) {
    const i = argv.indexOf('--host')
    const fromArg = i >= 0 ? String(argv[i + 1] || '').trim() : ''
    if (fromArg) return fromArg
    const fromEnv = String(process.env.WPS_AGENT_HOST || '').trim()
    return fromEnv || '127.0.0.1'
}

/** 判断是否为本机回环地址。 */
export function isLoopbackHost(host) {
    const h = String(host || '').trim().toLowerCase()
    return h === '127.0.0.1' || h === 'localhost' || h === '::1' || h === '[::1]'
}
