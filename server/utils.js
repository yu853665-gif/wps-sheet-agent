/**
 * server/utils.js —— 服务端进程、PID、健康探测与原子 JSON 读写公共工具
 *
 * 收口原先散落在 daemon / launch / watchdog / wait / install-task /
 * server / sessions / checkpoints 里的重复工具函数，避免改一处漏多处。
 */

import { existsSync, mkdirSync, readFileSync, writeFileSync, renameSync } from 'node:fs'
import { dirname } from 'node:path'

/** 读取 PID 文件中的正整数进程号；文件缺失或内容无效时返回 0。 */
export function readPid(file) {
    if (!file || !existsSync(file)) return 0
    try {
        const pid = Number(readFileSync(file, 'utf8').trim())
        return Number.isFinite(pid) && pid > 0 ? pid : 0
    } catch {
        return 0
    }
}

/** 探测指定 PID 当前是否存活。 */
export function isPidAlive(pid) {
    if (!pid || pid <= 0) return false
    try {
        process.kill(pid, 0)
        return true
    } catch {
        return false
    }
}

/** 异步探测本机指定端口 `/health`；成功返回解析后的 JSON，失败返回 null。 */
export async function probeHealth(port, timeout = 2000) {
    try {
        const res = await fetch(`http://127.0.0.1:${port}/health`, {
            signal: AbortSignal.timeout(timeout)
        })
        if (!res.ok) return null
        return await res.json().catch(() => ({ ok: true }))
    } catch {
        return null
    }
}

/** 布尔版健康检查（适合 watchdog / install-task 快速探活）。 */
export async function healthOk(port, timeout = 2000) {
    const h = await probeHealth(port, timeout)
    return !!(h && h.ok !== false)
}

/**
 * 原子写入 JSON（临时文件 + rename，防止中途断电/崩溃留下半截损坏文件）。
 *
 * @param {string} file 目标路径
 * @param {unknown} data 可序列化数据
 * @param {{ pretty?: boolean, ensureDir?: boolean, uniqueTmp?: boolean }} [opt]
 */
export function writeJsonAtomic(file, data, opt = {}) {
    if (opt.ensureDir) mkdirSync(dirname(file), { recursive: true })
    const tmp = opt.uniqueTmp
        ? `${file}.${process.pid}.${Math.random().toString(36).slice(2, 8)}.tmp`
        : `${file}.tmp`
    const payload = opt.pretty ? JSON.stringify(data, null, 2) : JSON.stringify(data)
    writeFileSync(tmp, payload, 'utf8')
    renameSync(tmp, file)
}

/** 安全读取 JSON 对象；文件缺失、为空或解析失败返回 null。 */
export function readJson(file) {
    try {
        if (!file || !existsSync(file)) return null
        const raw = readFileSync(file, 'utf8')
        if (!raw.trim()) return null
        const v = JSON.parse(raw)
        return v && typeof v === 'object' ? v : null
    } catch {
        return null
    }
}
