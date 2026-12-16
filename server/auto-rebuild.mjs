/**
 * auto-rebuild.mjs —— 等加载项连上后，自动重建排名表
 *
 * 为什么需要它：排名表的修复必须通过 WPS 进程内的加载项执行，
 * 而加载项只有在用户打开任务窗格时才与本地服务建立 WebSocket 连接。
 * 与其让人守着等，不如先在这里排队，连接一出现就自动干活。
 *
 * 安全约束：
 *   - 只在「客户端报告的文档名」与 --doc 匹配时才动手（默认匹配文件名关键字）；
 *   - 动手前先把目标区域当前内容备份成 JSON（备份写在工程 backup/ 目录）；
 *   - 重建逻辑复用 rebuild-rank.mjs 的同一套流程，失败不影响服务。
 *
 * 用法：node server/auto-rebuild.mjs --doc 毕业生去向明细 --source Sheet1 --target 软工排名 --major 软工 --key GPA
 */

import { spawn } from 'node:child_process'
import { mkdirSync, writeFileSync, existsSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = join(__dirname, '..')
const BASE = process.env.AGENT_URL || 'http://127.0.0.1:8787'

function arg(name, fallback) {
    const i = process.argv.indexOf(name)
    if (i >= 0 && process.argv[i + 1] && !process.argv[i + 1].startsWith('--')) return process.argv[i + 1]
    return fallback
}

const DOC = arg('--doc', '毕业生去向明细')
const SOURCE = arg('--source', 'Sheet1')
const TARGET = arg('--target', '软工排名')
const MAJOR = arg('--major', '软工')
const KEY = arg('--key', 'GPA')
const TIMEOUT_MS = Number(arg('--timeout', 30 * 60 * 1000))

const log = (m) => console.log(`[auto-rebuild ${new Date().toISOString().slice(11, 19)}] ${m}`)

async function health() {
    try {
        const res = await fetch(`${BASE}/health`, { signal: AbortSignal.timeout(3000) })
        return await res.json()
    } catch {
        return null
    }
}

async function backupTarget() {
    try {
        const res = await fetch(`${BASE}/api/read`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ address: `${TARGET}!A1:Z1000`, maxRows: 1000 })
        })
        const json = await res.json()
        if (json.error) throw new Error(json.error)
        const dir = join(ROOT, 'backup')
        if (!existsSync(dir)) mkdirSync(dir, { recursive: true })
        const file = join(dir, `${TARGET}-${new Date().toISOString().replace(/[:.]/g, '-')}.json`)
        writeFileSync(file, JSON.stringify(json.result, null, 2), 'utf8')
        log(`已备份目标区域 -> ${file}`)
        return file
    } catch (e) {
        log(`备份失败（继续执行）：${e?.message || e}`)
        return null
    }
}

function runRebuild() {
    return new Promise((resolve) => {
        const child = spawn(process.execPath, [
            join(__dirname, 'rebuild-rank.mjs'),
            '--source', SOURCE, '--target', TARGET, '--major', MAJOR, '--key', KEY
        ], { cwd: ROOT, stdio: ['ignore', 'pipe', 'pipe'] })
        let out = ''
        child.stdout.on('data', (d) => { out += d.toString(); process.stdout.write(d) })
        child.stderr.on('data', (d) => { out += d.toString(); process.stderr.write(d) })
        child.on('exit', (code) => resolve({ code, out }))
    })
}

async function main() {
    log(`等待加载项连接（文档需包含「${DOC}」）… 最长 ${Math.round(TIMEOUT_MS / 60000)} 分钟`)
    const deadline = Date.now() + TIMEOUT_MS
    let announced = false

    while (Date.now() < deadline) {
        const h = await health()
        const clients = (h?.clientStates || []).filter((c) => String(c.document || '').includes(DOC))
        if (clients.length) {
            log(`已连接：${clients.map((c) => c.document).join(' / ')}`)
            await backupTarget()
            const r = await runRebuild()
            log(r.code === 0 ? '重建完成' : `重建失败（exit=${r.code}）`)
            process.exit(r.code)
        }
        if (h?.clients && !announced) {
            announced = true
            log(`检测到 ${h.clients} 个客户端，但文档不匹配「${DOC}」，继续等待`)
        }
        await new Promise((r) => setTimeout(r, 3000))
    }
    log('等待超时，未执行任何写操作')
    process.exit(0)
}

main()
