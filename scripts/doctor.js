/**
 * doctor.js —— 一键体检
 *
 * 装好之后「表格 Agent 面板打不开 / 连不上 / 读不了表」这类问题，用户很难自己定位：
 * 服务没起来、dist 没构建、加载项没连接、WPS 没注册，表现都很像。
 * 这个脚本把七项检查一次跑完，逐项给出「结论 + 下一步怎么做」。
 *
 * 用法：node scripts/doctor.js
 */

import { existsSync, readFileSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { spawnSync } from 'node:child_process'
import { LOG_DIR, LOG_FILE, SUP_PID_FILE, TOKEN_FILE, resolvePort } from '../server/paths.js'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = join(__dirname, '..')
const PORT = resolvePort()
const BASE = `http://127.0.0.1:${PORT}`
const APPDATA = process.env.APPDATA || ''

let bad = 0
const rows = []

function item(name, ok, detail, fix) {
    if (!ok) bad++
    rows.push({ name, ok, detail: detail || '', fix: ok ? '' : (fix || '') })
}

function readAuthToken() {
    if (process.env.WPS_AGENT_TOKEN) return String(process.env.WPS_AGENT_TOKEN).trim()
    try {
        if (existsSync(TOKEN_FILE)) return readFileSync(TOKEN_FILE, 'utf8').trim()
    } catch { /* ignore */ }
    return ''
}

async function getJson(path, timeout = 8000) {
    const tok = readAuthToken()
    const headers = tok ? { Authorization: `Bearer ${tok}` } : {}
    const res = await fetch(BASE + path, { headers, signal: AbortSignal.timeout(timeout) })
    return res.json()
}

async function main() {
    console.log('WPS Sheet Agent 体检\n' + '='.repeat(56))

    // ① Node 版本：加载项走 fetch / AbortSignal.timeout，需要 18+
    const major = Number(process.versions.node.split('.')[0])
    item('Node.js 版本', major >= 18, `${process.version}${major >= 18 ? '' : '（需 18 及以上）'}`,
        '升级 Node.js 到 18 或更高版本')

    // ② 构建产物
    const distIndex = join(ROOT, 'dist', 'index.html')
    const hasDist = existsSync(distIndex)
    item('加载项产物 dist/index.html', hasDist, hasDist ? '存在' : '缺失',
        '运行 start.bat（会自动 npm run build），或 npm install && npm run build')

    // ③ 服务是否在跑
    let health = null
    try {
        health = await getJson('/health')
        item('本地服务 /health', !!health.ok, `pid=${health.pid} uptime=${health.uptime}s`)
    } catch (e) {
        item('本地服务 /health', false, String(e.message || e),
            '运行 node server/daemon.js start，或 start.bat / setup-task.bat')
    }

    // ④ 加载项连接
    const clients = health ? health.clients : 0
    const doc = health?.clientStates?.[0]
    item('WPS 加载项连接', clients > 0,
        clients > 0 ? `${clients} 个连接，文档「${doc?.document || '未命名'}」，表：${(doc?.sheets || []).join('、')}` : '没有连接',
        '在 WPS 里点「表格 Agent」功能区 → Agent 按钮，打开右侧面板')

    // ⑤ 真机能力（经桥接现场探测）
    if (clients > 0) {
        try {
            const res = await fetch(BASE + '/api/probe', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: '{}',
                signal: AbortSignal.timeout(20000)
            })
            const j = await res.json()
            if (j.ok) {
                const p = j.result
                item('桥接可操作（读工作簿）', !!p.caps,
                    `活动表=${p.caps?.active}，UsedRange 可读=${!!p.timing?.usedRange?.value}`)
                item('删表可静默（DisplayAlerts）', p.displayAlerts?.writable === true,
                    `writable=${p.displayAlerts?.writable}`,
                    '不可写时删除工作表会弹确认框，属 WPS 限制，点确定即可')
            } else {
                item('桥接可操作（读工作簿）', false, String(j.error || 'probe 失败'),
                    '面板可能是旧代码：在面板里点「清空」或重开面板')
            }
        } catch (e) {
            item('桥接可操作（读工作簿）', false, String(e.message || e), '面板可能未响应，重开面板再试')
        }
    } else {
        item('桥接可操作（读工作簿）', false, '跳过（无连接）', '')
    }

    // ⑥ WPS 注册
    const publish = join(LOG_DIR, 'publish.xml')
    let regOk = false
    let regDetail = 'publish.xml 不存在'
    if (existsSync(publish)) {
        try {
            const xml = readFileSync(publish, 'utf8')
            regOk = xml.includes(`127.0.0.1:${PORT}`)
            regDetail = regOk ? `已注册 http://127.0.0.1:${PORT}/` : '注册信息里没有当前端口'
        } catch (e) {
            regDetail = String(e.message || e)
        }
    }
    item('WPS 注册（publish.xml）', regOk, regDetail, '运行 node server/register.js --port ' + PORT)

    // ⑦ 自启动方式（计划任务 > 启动文件夹，任一即可）
    //
    // 说明：标准用户创建计划任务可能被系统拒绝（「拒绝访问」），安装器会自动
    // 降级到启动文件夹。所以这里不能只看新任务名，否则体检永远红着，
    // 反而掩盖了真正的问题。旧版任务名 `WpsSheetAgent` 也要认。
    const taskInstalled = (name) => {
        if (process.platform !== 'win32') return false
        return spawnSync('schtasks', ['/Query', '/TN', name], { windowsHide: true }).status === 0
    }
    const taskName = taskInstalled('WpsSheetAgentServer')
        ? 'WpsSheetAgentServer'
        : (taskInstalled('WpsSheetAgent') ? 'WpsSheetAgent' : '')
    const startupVbs = process.platform === 'win32'
        ? join(APPDATA, 'Microsoft', 'Windows', 'Start Menu', 'Programs', 'Startup', 'wps-sheet-agent.vbs')
        : ''
    const hasVbs = !!(startupVbs && existsSync(startupVbs))
    const runKey = process.platform === 'win32'
        ? spawnSync('reg', ['query', 'HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run', '/v', 'WpsSheetAgent'], { windowsHide: true })
        : { status: 1 }
    const hasRun = runKey.status === 0
    const autoOk = !!taskName || hasVbs || hasRun
    const how = taskName
        ? (taskName === 'WpsSheetAgentServer'
            ? '计划任务（失败后每分钟重试，最稳）'
            : '计划任务（旧版 WpsSheetAgent，登录即启；管理员身份重装可升级）')
        : (hasVbs ? '登录自启（启动文件夹 VBS；靠看门狗与 server 互活自愈）' : '未安装')
    // 重复入口是病：同一份服务挂两条自启，登录时会各拉一个 watchdog 抢端口
    const dupCount = (taskName ? 1 : 0) + (hasVbs ? 1 : 0) + (hasRun ? 1 : 0)
    item('随登录自启', autoOk, autoOk ? how : '未安装（当前只能手动启动）',
        !autoOk
            ? '双击 setup-task.bat 安装：断线自愈、开机自启'
            : (dupCount > 1
                ? `检测到 ${dupCount} 条重复自启，运行 node server/install-task.js 收敛为一条`
                : (taskName === 'WpsSheetAgentServer' ? '已是最优配置' : '以管理员身份双击 setup-task.bat 可升级为可重试的计划任务')))

    // ⑦b 看门狗是否在岗（真正的「自愈」执行者）
    const supFile = SUP_PID_FILE
    let supAlive = false
    try {
        const sup = Number(readFileSync(supFile, 'utf8').trim())
        process.kill(sup, 0)
        supAlive = true
        item('看门狗（watchdog）', true, `存活 pid ${sup}`, '')
    } catch {
        item('看门狗（watchdog）', false, '未运行 —— 进程被杀后不会自愈',
            '运行 node server/daemon.js start（server 也会在 20 秒内自动把它拉起来）')
    }

    // ⑧ 日志里的最近异常
    if (existsSync(LOG_FILE)) {
        const all = readFileSync(LOG_FILE, 'utf8').split('\n').filter(Boolean)
        // 只看「本次启动之后」的日志：历史上的崩溃/端口冲突已经修好，
        // 每次都翻出来只会让体检永远红着，反而使人忽略新问题。
        let from = 0
        for (let i = all.length - 1; i >= 0; i--) {
            if (all[i].includes('WPS Sheet Agent - Local Service')) { from = i; break }
        }
        const lines = all.slice(from).slice(-400)
        // 只把「内部故障」算异常。业务校验错误（工作表不存在、区域太小…）
        // 是正常的模型纠错过程，天天都有，算进来只会让体检永远红着。
        const INTERNAL = /等待加载项响应超时|没有已连接的 WPS 加载项|\[fatal\]|uncaught|exiting, code=[^0]/
        const errs = lines.filter((l) => INTERNAL.test(l)).slice(-5)
        item('日志异常', errs.length === 0,
            errs.length ? `最近 ${errs.length} 条：${errs[0].trim().slice(0, 90)}` : '最近 400 行无异常',
            errs.length ? `完整日志：${LOG_FILE}` : '')
        if (errs.length) {
            console.log('\n最近异常（倒序 5 条）：')
            errs.slice().reverse().forEach((l) => console.log('  ' + l.trim().slice(0, 160)))
        }
    }

    // 输出表格
    console.log('\n' + '='.repeat(56))
    for (const r of rows) {
        console.log(`${r.ok ? '✓' : '✗'} ${r.name}`)
        if (r.detail) console.log(`    ${r.detail}`)
        if (r.fix) console.log(`    → ${r.fix}`)
    }
    console.log('='.repeat(56))
    console.log(bad ? `${bad} 项需要处理。` : '全部正常，可以直接用。')
    if (bad) console.log(`日志：${LOG_FILE}`)
    process.exit(bad ? 1 : 0)
}

main().catch((e) => {
    console.error('[doctor] 异常：', e?.message || e)
    process.exit(1)
})
