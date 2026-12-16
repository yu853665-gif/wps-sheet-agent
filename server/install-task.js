/**
 * install-task.js —— 让本地服务「开机自启 + 被杀自愈」，且尽量不需要管理员权限
 *
 * 为什么需要：
 *   服务一旦退出，WPS 页签空白、外部 API 全挂，用户毫无感知。
 *   挂在某个终端/会话下，窗口一关就没了 —— 真机上已发生过两次「进程无声消失、
 *   日志里连一行错误都没有」。
 *
 * 为什么不在一条路上吊死：
 *   真机实测 `schtasks /Create /XML` 直接返回「拒绝访问」。原因是 XML 的
 *   <Principal> 里没写 <UserId> 时，部分 Windows 版本会按「创建系统级任务」
 *   校验权限，标准用户一律被拒。所以这里按顺序降级尝试：
 *
 *     1. 计划任务（XML + UserId）        —— 最好的自愈：失败后每分钟重试
 *     2. 计划任务（XML 不带 Principal）  —— 交给 schtasks 用当前身份
 *     3. 计划任务（/SC ONLOGON 简单式）  —— 不用 XML，绕开 Principal 解析
 *     4. 启动文件夹 .vbs（无需任何权限） —— 登录时隐藏启动，兜底
 *
 *   **只装一条路径**：1~3 任意一条成功就不再写启动项，并清掉历史遗留的
 *   VBS / Run 键。早期为了「双保险」会同时装 3 条，登录时三个 watchdog
 *   抢同一个端口，抢不到的反复重启；VBS 写坏时还会弹脚本错误框。
 *
 *   4 只保证「登录后自动起来」，进程互活由 watchdog + server 互相拉起负责
 *   （见 watchdog.js 与 server.js 的 ensureGuardian）：两者任一被杀，另一个会在
 *   几秒内把它重新拉起来。所以即使没有计划任务，自愈能力依然存在。
 *
 * 用法：
 *   node server/install-task.js            安装并立刻启动
 *   node server/install-task.js --remove   全部卸载（计划任务 + 启动项）
 *   node server/install-task.js --status   查看当前生效方式
 *   node server/install-task.js --port 8787
 */

import { spawn, spawnSync } from 'node:child_process'
import { writeFileSync, readFileSync, mkdirSync, existsSync, unlinkSync, openSync, closeSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { LOG_DIR, LOG_FILE, SUP_PID_FILE, STOP_FLAG, resolvePort } from './paths.js'

const __dirname = dirname(fileURLToPath(import.meta.url))
const ROOT = join(__dirname, '..')
const TASK_NAME = 'WpsSheetAgentServer'
/**
 * 历史版本用过的任务名。
 *
 * 早期 setup-task.bat 直接建 `WpsSheetAgent`，后来统一成 `WpsSheetAgentServer`。
 * 两个任务同时存在时，登录会各拉一个 watchdog —— 端口只有一个，
 * 抢不到的那个反复重启，日志被刷满，还很难看出是「装了两遍」。
 */
const LEGACY_TASKS = ['WpsSheetAgent']
const RUN_KEY = 'WpsSheetAgent'
const STARTUP_VBS = 'wps-sheet-agent.vbs'

const PORT = resolvePort()
/** 计划任务的 XML 落在这里（安装失败时用户可以手动导入）。 */
const XML_PATH = join(LOG_DIR, 'wps-agent-task.xml')
const STARTUP_DIR = join(process.env.APPDATA || '', 'Microsoft', 'Windows', 'Start Menu', 'Programs', 'Startup')
const STARTUP_PATH = join(STARTUP_DIR, STARTUP_VBS)

/* ------------------------------------------------------------------ *
 * 调用外部命令
 *
 * schtasks / reg 的输出是系统 ANSI 代码页（中文系统 = GBK），按 utf8 解会得到
 * 一串问号 —— 用户这次看到的 `����: �ܾ����ʡ�` 就是这么来的。
 * 这里按 buffer 收，再用 TextDecoder('gbk') 解，错误信息才读得懂。
 * ------------------------------------------------------------------ */

function decode(buf) {
    if (!buf || !buf.length) return ''
    try {
        return new TextDecoder('gbk').decode(buf)
    } catch {
        return Buffer.from(buf).toString('utf8')
    }
}

function run(cmd, args) {
    const r = spawnSync(cmd, args, { windowsHide: true, timeout: 20000 })
    return {
        code: r.status === null ? -1 : r.status,
        out: `${decode(r.stdout)}${decode(r.stderr)}`.trim()
    }
}

const schtasks = (args) => run('schtasks', args)
const reg = (args) => run('reg', args)

/** 当前用户是谁（Domain\User）。schtasks 的 /TR 与 XML 都要精确身份。 */
function currentUser() {
    const r = run('whoami', [])
    const name = (r.out || '').split(/\r?\n/)[0].trim()
    if (r.code === 0 && /\\/.test(name)) return name
    const dom = process.env.USERDOMAIN || ''
    const usr = process.env.USERNAME || ''
    return dom && usr ? `${dom}\\${usr}` : usr
}

function pidAlive(pid) {
    if (!pid) return false
    try {
        process.kill(pid, 0)
        return true
    } catch {
        return false
    }
}

function readPid(file) {
    try {
        const p = Number(readFileSync(file, 'utf8').trim())
        return p > 0 ? p : 0
    } catch {
        return 0
    }
}

async function healthOk(timeout = 2000) {
    try {
        const res = await fetch(`http://127.0.0.1:${PORT}/health`, {
            signal: AbortSignal.timeout(timeout)
        })
        return res.ok
    } catch {
        return false
    }
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms))

/* ------------------------------------------------------------------ *
 * 计划任务 XML
 * ------------------------------------------------------------------ */

const escapeXml = (s) => String(s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')

/**
 * 生成任务 XML。
 *
 * withPrincipal=true 时写入 <UserId> —— 这是「拒绝访问」的根因修复：
 * 缺了它，schtasks 在部分系统上会走「系统级任务」的权限校验，标准用户必被拒。
 */
function buildXml(withPrincipal, user) {
    const nodeExe = NODE_EXE
    const script = join(__dirname, 'watchdog.js')
    const principal = withPrincipal
        ? `  <Principals>
    <Principal id="Author">
      <UserId>${escapeXml(user)}</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
`
        : ''

    // 关键设置：
    //  - RestartOnFailure：进程整个退出（含被外部杀掉）后每分钟拉起，最多 999 次
    //  - ExecutionTimeLimit=PT0S：不设时长上限，否则任务会被计划任务「正常」终止
    //  - MultipleInstancesPolicy=IgnoreNew：避免重复启动抢同一个端口
    //  - DisallowStartIfOnBatteries/StopIfGoingOnBatteries=false：笔记本拔电源也照跑
    //  - StartWhenAvailable：错过触发（休眠/关机）后补跑
    return `<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>WPS Sheet Agent local service (addon host + REST bridge)</Description>
  </RegistrationInfo>
  <Triggers>
    <LogonTrigger>
      <Enabled>true</Enabled>
    </LogonTrigger>
  </Triggers>
${principal}  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <AllowHardTerminate>true</AllowHardTerminate>
    <StartWhenAvailable>true</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>false</RunOnlyIfNetworkAvailable>
    <IdleSettings>
      <StopOnIdleEnd>false</StopOnIdleEnd>
      <RestartOnIdle>false</RestartOnIdle>
    </IdleSettings>
    <AllowStartOnDemand>true</AllowStartOnDemand>
    <Enabled>true</Enabled>
    <Hidden>false</Hidden>
    <RunOnlyIfIdle>false</RunOnlyIfIdle>
    <WakeToRun>false</WakeToRun>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
    <Priority>7</Priority>
    <RestartOnFailure>
      <Interval>PT1M</Interval>
      <Count>999</Count>
    </RestartOnFailure>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>${escapeXml(nodeExe)}</Command>
      <Arguments>&quot;${escapeXml(script)}&quot; --port ${PORT}</Arguments>
      <WorkingDirectory>${escapeXml(ROOT)}</WorkingDirectory>
    </Exec>
  </Actions>
</Task>
`
}

/** 写 XML（schtasks 要求 UTF-16LE + BOM，否则中文路径解析失败）。 */
function writeXml(xml) {
    writeFileSync(XML_PATH, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(xml, 'utf16le')]))
}

/* ------------------------------------------------------------------ *
 * 启动文件夹 / 注册表兜底
 * ------------------------------------------------------------------ */

/**
 * 生成隐藏启动的 VBS。
 *
 * 用 .vbs 而不是 .bat：bat 在登录时会弹一下黑窗口（很吓人），
 * WScript.Shell.Run 的第二参数 0 = 隐藏窗口，全程无感。
 *
 * ⚠ 硬性约束：**这个文件必须是纯 ASCII**。
 *
 * Windows Script Host 读 .vbs 用的是系统 ANSI 代码页（中文系统 = GBK），
 * 不是 UTF-8。早期版本把含中文的绝对路径（用户名「橙子来咯」）写进 VBS，
 * 又用 utf8 落盘，于是开机时脚本被按 GBK 解释，中文路径变成乱码，
 * 第 7 行 CurrentDirectory 找不到目录 → 弹出
 * 「Windows Script Host：系统找不到指定的路径。错误 80070003」。
 *
 * 现在：脚本正文全英文，路径靠 %USERPROFILE% / %WPS_SHEET_AGENT_HOME% 展开，
 * 并且开头就 On Error Resume Next —— 任何异常都静默吞掉，绝不弹框打扰用户。
 */
function buildVbs() {
    // 兜底路径：只有在「去掉用户目录前缀后仍是纯 ASCII」时才写进脚本，
    // 否则只靠环境变量，避免再次引入乱码。
    const home = process.env.USERPROFILE || ''
    let fallback = ''
    if (home && ROOT.toUpperCase().startsWith(home.toUpperCase())) {
        const rest = ROOT.slice(home.length)
        if (/^[\x00-\x7F]*$/.test(rest)) fallback = '%USERPROFILE%' + rest
    }

    return `' WPS Sheet Agent - auto start local service at logon (hidden)
' Generated by server/install-task.js -- safe to delete to disable auto start.
' MUST stay pure ASCII: Windows Script Host reads .vbs as ANSI (GBK here).
Option Explicit
On Error Resume Next

Dim sh, fso, root, exe, watch, cmd

Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

root = sh.ExpandEnvironmentStrings("%WPS_SHEET_AGENT_HOME%")
If Len(root) = 0 Then root = sh.ExpandEnvironmentStrings("${fallback || '%USERPROFILE%'}")

If Not fso.FolderExists(root) Then WScript.Quit 0
watch = root & "\\server\\watchdog.js"
If Not fso.FileExists(watch) Then WScript.Quit 0

' Single instance guard: this entry (or a scheduled task) may already have
' started a watchdog. If one is running, quit quietly so two watchdogs
' never fight over the same port.
Dim running
running = 0
' Keep "On Error Resume Next" in force until the very end. An "On Error GoTo 0"
' here re-enabled error reporting for the lines below, so a failed sh.Run
' would pop up a Windows Script Host dialog at logon (same spot as 80070003).
Set running = GetObject("winmgmts:").ExecQuery("SELECT ProcessId FROM Win32_Process WHERE CommandLine LIKE '%watchdog.js%'")
If Err.Number = 0 Then
    If running.Count > 0 Then WScript.Quit 0
Else
    Err.Clear
End If

exe = "${NODE_EXE}"
If Not fso.FileExists(exe) Then exe = "node"
cmd = """" & exe & """ """ & watch & """ --port ${PORT}"
sh.Run cmd, 0, False
`
}

/** 校验 VBS 正文是纯 ASCII —— 有非 ASCII 字节就说明又埋了乱码雷。 */
function assertAscii(text, where) {
    if (/^[\x00-\x7F]*$/.test(text)) return true
    throw new Error(`${where} 含非 ASCII 字符，Windows Script Host 会按 GBK 解释导致路径乱码`)
}

function installStartupVbs() {
    try {
        if (!existsSync(STARTUP_DIR)) mkdirSync(STARTUP_DIR, { recursive: true })
        const content = buildVbs()
        assertAscii(content, STARTUP_PATH)
        writeFileSync(STARTUP_PATH, content, 'ascii')
        // 环境变量兜底：脚本里 %WPS_SHEET_AGENT_HOME% 展开后就是真实路径，
        // 这样脚本正文永远不需要出现中文。
        try { run('setx', ['WPS_SHEET_AGENT_HOME', ROOT]) } catch { /* ignore */ }
        return true
    } catch (e) {
        console.log(`[task] startup vbs failed: ${e?.message || e}`)
        return false
    }
}

function removeStartupVbs() {
    try { if (existsSync(STARTUP_PATH)) unlinkSync(STARTUP_PATH) } catch { /* ignore */ }
}

function removeRunKey() {
    reg(['delete', `HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run`, '/v', RUN_KEY, '/f'])
}

/* ------------------------------------------------------------------ *
 * 立刻把服务跑起来（不依赖计划任务是否成功）
 * ------------------------------------------------------------------ */

async function startNow() {
    if (await healthOk()) return true

    const sup = readPid(SUP_PID_FILE)
    if (!(sup && pidAlive(sup))) {
        // 没有看门狗 → 拉起一个（脱离当前进程，关终端不影响）
        const fd = openSync(LOG_FILE, 'a')
        const child = spawn(process.execPath, [join(__dirname, 'watchdog.js'), '--port', String(PORT)], {
            detached: true,
            stdio: ['ignore', fd, fd],
            windowsHide: true,
            cwd: ROOT
        })
        child.unref()
        // Windows 上要等 'spawn' 事件之后再关句柄，否则子进程可能秒退（exit code=5）
        child.on('spawn', () => { try { closeSync(fd) } catch { /* ignore */ } })
        child.on('error', () => { try { closeSync(fd) } catch { /* ignore */ } })
        try { writeFileSync(SUP_PID_FILE, String(child.pid), 'utf8') } catch { /* ignore */ }
        console.log(`[task] watchdog started, pid ${child.pid}`)
    }

    for (let i = 0; i < 20; i++) {
        if (await healthOk(1500)) return true
        await sleep(700)
    }
    return healthOk()
}

/* ------------------------------------------------------------------ *
 * 主流程
 * ------------------------------------------------------------------ */

if (process.argv.includes('--remove') || process.argv.includes('--uninstall')) {
    schtasks(['/End', '/TN', TASK_NAME, '/F'])
    const del = schtasks(['/Delete', '/TN', TASK_NAME, '/F'])
    const hadTask = del.code === 0
    for (const legacy of LEGACY_TASKS) {
        schtasks(['/End', '/TN', legacy, '/F'])
        const ld = schtasks(['/Delete', '/TN', legacy, '/F'])
        if (ld.code === 0) console.log(`[task] legacy task removed: ${legacy}`)
    }
    removeStartupVbs()
    removeRunKey()
    console.log(hadTask ? `[task] scheduled task removed: ${TASK_NAME}` : '[task] scheduled task was not installed')
    console.log('[task] startup entry removed')
    console.log('[task] note: the running service is not stopped. Use: node server/daemon.js stop')
    process.exit(0)
}

if (process.argv.includes('--status')) {
    const q = schtasks(['/Query', '/TN', TASK_NAME, '/FO', 'LIST'])
    if (q.code === 0) {
        console.log('[task] scheduled task: INSTALLED')
        for (const line of q.out.split(/\r?\n/)) {
            if (/任务名|状态|下次运行|TaskName|Status|Next Run/i.test(line)) console.log(`  ${line.trim()}`)
        }
    } else {
        console.log('[task] scheduled task: not installed')
    }
    for (const legacy of LEGACY_TASKS) {
        const lq = schtasks(['/Query', '/TN', legacy, '/FO', 'LIST'])
        if (lq.code === 0) console.log(`[task] LEGACY task   : ${legacy} (should be removed)`)
    }
    console.log(`[task] startup vbs   : ${existsSync(STARTUP_PATH) ? STARTUP_PATH : 'none'}`)
    const rk = reg(['query', `HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run`, '/v', RUN_KEY])
    // code -1 = 命令根本没跑起来（被安全策略拦），不能当成「没装」
    const rkText = rk.code === 0 ? 'present' : (rk.code === -1 ? 'unknown (query blocked)' : 'none')
    console.log(`[task] Run key       : ${rkText}`)
    const sup = readPid(SUP_PID_FILE)
    console.log(`[task] watchdog      : ${sup && pidAlive(sup) ? `alive (pid ${sup})` : 'not running'}`)
    process.exit(0)
}

if (!existsSync(LOG_DIR)) mkdirSync(LOG_DIR, { recursive: true })
// 安装即代表「我要它一直跑」，清掉上次 stop 留下的闸门
try { if (existsSync(STOP_FLAG)) unlinkSync(STOP_FLAG) } catch { /* ignore */ }

const user = currentUser()
console.log(`[task] user: ${user}`)
console.log(`[task] node: ${process.execPath}`)

/*
 * 内置 node 的隐患：若本脚本是被 WorkBuddy 内置 node 跑的，路径位于
 * .workbuddy/binaries/node/versions/<ver>/ 下 —— 升级或清理 WorkBuddy 后路径失效，
 * 开机自启静默失败（表现成「明明装了却不启动」，这种最难查）。
 * 所以优先选 PATH 里那个独立的 node；内置路径只作 VBS 的备选。
 */
function pickStableNode() {
    const bundled = /[\\/]\.workbuddy[\\/]/i.test(process.execPath)
    if (!bundled) return process.execPath
    const w = run('where', ['node'])
    const first = (w.out || '')
        .split(/\r?\n/)
        .map((x) => x.trim())
        .find((x) => x && !/\.workbuddy/i.test(x))
    if (w.code === 0 && first) {
        console.log('[task] note: current node is bundled by WorkBuddy; using PATH node instead')
        return first
    }
    return process.execPath
}
const NODE_EXE = pickStableNode()
console.log(`[task] node used for auto-start: ${NODE_EXE}`)

// 先清掉旧任务，避免 /F 覆盖时因来源不同被拒
schtasks(['/End', '/TN', TASK_NAME, '/F'])

// --vbs-only：只重写启动文件夹的 VBS，不碰计划任务。
// 用来「修好一个已经写坏的 VBS」—— 不用重新走一遍计划任务的权限地狱。
// 同时删掉 HKCU Run：同一份脚本不需要挂两个入口。
if (process.argv.includes('--vbs-only')) {
    const vbsOk = installStartupVbs()
    removeRunKey()
    console.log(`[task] ${vbsOk ? 'OK  ' : 'FAIL'} 启动文件夹 VBS（纯 ASCII）`)
    console.log('[task] HKCU Run 注册表项已移除（不再重复挂入口）')
    console.log(`[task] VBS 内容：\n${buildVbs()}`)
    process.exit(vbsOk ? 0 : 1)
}

const attempts = []

// 1) XML + UserId
writeXml(buildXml(true, user))
let r = schtasks(['/Create', '/TN', TASK_NAME, '/XML', XML_PATH, '/F'])
attempts.push({ name: '计划任务（XML + UserId）', ok: r.code === 0, err: r.out })
if (r.code !== 0) {
    // 2) XML 不带 Principal
    writeXml(buildXml(false, user))
    r = schtasks(['/Create', '/TN', TASK_NAME, '/XML', XML_PATH, '/F'])
    attempts.push({ name: '计划任务（XML 无 Principal）', ok: r.code === 0, err: r.out })
}
if (r.code !== 0) {
    // 3) 简单式：不用 XML。 /TR 里的引号交给 schtasks 自己解析
    const tr = `"${process.execPath}" "${join(__dirname, 'watchdog.js')}" --port ${PORT}`
    r = schtasks(['/Create', '/TN', TASK_NAME, '/SC', 'ONLOGON', '/TR', tr, '/F'])
    attempts.push({ name: '计划任务（/SC ONLOGON）', ok: r.code === 0, err: r.out })
}

const anyTask = attempts.some((a) => a.ok)
/**
 * 旧任务名也算「已经有计划任务」。
 *
 * 真机上标准用户建不了新任务（拒绝访问），但历史遗留的 `WpsSheetAgent`
 * 仍在正常工作。这种情况下如果再装一套启动项，等于又回到「三路并起」的老路。
 */
const legacyInstalled = LEGACY_TASKS.filter((n) => schtasks(['/Query', '/TN', n]).code === 0)
const hasAutostartTask = anyTask || legacyInstalled.length > 0
/**
 * 一条路径就够。
 *
 * 早期为了「双保险」，计划任务成功时仍然会写启动文件夹 + HKCU Run，
 * 结果登录时三路同时拉起 watchdog：端口只有一个，抢不到的就反复重启；
 * 而 VBS 一旦写坏（`Exit Script` 那次），开机还会弹 Windows Script Host 报错框。
 * 现在：有任务就不再装启动项，并把历史遗留的 VBS / Run 项一并清掉。
 */
let vbsOk = false
if (hasAutostartTask) {
    const hadVbs = existsSync(STARTUP_PATH)
    const hadRun = reg(['query', 'HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run', '/v', RUN_KEY]).code === 0
    removeStartupVbs()
    removeRunKey()
    if (hadVbs || hadRun) {
        console.log('[task] removed redundant startup entries (Startup VBS / HKCU Run)')
    }
    if (anyTask) {
        // 旧任务名一并清掉，避免两个任务各拉一个 watchdog
        for (const legacy of LEGACY_TASKS) {
            if (legacy === TASK_NAME) continue
            const d = schtasks(['/Delete', '/TN', legacy, '/F'])
            if (d.code === 0) console.log(`[task] removed legacy task: ${legacy}`)
        }
    } else {
        console.log(`[task] keeping working task: ${legacyInstalled.join(', ')}`)
        console.log('[task] run this installer as administrator to upgrade it (adds restart-on-failure)')
    }
} else {
    // 没有计划任务时的兜底：只装启动文件夹这一条，不再额外写 Run 键。
    // 同一份 VBS 挂两个入口没有意义，只会让登录时多起一个进程。
    vbsOk = installStartupVbs()
    removeRunKey()
}

for (const a of attempts) {
    const why = a.ok ? '' : `  -> ${a.err.split(/\r?\n/)[0] || '无输出（可能被安全策略或权限拦截）'}`
    console.log(`[task] ${a.ok ? 'OK  ' : 'FAIL'} ${a.name}${why}`)
}
console.log(`[task] ${vbsOk ? 'OK  ' : 'SKIP'} 启动文件夹（仅在没有计划任务时才装）${vbsOk ? '' : ''}`)

if (!hasAutostartTask && !vbsOk) {
    console.error('')
    console.error('[task] 所有方式都失败，自动启动无法安装。')
    console.error('[task] 你仍然可以手动启动：start.bat')
    process.exit(1)
}

// 安装成功不等于现在在跑 —— 立刻拉起来，并确认真的在应答
const started = await startNow()
console.log(started ? '[task] service responded on /health' : '[task] WARNING: service did not answer yet, check the log')

console.log('')
if (anyTask) {
    console.log('[task] 生效方式：Windows 计划任务（最稳：进程退出后每分钟自动重试，最多 999 次）')
    console.log(`[task] XML: ${XML_PATH}`)
} else if (legacyInstalled.length) {
    console.log(`[task] 生效方式：沿用现有计划任务 ${legacyInstalled.join(', ')}（登录即启）`)
    console.log('[task] 自愈由 watchdog 与 server 互相拉起保证：任一进程被杀，另一个几秒内重启它。')
    console.log('[task] 想升级成「进程退出后每分钟重试」的话，用管理员身份再跑一次本安装。')
} else {
    console.log('[task] 生效方式：登录自启（计划任务被系统拒绝，已自动降级）')
    console.log('[task] 自愈由 watchdog 与 server 互相拉起保证：任一进程被杀，另一个几秒内重启它。')
    console.log('[task] 想追求「连看门狗被杀也自愈」的话，用管理员身份再跑一次本安装即可升级为计划任务。')
}
console.log('[task] 查看状态：node server/install-task.js --status')
console.log('[task] 卸载    ：node server/install-task.js --remove')

process.exit(started ? 0 : 0)
