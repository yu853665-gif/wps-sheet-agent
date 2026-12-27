/**
 * scripts/lint.mjs —— 零外部依赖静态检查与工程质量门禁
 *
 * 检查项：
 *   1. 全仓 ES 模块语法校验（src/、server/、bench/ 下所有 .js/.mjs 通过 node --check）
 *   2. 相对路径 ES import 完整性校验（杜绝拼错路径/遗漏文件导致的运行时白屏）
 *   3. 安全基线校验（禁止通配符 CORS、禁止 eval/new Function、校验 XSS 引号转义与 HTML 净化、校验代理断连中止）
 *   4. 双 Mock 契约对齐检查（server/fakewps.js 与 src/core/wps-mock.js 核心宿主接口齐备）
 */

import fs from 'node:fs'
import path from 'node:path'
import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const __dirname = path.dirname(fileURLToPath(import.meta.url))
const ROOT = path.resolve(__dirname, '..')

const errors = []
const warnings = []

function walkJs(dir, out = []) {
    if (!fs.existsSync(dir)) return out
    for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
        if (ent.name === 'node_modules' || ent.name === 'dist' || ent.name.startsWith('.')) continue
        const full = path.join(dir, ent.name)
        if (ent.isDirectory()) walkJs(full, out)
        else if (/\.(js|mjs)$/.test(ent.name)) out.push(full)
    }
    return out
}

const files = [
    ...walkJs(path.join(ROOT, 'src')),
    ...walkJs(path.join(ROOT, 'server')),
    ...walkJs(path.join(ROOT, 'tests', 'unit')),
    path.join(ROOT, 'tests', 'e2e.mjs'),
    path.join(ROOT, 'tests', 'real.mjs'),
    path.join(ROOT, 'tests', 'smoke-real.mjs'),
    ...walkJs(path.join(ROOT, 'bench')),
    ...walkJs(path.join(ROOT, 'scripts'))
].filter((f) => fs.existsSync(f))

// 1. 语法检查（node --check）
for (const file of files) {
    const r = spawnSync(process.execPath, ['--check', file], { encoding: 'utf8' })
    if (r.status !== 0) {
        errors.push(`[SYNTAX] ${path.relative(ROOT, file)}: ${(r.stderr || '').trim().slice(0, 200)}`)
    }
}

// 2. 相对路径 import 存在性检查
const IMPORT_RE = /\b(?:import|export)\s+(?:[^'"]*?\s+from\s+)?['"](\.\.?\/[^'"]+)['"]/g
for (const file of files) {
    const src = fs.readFileSync(file, 'utf8')
    let m
    while ((m = IMPORT_RE.exec(src))) {
        const spec = m[1]
        const target = path.resolve(path.dirname(file), spec)
        if (!fs.existsSync(target)) {
            errors.push(`[IMPORT] ${path.relative(ROOT, file)} 引用了不存在的模块：${spec}`)
        }
    }
}

// 3. 安全基线校验
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8')
const serverSrc = readText('server/server.js')
const mdSrc = readText('src/ui/md.js')
const tpSrc = readText('src/ui/taskpane.js')

if (/Access-Control-Allow-Origin['"],\s*['"]\*['"]/.test(serverSrc)) {
    errors.push('[SECURITY] server/server.js 禁止使用通配符 Access-Control-Allow-Origin: *')
}
if (!/isAllowedOrigin/.test(serverSrc)) {
    errors.push('[SECURITY] server/server.js 缺少 isAllowedOrigin 来源白名单校验')
}
if (!/new AbortController\(\)/.test(serverSrc) || !/signal:\s*ac\.signal/.test(serverSrc)) {
    errors.push('[SECURITY] server/server.js /llm/chat 缺少客户端断连 AbortController 中止上游请求')
}
if (!/'GET \/config':\s*async \(\) => sanitizeUserConfig\(readUserConfig\(\)\)/.test(serverSrc)) {
    errors.push('[SECURITY] server/server.js GET /config 必须通过 sanitizeUserConfig() 脱敏返回')
}
const authExemptBlock = serverSrc.match(/const AUTH_EXEMPT = new Set\(\[([\s\S]*?)\]\)/)?.[1] || ''
if (/'POST \/config'/.test(authExemptBlock)) {
    errors.push('[SECURITY] server/server.js AUTH_EXEMPT 禁止包含 POST /config（需受 --token 保护）')
}
if (!/&quot;/.test(mdSrc) || !/&#39;/.test(mdSrc)) {
    errors.push('[SECURITY] src/ui/md.js escapeHtml 必须转义双引号与单引号')
}
if (!/sanitizeSavedHtml\(/.test(tpSrc)) {
    errors.push('[SECURITY] src/ui/taskpane.js 恢复历史 HTML 必须经 sanitizeSavedHtml 净化')
}

for (const file of [...walkJs(path.join(ROOT, 'src')), ...walkJs(path.join(ROOT, 'server'))]) {
    if (path.basename(file) === 'selftest.js' || path.basename(file) === 'verify.js') continue
    const src = fs.readFileSync(file, 'utf8')
    // 剥离块注释与单行注释后再查危险动态代码执行
    const stripped = src.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|[^:])\/\/.*$/gm, '$1')
    if (/\b(?:eval|Function)\s*\(/.test(stripped) && !/new\s+Function/.test('') && /\beval\s*\(|\bnew\s+Function\s*\(/.test(stripped)) {
        errors.push(`[SECURITY] ${path.relative(ROOT, file)} 出现禁止的 eval/new Function 动态执行`)
    }
}

// 4. 双 Mock 核心接口对齐检查（fakewps.js vs wps-mock.js 表格宿主 + wps-mock.js Word 宿主）
const fakeSrc = readText('server/fakewps.js')
const mockSrc = readText('src/core/wps-mock.js')
const SHEET_MOCK_APIS = [
    'ActiveWorkbook', 'ActiveSheet', 'Workbooks', 'Selection',
    'ScreenUpdating', 'Calculation', 'DisplayAlerts', 'UsedRange'
]
for (const sym of SHEET_MOCK_APIS) {
    const inFake = fakeSrc.includes(sym)
    const inMock = mockSrc.includes(sym)
    if (!inFake || !inMock) {
        warnings.push(`[MOCK_PARITY] 表格符号 ${sym} 对齐缺失（fakewps=${inFake}, wps-mock=${inMock}）`)
    }
}
const WORD_MOCK_APIS = ['ActiveDocument', 'Paragraphs', 'Tables', 'Bookmarks', 'Hyperlinks', 'Sections']
for (const sym of WORD_MOCK_APIS) {
    if (!mockSrc.includes(sym)) {
        warnings.push(`[MOCK_PARITY] Word 符号 ${sym} 在 wps-mock.js 中缺失`)
    }
}

console.log(`静态检查完成：扫描 ${files.length} 个 JS/MJS 文件，错误 ${errors.length} 项，提示 ${warnings.length} 项`)
for (const w of warnings) console.log(`  ⚠ ${w}`)
for (const e of errors) console.error(`  ✗ ${e}`)
if (errors.length) process.exit(1)

// 5. TypeScript 5.9 checkJs 全仓未定义标识符、导入导出、参数签名与桥接 op 一致性检查
const tc = spawnSync(process.execPath, [path.join(ROOT, 'scripts', 'typecheck.mjs')], { encoding: 'utf8', stdio: 'inherit' })
if (tc.status !== 0) process.exit(tc.status || 1)

console.log('✓ 全部静态语法、导入完整性、安全基线、双 Mock 契约与 TS checkJs 门禁校验通过')
