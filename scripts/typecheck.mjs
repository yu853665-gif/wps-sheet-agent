/**
 * scripts/typecheck.mjs —— 基于 TypeScript 5.9 Compiler API 的零运行时成本全仓 JS 静态检查
 *
 * 专杀纯 JS 项目里最容易漏网、且单靠语法检查（node --check）根本抓不到的致命隐患：
 *   - 未定义标识符（TS2304 / TS2552：如 scheduleSave / colToIndex / all）
 *   - 缺失或拼错的 ES 命名导入/导出（TS2305 / TS2306 / TS2307 / TS2613 / TS2614）
 *   - 函数实参个数错位与非法参数顺序（TS2554 / TS2555 / TS1016）
 *   - 给 const 重赋值 / 重复声明 / 声明前使用（TS2588 / TS2451 / TS2300 / TS2440 / TS2448）
 *   - 属性名疑似拼错（TS2551：Did you mean...）与不可调用表达式（TS2349）
 *   - 条件表达式中漏 await 的 Promise（TS2801）与 async 返回签名错配（TS1064 / TS8024）
 *   - 跨文件契约：server/server.js 派发的每一个 bridge op 必须在 src/core/bridge.js 中注册处理函数
 *
 * 用法：
 *   node scripts/typecheck.mjs              # 门禁模式（高置信错误码 + 桥接 op 一致性，0 误报）
 *   node scripts/typecheck.mjs --verbose    # 额外打印诊断分布统计
 *   node scripts/typecheck.mjs --all-diag   # 额外输出全部 TS2339/TS2345 辅助提示供深度审计
 */

import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import ts from 'typescript'

const __dirname = path.dirname(fileURLToPath(import.meta.url))
const ROOT = path.resolve(__dirname, '..')
const VERBOSE = process.argv.includes('--verbose')
const ALL_DIAG = process.argv.includes('--all-diag')

/**
 * 门禁级高置信错误码：几乎零误报，命中即代表真实代码逻辑缺陷或运行时必崩隐患。
 */
const GATE_CODES = new Set([
    1016, // A required parameter cannot follow an optional parameter
    1064, // The return type of an async function must be Promise<T>
    2304, // Cannot find name 'X'
    2552, // Cannot find name 'X'. Did you mean 'Y'?
    2305, // Module 'M' has no exported member 'X'
    2306, // File is not a module
    2307, // Cannot find module 'M'
    2613, // Module has no default export
    2614, // Module has no exported member (default vs named)
    2554, // Expected N arguments, but got M
    2555, // Expected at least N arguments, but got M
    2588, // Cannot assign to 'X' because it is a constant
    2451, // Cannot redeclare block-scoped variable
    2300, // Duplicate identifier
    2440, // Import declaration conflicts with local declaration
    2448, // Block-scoped variable used before its declaration
    2349, // This expression is not callable
    2551, // Property 'X' does not exist on type 'Y'. Did you mean 'Z'?
    2801, // This condition will always return true since this 'Promise' is always defined
    8024  // JSDoc '@param' tag has name 'X', but there is no parameter with that name
])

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

const rootScripts = ['tests/e2e.mjs', 'tests/real.mjs']
    .map((f) => path.join(ROOT, f))
    .filter((f) => fs.existsSync(f))

const files = [
    path.join(ROOT, 'types', 'globals.d.ts'),
    ...walkJs(path.join(ROOT, 'src')),
    ...walkJs(path.join(ROOT, 'server')),
    ...walkJs(path.join(ROOT, 'tests', 'unit')),
    ...walkJs(path.join(ROOT, 'scripts')),
    ...walkJs(path.join(ROOT, 'bench')),
    ...rootScripts
].filter((f) => fs.existsSync(f))

const compilerOptions = {
    allowJs: true,
    checkJs: true,
    noEmit: true,
    target: ts.ScriptTarget.ES2022,
    module: ts.ModuleKind.ESNext,
    moduleResolution: ts.ModuleResolutionKind.Bundler,
    lib: ['lib.es2022.d.ts', 'lib.dom.d.ts', 'lib.dom.iterable.d.ts'],
    skipLibCheck: true,
    strict: false,
    allowSyntheticDefaultImports: true,
    resolveJsonModule: true
}

const program = ts.createProgram(files, compilerOptions)
const allDiagnostics = ts.getPreEmitDiagnostics(program)

const gateErrors = []
const advisory = []
const byCode = new Map()

for (const d of allDiagnostics) {
    if (d.file && d.file.fileName.includes('node_modules')) continue
    byCode.set(d.code, (byCode.get(d.code) || 0) + 1)

    const rel = d.file ? path.relative(ROOT, d.file.fileName).replace(/\\/g, '/') : '<global>'
    const pos = d.file && d.start !== undefined
        ? d.file.getLineAndCharacterOfPosition(d.start)
        : { line: 0, character: 0 }
    const msg = ts.flattenDiagnosticMessageText(d.messageText, ' ')
    const entry = { rel, line: pos.line + 1, col: pos.character + 1, code: d.code, msg }

    if (GATE_CODES.has(d.code)) {
        gateErrors.push(entry)
    } else {
        advisory.push(entry)
    }
}

// 跨文件桥接 op 一致性校验：server/server.js dispatch 的每个 op 必须在 src/core/bridge.js 中有对应 handler
try {
    const serverSrc = fs.readFileSync(path.join(ROOT, 'server', 'server.js'), 'utf8')
    const bridgeSrc = fs.readFileSync(path.join(ROOT, 'src', 'core', 'bridge.js'), 'utf8')
    const registeredOps = new Set()
    for (const m of bridgeSrc.matchAll(/this\.on\(\s*['"]([^'"]+)['"]/g)) {
        registeredOps.add(m[1])
    }
    const dispatchedOps = new Set()
    for (const m of serverSrc.matchAll(/dispatch\(\s*\{\s*op:\s*['"]([^'"]+)['"]/g)) {
        dispatchedOps.add(m[1])
    }
    for (const op of dispatchedOps) {
        if (!registeredOps.has(op)) {
            gateErrors.push({
                rel: 'server/server.js',
                line: 1,
                col: 1,
                code: 'BRIDGE_OP',
                msg: `server.js 派发了桥接操作 '${op}'，但 src/core/bridge.js 中未注册 this.on('${op}', ...)`
            })
        }
    }
} catch (err) {
    gateErrors.push({ rel: 'scripts/typecheck.mjs', line: 1, col: 1, code: 'BRIDGE_OP', msg: String(err?.message || err) })
}

console.log(`静态类型检查（TS ${ts.version} checkJs）：扫描 ${files.length - 1} 个 JS/MJS 文件，门禁错误 ${gateErrors.length} 项`)

if (VERBOSE || ALL_DIAG) {
    const summary = [...byCode.entries()]
        .sort((a, b) => b[1] - a[1])
        .map(([c, n]) => `TS${c}:${n}`)
        .join('  ')
    console.log(`诊断分布：${summary || '无'}`)
}

for (const e of gateErrors) {
    console.error(`  ✗ ${e.rel}:${e.line}:${e.col} [${typeof e.code === 'number' ? 'TS' + e.code : e.code}] ${e.msg}`)
}

if (ALL_DIAG) {
    console.log(`\n--- 辅助诊断（${advisory.length} 项）---`)
    for (const a of advisory) {
        console.log(`  · ${a.rel}:${a.line}:${a.col} [TS${a.code}] ${a.msg}`)
    }
}

if (gateErrors.length > 0) {
    process.exit(1)
}
console.log('✓ 全部高置信静态标识符、导入导出、参数签名、桥接 op 与异步门禁校验通过')
