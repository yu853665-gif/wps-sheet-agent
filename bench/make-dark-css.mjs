/**
 * bench/make-dark-css.mjs —— 生成「强制深色」样式，供设计核对
 *
 * taskpane.css 的深色是一整块 @media (prefers-color-scheme: dark)，
 * 浏览器里没法手动触发它；这个脚本把外层 @media 剥掉，
 * 得到一份「不管系统设置、一律深色」的样式表：
 *
 *   node bench/make-dark-css.mjs
 *   然后打开 /bench/ui-preview.html?only=1&css=./_dark.css
 *
 * 产物是派生的，改了 taskpane.css 要重跑一次。
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

const here = dirname(fileURLToPath(import.meta.url))
const src = join(here, '..', 'src', 'ui', 'taskpane.css')
const out = join(here, '_dark.css')

const css = readFileSync(src, 'utf8')
const start = css.indexOf('@media (prefers-color-scheme: dark) {')
if (start < 0) {
    console.error('taskpane.css 里找不到深色块')
    process.exit(1)
}

// 手工配对花括号：块内还有嵌套规则，不能用 indexOf('}') 找结尾
let depth = 0
let end = -1
for (let i = css.indexOf('{', start); i < css.length; i++) {
    if (css[i] === '{') depth++
    else if (css[i] === '}') {
        depth--
        if (depth === 0) { end = i; break }
    }
}
if (end < 0) {
    console.error('深色块的花括号没有配对')
    process.exit(1)
}

const inner = css.slice(css.indexOf('{', start) + 1, end)
const base = css.slice(0, start) + css.slice(end + 1)
writeFileSync(out, `${base}\n/* 强制深色：由 bench/make-dark-css.mjs 生成，不要手改 */\n${inner}\n`)
console.log(`✓ 已生成 ${out}（${inner.length} 字符的深色规则）`)
