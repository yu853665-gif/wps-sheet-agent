/**
 * calc.js —— 安全表达式求值（给模型用的计算器）
 *
 * 为什么不直接 eval / new Function：表达式是模型生成的，属于不可信输入。
 * 一个 `constructor.constructor('return process')()` 就能从「算式」跳到 Node 环境，
 * 拿到文件权限。所以这里只做词法分析 + 递归下降求值，运算符表是白名单，
 * 全程没有任何动态代码执行。
 *
 * 为什么不干脆让模型写公式到表格：一次性算术写进单元格会留下一个 `=` 开头的格子，
 * 用户看到的是公式不是数字，还得再 paste_values 固化一次。算一个数就只是算一个数。
 *
 * 覆盖范围刻意压到「最基本」：四则、乘方、括号、百分号、取整类函数。
 * 不要往里加统计函数 —— 那是 profile_range 的活，两处都能算统计只会让模型选错工具。
 */

const MAX_LEN = 500
const MAX_ARGS = 1000

/**
 * 全角与数学符号归一。
 *
 * 中文输入法下模型经常写 `（3+4）÷2`、`50％`，这些不是语法错误而是输入习惯；
 * 直接报「不认识的字符」会白烧一轮，识别成对应符号即可。
 */
const NORMALIZE = [
    [/[（]/g, '('], [/[）]/g, ')'],
    [/[×✕✖]/g, '*'], [/[÷]/g, '/'],
    [/[，]/g, ','], [/[－−–]/g, '-'],
    [/[＋]/g, '+'], [/[％]/g, '%']
]

function fail(code, msg) {
    const e = new Error(`[${code}] ${msg}`)
    e.code = code
    e.retryable = false
    return e
}

/**
 * 按十进制位数取整（不是二进制），与 Excel 的 ROUND 一致。
 *
 * `Math.round(2.345 * 100)` 会得到 234 —— 因为 2.345 在二进制里是 2.34499999…。
 * 先用 toPrecision(15) 抹掉这层噪声再乘，才和用户/Excel 的预期一致。
 */
function roundTo(x, d = 0) {
    const n = Math.trunc(Number(d) || 0)
    if (n < -12 || n > 12) throw fail('ERANGE', 'round 的小数位数要在 -12 到 12 之间。')
    const num = Number(x)
    if (!Number.isFinite(num) || num === 0) return 0
    const sign = num < 0 ? -1 : 1
    // 用科学计数法显式拆尾数/指数移位，兼容 < 1e-6 与 >= 1e21（避免拼接双 e 得到 NaN）
    const [mant, expStr] = Math.abs(num).toExponential(14).split('e')
    const exp = Number(expStr)
    const shifted = Number(`${mant}e${exp + n}`)
    const rounded = Math.round(Number(shifted.toPrecision(15)))
    const [rm, reStr] = Math.abs(rounded).toExponential(14).split('e')
    const res = rounded === 0 ? 0 : Number(`${rm}e${Number(reStr) - n}`)
    return res === 0 ? 0 : sign * (rounded < 0 ? -res : res)
}

/** 函数表：n 是 [最少参数, 最多参数]。 */
const FUNCS = {
    abs: { n: [1, 1], f: (x) => Math.abs(x) },
    round: { n: [1, 2], f: (x, d = 0) => roundTo(x, d) },
    floor: { n: [1, 1], f: (x) => Math.floor(x) },
    ceil: { n: [1, 1], f: (x) => Math.ceil(x) },
    sqrt: {
        n: [1, 1],
        f: (x) => {
            if (x < 0) throw fail('ERANGE', 'sqrt 的参数不能是负数。')
            return Math.sqrt(x)
        }
    },
    mod: {
        n: [2, 2],
        f: (a, b) => {
            if (b === 0) throw fail('EDIV', 'mod 的除数为 0。')
            return a % b
        }
    },
    pow: { n: [2, 2], f: (a, b) => Math.pow(a, b) },
    min: { n: [1, MAX_ARGS], f: (...a) => Math.min(...a) },
    max: { n: [1, MAX_ARGS], f: (...a) => Math.max(...a) },
    sum: { n: [1, MAX_ARGS], f: (...a) => a.reduce((s, x) => s + x, 0) },
    avg: { n: [1, MAX_ARGS], f: (...a) => a.reduce((s, x) => s + x, 0) / a.length }
}

const FUNC_NAMES = Object.keys(FUNCS).join('、')

function tokenize(src) {
    const out = []
    let i = 0
    while (i < src.length) {
        const c = src[i]
        if (c === ' ' || c === '\t' || c === '\n' || c === '\r') { i++; continue }

        if (c >= '0' && c <= '9' || c === '.') {
            const m = /^\d*\.?\d+(?:[eE][+-]?\d+)?/.exec(src.slice(i))
            if (!m) {
                throw fail('ESYNTAX', `第 ${i + 1} 个字符处的数字写法不对：「${src.slice(i, i + 6)}」。`)
            }
            out.push({ t: 'num', v: Number(m[0]), at: i })
            i += m[0].length
            continue
        }

        if (/[a-zA-Z_]/.test(c)) {
            const m = /^[a-zA-Z_][a-zA-Z_0-9]*/.exec(src.slice(i))
            out.push({ t: 'id', v: m[0].toLowerCase(), at: i })
            i += m[0].length
            continue
        }

        if ('+-*/^%(),'.includes(c)) {
            out.push({ t: c, at: i })
            i++
            continue
        }

        const looksLikeSheetRef = /[!:]/.test(src)
        throw fail('ECHAR',
            `不认识的字符「${c}」（第 ${i + 1} 个）。只能写数字、+ - * / ^ % ( ) , 和函数名。` +
            (looksLikeSheetRef
                ? ' calculate 是纯数字计算器，不支持工作表名或单元格区域引用（如 表!E2:E5）；请先用 profile_range 取汇总数，或直接把具体数字传进 calculate（如 sum(18000,22000)*0.1）。'
                : '不要写千分位逗号（1,234 会被当成两个参数）；取模用 mod(a,b)。'))
    }
    return out
}

function parse(tokens) {
    let p = 0
    const peek = () => tokens[p]
    const eat = (t) => {
        if (tokens[p] && tokens[p].t === t) { p++; return true }
        return false
    }

    function expr() {
        let v = term()
        while (peek() && (peek().t === '+' || peek().t === '-')) {
            const op = tokens[p++].t
            const r = term()
            v = op === '+' ? v + r : v - r
        }
        return v
    }

    function term() {
        let v = unary()
        while (peek() && (peek().t === '*' || peek().t === '/')) {
            const op = tokens[p++].t
            const r = unary()
            if (op === '/') {
                if (r === 0) throw fail('EDIV', '除数为 0。检查分母，或改用 IFERROR 那样的兜底。')
                v = v / r
            } else {
                v = v * r
            }
        }
        return v
    }

    /* 一元负号在乘方之外：-2^2 = -4（不是 4），与数学/Excel 一致。 */
    function unary() {
        if (eat('-')) return -unary()
        if (eat('+')) return unary()
        return power()
    }

    function power() {
        const base = postfix()
        if (eat('^')) return Math.pow(base, unary())
        return base
    }

    /* 百分号是后缀：50% = 0.5、200*5% = 10。取模请用 mod(a,b)。 */
    function postfix() {
        let v = primary()
        while (eat('%')) v = v / 100
        return v
    }

    function primary() {
        const tk = peek()
        if (!tk) throw fail('ESYNTAX', '表达式在这里就结束了：缺一个数或右括号。')

        if (tk.t === 'num') { p++; return tk.v }

        if (tk.t === '(') {
            p++
            const v = expr()
            if (!eat(')')) throw fail('ESYNTAX', '括号没有闭合（缺右括号）。')
            return v
        }

        if (tk.t === 'id') {
            p++
            const name = tk.v
            if (peek() && peek().t === '(') {
                p++
                const args = []
                if (!eat(')')) {
                    do { args.push(expr()) } while (eat(','))
                    if (!eat(')')) throw fail('ESYNTAX', `函数 ${name}(…) 的括号没有闭合。`)
                }
                const fn = FUNCS[name]
                if (!fn) throw fail('EFUNC', `没有函数「${name}」。可用：${FUNC_NAMES}。`)
                const [lo, hi] = fn.n
                if (args.length < lo || args.length > hi) {
                    throw fail('EARG',
                        `${name} 需要 ${lo === hi ? lo : `${lo}~${hi}`} 个参数，收到 ${args.length} 个。`)
                }
                return fn.f(...args)
            }
            if (name === 'pi') return Math.PI
            if (name === 'e') return Math.E
            throw fail('ENOENT',
                `不认识的名字「${name}」。常量只有 pi、e；函数：${FUNC_NAMES}。` +
                '要引用表格里的数，先把值读出来再传进来。')
        }

        throw fail('ESYNTAX', `第 ${tk.at + 1} 个字符这里应该是数字、括号或函数名，读到的是「${tk.t}」。`)
    }

    const v = expr()
    if (p < tokens.length) {
        throw fail('ESYNTAX',
            `第 ${tokens[p].at + 1} 个字符之后还有内容，检查是不是少了运算符（两个数之间必须有 + - * / ^）。`)
    }
    return v
}

/**
 * 求值。
 *
 * @param {string} input 算式，如 `(3.79+3.78+3.67)/3`、`sum(88,92,76)`、`round(2.345,2)`
 * @returns {{expression:string, value:number, note?:string}}
 */
export function evaluate(input) {
    if (input && typeof input === 'object') {
        input = input.expression ?? input.expr ?? input.formula ?? ''
    }
    let text = String(input ?? '').trim()
    if (!text) {
        throw fail('EARGS', '表达式是空的。传一个算式，如 (3+4)/2、sum(88,92,76)、round(2.345,2)。')
    }
    if (text.length > MAX_LEN) {
        throw fail('EARGS', `表达式太长（${text.length} 字符，上限 ${MAX_LEN}）。分成几步算。`)
    }
    // 模型爱把 Excel 习惯带过来，写成 "=1+2"
    if (text.startsWith('=')) text = text.slice(1).trim()
    if (!text) throw fail('EARGS', '只有一个等号，没有算式。')

    let s = text
    for (const [re, to] of NORMALIZE) s = s.replace(re, to)

    const raw = parse(tokenize(s))
    if (Number.isNaN(raw)) throw fail('ERANGE', '结果不是数字（NaN）。检查是否写了非法运算。')
    if (!Number.isFinite(raw)) throw fail('ERANGE', `结果超出范围（${raw}），检查是否溢出。`)

    /*
     * 15 位有效数字（安全整数原样保留）。
     *
     * 0.1+0.2 在二进制里是 0.30000000000000004，toPrecision(15) 可精准抹掉双精度尾差，
     * 同时不截断 13–15 位精确整数（如大额金额/长编号计算）及 round(大数, 2) 的小数位。
     */
    const value = Number.isSafeInteger(raw) ? raw : Number(raw.toPrecision(15))
    const out = { expression: text, value }
    if (value !== raw) {
        out.note = '已按 15 位有效数字消除浮点尾差，需要指定小数位请自行 round。'
    }
    return out
}
