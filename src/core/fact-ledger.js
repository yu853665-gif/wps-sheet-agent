/**
 * fact-ledger.js —— 零成本结构化业务事实账本
 *
 * 从已验证的工具执行结果中确定性提取关键数字、表结构与清洗/导出状态，
 * 在长会话或紧预算触发 Tier 2 压缩后保住核心事实、杜绝失忆，同时不消耗额外 LLM 调用。
 */

export const FACT_LEDGER_MAX_ENTRIES = 20
export const FACT_LEDGER_CHARS = 1200

/** 与 agent.js 对齐的轻量失败判定，避免循环导入。 */
function isFailed(r) {
    if (!r || typeof r !== 'object') return false
    if (r.error) return true
    if (r.rolledBack || r.transaction?.rolledBack) return true
    if (r.stopped === true && typeof r.failed === 'number' && r.failed > 0 && r.transaction?.enabled) return true
    if (typeof r.failed === 'number' && typeof r.ok === 'number') return r.failed > 0 && r.ok === 0
    return false
}

/**
 * 从已验证的工具执行结果中零成本提取高价值业务事实（不调用 LLM、绝不编造）。
 *
 * @param {string} name 工具名
 * @param {object} args 调用参数
 * @param {object} result 工具返回
 * @returns {Array<[string, string]>} [去重键, 事实句] 列表
 */
export function extractToolFacts(name, args, result) {
    if (!result || typeof result !== 'object' || isFailed(result)) return []
    const a = args && typeof args === 'object' ? args : {}
    const out = []
    const push = (k, v) => {
        const key = String(k || '').trim()
        const val = String(v || '').replace(/\s+/g, ' ').trim()
        if (key && val) out.push([key, val.slice(0, 200)])
    }

    if (name === 'batch' && Array.isArray(result.results)) {
        const ops = Array.isArray(a.operations) ? a.operations : []
        for (const step of result.results) {
            if (!step || !step.ok || !step.result) continue
            const stepArgs = ops[(step.step || 1) - 1]?.args || {}
            for (const pair of extractToolFacts(step.tool, stepArgs, step.result)) {
                out.push(pair)
            }
        }
        return out
    }

    const scope = String(result.sheet
        ? `${result.sheet}!${result.address || ''}`
        : (a.address || (Array.isArray(a.addresses) ? a.addresses.join('+') : '') || a.sheet || '')).slice(0, 60)

    if (name === 'read_range' && Array.isArray(result.values) && result.values.length) {
        const rows = result.values
        const cols = rows[0]?.length || 0
        if (rows.length <= 25 && cols <= 10) {
            const highlights = []
            for (let i = 0; i < rows.length && highlights.length < 6; i++) {
                const cells = (rows[i] || []).map((v) => String(v ?? '').trim()).filter(Boolean)
                if (!cells.length) continue
                const line = cells.join('=')
                if (i === 0 || /合计|总计|比例|费率|标准|结论|总额|人数|%|\d{4,}/.test(line)) {
                    highlights.push(line.slice(0, 48))
                }
            }
            if (highlights.length) {
                push(`read:${scope}`, `${scope}（${result.rows || rows.length}×${cols}）：${highlights.join('；')}`)
            }
        }
        return out
    }

    if (name === 'audit_range') {
        const bits = []
        if (result.clean === true) bits.push('体检无异常')
        if (Number(result.headerRow) > 1) bits.push(`表头行=${result.headerRow}`)
        if (result.duplicates?.count) bits.push(`重复=${result.duplicates.count}`)
        if (result.crossSheetDuplicates?.count) bits.push(`跨表重复=${result.crossSheetDuplicates.count}`)
        if (result.numericText?.count) bits.push(`文本数字=${result.numericText.count}`)
        if (result.whitespace?.count) bits.push(`空格=${result.whitespace.count}`)
        if (Array.isArray(result.bySheet) && result.bySheet.length) {
            const sub = result.bySheet.slice(0, 4).map((s) =>
                `${s.sheet}(r${s.headerRow || 1}${s.clean ? ':净' : ':异'})`).join(',')
            bits.push(sub)
        }
        if (bits.length) push(`audit:${scope || 'multi'}`, `体检 ${scope || '多表'}：${bits.join('，')}`)
        return out
    }

    if (name === 'profile_range') {
        const bits = []
        if (Array.isArray(result.groups) && result.groups.length) {
            const top = result.groups.slice(0, 6).map((g) => {
                const kvs = Object.entries(g)
                    .filter(([k]) => k !== 'key' && k !== 'keys')
                    .slice(0, 3)
                    .map(([k, v]) => `${k}=${v}`)
                    .join(',')
                return `${g.key}(${kvs})`
            })
            bits.push(top.join('；'))
        } else if (Array.isArray(result.columns)) {
            const dupCols = result.columns.filter((c) => c.duplicateRows > 0)
            for (const c of dupCols.slice(0, 2)) {
                bits.push(`${c.header || c.col}:行数${c.keyRows}/去重${c.keyDistinct}/重复${c.duplicateRows}`)
            }
        }
        if (result.totalRows) bits.push(`扫描${result.totalRows}行`)
        if (bits.length) {
            const gb = Array.isArray(a.groupBy) ? a.groupBy.join('+') : (a.groupBy || 'profile')
            push(`profile:${scope}:${gb}`, `统计 ${scope}(${gb})：${bits.join('，')}`)
        }
        return out
    }

    if (name === 'coerce_numbers' || name === 'replace_cells' || name === 'remove_duplicates') {
        const cnt = result.converted ?? result.replaced ?? result.removed ?? 0
        push(`clean:${name}:${scope}`, `清洗 ${name} ${scope}：处理 ${cnt} 处${result.kept !== undefined ? `（保留 ${result.kept} 行）` : ''}`)
        return out
    }

    if (name === 'filter_to_sheet') {
        if (result.splitBy) {
            push(`export:split:${result.splitBy}`,
                `拆表(${result.splitBy})：新建 ${result.sheetsCreated || 0}/更新 ${result.sheetsUpdated || 0} 表，共写入 ${result.totalWrittenRows || 0} 行` +
                (result.deduped ? `，去重 ${result.deduped} 行` : ''))
        } else {
            push(`export:${result.targetSheet || a.target || scope}`,
                `导出「${result.targetSheet || a.target || ''}」：${result.rows ?? result.matched ?? '?'} 行` +
                (result.deduped ? `（去重 ${result.deduped} 行）` : ''))
        }
        return out
    }

    if (name === 'manage_sheet' && a.action && a.action !== 'list') {
        push(`sheet:${a.action}:${a.name || ''}`, `工作表 ${a.action}「${a.name || ''}」${a.newName ? `→「${a.newName}」` : ''}`)
        return out
    }

    if (name === 'write_range') {
        push(`write:${scope}`, `已写入 ${scope}（${result.affected ?? result.written?.cells ?? '?'} 格）`)
        return out
    }

    if (name === 'calculate') {
        if (result.batch && Array.isArray(result.results)) {
            const okItems = result.results.filter((r) => !r.error).slice(0, 6)
                .map((r) => `${r.label || r.expression}=${r.value ?? r.result}`)
            if (okItems.length) push(`calc:batch:${okItems[0]}`, `计算：${okItems.join('；')}`)
        } else if (result.value !== undefined || result.result !== undefined) {
            push(`calc:${a.expression || ''}`, `计算 ${a.expression || ''} = ${result.value ?? result.result}`)
        }
        return out
    }

    if (name === 'audit_doc' || name === 'insert_toc' || name === 'format_thesis' || name === 'manage_doc') {
        const bits = []
        if (Number.isFinite(result.paragraphs)) bits.push(`${result.paragraphs}段`)
        if (Number.isFinite(result.words)) bits.push(`${result.words}字`)
        if (Number.isFinite(result.headingsCount)) bits.push(`${result.headingsCount}标题`)
        if (Number.isFinite(result.tocCount)) bits.push(`目录${result.tocCount}`)
        if (Number.isFinite(result.issueCount)) bits.push(`问题${result.issueCount}`)
        if (Number.isFinite(result.estimatedPages)) bits.push(`约${result.estimatedPages}页`)
        if (bits.length) push(`word:${name}`, `文档(${name})：${bits.join('/')}`)
        return out
    }

    return out
}

/** 从地址字符串提取干净表名（去掉 [簿]、单引号与 !区域）。 */
function bareSheetOf(raw) {
    const s = String(raw || '').trim()
    if (!s) return ''
    const bang = s.lastIndexOf('!')
    const head = bang > 0 ? s.slice(0, bang) : s
    return head.replace(/^'?\[[^\]]+\]/, '').replace(/^'|'$/g, '').trim()
}

/**
 * 从工具调用与回执中零成本抽取跨表依赖边 `[sourceSheet, dependentSheet]`。
 * 当 sourceSheet 发生写操作时，FactLedger 可据此级联吊销下游汇总表的过期事实。
 */
export function extractSheetDependencies(name, args, result) {
    if (!result || typeof result !== 'object' || isFailed(result)) return []
    const a = args && typeof args === 'object' ? args : {}
    const edges = []
    const pushEdge = (src, dst) => {
        const s = bareSheetOf(src)
        const d = bareSheetOf(dst)
        if (s && d && s !== d) edges.push([s, d])
    }

    if (name === 'batch' && Array.isArray(result.results)) {
        const ops = Array.isArray(a.operations) ? a.operations : []
        for (const step of result.results) {
            if (!step || !step.ok || !step.result) continue
            const stepArgs = ops[(step.step || 1) - 1]?.args || {}
            edges.push(...extractSheetDependencies(step.tool, stepArgs, step.result))
        }
        return edges
    }

    if (name === 'link_formulas') {
        const src = result.source || a.source
        const dst = result.target || a.target
        pushEdge(src, dst)
        return edges
    }

    if (name === 'filter_to_sheet') {
        const srcs = Array.isArray(a.sources) ? a.sources : (a.source ? [a.source] : [])
        const dsts = []
        if (result.targetSheet) dsts.push(result.targetSheet)
        if (result.masterSheet) dsts.push(result.masterSheet)
        if (Array.isArray(result.sheets)) {
            for (const sh of result.sheets) {
                if (sh && (sh.sheet || typeof sh === 'string')) dsts.push(sh.sheet || sh)
            }
        }
        if (!dsts.length && a.target) dsts.push(a.target)
        for (const s of srcs) {
            for (const d of dsts) pushEdge(s, d)
        }
        return edges
    }

    if (name === 'create_pivot') {
        pushEdge(result.source || a.address, result.target || result.sheet)
        return edges
    }

    if (name === 'write_range' || name === 'fill_formula' || name === 'set_formula') {
        const dst = result.sheet || bareSheetOf(a.address)
        if (dst) {
            if (Array.isArray(result.settled?.referencedColumns)) {
                for (const rc of result.settled.referencedColumns) {
                    if (rc && rc.ref) pushEdge(rc.ref, dst)
                }
            }
            const scanStr = (v) => {
                if (typeof v !== 'string' || !v.trimStart().startsWith('=')) return
                const clean = v.replace(/"(?:""|[^"])*"/g, '""')
                for (const m of clean.matchAll(/(?:'((?:''|[^'])+)'|([^\s'"(),+\-*/^&<>=:!]+))!/g)) {
                    const s = m[1] ? m[1].replace(/''/g, "'") : m[2]
                    if (s) pushEdge(s, dst)
                }
            }
            scanStr(a.formula)
            scanStr(a.formulaTemplate)
            if (typeof a.value === 'string') scanStr(a.value)
            else if (Array.isArray(a.value)) {
                for (const row of a.value.slice(0, 20)) {
                    if (Array.isArray(row)) for (const cell of row.slice(0, 20)) scanStr(cell)
                    else scanStr(row)
                }
            }
        }
        return edges
    }

    return edges
}

/** 轻量有序结构化事实账本：LRU 淘汰 + 字符上限封顶 + 表级依赖级联失效，支持持久化导入导出。 */
export class FactLedger {
    constructor(opt = {}) {
        this.maxEntries = opt.maxEntries || FACT_LEDGER_MAX_ENTRIES
        this.maxChars = opt.maxChars || FACT_LEDGER_CHARS
        this.map = new Map()
        /** @type {Map<string, Set<string>>} sourceSheet -> dependentSheet 集合 */
        this.deps = new Map()
    }

    addDependency(sourceSheet, dependentSheet) {
        const s = bareSheetOf(sourceSheet)
        const d = bareSheetOf(dependentSheet)
        if (!s || !d || s === d) return
        if (!this.deps.has(s)) this.deps.set(s, new Set())
        this.deps.get(s).add(d)
    }

    set(key, text) {
        const k = String(key || '').trim()
        const v = String(text || '').trim()
        if (!k || !v) return
        if (this.map.has(k)) this.map.delete(k)
        this.map.set(k, v)
        while (this.map.size > this.maxEntries) {
            const oldest = this.map.keys().next().value
            this.map.delete(oldest)
        }
        while (this.map.size > 1 && this.render().length > this.maxChars) {
            const oldest = this.map.keys().next().value
            this.map.delete(oldest)
        }
    }

    record(name, args, result) {
        const edges = extractSheetDependencies(name, args, result)
        for (const [s, d] of edges) this.addDependency(s, d)
        const pairs = extractToolFacts(name, args, result)
        for (const [k, v] of pairs) this.set(k, v)
        return pairs.length
    }

    /** 某张表被写入/清洗/删除/还原后，级联吊销账本中该表及其所有下游依赖表的过时读/体检/统计结论（精确边界匹配，避免「汇总」误删「月度汇总」）。 */
    invalidateSheet(sheetName) {
        const start = bareSheetOf(sheetName)
        if (!start) return 0
        const queue = [start]
        const visited = new Set([start])
        while (queue.length) {
            const cur = queue.shift()
            const nexts = this.deps.get(cur)
            if (!nexts) continue
            for (const dep of nexts) {
                if (!visited.has(dep)) {
                    visited.add(dep)
                    queue.push(dep)
                }
            }
        }
        let removed = 0
        for (const sn of visited) {
            const esc = sn.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
            const bangRe = new RegExp(`(?:^|[:\\s\\[\\]\`'＂"“”「『(（,;；、])${esc}!`)
            const exactKeyRe = new RegExp(`[:|]${esc}$`)
            for (const [k, v] of [...this.map.entries()]) {
                if (k.startsWith('read:') || k.startsWith('audit:') || k.startsWith('profile:') || k.startsWith('write:')) {
                    if (exactKeyRe.test(k) || bangRe.test(k) || bangRe.test(v) || v.includes(`「${sn}」`)) {
                        this.map.delete(k)
                        removed++
                    }
                }
            }
        }
        return removed
    }

    get size() { return this.map.size }

    clear() {
        this.map.clear()
        this.deps.clear()
    }

    render() {
        if (!this.map.size) return ''
        const lines = ['【已验证事实账本（来自工具实测，压缩后仍可信）】']
        for (const v of this.map.values()) lines.push(`- ${v}`)
        const text = lines.join('\n')
        return text.length > this.maxChars ? `${text.slice(0, this.maxChars - 1)}…` : text
    }

    export() { return [...this.map.entries()] }

    exportDeps() {
        return [...this.deps.entries()].map(([src, dsts]) => [src, [...dsts]])
    }

    import(entries) {
        this.map.clear()
        if (!Array.isArray(entries)) return
        for (const item of entries) {
            if (Array.isArray(item) && item.length >= 2) this.set(item[0], item[1])
        }
    }

    importDeps(entries) {
        this.deps.clear()
        if (!Array.isArray(entries)) return
        for (const item of entries) {
            if (!Array.isArray(item) || item.length < 2) continue
            const src = item[0]
            const dsts = Array.isArray(item[1]) ? item[1] : []
            for (const d of dsts) this.addDependency(src, d)
        }
    }
}
