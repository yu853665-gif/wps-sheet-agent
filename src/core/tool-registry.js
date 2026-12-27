/**
 * tool-registry.js —— 双宿主（Sheet 45 + Word 38）工具元数据单一真相源与一致性校验
 *
 * 汇总 schema、只读分类、额外别名参数、事实提取与描述覆盖校验，防止新增工具时清单漂移。
 */
import { TOOL_SCHEMAS, READ_ONLY_TOOLS } from './tool-schemas.js'
import { EXTRA_ARGS } from './tool-normalize.js'
import {
    WORD_TOOL_SCHEMAS, WORD_READ_ONLY_TOOLS, WORD_PURE_READ_TOOLS
} from './word-tool-schemas.js'
import { WORD_EXTRA_ARGS } from './word-tools.js'
import { describeChange } from './agent-guards.js'

const SHEET_CONDITIONAL_RO = new Set(['manage_chart', 'manage_image', 'word_bridge', 'link_formulas', 'spec', 'batch'])
const WORD_CONDITIONAL_RO = new Set(['manage_doc', 'manage_lists', 'manage_word_table', 'manage_bookmarks', 'manage_hyperlinks', 'manage_notes', 'manage_captions', 'insert_toc', 'proofread_doc', 'track_changes', 'manage_comments', 'undo_doc', 'pull_sheet_data', 'batch', 'replace_doc_text', 'delete_paragraphs', 'smart_fill_field', 'format_paragraphs', 'apply_doc_preset', 'format_thesis', 'set_page_setup', 'manage_header_footer'])
const FACT_SUPPORTED_TOOLS = new Set([
    'read_range', 'audit_range', 'profile_range', 'coerce_numbers', 'replace_cells',
    'remove_duplicates', 'filter_to_sheet', 'write_range', 'fill_formula', 'set_formula',
    'link_formulas', 'analyze_sheet', 'create_pivot', 'manage_sheet', 'reconcile', 'verify_text_claims', 'batch'
])

/** 统一工具注册表（键为 `sheet:<name>` 或 `word:<name>`）。 */
export const TOOL_REGISTRY = new Map()

for (const schema of TOOL_SCHEMAS) {
    const name = schema.function.name
    const readOnly = READ_ONLY_TOOLS.has(name)
        ? 'always'
        : (SHEET_CONDITIONAL_RO.has(name) ? 'conditional' : 'write')
    TOOL_REGISTRY.set(`sheet:${name}`, {
        name,
        host: 'sheet',
        readOnly,
        schema,
        extraArgs: [...(EXTRA_ARGS[name] || [])],
        factSupported: FACT_SUPPORTED_TOOLS.has(name),
        dedupeGroup: READ_ONLY_TOOLS.has(name) ? 'read' : 'mut'
    })
}

for (const schema of WORD_TOOL_SCHEMAS) {
    const name = schema.function.name
    const readOnly = WORD_PURE_READ_TOOLS.has(name)
        ? 'always'
        : (WORD_READ_ONLY_TOOLS.has(name) || WORD_CONDITIONAL_RO.has(name) ? 'conditional' : 'write')
    TOOL_REGISTRY.set(`word:${name}`, {
        name,
        host: 'word',
        readOnly,
        schema,
        extraArgs: [...(WORD_EXTRA_ARGS[name] || [])],
        factSupported: false,
        dedupeGroup: WORD_PURE_READ_TOOLS.has(name) ? 'read' : 'mut'
    })
}

/**
 * 查询单个工具元数据。
 * @param {string} name
 * @param {'sheet'|'word'} [host='sheet']
 */
export function getToolMeta(name, host = 'sheet') {
    return TOOL_REGISTRY.get(`${host === 'word' ? 'word' : 'sheet'}:${name}`) || null
}

/**
 * 校验双宿主工具声明、只读集合、额外别名表与 describeChange 之间的一致性。
 * @returns {{ ok: boolean, sheetCount: number, wordCount: number, errors: string[] }}
 */
export function verifyToolRegistryConsistency() {
    const errors = []

    const sheetNames = new Set()
    for (const s of TOOL_SCHEMAS) {
        const n = s?.function?.name
        if (!n) { errors.push('Sheet schema 存在缺名项'); continue }
        if (sheetNames.has(n)) errors.push(`Sheet schema 重复工具名: ${n}`)
        sheetNames.add(n)
    }

    const wordNames = new Set()
    for (const s of WORD_TOOL_SCHEMAS) {
        const n = s?.function?.name
        if (!n) { errors.push('Word schema 存在缺名项'); continue }
        if (wordNames.has(n)) errors.push(`Word schema 重复工具名: ${n}`)
        wordNames.add(n)
    }

    for (const ro of READ_ONLY_TOOLS) {
        if (!sheetNames.has(ro)) errors.push(`READ_ONLY_TOOLS 含死条目（不在 Sheet schema 中）: ${ro}`)
    }
    for (const pr of WORD_PURE_READ_TOOLS) {
        if (!WORD_READ_ONLY_TOOLS.has(pr)) errors.push(`WORD_PURE_READ_TOOLS 项不在 WORD_READ_ONLY_TOOLS 中: ${pr}`)
        if (!wordNames.has(pr)) errors.push(`WORD_PURE_READ_TOOLS 含死条目: ${pr}`)
    }
    for (const ro of WORD_READ_ONLY_TOOLS) {
        if (!wordNames.has(ro)) errors.push(`WORD_READ_ONLY_TOOLS 含死条目（不在 Word schema 中）: ${ro}`)
    }

    for (const k of Object.keys(EXTRA_ARGS)) {
        if (!sheetNames.has(k)) errors.push(`EXTRA_ARGS 含死条目（不在 Sheet schema 中）: ${k}`)
    }
    for (const k of Object.keys(WORD_EXTRA_ARGS)) {
        if (!wordNames.has(k)) errors.push(`WORD_EXTRA_ARGS 含死条目（不在 Word schema 中）: ${k}`)
    }

    // 校验所有非只读工具均在 describeChange 中具备人类可读中文描述（不退回裸工具名）
    for (const n of sheetNames) {
        if (READ_ONLY_TOOLS.has(n)) continue
        const desc = describeChange({ name: n, args: {}, result: {} })
        if (!desc || desc === n) errors.push(`Sheet 工具缺少 describeChange 中文文案: ${n}`)
    }
    for (const n of wordNames) {
        if (WORD_PURE_READ_TOOLS.has(n)) continue
        const desc = describeChange({ name: n, args: {}, result: {} })
        if (!desc || desc === n) errors.push(`Word 工具缺少 describeChange 中文文案: ${n}`)
    }

    return {
        ok: errors.length === 0,
        sheetCount: sheetNames.size,
        wordCount: wordNames.size,
        errors
    }
}
