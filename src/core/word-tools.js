/**
 * word-tools.js —— WPS 文字（Word）完整工具集、只读/高危护栏、按需技能、动态路由与跨应用表格拉数
 *
 * 与 SheetAgent 共用同一个 Agent 执行循环、KV-Cache 优化与上下文预算机制，
 * 通过 createWordAgentOptions() 注入 profile + runner。
 */

import { extractBatchRawOps } from './batch-tx.js'

export const WORD_BASE_SYSTEM_PROMPT = `你是 WPS 文字（Word）里的全能助手，直接读写、排版、校对并审阅当前打开的文档。
用户说一句需求，你就把文档改好 —— 不要教用户怎么手工点菜单。

〔最小可用产物优先级与安全顺序〕
改动必须遵循不可逆安全顺序，每步优先保留原文，避免一错全毁：
1. **先读清再改**：用 read_doc({}) 读正文、totalChars 与每段无副作用稳定引用 paraRef（p_xxxxxxxx，增删其他段后仍可用作 match 定位！）；精确改词先用 find_positions 拿 [start, end] 偏移再调 replace_range；了解全局指标可用 manage_doc({ action:"stats" })。
2. **模板填写优先 smart_fill_field**：遇到下划线、冒号后空白、{{占位符}}、【占位符】或表格标签右邻格填写时，**优先用 smart_fill_field**（填写 2 个及以上字段时合并为 fields:[...] 一次批量提交），严禁用 replace_doc_text 误删字段标签！书签占位符优先 manage_bookmarks({ action:"replace" })（会自动重建书签防丢失）。
3. **排版原位修改**：升标题入大纲、洗网页残留样式、设置中西文字体/行距/缩进/高亮/下划线/列表/边框底纹一律用 format_paragraphs（返回 affected/skipped/headings；增删工具会返回 insertedRange/shiftDelta/neighbors，勿反复全量 read_doc！）；整篇规范化可用 apply_doc_preset（official 公文 / business 商务 / contract 合同 / minimal 笔记）；**毕业论文、学位论文、课程论文与期刊论文优先使用专用的 format_thesis**（先 analyze 或 dryRun 检查 conflicts 冲突清单，必要时传 preserveExistingHeadings/PageSetup/HeaderFooter）。**严禁为了改样式而删旧段重插**！
4. **布局、页眉页脚与目录**：查分节/页边距/页眉页脚/页码样式统一用 **get_section_outline**（一次读全，不用多次猜）；设置页面用 set_page_setup；页眉页脚与自动页码域用 manage_header_footer；大纲标题就位后用 insert_toc 生成真目录域（同参数幂等就地更新、失败自动保留旧目录），用 insert_toc({ action:"inspect" }) 或 update_fields 返回的 fieldsStatus 直接核验条目与页码！
5. **校对与审阅**：涉及校对修改时建议先 track_changes({ action:"enable" }) 开启修订模式，再运行 proofread_doc（先检测，必要时 autoFix:true 或 annotateAsComments:true；注意正文改字后该段 paraRef 会变化，后续批注/改段请直接用返回的 updatedParagraphs[].paraRef 或 paraIndex！手动修改零散口语/措辞优先 replace_doc_text 一步替换，勿反复 find_positions+replace_range），协作意见用 manage_comments 管理。
6. **表格与富对象**：现有表格增删行列、改格、合并拆分、三线表美化、排序、导出 CSV 一律用 manage_word_table；插图片/超链接/脚注尾注/题注用对应工具。
7. **护栏与回滚**：删段先 dryRun 预览，遇错或字数骤降(>15%)立即 undo_doc 撤销并如实报告。batch 默认遇错即停并回滚，且禁止在增删段后复用旧数字段号。insert_toc({ action:"insert" }) 成功后勿反复重插，核验一律用 insert_toc({ action:"inspect" })。
8. **跨应用拉数**：从 WPS 表格写报告时用 pull_sheet_data（支持 context/sheets/read/profile/charts/export_chart/insert_table，可一步将表格或汇总插入为规范三线表）。
· 答复简短准确（中文）：只报真实改了什么、保留与缺失了什么。`

export const WORD_CHAT_MODE_PROMPT = `【当前处于 Chat 只读模式（重要覆盖规则）】
你只能读取、检索、定位、校对检测、审阅查看、体检分析或拉取表格数据，**严格禁止**对 Word 文档做任何修改（不可插删改段落、不可改表格/样式/页面/页眉页脚/书签/批注/修订、不可自动修复校对问题）。
· 如用户要求直接修改文档，先给定位、校对结果与修改方案，并提醒切换到「Agent 编辑模式」后自动执行。`

export const WORD_PURE_READ_TOOLS = new Set([
    'read_doc', 'read_range', 'search_doc', 'find_positions', 'read_word_table', 'get_section_outline', 'audit_doc'
])

/** 静态声明的全量只读集合（兼容旧调用方）。 */
export const WORD_READ_ONLY_TOOLS = new Set([
    ...WORD_PURE_READ_TOOLS, 'pull_sheet_data', 'proofread_doc'
])

const WORD_ACTION_READ_OPS = {
    manage_doc: new Set(['list_open', 'list', 'stats', 'word_count']),
    manage_word_table: new Set(['list', 'read', 'to_csv']),
    manage_header_footer: new Set(['get', 'outline']),
    insert_toc: new Set(['inspect', 'status']),
    manage_bookmarks: new Set(['list', 'read']),
    manage_hyperlinks: new Set(['list']),
    manage_notes: new Set(['list']),
    manage_captions: new Set(['list']),
    manage_lists: new Set(['list']),
    manage_comments: new Set(['list']),
    track_changes: new Set(['status', 'list']),
    undo_doc: new Set(['list'])
}

export const WORD_TOOL_SCHEMAS = [
    /* ---------------- 文档读取、检索、生命周期 ---------------- */
    {
        type: 'function',
        function: {
            name: 'read_doc',
            description: '分页或按章节读取 Word 文档段落文本、样式与稳定引用 paraRef（1-based 段落号 + p_xxxxxxxx 引用，并附 totalChars，默认 12000 字）。',
            parameters: {
                type: 'object',
                properties: {
                    startPara: { type: 'number', description: '起始段落号（默认 1）' },
                    endPara: { type: 'number', description: '结束段落号；省略=读到预算上限或文末' },
                    section: { type: 'string', description: '按章节标题/段号整章读取' },
                    maxChars: { type: 'number', description: '单次最多返回字符数（默认 12000）' },
                    outlineOnly: { type: 'boolean', description: 'true=仅返回标题大纲段落' },
                    includeOffsets: { type: 'boolean', description: 'true=附加每段字符起止偏移 start/end' },
                    includeFormat: { type: 'boolean', description: 'true=回读每段实际生效的字体/字号/加粗/斜体/颜色/对齐/行距/底纹（混合 run 标注 mixed）' },
                    includeAll: { type: 'boolean', description: 'true=将单次默认上限放宽至 40000 字符（跳过 alreadyInContext 去重）' },
                    force: { type: 'boolean', description: 'true=强制重读正文（跳过 alreadyInContext 去重）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'read_range',
            description: '按精确字符偏移 [start, end] 读取文档原始文本片段。',
            parameters: {
                type: 'object',
                properties: {
                    start: { type: 'number', description: '起始字符偏移（0-based）' },
                    end: { type: 'number', description: '结束字符偏移（省略=读到文末）' },
                    clamp: { type: 'boolean', description: 'true=end 超出文末时自动截断到 totalEnd 而不报错' },
                    maxChars: { type: 'number', description: '最多返回字符数（默认 12000）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'search_doc',
            description: '在 Word 文档全文中按关键字或正则检索匹配段落及段号。',
            parameters: {
                type: 'object',
                properties: {
                    query: { type: 'string', description: '搜索关键词或正则表达式' },
                    regex: { type: 'boolean', description: '是否按正则表达式匹配' },
                    matchCase: { type: 'boolean', description: '是否区分大小写' },
                    maxHits: { type: 'number', description: '最多返回命中段数（默认 30）' }
                },
                required: ['query']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'find_positions',
            description: '仅查找不替换：返回关键字/正则的精确字符范围 [start, end]、所在段号与上下文。',
            parameters: {
                type: 'object',
                properties: {
                    findText: { type: 'string', description: '要查找的文本或正则' },
                    regex: { type: 'boolean', description: '是否正则匹配' },
                    matchCase: { type: 'boolean', description: '是否区分大小写' },
                    matchWholeWord: { type: 'boolean', description: '是否全字匹配' },
                    maxResults: { type: 'number', description: '最多返回处数（默认 30）' },
                    contextChars: { type: 'number', description: '前后上下文字符数（默认 40）' }
                },
                required: ['findText']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_doc',
            description: '多文档与生命周期管理：列出已打开文档/切换/打开/新建/保存/另存/导出PDF/关闭/详细字数统计。',
            parameters: {
                type: 'object',
                properties: {
                    action: {
                        type: 'string',
                        enum: ['list_open', 'switch', 'open', 'new', 'save', 'save_as', 'export_pdf', 'close', 'stats'],
                        description: '操作类型'
                    },
                    name: { type: 'string', description: 'switch 时的目标文档名' },
                    filePath: { type: 'string', description: 'open/save_as/export_pdf 的文件路径' },
                    title: { type: 'string', description: 'new 时的首行标题文本' },
                    readOnly: { type: 'boolean', description: 'open 时是否只读打开' },
                    save: { type: 'boolean', description: 'close 时是否保存修改' },
                    discardChanges: { type: 'boolean', description: 'close 时确认放弃未保存修改' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'audit_doc',
            description: '全面体检：空行/标题跳级/网页残留样式/假目录/悬空引用/表格空位/页面参数/高置信错别字摘要。',
            parameters: {
                type: 'object',
                properties: {
                    detail: { type: 'string', description: '可选诊断级别（保留字段）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'pull_sheet_data',
            description: '跨应用协同：从当前打开的 WPS 表格读取区域/汇总、列出或导出图表，或一步插入为 Word 三线表。',
            parameters: {
                type: 'object',
                properties: {
                    action: {
                        type: 'string',
                        enum: ['context', 'sheets', 'read', 'profile', 'charts', 'export_chart', 'insert_table'],
                        description: 'context=概览，sheets=表清单，read=读数据，profile=分组统计，charts=列出图表，export_chart=导出图表图片，insert_table=直接插入为Word表格'
                    },
                    address: { type: 'string', description: 'read/profile/insert_table 时的表格地址（charts 时可选表名）；留空=活动表已用区' },
                    book: { type: 'string', description: '目标工作簿文件名' },
                    header: { type: ['number', 'string', 'boolean'], description: '表头行号（1-based）、"auto" 或 false' },
                    groupBy: { type: 'string', description: 'profile 时的分组列名；省略且传 aggs/where 时做全表条件汇总' },
                    where: {
                        type: 'array',
                        description: '可选行过滤条件（read/profile 均生效），如 [{column:"绩点",op:">=",value:3.5}]',
                        items: {
                            type: 'object',
                            properties: {
                                column: { type: 'string', description: '列名/列字母/序号' },
                                op: { type: 'string', enum: ['=', '==', '!=', '<>', '>', '>=', '<', '<=', 'contains', 'not_contains', 'empty', 'not_empty', 'in'], description: '比较符' },
                                value: { description: '比较值（empty/not_empty 可省略）' }
                            },
                            required: ['column', 'op']
                        }
                    },
                    aggs: {
                        type: 'array',
                        description: 'profile 时的聚合定义（支持条件计数 countif / 条件求和 sumif / 条件均值 avgif）',
                        items: {
                            type: 'object',
                            properties: {
                                column: { type: 'string', description: '聚合字段列名' },
                                fn: { type: 'string', enum: ['sum', 'count', 'counta', 'avg', 'wavg', 'weighted_avg', 'max', 'min', 'countif', 'sumif', 'avgif'], description: '聚合方式（avg 为等权算术平均；加权请用 wavg 并传 weightColumn）' },
                                weightColumn: { type: 'string', description: 'wavg/weighted_avg 的权重列名（如 学分/人数）' },
                                op: { type: 'string', enum: ['=', '==', '!=', '<>', '>', '>=', '<', '<=', 'contains', 'not_contains', 'empty', 'not_empty', 'in'], description: 'countif/sumif/avgif 比较符' },
                                value: { description: 'countif/sumif/avgif 比较值' },
                                as: { type: 'string', description: '输出字段别名' },
                                digits: { type: 'number', description: '小数位数' }
                            },
                            required: ['column']
                        }
                    },
                    maxRows: { type: 'number', description: 'read/insert_table 最多返回行数（默认 80）' },
                    chartName: { type: 'string', description: 'export_chart 时的图表名称' },
                    chartIndex: { type: 'number', description: 'export_chart 时的图表序号（1-based）' },
                    outputPath: { type: 'string', description: 'export_chart 时的图片输出路径' },
                    caption: { type: 'string', description: 'insert_table 时的表题' },
                    tableStyle: { type: 'string', enum: ['three_line', 'grid', 'academic', 'modern'], description: 'insert_table 样式（默认 three_line）' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: 'insert_table 插入位置（默认 end）' },
                    paraIndex: { type: 'number', description: 'insert_table 锚点段号' },
                    paraRef: { type: 'string', description: 'insert_table 稳定段落引用' },
                    match: { type: 'string', description: 'insert_table 锚点文本' }
                },
                required: ['action']
            }
        }
    },
    /* ---------------- 正文编辑与模板填充 ---------------- */
    {
        type: 'function',
        function: {
            name: 'insert_text',
            description: '向 Word 文档插入一段或多段正文（文末/文首/选区/paraIndex或match锚点前后）。',
            parameters: {
                type: 'object',
                properties: {
                    text: { type: 'string', description: '要插入的正文文本（\\n 分段）' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: '插入位置（默认 end）' },
                    paraIndex: { type: 'number', description: '锚点段落号（1-based）' },
                    paraRef: { type: 'string', description: '稳定段落引用 p_xxxxxxxx（等价于 match 传 paraRef）' },
                    match: { type: 'string', description: '锚点定位文本或 p_xxxxxxxx' },
                    style: { type: 'string', description: '可选段落样式名，如 正文' },
                    level: { type: 'number', description: '可选标题级别 1~6' },
                    allowInsideToc: { type: 'boolean', description: 'true=允许插入到自动目录域内部（默认拦截防污染目录）' }
                },
                required: ['text']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'replace_paragraph',
            description: '安全改写指定段落正文（保留尾部段落标记不误合并，默认保留原样式）。',
            parameters: {
                type: 'object',
                properties: {
                    index: { type: 'number', description: '目标段落号（1-based）' },
                    paraRef: { type: 'string', description: '稳定段落引用 p_xxxxxxxx（防段号漂移/重名歧义）' },
                    match: { type: 'string', description: '目标段落文本锚点或 p_xxxxxxxx' },
                    text: { type: 'string', description: '替换后的段落文本' },
                    preserveStyle: { type: 'boolean', description: '是否保留原样式（默认 true）' }
                },
                required: ['text']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'replace_range',
            description: '按精确字符偏移 [start, end] 替换文本（修订模式下自动留痕，支持原文校验 expectedText）。',
            parameters: {
                type: 'object',
                properties: {
                    start: { type: 'number', description: '起始字符偏移' },
                    end: { type: 'number', description: '结束字符偏移' },
                    text: { type: 'string', description: '替换文本' },
                    expectedText: { type: 'string', description: '可选原文校验，防偏移错位' }
                },
                required: ['start', 'end', 'text']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'replace_doc_text',
            description: '查找替换文本（支持正则/$1或\\1反向引用/全字匹配/范围 body|tables|all|selection/dryRun 预览；清理自动编号请用 manage_lists remove，勿逐条删中文「一、」）。',
            parameters: {
                type: 'object',
                properties: {
                    find: { type: 'string', description: '查找文本或正则' },
                    replace: { type: 'string', description: '替换为文本' },
                    regex: { type: 'boolean', description: '是否正则匹配' },
                    matchCase: { type: 'boolean', description: '是否区分大小写' },
                    matchWholeWord: { type: 'boolean', description: '是否全字匹配' },
                    scope: { type: 'string', enum: ['all', 'body', 'tables', 'selection'], description: '替换范围（默认 all）' },
                    all: { type: 'boolean', description: 'true=全部替换（默认），false=仅第一处' },
                    dryRun: { type: 'boolean', description: 'true=仅预览命中，不修改文档' }
                },
                required: ['find', 'replace']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'delete_paragraphs',
            description: '安全倒序删除段落（含目录域/标题/字数降幅门禁与 dryRun 预览，删前自动快照）。注：修订模式开启时删段会暂留修订删除痕迹，清理空行或假目录请先关闭修订模式或删后接受修订。',
            parameters: {
                type: 'object',
                properties: {
                    paragraphs: { type: 'array', description: '段落号或文本列表', items: { type: 'string', description: '段号或文本' } },
                    startPara: { type: 'number', description: '连续删除起始段号' },
                    endPara: { type: 'number', description: '连续删除结束段号' },
                    match: { type: 'string', description: '按文本定位删除或 p_xxxxxxxx' },
                    paraRef: { type: 'string', description: '稳定段落引用 p_xxxxxxxx' },
                    paraRefs: { type: 'array', description: '稳定段落引用列表', items: { type: 'string', description: 'p_xxxxxxxx' } },
                    count: { type: 'number', description: '配合 match 连续删除段数' },
                    dryRun: { type: 'boolean', description: 'true=仅预览影响' },
                    confirmDelete: { type: 'boolean', description: '高危删除确认后置 true' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'insert_heading',
            description: '新插入带标题样式（H1~H6）的标题段落。已有段升标题请用 format_paragraphs。',
            parameters: {
                type: 'object',
                properties: {
                    text: { type: 'string', description: '标题文本' },
                    level: { type: 'number', description: '标题级别 1~6（默认 1）' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: '插入位置' },
                    paraIndex: { type: 'number', description: '锚点段落号' },
                    paraRef: { type: 'string', description: '稳定段落引用 p_xxxxxxxx' },
                    match: { type: 'string', description: '锚点文本或 p_xxxxxxxx' }
                },
                required: ['text']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'smart_fill_field',
            description: '模板智能填槽（填写多个字段优先用 fields 批量数组一次完成）：自动识别占位符/下划线/表格右邻格/冒号后/标签后并保留格式。若原文为“项目编号：{{code}}”，fillMode:"placeholder" 时 keyword 应传占位符内的 "code"。',
            parameters: {
                type: 'object',
                properties: {
                    keyword: { type: 'string', description: '单个字段关键字' },
                    value: { type: 'string', description: '单个字段填入值' },
                    fillMode: { type: 'string', enum: ['auto', 'placeholder', 'underline', 'tableCell', 'afterColon', 'afterLabel'], description: '填槽模式（默认 auto）' },
                    fields: {
                        type: 'array',
                        description: '批量填写清单 [{keyword,value,fillMode,direction}]',
                        items: {
                            type: 'object',
                            properties: {
                                keyword: { type: 'string', description: '字段关键字' },
                                value: { type: 'string', description: '填入值' },
                                fillMode: { type: 'string', description: '可选模式' },
                                direction: { type: 'string', description: 'tableCell 方向 right/below' }
                            },
                            required: ['keyword', 'value']
                        }
                    },
                    occurrence: { type: 'string', enum: ['first', 'all'], description: '填充首处还是全部' },
                    highlightFilled: { type: 'number', description: '可选高亮色索引（如 7=黄）' },
                    dryRun: { type: 'boolean', description: 'true=仅预览匹配，不写入' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_lists',
            description: '项目符号/编号/多级大纲列表管理（查看/应用/移除）。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['list', 'apply', 'remove'], description: '操作类型' },
                    listType: { type: 'string', enum: ['bullet', 'number', 'outline'], description: '列表类型' },
                    paragraphs: { type: 'array', description: '目标段落号或文本', items: { type: 'string', description: '段号或文本' } },
                    startPara: { type: 'number', description: '起始段号' },
                    endPara: { type: 'number', description: '结束段号' },
                    section: { type: 'string', description: '章节名' }
                },
                required: ['action']
            }
        }
    },
    /* ---------------- 排版、页面与目录 ---------------- */
    {
        type: 'function',
        function: {
            name: 'format_paragraphs',
            description: '原位设置段落样式、中西文字体、缩进、行距、边框底纹与分页。',
            parameters: {
                type: 'object',
                properties: {
                    paragraphs: { type: 'array', description: '段号或文本列表', items: { type: 'string', description: '段号或文本' } },
                    startPara: { type: 'number', description: '起始段号' },
                    endPara: { type: 'number', description: '结束段号' },
                    match: { type: 'string', description: '定位文本或paraRef' },
                    paraRef: { type: 'string', description: '稳定段落引用' },
                    paraRefs: { type: 'array', description: '多个paraRef', items: { type: 'string', description: 'p_xxxxxxxx' } },
                    section: { type: 'string', description: '章节名' },
                    dryRun: { type: 'boolean', description: '仅预览不修改' },
                    all: { type: 'boolean', description: '显式作用于全文' },
                    scope: { type: 'string', enum: ['all', 'body', 'heading'], description: '过滤正文/标题' },
                    style: { type: 'string', description: '样式名' },
                    headingLevel: { type: 'number', description: '0正文/1~6标题' },
                    forceHeading: { type: 'boolean', description: '长段强设标题' },
                    pageBreakBefore: { type: 'boolean', description: '段前分页' },
                    keepWithNext: { type: 'boolean', description: '与下段同页' },
                    keepTogether: { type: 'boolean', description: '段中不分页' },
                    fontName: { type: 'string', description: '字体名' },
                    fontNameEastAsia: { type: 'string', description: '中文字体' },
                    fontNameAscii: { type: 'string', description: '西文字体' },
                    size: { type: 'number', description: '字号pt' },
                    bold: { type: 'boolean', description: '加粗' },
                    italic: { type: 'boolean', description: '斜体' },
                    underline: { type: 'string', description: '下划线样式' },
                    strikethrough: { type: 'boolean', description: '删除线' },
                    color: { type: 'string', description: '文字颜色' },
                    highlight: { type: 'string', description: '高亮底色' },
                    subscript: { type: 'boolean', description: '下标' },
                    superscript: { type: 'boolean', description: '上标' },
                    charSpacing: { type: 'number', description: '字间距pt' },
                    align: { type: 'string', enum: ['left', 'center', 'right', 'justify', 'distributed'], description: '对齐' },
                    lineSpacingRule: { type: 'string', enum: ['single', '1.5', 'double', 'exact', 'atLeast', 'multiple'], description: '行距规则' },
                    lineSpacing: { type: 'number', description: '行距值' },
                    firstLineIndent: { type: 'number', description: '首行缩进' },
                    hangingIndent: { type: 'number', description: '悬挂缩进' },
                    leftIndent: { type: 'number', description: '左缩进' },
                    rightIndent: { type: 'number', description: '右缩进' },
                    indentUnit: { type: 'string', enum: ['pt', 'cm', 'char'], description: '缩进单位' },
                    spaceBefore: { type: 'number', description: '段前距pt' },
                    spaceAfter: { type: 'number', description: '段后距pt' },
                    shadingColor: { type: 'string', description: '底纹hex' },
                    borderBottom: { type: 'boolean', description: '底边框线' },
                    borderBox: { type: 'boolean', description: '四周框线' },
                    listType: { type: 'string', enum: ['none', 'bullet', 'number', 'outline'], description: '列表类型' },
                    clearFormatting: { type: 'boolean', description: '清直接格式' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'format_text_range',
            description: '行内字符级格式（选区/偏移/关键词）：加粗/斜体/下划线/删除线/颜色/高亮/上下标而不动整段其他文字。',
            parameters: {
                type: 'object',
                properties: {
                    find: { type: 'string', description: '要着色的关键词或正则' },
                    regex: { type: 'boolean', description: '是否正则匹配' },
                    matchCase: { type: 'boolean', description: '是否区分大小写' },
                    all: { type: 'boolean', description: 'true=所有命中（默认），false=首处' },
                    start: { type: 'number', description: '精确起始偏移' },
                    end: { type: 'number', description: '精确结束偏移' },
                    section: { type: 'string', description: '限定章节' },
                    paraIndex: { type: 'number', description: '限定段落号' },
                    fontName: { type: 'string', description: '字体名' },
                    size: { type: 'number', description: '字号（磅）' },
                    bold: { type: 'boolean', description: '加粗' },
                    italic: { type: 'boolean', description: '斜体' },
                    underline: { type: 'string', description: '下划线样式' },
                    strikethrough: { type: 'boolean', description: '删除线' },
                    color: { type: 'string', description: '颜色 hex 或名称' },
                    highlight: { type: 'string', description: '高亮色' },
                    subscript: { type: 'boolean', description: '下标' },
                    superscript: { type: 'boolean', description: '上标' },
                    clearFormatting: { type: 'boolean', description: '清除格式' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'copy_format',
            description: '格式刷：把源段落（fromPara/fromMatch）的样式、字体与段落格式复制到目标段落或整章。',
            parameters: {
                type: 'object',
                properties: {
                    fromPara: { type: 'number', description: '源段落号' },
                    fromMatch: { type: 'string', description: '源段落文本锚点' },
                    paragraphs: { type: 'array', description: '目标段落号或文本列表', items: { type: 'string', description: '段号或文本' } },
                    startPara: { type: 'number', description: '目标起始段号' },
                    endPara: { type: 'number', description: '目标结束段号' },
                    section: { type: 'string', description: '目标章节名' },
                    includeStyle: { type: 'boolean', description: '复制样式（默认 true）' },
                    includeFont: { type: 'boolean', description: '复制字体（默认 true）' },
                    includeParagraph: { type: 'boolean', description: '复制段落格式（默认 true）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'apply_doc_preset',
            description: '一键套用中文专业排版预设（official 公文GB/T 9704 / thesis 学位论文 / business 商务报告 / contract 合同 / minimal 笔记）。',
            parameters: {
                type: 'object',
                properties: {
                    preset: { type: 'string', enum: ['official', 'thesis', 'business', 'contract', 'minimal'], description: '预设名' },
                    headerText: { type: 'string', description: '可选页眉标题文本' },
                    applyPageSetup: { type: 'boolean', description: '是否同步设置页边距纸张（默认 true）' },
                    applyHeaderFooter: { type: 'boolean', description: '是否同步设置页脚页码（默认 true）' },
                    dryRun: { type: 'boolean', description: 'true=仅预览受影响段落统计' }
                },
                required: ['preset']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'set_page_setup',
            description: '设置或读取页面布局（纸张A4/A3/B5/Letter/16开、横纵向、页边距、装订线、分栏、行号、首页/奇偶页不同）。',
            parameters: {
                type: 'object',
                properties: {
                    getOnly: { type: 'boolean', description: 'true=仅读取当前页面设置' },
                    action: { type: 'string', enum: ['set', 'get', 'outline'], description: 'set=设置，get=读单节，outline=读全部分节大纲' },
                    section: { type: 'string', description: '节号（1-based 或 "all"）' },
                    paperSize: { type: 'string', description: 'A4 / A3 / A5 / B5 / Letter / Legal / 16开 / 32开' },
                    orientation: { type: 'string', enum: ['portrait', 'landscape'], description: '纵向/横向' },
                    unit: { type: 'string', enum: ['cm', 'mm', 'pt', 'inch'], description: '数值单位（默认 cm）' },
                    marginTop: { type: 'number', description: '上边距' },
                    marginBottom: { type: 'number', description: '下边距' },
                    marginLeft: { type: 'number', description: '左边距' },
                    marginRight: { type: 'number', description: '右边距' },
                    gutter: { type: 'number', description: '装订线宽度' },
                    headerDistance: { type: 'number', description: '页眉距边界' },
                    footerDistance: { type: 'number', description: '页脚距边界' },
                    columns: { type: 'number', description: '分栏数（1~6）' },
                    columnLineBetween: { type: 'boolean', description: '栏间分隔线' },
                    mirrorMargins: { type: 'boolean', description: '对称页边距' },
                    differentFirstPage: { type: 'boolean', description: '首页不同' },
                    differentOddAndEven: { type: 'boolean', description: '奇偶页不同' },
                    lineNumbers: { type: 'boolean', description: '显示行号' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_header_footer',
            description: '分节页眉页脚与自动页码域管理（读取/设置/清空/添加 PAGE 与 NUMPAGES 页码域，支持首页与奇偶页）。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['get', 'set', 'clear', 'add_page_number', 'outline'], description: '操作类型（outline=读取全部分节与页眉页脚大纲）' },
                    target: { type: 'string', enum: ['header', 'footer'], description: '页眉或页脚' },
                    section: { type: 'number', description: '节编号（1-based，默认 1）' },
                    headerType: { type: 'string', enum: ['primary', 'first_page', 'even_pages'], description: '首页/奇偶页/常规页' },
                    text: { type: 'string', description: '页眉页脚文本' },
                    align: { type: 'string', enum: ['left', 'center', 'right'], description: '对齐方式' },
                    fontName: { type: 'string', description: '字体名' },
                    size: { type: 'number', description: '字号（磅）' },
                    color: { type: 'string', description: '文字颜色' },
                    borderBottom: { type: 'boolean', description: '页眉底分割线' },
                    borderTop: { type: 'boolean', description: '页脚顶分割线' },
                    linkToPrevious: { type: 'boolean', description: '是否同前节' },
                    pageNumberFormat: { type: 'string', enum: ['page', 'page_of_total', 'slash', 'dash'], description: '页码格式' },
                    startNumber: { type: 'number', description: '起始页码' },
                    numberStyle: { type: 'string', enum: ['arabic', 'roman_upper', 'roman_lower', 'chinese'], description: '页码数字样式' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'insert_break',
            description: '插入原生分页符/分栏符/分节符/换行符。',
            parameters: {
                type: 'object',
                properties: {
                    type: { type: 'string', enum: ['page', 'column', 'section_next', 'section_continuous', 'section_even', 'section_odd', 'line'], description: '分隔符类型' },
                    position: { type: 'string', enum: ['before', 'after', 'end', 'start', 'selection'], description: '插入位置' },
                    paraIndex: { type: 'number', description: '目标段落号' },
                    match: { type: 'string', description: '目标段落锚点文本' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'get_section_outline',
            description: '统一读取全文档分节大纲：每节页面设置、页眉/页脚文本与 linkToPrevious、页码数字样式/起始页码、目录数量与手动分页符位置（只读一次拿全）。',
            parameters: {
                type: 'object',
                properties: {}
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'insert_toc',
            description: '插入/更新/检查/移除原生自动目录域，或 update_fields 一键刷新全部域。insert 同参数幂等就地更新且已自动 Update() 并返回 fieldsStatus（无需紧接 update_fields / inspect / read_doc），确需替换失败时自动保留旧目录。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['insert', 'update', 'remove', 'inspect', 'update_fields'], description: '操作类型（inspect=只读查看目录条目/页码/域错误）' },
                    position: { type: 'string', enum: ['after', 'before', 'start', 'end'], description: '插入位置' },
                    paraIndex: { type: 'number', description: '锚点段落号' },
                    match: { type: 'string', description: '锚点文本（如 "目录"）' },
                    upperLevel: { type: 'number', description: '最高标题级（默认 1）' },
                    lowerLevel: { type: 'number', description: '最低标题级（默认 3）' },
                    includePageNumbers: { type: 'boolean', description: '是否显示页码（默认 true）' },
                    rightAlignPageNumbers: { type: 'boolean', description: '页码右对齐' },
                    tabLeader: { type: 'string', enum: ['dots', 'dashes', 'line', 'none'], description: '前导符样式' },
                    replaceExisting: { type: 'boolean', description: '先替换旧目录域（默认 true）' }
                }
            }
        }
    },
    /* ---------------- 原生表格与富对象 ---------------- */
    {
        type: 'function',
        function: {
            name: 'format_thesis',
            description: '学术论文专项排版与合规分析（GB/T 7713/7714）。自动分区识别封面、中英文摘要与关键词（标签加粗）、目录（跳过）、各级标题（可选自动提升纯文本标题）、正文（宋体+Times New Roman 首行2字符）、表题（keepWithNext）/图题、三线表、GB/T 7714 参考文献（悬挂缩进+类型标识/编号/句点检查），并支持前置罗马页码+正文阿拉伯从1重编分节与期刊正文双栏。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['analyze', 'format'], description: 'analyze=仅只读分析论文结构与 GB/T 合规问题；format=执行专项排版（默认 format）' },
                    profile: { type: 'string', enum: ['general', 'undergrad', 'master', 'journal'], description: 'general=通用学位论文(GB/T 7713)；undergrad=本科/课程论文；master=硕博双面装订(含装订线/章节另起页/罗马+阿拉伯分节)；journal=期刊投稿五号紧凑' },
                    dryRun: { type: 'boolean', description: 'true=仅预览受影响分区数量与合规提示，不修改文档' },
                    promoteHeadings: { type: 'boolean', description: '是否自动将纯文本学术标题（第X章/1.1/引言/参考文献/致谢/附录）提升入大纲（默认 true）' },
                    threeLineTables: { type: 'boolean', description: '是否将文档所有表格美化为三线表（默认 true）' },
                    formatReferences: { type: 'boolean', description: '是否将参考文献设为五号悬挂缩进（默认 true）' },
                    formatCaptions: { type: 'boolean', description: '是否统一图题/表题字号居中与表题 keepWithNext（默认 true）' },
                    formatKeywords: { type: 'boolean', description: '是否排版中英文关键词并加粗标签（默认 true）' },
                    boldKeywordLabel: { type: 'boolean', description: '是否加粗“关键词：”/“Key words:”标签（默认 true）' },
                    chapterPageBreak: { type: 'boolean', description: '是否让各章一级标题与参考文献/致谢/附录另起新页' },
                    applySectionNumbering: { type: 'boolean', description: '是否自动分节实现封面无页眉页脚、摘要/目录小写罗马页码、正文第1章起阿拉伯页码从 1 重编' },
                    bodyColumns: { type: 'number', description: '正文分栏数（1~3，期刊投稿可设 2）' },
                    headerText: { type: 'string', description: '自定义页眉文本（空串=不设页眉；省略=自动取论文标题）' },
                    bodyFont: { type: 'string', description: '覆盖正文中文字体（如 宋体）' },
                    bodySize: { type: 'number', description: '覆盖正文字号（pt，如 12 或 10.5）' },
                    lineSpacingRule: { type: 'string', enum: ['single', '1.5', 'double', 'exact', 'multiple'], description: '覆盖正文行距规则' },
                    lineSpacing: { type: 'number', description: '覆盖正文行距数值（如 exact 配 22）' },
                    marginTop: { type: 'number', description: '上边距（cm）' },
                    marginBottom: { type: 'number', description: '下边距（cm）' },
                    marginLeft: { type: 'number', description: '左边距（cm）' },
                    marginRight: { type: 'number', description: '右边距（cm）' },
                    gutter: { type: 'number', description: '装订线宽度（cm）' },
                    applyHeaderFooter: { type: 'boolean', description: '是否应用页眉页脚与页码（默认 true）' },
                    applyPageSetup: { type: 'boolean', description: '是否应用纸张与页边距（默认 true）' },
                    preserveExistingHeadings: { type: 'boolean', description: 'true=保留文档中已有大纲标题的字体/对齐/间距，仅排纯文本与新提升标题' },
                    preserveExistingPageSetup: { type: 'boolean', description: 'true=保留当前页面设置不被论文规范覆盖' },
                    preserveExistingHeaderFooter: { type: 'boolean', description: 'true=保留现有页眉页脚与页码不被重写' },
                    updateToc: { type: 'boolean', description: '排完后若存在目录域是否自动刷新（默认 true）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'read_word_table',
            description: '读取 Word 文档内指定序号的原生表格内容（二维数组，兼容合并单元格）。',
            parameters: {
                type: 'object',
                properties: {
                    tableIndex: { type: 'number', description: '表格序号（1-based，默认 1）' },
                    maxRows: { type: 'number', description: '最多读取行数（默认 100）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'insert_word_table',
            description: '插入原生 Word 表格（支持三线表 three_line / modern / grid 预设、列宽、对齐、跨页表头与表题）。',
            parameters: {
                type: 'object',
                properties: {
                    headers: { type: 'array', description: '表头列名数组', items: { type: 'string', description: '列名' } },
                    data: { type: 'array', description: '二维数据行数组', items: { type: 'array', description: '单行' } },
                    title: { type: 'string', description: '上方章节小标题' },
                    titleLevel: { type: 'number', description: '小标题级别（默认 2）' },
                    caption: { type: 'string', description: '自动生成表题（如 表 1 汇总表）' },
                    stylePreset: { type: 'string', enum: ['grid', 'three_line', 'modern', 'plain'], description: '表格样式预设' },
                    colWidths: { type: 'array', description: '列宽数组（cm）', items: { type: 'number', description: '宽度' } },
                    repeatHeader: { type: 'boolean', description: '跨页重复表头' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: '插入位置' },
                    paraIndex: { type: 'number', description: '锚点段落号' },
                    paraRef: { type: 'string', description: '稳定段落引用 p_xxxxxxxx' },
                    match: { type: 'string', description: '锚点文本或 p_xxxxxxxx' }
                },
                required: ['data']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_word_table',
            description: '全功能编辑已有原生表格：清单/读写单元格/增删行列/合并拆分/三线表样式/列宽/自适应/排序/导CSV/删除。',
            parameters: {
                type: 'object',
                properties: {
                    action: {
                        type: 'string',
                        enum: ['list', 'read', 'write_cell', 'write_data', 'add_row', 'delete_row', 'add_col', 'delete_col', 'merge_cells', 'split_cell', 'style', 'set_widths', 'autofit', 'sort', 'to_csv', 'delete'],
                        description: '操作类型'
                    },
                    tableIndex: { type: 'number', description: '表格序号（1-based）' },
                    row: { type: 'number', description: '行号（1-based）' },
                    col: { type: 'number', description: '列号（1-based）' },
                    value: { type: 'string', description: 'write_cell 值' },
                    values: { type: 'array', description: 'add_row/add_col 初始值列表', items: { type: 'string', description: '单元格值' } },
                    data: { type: 'array', description: 'write_data 二维数组', items: { type: 'array', description: '行' } },
                    rowIndex: { type: 'number', description: '增删行位置' },
                    colIndex: { type: 'number', description: '增删列位置' },
                    startRow: { type: 'number', description: '起始行' },
                    startCol: { type: 'number', description: '起始列' },
                    endRow: { type: 'number', description: '结束行' },
                    endCol: { type: 'number', description: '结束列' },
                    numRows: { type: 'number', description: 'split_cell 拆分行数' },
                    numCols: { type: 'number', description: 'split_cell 拆分列数' },
                    stylePreset: { type: 'string', enum: ['grid', 'three_line', 'modern', 'plain'], description: '表格样式预设' },
                    colWidths: { type: 'array', description: '列宽数组', items: { type: 'number', description: '宽度' } },
                    widthUnit: { type: 'string', enum: ['cm', 'mm', 'pt'], description: '列宽单位（默认 cm）' },
                    mode: { type: 'string', enum: ['window', 'content', 'fixed'], description: 'autofit 模式' },
                    column: { type: 'string', description: 'sort 排序列号或表头名' },
                    order: { type: 'string', enum: ['asc', 'desc'], description: '排序方向' },
                    header: { type: 'boolean', description: 'sort 是否含表头（默认 true）' },
                    repeatHeader: { type: 'boolean', description: '跨页重复表头' },
                    headerBg: { type: 'string', description: '表头背景色 hex' },
                    zebraBg: { type: 'string', description: '斑马纹背景色 hex' },
                    bold: { type: 'boolean', description: 'write_cell/style 是否加粗' },
                    italic: { type: 'boolean', description: 'style 是否斜体' },
                    fontName: { type: 'string', description: 'style 统一字体名' },
                    fontNameEastAsia: { type: 'string', description: 'style 中文字体名（如 宋体）' },
                    fontNameAscii: { type: 'string', description: 'style 西文字体名（如 Times New Roman）' },
                    size: { type: 'number', description: 'style 表内字号（磅，如 10.5/11）' },
                    lineSpacing: { type: 'number', description: 'style 固定行距（磅）' },
                    headerBold: { type: 'boolean', description: 'style 表头行是否加粗（默认 true）' },
                    headerTextColor: { type: 'string', description: 'style 表头文字色 hex' },
                    borderColor: { type: 'string', description: 'style 边框色 hex' },
                    vAlign: { type: 'string', enum: ['top', 'center', 'middle', 'bottom'], description: 'style 垂直对齐' },
                    color: { type: 'string', description: '文字颜色 hex' },
                    bgColor: { type: 'string', description: '单元格底纹 hex' },
                    align: { type: 'string', enum: ['left', 'center', 'right'], description: '对齐方式' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_bookmarks',
            description: '书签管理（list/add/read/replace/delete/goto）；replace 替换内容后会自动重建书签防丢失。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['list', 'add', 'read', 'replace', 'delete', 'goto', 'prune_toc'], description: '操作类型（list 默认隐藏 _Toc 内部书签；prune_toc 清理孤立目录内部书签）' },
                    includeInternal: { type: 'boolean', description: 'list 时是否同时显示 _Toc/_GoBack 等内部书签（默认 false）' },
                    name: { type: 'string', description: '书签名称' },
                    text: { type: 'string', description: 'replace 时的替换文本' },
                    match: { type: 'string', description: 'add 锚点文本或 p_xxxxxxxx' },
                    paraRef: { type: 'string', description: 'add 稳定段落引用 p_xxxxxxxx' },
                    paraIndex: { type: 'number', description: 'add 锚点段号' },
                    start: { type: 'number', description: 'add 全文 0-based 起始偏移（与 paraIndex/match 互斥，勿传段内偏移）' },
                    end: { type: 'number', description: 'add 全文 0-based 结束偏移（与 paraIndex/match 互斥，勿传段内偏移）' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'insert_image',
            description: '向文档插入图片（本地路径或 URL），支持宽高、单位、等比缩放、居中对齐、替代文字与自动图题。',
            parameters: {
                type: 'object',
                properties: {
                    path: { type: 'string', description: '图片文件路径或 URL' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: '插入位置' },
                    paraIndex: { type: 'number', description: '锚点段落号' },
                    paraRef: { type: 'string', description: '稳定段落引用 p_xxxxxxxx' },
                    match: { type: 'string', description: '锚点文本或 p_xxxxxxxx' },
                    width: { type: 'number', description: '宽度' },
                    height: { type: 'number', description: '高度' },
                    unit: { type: 'string', enum: ['cm', 'mm', 'pt', 'inch'], description: '尺寸单位（默认 cm）' },
                    keepAspect: { type: 'boolean', description: '锁定纵横比（默认 true）' },
                    align: { type: 'string', enum: ['left', 'center', 'right'], description: '对齐方式' },
                    altText: { type: 'string', description: '无障碍替代文字' },
                    caption: { type: 'string', description: '自动在下方添加图题' }
                },
                required: ['path']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_hyperlinks',
            description: '超链接管理（list/add/delete），支持外部网址 URL 或内部书签跳转。传 start/end 可精确替换字符范围；传 paraIndex/match + text 若该段已含 text 会原位挂链，否则插在段尾。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['list', 'add', 'delete'], description: '操作类型' },
                    url: { type: 'string', description: '外部网址 URL' },
                    bookmark: { type: 'string', description: '内部跳转书签名' },
                    text: { type: 'string', description: '显示文本' },
                    screenTip: { type: 'string', description: '悬停提示' },
                    start: { type: 'number', description: '精确起始字符偏移（可选）' },
                    end: { type: 'number', description: '精确结束字符偏移（可选）' },
                    index: { type: 'number', description: 'delete 序号（1-based）' },
                    includeInternal: { type: 'boolean', description: 'list 时是否包含目录内部 _Toc* 跳转超链接（默认 true，每项带 isTocInternal 标记）' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: '插入位置' },
                    paraIndex: { type: 'number', description: '锚点段号' },
                    match: { type: 'string', description: '锚点文本' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_notes',
            description: '脚注与尾注管理（type: footnote/endnote; action: list/add/update/delete）。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['list', 'add', 'update', 'delete'], description: '操作类型' },
                    type: { type: 'string', enum: ['footnote', 'endnote'], description: '脚注或尾注（默认 footnote）' },
                    text: { type: 'string', description: '注释文本' },
                    index: { type: 'number', description: 'update/delete 序号（1-based）' },
                    match: { type: 'string', description: 'add 锚点文本' },
                    paraIndex: { type: 'number', description: 'add 锚点段号' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_captions',
            description: '图/表/公式题注清单与自动递增编号插入。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['list', 'add'], description: '操作类型' },
                    label: { type: 'string', description: '题注标签（如 图/表/公式）' },
                    text: { type: 'string', description: '题注标题文字' },
                    number: { type: 'number', description: '可选手工编号（省略则自动递增）' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: '插入位置' },
                    paraIndex: { type: 'number', description: '锚点段号' },
                    match: { type: 'string', description: '锚点文本' }
                },
                required: ['action']
            }
        }
    },
    /* ---------------- 校对、修订、批注与批处理 ---------------- */
    {
        type: 'function',
        function: {
            name: 'proofread_doc',
            description: '本地零 API 中文校对引擎：检测错别字/的得地/在再/叠词(带白名单)/重复标点/未配对括号/中英混排/句式冗余/口语化，支持 autoFix 自动修复与批注标记。',
            parameters: {
                type: 'object',
                properties: {
                    mode: { type: 'string', enum: ['standard', 'formal', 'strict'], description: '校对严格度（formal/strict 检测口语化）' },
                    text: { type: 'string', description: '仅校对指定文本片段（省略=校对文档）' },
                    section: { type: 'string', description: '限定章节' },
                    startPara: { type: 'number', description: '起始段号' },
                    endPara: { type: 'number', description: '结束段号' },
                    autoFix: { type: 'boolean', description: 'true=自动修复高置信度错误（兼容修订模式与撤销）' },
                    minConfidence: { type: 'string', enum: ['high', 'medium'], description: 'autoFix 最低置信度（默认 high）' },
                    annotateAsComments: { type: 'boolean', description: 'true=把问题写入 Word 批注' },
                    dryRun: { type: 'boolean', description: 'true=仅预览待修复项' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'track_changes',
            description: '修订模式（Track Changes）管理：查询状态/开启/关闭/列出修订/接受或拒绝单条或全部修订。',
            parameters: {
                type: 'object',
                properties: {
                    action: {
                        type: 'string',
                        enum: ['status', 'enable', 'disable', 'list', 'accept', 'reject', 'accept_all', 'reject_all'],
                        description: '操作类型'
                    },
                    index: { type: 'number', description: 'accept/reject 时的修订序号（1-based）' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_comments',
            description: '批注协作管理（list/add/reply/resolve/delete/delete_all），支持锚定选区/段号/文本或偏移范围。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['list', 'add', 'reply', 'resolve', 'delete', 'delete_all'], description: '操作类型' },
                    text: { type: 'string', description: '批注或回复文本' },
                    author: { type: 'string', description: '可选批注作者名' },
                    index: { type: 'number', description: '目标批注序号（1-based）' },
                    resolved: { type: 'boolean', description: 'resolve 目标状态（默认 true）' },
                    match: { type: 'string', description: 'add 锚点文本或 p_xxxxxxxx' },
                    paraRef: { type: 'string', description: 'add 稳定段落引用 p_xxxxxxxx' },
                    paraIndex: { type: 'number', description: 'add 锚点段号' },
                    start: { type: 'number', description: 'add 全文 0-based 起始偏移（与 paraIndex/match 互斥，勿传段内偏移）' },
                    end: { type: 'number', description: 'add 全文 0-based 结束偏移（与 paraIndex/match 互斥，勿传段内偏移）' }
                },
                required: ['action']
            }
        }
    },
        {
            type: 'function',
            function: {
                name: 'undo_doc',
                description: '查看或撤销 Word 修改（支持内存快照与磁盘持久化 checkpoints 回退，面板重载后仍可恢复）。多步撤销前先传 action:"list" 查看内存栈与磁盘存档列表。',
                parameters: {
                    type: 'object',
                    properties: {
                        action: { type: 'string', enum: ['undo', 'list', 'restore_checkpoint'], description: '默认 undo；list 查看内存撤销栈与磁盘存档；restore_checkpoint 按 checkpointId 从磁盘恢复' },
                        steps: { type: 'number', description: '连续撤销步数（默认 1）' },
                        checkpointId: { type: 'string', description: 'restore_checkpoint 时的持久化存档 ID' },
                        force: { type: 'boolean', description: 'true=忽略文档名校验强制恢复（慎用）' },
                        reason: { type: 'string', description: '可选撤销说明' }
                    }
                }
            }
        },
    {
        type: 'function',
        function: {
            name: 'batch',
            description: '多步 Word 工具批量执行（{operations:[{tool,args}]}）。默认遇错即停并回滚，且禁止增删段后复用旧数字段号。',
            parameters: {
                type: 'object',
                properties: {
                    operations: {
                        type: 'array',
                        minItems: 1,
                        description: '步骤数组 [{"tool","args"}]',
                        items: {
                            type: 'object',
                            properties: {
                                tool: { type: 'string', description: '工具名' },
                                args: { type: 'object', description: '工具参数' }
                            },
                            required: ['tool', 'args']
                        }
                    },
                    stopOnError: { type: 'boolean', description: 'true=遇错即停并自动回滚（默认 true）' }
                },
                required: ['operations']
            }
        }
    }
]

export const WORD_TOOL_NAMES = WORD_TOOL_SCHEMAS.map((t) => t.function.name)

const unwrapBatchOperations = (raw) => extractBatchRawOps(raw)

export function isWordReadOnlyTool(name, args) {
    const a = args && typeof args === 'object' ? args : {}
    if (WORD_PURE_READ_TOOLS.has(name)) return true
    if (name === 'pull_sheet_data') {
        const act = String(a.action || 'context').toLowerCase()
        return act !== 'insert_table'
    }
    if (name === 'proofread_doc') {
        return (!a.autoFix && !a.annotateAsComments) || a.dryRun === true
    }
    if (name === 'set_page_setup') {
        const act = String(a.action || '').trim().toLowerCase()
        return !!a.getOnly || act === 'get' || act === 'outline'
    }
    if (name === 'undo_doc') {
        return String(a.action || 'undo').toLowerCase() === 'list'
    }
    if ((name === 'delete_paragraphs' || name === 'replace_doc_text' || name === 'smart_fill_field' || name === 'apply_doc_preset' || name === 'format_thesis' || name === 'format_paragraphs') && a.dryRun === true) {
        return true
    }
    if (name === 'format_thesis') {
        return String(a.action || 'format').toLowerCase() === 'analyze'
    }
    const allowedActions = WORD_ACTION_READ_OPS[name]
    if (allowedActions) {
        const act = String(a.action || 'list').toLowerCase()
        return allowedActions.has(act)
    }
    if (name === 'batch') {
        const { operations: ops } = unwrapBatchOperations(a)
        if (!ops || !ops.length) return false
        return ops.every((o) => {
            const tn = o && (o.tool || o.name)
            return !!tn && tn !== 'batch' && isWordReadOnlyTool(tn, o.args)
        })
    }
    return false
}

export function isWordMutatingCall(name, args) {
    return !isWordReadOnlyTool(name, args)
}

export function isWordDestructiveCall(name, args = {}) {
    const a = args && typeof args === 'object' ? args : {}
    if (name === 'delete_paragraphs' && a.dryRun !== true) {
        const span = Array.isArray(a.paragraphs) ? `${a.paragraphs.length} 处` : (a.match || `P${a.startPara}..P${a.endPara ?? a.startPara}`)
        return { destructive: true, reason: `删除 Word 段落（${span}）` }
    }
    if (name === 'replace_doc_text' && a.all !== false && a.dryRun !== true) {
        return { destructive: true, reason: `全文替换「${a.find || ''}」→「${a.replace || ''}」` }
    }
    if (name === 'manage_word_table') {
        const act = String(a.action || '').toLowerCase()
        if (act === 'delete') return { destructive: true, reason: `删除 Word 第 ${a.tableIndex || 1} 个表格` }
        if (act === 'delete_row' || act === 'delete_col') return { destructive: true, reason: `删除表格${act === 'delete_row' ? '行' : '列'}（表 ${a.tableIndex || 1}）` }
    }
    if (name === 'track_changes') {
        const act = String(a.action || '').toLowerCase()
        if (act === 'accept_all' || act === 'reject_all') return { destructive: true, reason: `${act === 'accept_all' ? '接受全部' : '拒绝全部'}修订` }
    }
    if (name === 'manage_comments' && String(a.action || '').toLowerCase() === 'delete_all') {
        return { destructive: true, reason: '删除文档中全部批注' }
    }
    if (name === 'manage_bookmarks' && String(a.action || '').toLowerCase() === 'delete') {
        return { destructive: true, reason: `删除书签「${a.name || ''}」` }
    }
    if (name === 'manage_doc' && String(a.action || '').toLowerCase() === 'close' && a.discardChanges) {
        return { destructive: true, reason: '放弃未保存修改并关闭文档' }
    }
    if (name === 'proofread_doc' && a.autoFix && a.dryRun !== true) {
        return { destructive: true, reason: '执行校对高置信度批量自动修复' }
    }
    if (name === 'apply_doc_preset' && a.dryRun !== true) {
        return { destructive: true, reason: `套用「${a.preset || 'business'}」整篇排版预设` }
    }
    if (name === 'format_thesis' && a.dryRun !== true && String(a.action || 'format').toLowerCase() !== 'analyze') {
        return { destructive: true, reason: `执行「${a.profile || 'general'}」学术论文专项排版` }
    }
    if (name === 'batch') {
        const { operations: ops } = unwrapBatchOperations(a)
        if (ops) {
            for (const op of ops) {
                const tn = op && (op.tool || op.name)
                if (!tn || tn === 'batch') continue
                const r = isWordDestructiveCall(tn, op.args)
                if (r.destructive) return r
            }
        }
    }
    return { destructive: false, reason: '' }
}

const CORE_WORD_TOOL_NAMES = new Set([
    'read_doc', 'search_doc', 'find_positions', 'audit_doc',
    'insert_text', 'replace_paragraph', 'replace_doc_text', 'delete_paragraphs',
    'insert_heading', 'format_paragraphs', 'insert_word_table', 'read_word_table',
    'get_section_outline', 'insert_break', 'insert_toc', 'undo_doc', 'batch'
])

const WORD_TOOL_GROUPS = [
    {
        tools: ['manage_doc', 'read_range', 'replace_range'],
        keywords: ['文档', '打开', '切换', '新建', '保存', '另存', '导出', 'pdf', '关闭', '字数', '统计', '偏移', '字符范围', '多文档']
    },
    {
        tools: ['format_text_range', 'copy_format', 'apply_doc_preset', 'format_thesis', 'manage_lists'],
        keywords: ['排版', '格式', '公文', '论文', '学位论文', '毕业论文', '课程论文', '期刊', '摘要', '关键词', '参考文献', '致谢', '附录', '合同', '商务', '预设', '格式刷', '列表', '编号', '项目符号', '高亮', '下划线', '删除线', '上标', '下标', '加粗', '标红', 'gb/t', '7713', '7714', '9704', '统一格式']
    },
    {
        tools: ['set_page_setup', 'manage_header_footer', 'get_section_outline'],
        keywords: ['页面', '纸张', 'a4', 'a3', 'b5', '横向', '纵向', '边距', '页边距', '装订线', '分栏', '行号', '页眉', '页脚', '页码', '奇偶页', '首页不同', '分节', '目录']
    },
    {
        tools: ['manage_word_table', 'manage_captions'],
        keywords: ['表格', '三线表', '单元格', '合并', '拆分', '增行', '删行', '加列', '删列', '列宽', '表头', '排序', 'csv', '表题', '图题', '题注', '斑马纹']
    },
    {
        tools: ['smart_fill_field', 'manage_bookmarks'],
        keywords: ['模板', '填写', '填空', '填槽', '占位符', '下划线', '合同', '表单', '书签', '字段', '申报书', '标书']
    },
    {
        tools: ['insert_image', 'manage_hyperlinks', 'manage_notes', 'manage_captions'],
        keywords: ['图片', '插图', '超链接', '链接', '脚注', '尾注', '注释', '图题', '题注', 'url', '截图']
    },
    {
        tools: ['proofread_doc', 'track_changes', 'manage_comments', 'find_positions', 'replace_range'],
        keywords: ['校对', '错别字', '语病', '标点', '口语', '修订', '批注', '审阅', '接受', '拒绝', '留痕', '核校', '检查', '体检', '的得地']
    },
    {
        tools: ['pull_sheet_data'],
        keywords: ['表格', 'excel', '数据', '汇总', '报表', '经营', '拉取', '统计', '隔壁', '同步', '图表', '插表', '三线表']
    }
]

/**
 * 智能选择 Word 工具集（readOnly 只返回只读工具；有 hint 时返回核心 + 意图命中的扩展组；无 hint 时返回全量）。
 */
export function selectWordTools(hint, opt = {}) {
    if (opt.readOnly) {
        return WORD_TOOL_SCHEMAS.filter((t) => {
            const nm = t.function.name
            return WORD_PURE_READ_TOOLS.has(nm) ||
                nm === 'pull_sheet_data' ||
                nm === 'proofread_doc' ||
                nm === 'format_thesis' ||
                nm === 'batch' ||
                !!WORD_ACTION_READ_OPS[nm] ||
                nm === 'set_page_setup'
        })
    }
    if (!hint || opt.includeAll) return WORD_TOOL_SCHEMAS
    const text = String(hint).toLowerCase()
    const picked = new Set(CORE_WORD_TOOL_NAMES)
    for (const g of WORD_TOOL_GROUPS) {
        if (g.keywords.some((kw) => text.includes(kw.toLowerCase()))) {
            for (const tn of g.tools) picked.add(tn)
        }
    }
    // 常规对话仅发 17 个核心工具（而非兜底吐全部 38 个 14K schema），需要专项能力时按关键词自动扩入
    return WORD_TOOL_SCHEMAS.filter((t) => picked.has(t.function.name))
}

export const WORD_SKILLS = [
    {
        id: 'thesis-format',
        title: '学术论文专项排版（GB/T 7713 / 7714 · 摘要/题注/三线表/参考文献/分节页码）',
        requiresTools: ['format_thesis'],
        keywords: ['论文', '学位论文', '毕业论文', '课程论文', '期刊', '摘要', 'abstract', '关键词', '参考文献', '致谢', '附录', '三线表', '7713', '7714', '答辩', '投稿', '罗马页码', '悬挂缩进'],
        body: `1) 先调用 format_thesis({ action:"analyze", profile:"general"|"undergrad"|"master"|"journal" }) 诊断论文结构与 GB/T 合规问题（摘要关键词配对与分号分隔、参考文献缺失 [J]/[M]/[D] 类型标识/重号/乱序/句点、图/表题号断档、无题注表格、章节跳号、悬空引用）。
2) 用 format_thesis({ action:"format", profile, dryRun:true }) 预览 planDetails（各分区具体段号）与 conflicts（将覆盖的已有标题/页面/页眉页脚/分节冲突清单）；如需保留已有格式可传 preserveExistingHeadings/preserveExistingPageSetup/preserveExistingHeaderFooter。
3) 硕博学位论文推荐 profile:"master"（含装订线 0.5cm、章节另起新页、封面无页眉页脚 + 摘要目录小写罗马页码 + 正文第1章起阿拉伯页码从 1 重编）；期刊投稿可用 profile:"journal" + bodyColumns:2。
4) 若文档需真目录域，可在 format_thesis 后调 insert_toc({ action:"insert" }) 与 update_fields，直接读取返回的 fieldsStatus（或 insert_toc({ action:"inspect" })）；再跑 audit_doc 收尾。`
    },
    {
        id: 'doc-format',
        title: '公文与论文规范排版（预设/中西文字体/样式/目录域）',
        requiresTools: ['format_paragraphs'],
        keywords: ['排版', '格式', '样式', '公文', '论文', '合同', '预设', '目录', '分页', '字体', '字号', '行距', '缩进', '标题', '大纲', '普通(网站)', '格式刷'],
        body: `1) 一键规范化：用 apply_doc_preset({ preset: "official"|"thesis"|"business"|"contract"|"minimal" }) 可同时设置纸张边距、标题层级样式与页码（先 dryRun 预览）。
2) 精细排版：已有标题升大纲用 format_paragraphs({ headingLevel })，清洗网页残留样式用 style:"正文"；中西文分离传 fontNameEastAsia:"宋体" 与 fontNameAscii:"Times New Roman"；悬挂缩进传 hangingIndent。
3) 行内重点词用 format_text_range({ find, bold, color, highlight })，同风格复用用 copy_format。
4) 真目录域：先让章节进入 H1~H3，再调 insert_toc({ action:"insert" }) 与 update_fields。`
    },
    {
        id: 'doc-layout',
        title: '页面布局、分节页眉页脚与自动页码',
        requiresTools: ['set_page_setup', 'manage_header_footer'],
        keywords: ['页面', '纸张', 'a4', '横向', '纵向', '边距', '分栏', '分节', '页眉', '页脚', '页码', '首页不同', '奇偶页'],
        body: `1) 先用 get_section_outline({}) 一次看清总节数、每节页面设置、页眉/页脚文本与 linkToPrevious、页码数字样式/起始页码和手动分页符位置。
2) 用 set_page_setup({ paperSize:"A4", orientation, marginTop/Bottom/Left/Right, unit:"cm", columns, differentFirstPage, differentOddAndEven }) 统一或按节设置页面。
3) 分节隔离页眉页脚：先 insert_break({ type:"section_next" })（注意 type:"page" 不产生新节！），再调 manage_header_footer({ action:"set", section:2, linkToPrevious:false, text })。
4) 自动页码域：manage_header_footer({ action:"add_page_number", target:"footer", pageNumberFormat:"page_of_total"|"dash"|"page"|"slash" })。`
    },
    {
        id: 'doc-template',
        title: '合同/表单模板智能填槽与书签替换',
        requiresTools: ['smart_fill_field'],
        keywords: ['模板', '填写', '填空', '填槽', '占位符', '下划线', '合同', '表单', '书签', '申报书', '标书'],
        body: `1) 填写模板字段优先调 smart_fill_field（支持单条或批量 fields），自动识别 {{占位符}}、下划线 ____、表格标签右邻格、冒号后与标签后，严禁直接 replace_doc_text 破坏字段名。
2) 若文档使用书签占位，调 manage_bookmarks({ action:"list" }) 查看后用 action:"replace" 替换（会自动重建书签防丢失）。`
    },
    {
        id: 'doc-table',
        title: '原生 Word 表格深度编辑与三线表',
        requiresTools: ['manage_word_table'],
        keywords: ['表格', '三线表', '单元格', '合并', '拆分', '增行', '删行', '加列', '删列', '列宽', '排序', 'csv', '表题'],
        body: `1) 先 manage_word_table({ action:"list" }) 查看文档内所有表格结构。
2) 学术三线表直接用 stylePreset:"three_line"（或 manage_word_table action:"style"），自动配置 1.5pt 顶/底线与 0.75pt 表头下线并开启跨页重复表头。
3) 支持 write_cell/write_data/add_row/delete_row/add_col/delete_col/merge_cells/split_cell/set_widths/sort/to_csv。`
    },
    {
        id: 'doc-proofread',
        title: '中文校对、修订留痕 (Track Changes) 与批注协作',
        requiresTools: ['proofread_doc'],
        keywords: ['校对', '错别字', '语病', '标点', '口语', '修订', '批注', '审阅', '接受', '拒绝', '留痕', '的得地'],
        body: `1) 规范校对流程：先 track_changes({ action:"enable" }) 开启修订留痕 → proofread_doc({ mode:"formal" }) 全面扫描错别字/的得地/在再/叠词/标点/冗余/口语化。
2) 需要精确改动时用 find_positions 拿偏移再 replace_range（修订模式自动留痕）；或直接 proofread_doc({ autoFix:true, dryRun:true }) 预览后修复高置信度错误（修复后用返回的 updatedParagraphs[].paraRef 或 paraIndex 定位）。
3) 需人工复核的意见用 manage_comments({ action:"add" }) 或 proofread_doc({ annotateAsComments:true }) 写入批注。`
    },
    {
        id: 'doc-objects',
        title: '图片、超链接、脚注尾注与题注',
        requiresTools: ['insert_image'],
        keywords: ['图片', '插图', '超链接', '链接', '脚注', '尾注', '注释', '图题', '表题', '题注'],
        body: `插图用 insert_image（可同时传 width/unit/align/caption）；超链接用 manage_hyperlinks（支持外部 URL 或内部书签）；学术脚注/尾注用 manage_notes；自动编号题注用 manage_captions。`
    },
    {
        id: 'doc-polish',
        title: '润色改写与结构精简',
        requiresTools: ['replace_paragraph'],
        keywords: ['润色', '改写', '扩写', '精简', '缩写', '书面', '总结', '摘要'],
        body: `改写先读原段（read_doc），再用 replace_paragraph({ match/index, text, preserveStyle:true }) 保留原段落样式与段落分隔。
多段非连续清理用 delete_paragraphs({ paragraphs:[...], dryRun:true }) 预览后再倒序删除。`
    },
    {
        id: 'doc-audit',
        title: '文档核校、文献引用与结构体检',
        requiresTools: ['audit_doc'],
        keywords: ['检查', '体检', '核校', '空行', '跳级', '参考文献', '引用', '问题', 'audit'],
        body: `audit_doc 一次检测：连续空行、标题跳级、网页残留样式(dirtyStyles)、假目录(fakeTocParagraphs)、孤立静态目录行(orphanFakeTocParagraphs)、目录域残余空段(tocResidualEmptyParagraphs)、域错误(tocFieldErrors)、空目录域(tocEmptyEntries)、目录过期/缺项(tocStaleEntries)、未刷新页码域(unupdatedPageFields)、悬空引用(danglingCitations)、表格空单元格、页面参数摘要与高置信错别字摘要；并返回 issuesSummary 与 fieldsStatus。`
    },
    {
        id: 'doc-multidoc',
        title: '多文档管理与导出 PDF',
        requiresTools: ['manage_doc'],
        keywords: ['打开', '切换', '新建', '保存', '另存', '导出', 'pdf', '关闭', '字数', '统计'],
        body: `用 manage_doc 支持 list_open / switch / open / new / save / save_as / export_pdf / close / stats。关闭含未保存修改的文档会触发保护确认。`
    },
    {
        id: 'sheet-to-word',
        title: '表格数据联动作报告',
        requiresTools: ['pull_sheet_data'],
        keywords: ['表格', 'excel', '数据', '汇总', '报表', '经营', '拉取', '统计', '报告', '同步'],
        body: `1) pull_sheet_data({ action:"context" }) 看工作簿结构；
2) pull_sheet_data({ action:"profile", groupBy, aggs }) 或 read 拿准确数值；
3) insert_heading / insert_text 写分析，insert_word_table({ stylePreset:"modern"|"three_line" }) 插入原生表。`
    }
]

export function matchWordSkills(text, opt = {}) {
    const max = opt.max ?? 3
    if (!text) return []
    const avail = opt.availableTools
        ? (opt.availableTools instanceof Set ? opt.availableTools : new Set(opt.availableTools))
        : null
    const lower = String(text).toLowerCase()
    return WORD_SKILLS
        .filter((s) => !avail || !Array.isArray(s.requiresTools) || s.requiresTools.every((t) => avail.has(t)))
        .map((s) => ({ skill: s, score: s.keywords.reduce((n, kw) => n + (lower.includes(kw.toLowerCase()) ? 1 : 0), 0) }))
        .filter((x) => x.score > 0)
        .sort((a, b) => b.score - a.score)
        .slice(0, max)
        .map((x) => x.skill)
}

export const renderWordSkills = (skills) => (skills && skills.length ? skills.map((s) => `【${s.title}】\n${s.body}`).join('\n\n') : '')

export function buildWordSelectionBlock(sel) {
    if (!sel || !sel.text) return ''
    const clip = sel.text.length > 500 ? `${sel.text.slice(0, 500)}…` : sel.text
    const loc = sel.paraIndex
        ? `位于 P${sel.paraIndex}${sel.endParaIndex && sel.endParaIndex !== sel.paraIndex ? `..P${sel.endParaIndex}` : ''}` +
          `（样式：${sel.paraStyle || '正文'}${sel.paraLevel ? ` / H${sel.paraLevel}` : ''}` +
          `${Number.isFinite(sel.offsetInPara) ? `，段内偏移 ${sel.offsetInPara}` : ''}）`
        : ''
    const paraCtx = sel.paraPreview ? `\n所在段落全文预览：${sel.paraPreview}` : ''
    const inTocWarn = /^(?:目录|toc)\s*[1-9]\d*$/i.test(String(sel.paraStyle || '').trim())
        ? `\n⚠ 注意：当前选区位于目录域条目内（${sel.paraStyle}），切勿在 position:"selection" 或该段号直接 insert_text/replace_paragraph，以免污染目录域；修改正文请先定位到对应标题段，刷新目录请用 insert_toc({ action:"update_fields" })。`
        : ''
    return `【用户当前选中文本】（约 ${sel.chars} 字${loc ? ` · ${loc}` : ''}）\n选中内容：「${clip}」${paraCtx}${inTocWarn}\n` +
        '用户说「这段 / 这句 / 选中内容 / 这里」时，请结合上述所在段落编号（P#）定位并执行。'
}

const isCountChangingStep = (tn, args = {}) => {
    const a = args && typeof args === 'object' ? args : {}
    if (tn === 'delete_paragraphs') return a.dryRun !== true
    if (tn === 'insert_text' || tn === 'insert_heading' || tn === 'insert_word_table' || tn === 'insert_image' || tn === 'insert_break') return true
    if (tn === 'insert_toc') {
        const act = String(a.action || 'insert').toLowerCase()
        return act === 'insert' || act === 'delete' || act === 'remove' || act === 'update_fields' || act === 'update'
    }
    if (tn === 'manage_captions') {
        const act = String(a.action || 'list').toLowerCase()
        return act === 'add' || act === 'insert'
    }
    if (tn === 'undo_doc') {
        return String(a.action || 'undo').toLowerCase() !== 'list'
    }
    return false
}
const hasNumericParaRef = (a = {}) => {
    if (a.match || a.section) return false
    if (a.paraIndex !== undefined || a.index !== undefined || a.startPara !== undefined || a.endPara !== undefined ||
        a.fromPara !== undefined || a.start !== undefined || a.end !== undefined || a.startPos !== undefined || a.endPos !== undefined) return true
    if (Array.isArray(a.paragraphs) && a.paragraphs.some((x) => typeof x === 'number' || /^\d+$/.test(String(x)))) return true
    return false
}

const WORD_EXTRA_ARGS = {
    insert_text: ['skipUndo'],
    replace_paragraph: ['paraIndex', 'skipUndo'],
    replace_range: ['startPos', 'endPos', 'skipUndo'],
    replace_doc_text: ['findText', 'replaceText', 'replaceAll', 'skipUndo'],
    delete_paragraphs: ['skipUndo'],
    insert_heading: ['skipUndo'],
    smart_fill_field: ['fill_mode', 'skipUndo'],
    manage_lists: ['match', 'paraIndex', 'skipUndo'],
    format_paragraphs: ['paraIndex', 'index', 'widowControl', 'skipUndo'],
    format_text_range: ['startPara', 'endPara', 'match', 'skipUndo'],
    copy_format: ['match', 'paraIndex', 'paraRef', 'skipUndo'],
    apply_doc_preset: ['skipUndo'],
    format_thesis: ['skipUndo'],
    set_page_setup: ['pageWidth', 'pageHeight', 'columnSpacing', 'skipUndo'],
    manage_header_footer: ['unlink', 'bold', 'showFirstPage', 'skipUndo'],
    insert_break: ['skipUndo'],
    insert_toc: ['useHyperlinks', 'trackFieldUpdates', 'skipUndo'],
    manage_doc: ['path', 'template'],
    insert_word_table: ['style', 'fontName', 'size', 'cellAlign', 'headerBold', 'headerBg', 'headerTextColor', 'zebraBg', 'borderColor', 'skipUndo'],
    manage_word_table: ['style', 'fontName', 'size', 'cellAlign', 'headerBold', 'headerTextColor', 'borderColor', 'maxRows', 'skipUndo'],
    manage_bookmarks: ['position', 'skipUndo'],
    insert_image: ['imagePath', 'filePath', 'url', 'linkToFile', 'saveWithDoc', 'skipUndo'],
    manage_hyperlinks: ['address', 'subAddress', 'textToDisplay', 'paraRef', 'skipUndo'],
    manage_notes: ['start', 'end', 'position', 'paraRef', 'skipUndo'],
    manage_captions: ['paraRef', 'skipUndo'],
    proofread_doc: ['paraIndex', 'startOffset', 'skipUndo'],
    track_changes: ['skipUndo'],
    manage_comments: ['skipUndo']
}

const OMISSION_STUB_RE = /^\[[^\]]*此参数为省略标记[^\]]*\]$/
const WORD_ENUM_ALIASES = {
    'manage_lists.listType': ['ordered', 'none'],
    'format_paragraphs.listType': ['remove', 'ordered'],
    'manage_header_footer.pageNumberFormat': ['chinese_dash'],
    'manage_header_footer.numberStyle': ['letter_upper', 'letter_lower'],
    'insert_word_table.stylePreset': ['academic', '三线表'],
    'manage_word_table.stylePreset': ['academic', '三线表']
}

/**
 * Word 工具小模型参数容错归一化（在 assertKnownWordArgs 前执行，仅归并无歧义同义键与标量/字符串数字包装）。
 */
export function normalizeWordToolArgs(name, rawArgs) {
    if (!rawArgs || typeof rawArgs !== 'object' || Array.isArray(rawArgs)) return rawArgs
    const out = { ...rawArgs }

    const toNum = (k) => {
        if (typeof out[k] === 'string' && /^-?\d+(?:\.\d+)?$/.test(out[k].trim())) {
            out[k] = Number(out[k].trim())
        }
    }
    const moveKey = (from, to) => {
        if (out[to] === undefined && out[from] !== undefined) {
            out[to] = out[from]
            delete out[from]
        }
    }

    if (name === 'replace_paragraph') {
        moveKey('paraIndex', 'index')
        moveKey('content', 'text')
        moveKey('newText', 'text')
        toNum('index')
    } else if (name === 'insert_text') {
        moveKey('content', 'text')
        moveKey('index', 'paraIndex')
        moveKey('headingLevel', 'level')
        toNum('paraIndex'); toNum('level')
    } else if (name === 'insert_heading') {
        moveKey('title', 'text')
        moveKey('content', 'text')
        moveKey('index', 'paraIndex')
        moveKey('headingLevel', 'level')
        toNum('paraIndex'); toNum('level')
    } else if (name === 'replace_doc_text') {
        moveKey('oldText', 'find'); moveKey('search', 'find'); moveKey('findText', 'find')
        moveKey('newText', 'replace'); moveKey('replaceText', 'replace')
        moveKey('replaceAll', 'all')
    } else if (name === 'search_doc') {
        moveKey('keyword', 'query'); moveKey('find', 'query'); moveKey('text', 'query')
    } else if (name === 'find_positions') {
        moveKey('query', 'findText'); moveKey('find', 'findText'); moveKey('keyword', 'findText')
    } else if (name === 'delete_paragraphs') {
        if (out.paragraphs !== undefined && !Array.isArray(out.paragraphs)) out.paragraphs = [out.paragraphs]
        if (out.paragraphs === undefined && out.paraIndex !== undefined) { out.paragraphs = [out.paraIndex]; delete out.paraIndex }
        if (out.paragraphs === undefined && out.index !== undefined) { out.paragraphs = [out.index]; delete out.index }
        toNum('startPara'); toNum('endPara'); toNum('count')
    } else if (name === 'format_paragraphs') {
        if (out.paragraphs !== undefined && !Array.isArray(out.paragraphs)) out.paragraphs = [out.paragraphs]
        moveKey('fontSize', 'size')
        moveKey('level', 'headingLevel')
        moveKey('alignment', 'align')
        if (typeof out.align === 'string' && out.align.trim().toLowerCase() === 'middle') out.align = 'center'
        toNum('headingLevel'); toNum('size'); toNum('startPara'); toNum('endPara')
    } else if (name === 'format_text_range') {
        moveKey('fontSize', 'size')
        toNum('size'); toNum('paraIndex'); toNum('start'); toNum('end')
    } else if (name === 'insert_word_table') {
        moveKey('preset', 'stylePreset')
        if (out.data === undefined && Array.isArray(out.rows)) { out.data = out.rows; delete out.rows }
    } else if (name === 'manage_word_table') {
        moveKey('preset', 'stylePreset')
        moveKey('text', 'value'); moveKey('content', 'value')
        toNum('tableIndex'); toNum('row'); toNum('col')
    } else if (name === 'manage_comments') {
        moveKey('content', 'text'); moveKey('comment', 'text')
        if (String(out.action || '').toLowerCase() === 'add') moveKey('index', 'paraIndex')
        toNum('paraIndex'); toNum('index')
    } else if (name === 'set_page_setup') {
        moveKey('top', 'marginTop'); moveKey('bottom', 'marginBottom')
        moveKey('left', 'marginLeft'); moveKey('right', 'marginRight')
        toNum('marginTop'); toNum('marginBottom'); toNum('marginLeft'); toNum('marginRight'); toNum('columns')
    } else if (name === 'manage_header_footer') {
        moveKey('content', 'text')
        toNum('section'); toNum('size'); toNum('startNumber')
    } else if (name === 'undo_doc') {
        toNum('steps')
    } else if (name === 'read_doc') {
        toNum('startPara'); toNum('endPara'); toNum('maxChars')
    } else if (name === 'batch') {
        moveKey('steps', 'operations'); moveKey('ops', 'operations'); moveKey('calls', 'operations')
    }

    return out
}

/**
 * 未知参数与非法枚举值直接报 EARGS（学习 Sheet Agent `tools.js` 的 assertKnownArgs）。
 * 以前传了 schema 里没有的参数或非法枚举（如 stylePreset:"foo" / align:"middle"）会被静默忽略并报“成功”。
 */
function assertKnownWordArgs(name, args) {
    if (!args || typeof args !== 'object' || Array.isArray(args)) return
    const schema = WORD_TOOL_SCHEMAS.find((t) => t.function.name === name)
    if (!schema) return
    const props = (schema.function.parameters && schema.function.parameters.properties) || {}
    const allowed = new Set(Object.keys(props))
    for (const k of WORD_EXTRA_ARGS[name] || []) allowed.add(k)
    const unknown = Object.keys(args).filter((k) => !allowed.has(k))
    if (unknown.length) {
        const hintList = allowed.size ? [...allowed].join('、') : '（无参数）'
        const err = new Error(`[EARGS] ${name} 不认识参数：${unknown.join('、')}。\n→ 可用参数：${hintList}`)
        err.code = 'EARGS'
        err.retryable = false
        throw err
    }
    for (const [k, v] of Object.entries(args)) {
        if (typeof v === 'string' && OMISSION_STUB_RE.test(v.trim())) {
            const err = new Error(
                `[EARGS] ${name} 的参数 ${k} 收到了历史压缩生成的「省略标记」占位文本，不能作为真实参数值执行。` +
                '\n→ 请勿照抄历史省略标记，重新给出完整的真实参数值。'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        const def = props[k]
        if (def && Array.isArray(def.enum) && def.enum.length && v !== undefined && v !== null && v !== '') {
            const norm = String(v).toLowerCase().trim()
            const aliases = WORD_ENUM_ALIASES[`${name}.${k}`] || []
            const okSet = new Set([...def.enum, ...aliases].map((x) => String(x).toLowerCase().trim()))
            if (!okSet.has(norm)) {
                const err = new Error(`[EARGS] ${name} 的参数 ${k}="${v}" 无效。\n→ 可选值：${def.enum.join('、')}`)
                err.code = 'EARGS'
                err.retryable = false
                throw err
            }
        }
    }
}

function replayOfWord(step, tool, args) {
    let text = ''
    try { text = JSON.stringify(args ?? {}) } catch { text = '' }
    if (text && text.length <= 1200) {
        return { step, tool, args, hint: '改这里出错的字段后重发本步即可' }
    }
    return {
        step, tool,
        argsSummary: { keys: Object.keys(args || {}), chars: text.length },
        hint: '参数过长未回显：沿用上一轮调用里的参数，只改出错字段后重发本步'
    }
}

function buildWordStateSummary(wordApi) {
    try {
        const info = wordApi && wordApi.docInfo ? wordApi.docInfo({ allowCache: true, fastIfLarge: true }) : null
        if (!info || !info.open) return null
        return {
            paragraphs: info.paragraphs,
            words: info.words,
            tocCount: info.tocCount,
            headingsCount: (info.headings && info.headings.length) || 0,
            tables: info.tables,
            tableChars: info.tableChars || 0,
            revisionsCount: info.revisionsCount || 0,
            commentsCount: info.commentsCount || 0
        }
    } catch { return null }
}

/** 构造 WPS 文字（Word）工具执行器。 */
export function createWordToolRunner(wordApi, opt = {}) {
    let docVersion = 0
    let readCursor = { version: -1, fp: '', coveredEnd: 0, total: 0 }
    const currentDocFp = () => {
        try {
            if (wordApi && typeof wordApi.docFingerprint === 'function' && typeof wordApi.activeDoc === 'function') {
                return wordApi.docFingerprint(wordApi.activeDoc())
            }
            const info = wordApi?.docInfo?.({ allowCache: true, fastIfLarge: true })
            return info ? `${info.name || ''}|${info.paragraphs || 0}|${info.totalChars || 0}` : ''
        } catch { return '' }
    }

    const snapState = () => buildWordStateSummary(wordApi)

    const resolveBase = () => (typeof opt.getServiceBase === 'function' ? opt.getServiceBase() : opt.serviceBase) ||
        (typeof location !== 'undefined' && /^https?:/i.test(location.origin || '') ? location.origin : 'http://127.0.0.1:8787')
    const resolveToken = () => String((typeof opt.getToken === 'function' ? opt.getToken() : opt.token) || '')

    async function pullSheetData(args = {}) {
        const action = String(args.action || 'context').toLowerCase()
        const base = String(resolveBase()).replace(/\/+$/, '')
        const headers = { 'Content-Type': 'application/json' }
        const tok = resolveToken()
        if (tok) headers.Authorization = `Bearer ${tok}`

        const callApi = async (method, path, body, timeoutMs = 30000) => {
            if (typeof fetch !== 'function') throw new Error('当前环境不支持 fetch，无法连接本地表格服务')
            const ctrl = typeof AbortController === 'function' ? new AbortController() : null
            const timer = ctrl ? setTimeout(() => ctrl.abort(), timeoutMs) : null
            let res
            try {
                res = await fetch(`${base}${path}`, {
                    method,
                    headers,
                    ...(body ? { body: JSON.stringify(body) } : {}),
                    ...(ctrl ? { signal: ctrl.signal } : {})
                })
            } catch (e) {
                if (e && e.name === 'AbortError') {
                    const err = new Error(`跨应用读取 WPS 表格超时（${Math.round(timeoutMs / 1000)}s），请确认 WPS 表格未弹出阻塞对话框且数据范围合理。`)
                    err.code = 'ETIMEOUT'
                    throw err
                }
                throw e
            } finally {
                if (timer) clearTimeout(timer)
            }
            const data = await res.json().catch(() => ({}))
            if (!res.ok || (data && data.ok === false)) {
                const rawMsg = (data && data.error) || `HTTP ${res.status}`
                const noSheetHost = /没有已连接的 WPS 加载项/.test(rawMsg)
                const hint = noSheetHost ? '请在 WPS 表格里打开工作簿并连接「表格 Agent」面板后再重试。' : ''
                const err = new Error(hint ? `${rawMsg}\n→ ${hint}` : rawMsg)
                if (noSheetHost) {
                    err.code = 'ENOSHEET_HOST'
                    err.hint = hint
                    err.retryable = false
                }
                throw err
            }
            return data && data.result !== undefined ? data.result : data
        }

        if (action === 'context') return callApi('POST', '/api/context', {})
        if (action === 'sheets') return callApi('GET', '/api/sheets')
        if (action === 'read') {
            const hasWhere = Array.isArray(args.where) ? args.where.length > 0 : !!(args.where && typeof args.where === 'object')
            const res = await callApi('POST', '/api/read', { address: args.address || '', ...(args.book ? { book: args.book } : {}), maxRows: args.maxRows || 80, ...(args.header !== undefined ? { header: args.header } : {}), ...(hasWhere ? { where: args.where } : {}) }, 65000)
            if (hasWhere && !(res && (res.whereApplied === true || res.filtered === true))) {
                const err = new Error('[ESERVER_OUTDATED] where 过滤条件未被本地服务端执行（旧版 server.js 忽略了 where 参数，已拒绝返回未过滤数据）。\n→ 请重启本地服务（如 npm run daemon:stop; npm run daemon）并重载任务窗格后重试。')
                err.code = 'ESERVER_OUTDATED'
                err.retryable = false
                throw err
            }
            return res
        }
        if (action === 'profile') {
            const hasWhere = Array.isArray(args.where) ? args.where.length > 0 : !!(args.where && typeof args.where === 'object')
            if (args.groupBy || args.aggs || hasWhere) {
                const res = await callApi('POST', '/api/group-summary', { address: args.address || '', ...(args.book ? { book: args.book } : {}), groupBy: args.groupBy || '__ALL__', aggs: args.aggs, ...(args.header !== undefined ? { header: args.header } : {}), ...(hasWhere ? { where: args.where } : {}) }, 65000)
                if (hasWhere && !(res && res.whereApplied === true)) {
                    const err = new Error('[ESERVER_OUTDATED] where 过滤条件未被本地服务端执行（旧版 server.js 忽略了 where 参数，已拒绝返回未过滤数据）。\n→ 请重启本地服务（如 npm run daemon:stop; npm run daemon）并重载任务窗格后重试。')
                    err.code = 'ESERVER_OUTDATED'
                    err.retryable = false
                    throw err
                }
                return res
            }
            return callApi('POST', '/api/profile', { address: args.address || '', ...(args.book ? { book: args.book } : {}), ...(args.header !== undefined ? { header: args.header } : {}) }, 65000)
        }
        if (action === 'charts') {
            return callApi('POST', '/api/chart', { action: 'list', ...(args.address ? { sheet: args.address } : {}), ...(args.book ? { book: args.book } : {}) }, 30000)
        }
        if (action === 'export_chart') {
            const exported = await callApi('POST', '/api/chart', {
                action: 'export',
                ...(args.chartName ? { name: args.chartName } : {}),
                ...(args.chartIndex !== undefined ? { index: args.chartIndex } : {}),
                ...(args.outputPath ? { path: args.outputPath } : {}),
                ...(args.address ? { sheet: args.address } : {}),
                ...(args.book ? { book: args.book } : {})
            }, 30000)
            return {
                ...exported,
                hint: '图表导出后可调用 insert_image({ path }) 将图片插入 Word 文档。'
            }
        }
        if (action === 'insert_table') {
            const hasWhere = Array.isArray(args.where) ? args.where.length > 0 : !!(args.where && typeof args.where === 'object')
            const maxRows = Math.min(80, Math.max(1, Number(args.maxRows) || 60))
            let srcRes
            let grid = []
            if (args.groupBy || args.aggs) {
                srcRes = await callApi('POST', '/api/group-summary', {
                    address: args.address || '',
                    ...(args.book ? { book: args.book } : {}),
                    groupBy: args.groupBy || '__ALL__',
                    aggs: args.aggs,
                    ...(args.header !== undefined ? { header: args.header } : {}),
                    ...(hasWhere ? { where: args.where } : {}),
                    asTable: true
                }, 65000)
                if (Array.isArray(srcRes?.table) && srcRes.table.length) {
                    grid = srcRes.table.slice(0, maxRows)
                } else if (Array.isArray(srcRes?.rows) && srcRes.rows.length) {
                    const cols = Object.keys(srcRes.rows[0] || {})
                    if (cols.length) {
                        grid = [cols, ...srcRes.rows.slice(0, Math.max(1, maxRows - 1)).map((r) => cols.map((c) => (r[c] ?? '')))]
                    }
                }
            } else {
                srcRes = await callApi('POST', '/api/read', {
                    address: args.address || '',
                    ...(args.book ? { book: args.book } : {}),
                    maxRows,
                    ...(args.header !== undefined ? { header: args.header } : {}),
                    ...(hasWhere ? { where: args.where } : {})
                }, 65000)
                if (Array.isArray(srcRes?.values)) grid = srcRes.values
            }
            if (!grid.length || !Array.isArray(grid[0]) || !grid[0].length) {
                const err = new Error('[ENOENT] 未从 WPS 表格读取到可插入的二维数据（区域为空或表头缺失）')
                err.code = 'ENOENT'
                throw err
            }
            const data = grid.map((row) => (Array.isArray(row) ? row : [row]).map((c) => (c === null || c === undefined ? '' : String(c))))
            const tableRes = wordApi.insertWordTable({
                data,
                ...(args.caption ? { caption: args.caption } : {}),
                stylePreset: args.tableStyle || 'three_line',
                position: args.position || 'end',
                ...(args.paraIndex !== undefined ? { paraIndex: args.paraIndex } : {}),
                ...((args.match || args.paraRef) ? { match: args.match || args.paraRef } : {})
            })
            return {
                inserted: true,
                sourceSheet: srcRes?.sheet || '',
                sourceAddress: srcRes?.address || args.address || '',
                rows: data.length,
                cols: Math.max(...data.map((r) => r.length)),
                table: tableRes
            }
        }
        const err = new Error(`pull_sheet_data 不支持的 action="${args.action}"`)
        err.code = 'EARGS'
        throw err
    }

    async function fetchWordDiskCheckpoints(docName = '') {
        if (typeof fetch !== 'function') return null
        const explicitBase = typeof opt.getServiceBase === 'function' ? opt.getServiceBase() : opt.serviceBase
        const locBase = (typeof location !== 'undefined' && /^https?:/i.test(location.origin || '')) ? location.origin : ''
        const base = String(explicitBase || locBase || '').replace(/\/+$/, '')
        if (!base) return null
        const ctrl = typeof AbortController === 'function' ? new AbortController() : null
        const timer = ctrl ? setTimeout(() => ctrl.abort(), 2000) : null
        try {
            const qs = new URLSearchParams({ kind: 'word' })
            if (docName) qs.set('doc', docName)
            const headers = {}
            const tok = resolveToken()
            if (tok) headers.Authorization = `Bearer ${tok}`
            const res = await fetch(`${base}/api/checkpoints?${qs.toString()}`, {
                headers,
                ...(ctrl ? { signal: ctrl.signal } : {})
            })
            if (!res.ok) return null
            const data = await res.json().catch(() => null)
            const r = data && data.result !== undefined ? data.result : data
            const list = Array.isArray(r?.checkpoints) ? r.checkpoints : []
            return list
        } catch {
            return null
        } finally {
            if (timer) clearTimeout(timer)
        }
    }

    async function restoreWordDiskCheckpoint(a = {}) {
        const id = String(a.checkpointId || '').trim()
        if (!id) {
            const err = new Error('[EARGS] restore_checkpoint 必须指定 checkpointId（先调 undo_doc({ action:"list" }) 查看 diskCheckpoints）')
            err.code = 'EARGS'
            throw err
        }
        if (typeof fetch !== 'function') throw new Error('当前环境不支持 fetch，无法读取持久化存档')
        const base = String(resolveBase()).replace(/\/+$/, '')
        const headers = {}
        const tok = resolveToken()
        if (tok) headers.Authorization = `Bearer ${tok}`
        const ctrl = typeof AbortController === 'function' ? new AbortController() : null
        const timer = ctrl ? setTimeout(() => ctrl.abort(), 5000) : null
        let res
        try {
            res = await fetch(`${base}/api/checkpoints?id=${encodeURIComponent(id)}`, {
                headers,
                ...(ctrl ? { signal: ctrl.signal } : {})
            })
        } finally {
            if (timer) clearTimeout(timer)
        }
        const body = await res.json().catch(() => ({}))
        if (!res.ok || body?.ok === false) {
            throw new Error(body?.error || `读取持久化存档失败（HTTP ${res.status}）`)
        }
        const cp = body && body.result !== undefined ? body.result : body
        if (!cp || cp.kind !== 'word' || !Array.isArray(cp.items)) {
            const err = new Error(`[EARGS] 存档「${id}」不是有效的 Word 文档快照`)
            err.code = 'EARGS'
            throw err
        }
        const curDoc = (() => {
            try { return String(wordApi.activeDoc?.()?.Name || wordApi.docInfo?.({ fast: true })?.name || '') } catch { return '' }
        })()
        if (!a.force && cp.doc && curDoc && cp.doc !== curDoc) {
            const err = new Error(`[EARGS] 存档「${id}」属于文档「${cp.doc}」，当前打开的是「${curDoc}」。如需强制恢复请传 force:true。`)
            err.code = 'EARGS'
            throw err
        }
        const restored = wordApi.restoreDocCheckpoint(cp)
        return {
            undone: true,
            source: 'disk_checkpoint',
            checkpointId: id,
            restoredLabel: cp.label || '文档存档',
            ...restored
        }
    }

    const ops = {
        read_doc: (a) => {
            const arg = a || {}
            const keepBudget = (src, dst) => {
                if (src && typeof src === 'object' && Number.isFinite(src._maxChars)) {
                    try { Object.defineProperty(dst, '_maxChars', { value: src._maxChars, enumerable: false, configurable: true }) } catch { /* ignore */ }
                }
                return dst
            }
            const curFp = currentDocFp()
            const isBareFullRead = !arg.force && !arg.includeAll && !arg.includeFormat && arg.startPara === undefined && arg.endPara === undefined && !arg.section && !arg.outlineOnly && !arg.includeOffsets
            if (isBareFullRead && readCursor.version === docVersion && readCursor.fp === curFp && readCursor.total > 0) {
                const info = (wordApi.docInfo && wordApi.docInfo({ allowCache: true, fastIfLarge: true })) || {}
                if (readCursor.coveredEnd < readCursor.total) {
                    const res = wordApi.readDoc({ ...arg, startPara: readCursor.coveredEnd + 1 })
                    readCursor.coveredEnd = Math.max(readCursor.coveredEnd, Number(res.endPara) || readCursor.coveredEnd)
                    return keepBudget(res, { ...res, docVersion, autoAdvancedFrom: 1, note: '前半部分已在本轮上下文中，已自动为您继续读取后续未读段落；如需重读请传 force: true。' })
                }
                return {
                    doc: info.name || '',
                    docVersion,
                    totalParagraphs: readCursor.total,
                    totalChars: info.totalChars || 0,
                    alreadyInContext: true,
                    omitted: true,
                    omittedParagraphs: readCursor.total,
                    omittedChars: info.totalChars || 0,
                    headingsCount: (info.headings && info.headings.length) || 0,
                    headings: info.headings || [],
                    sections: info.sections || [],
                    message: `已省略 ${readCursor.total} 段正文（文档未修改，全文已缓存于上文上下文）；如需重新取回正文请传 force: true 或指定具体 startPara/endPara。`
                }
            }
            const res = wordApi.readDoc(arg)
            const sameDocState = readCursor.version === docVersion && readCursor.fp === curFp
            const prevCovered = sameDocState ? readCursor.coveredEnd : 0
            if (!arg.section && !arg.outlineOnly && !arg.includeOffsets && !arg.includeFormat && (!arg.startPara || Number(arg.startPara) <= prevCovered + 1)) {
                readCursor = {
                    version: docVersion,
                    fp: curFp,
                    coveredEnd: Math.max(prevCovered, Number(res.endPara) || 0),
                    total: Number(res.totalParagraphs) || 0
                }
            }
            return keepBudget(res, {
                ...res,
                docVersion,
                ...(docVersion === 0 ? { docVersionNote: '内存态版本号，仅计当前面板会话内的写操作次数；重载面板后归 0。' } : {})
            })
        },
        read_range: (a) => wordApi.readRange(a || {}),
        search_doc: (a) => wordApi.searchDoc(a || {}),
        find_positions: (a) => wordApi.findPositions(a || {}),
        manage_doc: (a) => wordApi.manageDoc(a || {}),
        audit_doc: () => wordApi.auditDoc(),
        pull_sheet_data: (a) => pullSheetData(a || {}),
        insert_text: (a) => wordApi.insertText(a || {}),
        replace_paragraph: (a) => wordApi.replaceParagraph(a || {}),
        replace_range: (a) => wordApi.replaceRange(a || {}),
        replace_doc_text: (a) => wordApi.replaceDocText(a || {}),
        delete_paragraphs: (a) => wordApi.deleteParagraphs(a || {}),
        insert_heading: (a) => wordApi.insertHeading(a || {}),
        smart_fill_field: (a) => wordApi.smartFillField(a || {}),
        manage_lists: (a) => wordApi.manageLists(a || {}),
        format_paragraphs: (a) => wordApi.formatParagraphs(a || {}),
        format_text_range: (a) => wordApi.formatTextRange(a || {}),
        copy_format: (a) => wordApi.copyFormat(a || {}),
        apply_doc_preset: (a) => wordApi.applyDocPreset(a || {}),
        format_thesis: (a) => wordApi.formatThesis(a || {}),
        set_page_setup: (a) => wordApi.setPageSetup(a || {}),
        manage_header_footer: (a) => wordApi.manageHeaderFooter(a || {}),
        get_section_outline: () => wordApi.getSectionOutline(),
        insert_break: (a) => wordApi.insertBreak(a || {}),
        insert_toc: (a) => wordApi.insertToc(a || {}),
        read_word_table: (a) => wordApi.readWordTable(a || {}),
        insert_word_table: (a) => wordApi.insertWordTable(a || {}),
        manage_word_table: (a) => wordApi.manageWordTable(a || {}),
        manage_bookmarks: (a) => wordApi.manageBookmarks(a || {}),
        insert_image: (a) => wordApi.insertImage(a || {}),
        manage_hyperlinks: (a) => wordApi.manageHyperlinks(a || {}),
        manage_notes: (a) => wordApi.manageNotes(a || {}),
        manage_captions: (a) => wordApi.manageCaptions(a || {}),
        proofread_doc: (a) => wordApi.proofreadDoc(a || {}),
        track_changes: (a) => wordApi.trackChanges(a || {}),
        manage_comments: (a) => wordApi.manageComments(a || {}),
        undo_doc: async (a) => {
            const arg = a || {}
            const act = String(arg.action || (arg.checkpointId ? 'restore_checkpoint' : 'undo')).toLowerCase()
            if (act === 'restore_checkpoint') {
                return restoreWordDiskCheckpoint(arg)
            }
            const res = wordApi.undoDoc(arg)
            if (act === 'list') {
                const diskAll = await fetchWordDiskCheckpoints(res?.doc || '')
                if (Array.isArray(diskAll)) {
                    const diskCheckpoints = diskAll.slice(0, 10).map((c) => ({
                        id: c.id,
                        label: c.label,
                        source: c.source,
                        paragraphs: c.paragraphs,
                        words: c.words,
                        createdAt: c.createdAt
                    }))
                    const out = {
                        ...res,
                        diskCheckpointsCount: diskAll.length,
                        diskCheckpoints
                    }
                    if (!res.count && diskAll.length > 0) {
                        out.diskCheckpointNote = `内存撤销栈为空，但磁盘中保留了 ${diskAll.length} 份持久化文档存档；可调用 undo_doc({ action:"restore_checkpoint", checkpointId:"${diskAll[0].id}" }) 回退。`
                    }
                    return out
                }
            }
            return res
        }
    }

    const runOne = async (name, args, runOpt = {}) => {
        if (name === 'batch') throw new Error('batch 内不能再嵌套 batch')
        const fn = ops[name]
        if (!fn) {
            const err = new Error(`[EARGS] 未知 Word 工具：${name}。\n→ 可用工具：${Object.keys(ops).join('、')}`)
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        if (runOpt.readOnly && !isWordReadOnlyTool(name, args)) {
            const err = new Error(`[EREADONLY] 当前处于「Chat 只读模式」，已拦截修改文档操作（${name}）。\n→ 请先给出方案并提醒切换到「Agent 编辑模式」。`)
            err.code = 'EREADONLY'
            err.retryable = false
            throw err
        }
        const normArgs = normalizeWordToolArgs(name, args)
        assertKnownWordArgs(name, normArgs)
        let callArgs = normArgs || {}
        if (callArgs.paraRef && typeof callArgs.paraRef === 'string' && !callArgs.match && callArgs.paraIndex === undefined && callArgs.index === undefined &&
            ['insert_text', 'replace_paragraph', 'delete_paragraphs', 'insert_heading', 'insert_word_table', 'insert_image', 'manage_bookmarks', 'manage_hyperlinks', 'manage_notes', 'manage_captions', 'manage_comments', 'copy_format'].includes(name)) {
            callArgs = { ...callArgs, match: callArgs.paraRef }
        }
        const mutating = !isWordReadOnlyTool(name, callArgs)
        const before = mutating && !runOpt._inBatch ? snapState() : null
        const out = fn(callArgs)
        const res = (out && typeof out.then === 'function') ? await out : out
        if (mutating) {
            docVersion++
            if (wordApi && typeof wordApi.invalidateDocCaches === 'function') wordApi.invalidateDocCaches()
        }
        if (before && res && typeof res === 'object' && !runOpt._inBatch) {
            const after = snapState()
            if (after) {
                res.docDelta = {
                    paragraphs: `${before.paragraphs}→${after.paragraphs}`,
                    words: `${before.words}→${after.words}`,
                    tableChars: `${before.tableChars || 0}→${after.tableChars || 0}`,
                    headings: `${before.headingsCount}→${after.headingsCount}`,
                    tocCount: after.tocCount
                }
            }
        }
        return res
    }

    const runBatch = async (payload, runOpt = {}) => {
        const raw = normalizeWordToolArgs('batch', payload && typeof payload === 'object' ? payload : {}) || {}
        const unwrapped = unwrapBatchOperations(raw)
        if (unwrapped.omissionStub) {
            const err = new Error(
                '[EARGS] batch 的 operations 收到了历史压缩生成的「省略标记」占位文本，而非真实的步骤数组。\n' +
                '→ 省略标记仅用于上下文展示，请重新构造对象数组：{"operations":[{"tool":"replace_paragraph","args":{"index":1,"text":"..."}}]}，或拆分为单步调用。'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        const operations = unwrapped.operations
        const autoWrapped = unwrapped.autoWrapped
        if (!Array.isArray(operations) || !operations.length) {
            const got = raw.operations === undefined ? 'undefined（没有 operations 字段）' : JSON.stringify(raw.operations)
            const err = new Error(
                `[EARGS] batch 的 operations 必须是非空数组（实际收到：${got}）。\n` +
                '→ 正确写法：{"operations":[{"tool":"replace_paragraph","args":{"index":1,"text":"..."}}]}'
            )
            err.code = 'EARGS'
            err.retryable = false
            throw err
        }
        const fixes = autoWrapped ? {
            autoWrapped: true,
            autoWrapNote: autoWrapped + '。多步调用请仍然用 {"operations":[…]}。'
        } : {}
        if (runOpt.readOnly) {
            for (let i = 0; i < operations.length; i++) {
                const o = operations[i] || {}
                const tn = o.tool || o.name || ''
                if (!tn || !isWordReadOnlyTool(tn, o.args)) {
                    const curState = snapState()
                    const err = new Error(`[EREADONLY] 当前处于「Chat 只读模式」，已拦截第 ${i + 1} 步修改调用（${tn}）。（预检拦截：前序 0 步已执行，文档未发生任何改动）`)
                    err.code = 'EREADONLY'
                    err.retryable = false
                    err.appliedSteps = 0
                    err.totalSteps = operations.length
                    err.failedAtStep = i + 1
                    err.rolledBack = false
                    err.docUnchanged = true
                    err.currentState = curState
                    throw err
                }
            }
        }

        let sawCountMutator = false
        let hasMutator = false
        for (let i = 0; i < operations.length; i++) {
            const step = operations[i] || {}
            const tn = step.tool || step.name || ''
            if (!isWordReadOnlyTool(tn, step.args)) hasMutator = true
            if (sawCountMutator && hasNumericParaRef(step.args)) {
                const curState = snapState()
                const err = new Error(
                    `[EARGS] 禁止在同一次 batch 中将增删段落与后续数字段号混用（第 ${i + 1} 步 ${tn} 使用了绝对段号，前面增删会造成串号）。` +
                    '请改用 match 文本锚点 / section 章节名，或拆分为独立调用。' +
                    `（预检拦截：前序 0 步已执行，文档未发生任何改动${curState ? `，当前共 ${curState.paragraphs} 段 / ${curState.words} 字` : ''}）`
                )
                err.code = 'EARGS'
                err.retryable = false
                err.appliedSteps = 0
                err.totalSteps = operations.length
                err.failedAtStep = i + 1
                err.rolledBack = false
                err.docUnchanged = true
                err.currentState = curState
                throw err
            }
            if (isCountChangingStep(tn, step.args)) sawCountMutator = true
        }

        const before = hasMutator ? snapState() : null
        const preCp = hasMutator && typeof wordApi.captureDocCheckpoint === 'function'
            ? wordApi.captureDocCheckpoint({ label: 'Word batch 自动事务保护点', source: 'word-batch-auto' })
            : null

        const results = []
        let ok = 0
        let failed = 0
        let mutatedDone = 0
        const stopOnError = !payload || payload.stopOnError !== false
        for (let i = 0; i < operations.length; i++) {
            const step = operations[i] || {}
            const tn = step.tool || step.name || ''
            let stepArgs = step.args !== undefined ? step.args : (step.arguments !== undefined ? step.arguments : (step.params !== undefined ? step.params : {}))
            if (typeof stepArgs === 'string') {
                try { stepArgs = JSON.parse(stepArgs) } catch { /* ignore */ }
            }
            try {
                // batch 已预抓整体 preCp 时，内层写步骤统一 skipUndo:true，避免失败回滚后在撤销栈留下半成品中间快照
                const innerArgs = (preCp && stepArgs && typeof stepArgs === 'object' && !Array.isArray(stepArgs) && !isWordReadOnlyTool(tn, stepArgs) && tn !== 'undo_doc' && tn !== 'manage_doc')
                    ? { ...stepArgs, skipUndo: true }
                    : (stepArgs || {})
                const r = await runOne(tn, innerArgs, { ...runOpt, _inBatch: true })
                if (!isWordReadOnlyTool(tn, stepArgs)) mutatedDone++
                ok++
                results.push({ step: i + 1, tool: tn, ok: true, result: r })
            } catch (e) {
                failed++
                results.push({
                    step: i + 1,
                    tool: tn,
                    ok: false,
                    ...(e && e.code ? { code: e.code } : {}),
                    error: String((e && e.message) || e),
                    ...(tn ? { replay: replayOfWord(i + 1, tn, stepArgs) } : {})
                })
                if (stopOnError) break
            }
        }

        let rolledBack = false
        if (stopOnError && failed > 0 && mutatedDone > 0 && preCp && typeof wordApi.restoreDocCheckpoint === 'function') {
            try {
                wordApi.restoreDocCheckpoint(preCp)
                docVersion++
                rolledBack = true
            } catch { /* ignore */ }
        } else if (mutatedDone > 0 && preCp && typeof wordApi.pushWordUndoSnapshot === 'function') {
            wordApi.pushWordUndoSnapshot(preCp)
        }

        const after = hasMutator ? snapState() : null
        const firstFail = results.find((x) => !x.ok)
        return {
            total: operations.length,
            ok,
            failed,
            appliedSteps: ok,
            stopped: stopOnError && failed > 0,
            stoppedAtStep: failed > 0 ? firstFail.step : null,
            rolledBack,
            docUnchanged: rolledBack || mutatedDone === 0,
            ...fixes,
            ...(firstFail ? { failedError: firstFail.error } : {}),
            ...(after ? { currentState: after } : {}),
            ...(before && after ? {
                docDelta: {
                    paragraphs: `${before.paragraphs}→${after.paragraphs}`,
                    words: `${before.words}→${after.words}`,
                    tableChars: `${before.tableChars || 0}→${after.tableChars || 0}`,
                    headings: `${before.headingsCount}→${after.headingsCount}`,
                    tocCount: after.tocCount
                }
            } : {}),
            results
        }
    }

    return {
        ...ops,
        batch: (a, runOpt) => runBatch(a || {}, runOpt),
        __run: (name, args, runOpt) => (name === 'batch' ? runBatch(args || {}, runOpt) : runOne(name, args, runOpt))
    }
}

export function createWordAgentOptions(wordApi, opt = {}) {
    const runner = createWordToolRunner(wordApi, opt)
    const { serviceBase, getServiceBase, token, getToken, ...agentRest } = opt
    return {
        ...agentRest,
        sheetApi: wordApi,
        runner,
        profile: {
            kind: 'word',
            basePrompt: WORD_BASE_SYSTEM_PROMPT,
            chatPrompt: WORD_CHAT_MODE_PROMPT,
            contextTitle: '当前文档',
            opTitle: '上一轮文档操作',
            selectTools: selectWordTools,
            allToolSchemas: WORD_TOOL_SCHEMAS,
            readOnlyTools: WORD_READ_ONLY_TOOLS,
            isMutatingCall: isWordMutatingCall,
            isDestructiveCall: isWordDestructiveCall,
            matchSkills: matchWordSkills,
            renderSkills: renderWordSkills,
            buildSelectionBlock: buildWordSelectionBlock,
            getStateSummary: () => buildWordStateSummary(wordApi)
        }
    }
}
