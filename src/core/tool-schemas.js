/**
 * tool-schemas.js —— 表格 Agent 工具清单、OpenAI Schema 声明与按需意图路由
 *
 * 从 tools.js 拆出（纯声明与意图匹配，无环 DAG 底层模块）。
 */

/** 只读工具：事务里与 Chat 只读模式下允许安全执行。 */
export const READ_ONLY_TOOLS = new Set([
    'read_range', 'profile_range', 'inspect_sheet', 'list_sheets',
    'find_cells', 'locate_extent', 'last_row', 'last_column', 'calculate',
    'audit_range',
    'trace_formula', 'lint_range', 'read_format', 'verify_text_claims',
    'reconcile', 'recheck', 'list_blocks'
])


/* ------------------------------------------------------------------ *
 * 工具 schema
 * ------------------------------------------------------------------ */

export const TOOL_SCHEMAS = [
    {
        type: 'function',
        function: {
            name: 'read_range',
            description: '读值或公式，支持分页、过滤与可见行。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域，留空=整表' },
                    book: { type: 'string', description: '簿名' },
                    formula: { type: 'boolean', description: '读公式文本' },
                    maxRows: { type: 'number', description: '最大行数' },
                    maxChars: { type: 'number', description: '字符预算默认12000上限40000' },
                    offset: { type: 'number', description: '分页跳过行数' },
                    visibleOnly: { type: 'boolean', description: '只读可见行' },
                    where: { type: 'array', description: '行过滤[{column,op,value}]', items: { type: 'object' } }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'write_range',
            description: '写值或公式，支持 sheets 广播与回读。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '目标地址' },
                    book: { type: 'string', description: '簿名' },
                    value: {
                        type: ['array', 'string', 'number'],
                        description: '值/公式/二维数组'
                    },
                    formula: { type: 'boolean', description: '强制按公式写' },
                    asText: { type: 'boolean', description: '=开头也按文本写' },
                    createSheet: { type: 'boolean', description: '不存在则建表' },
                    sheets: { type: 'array', items: { type: 'string' }, description: '广播多表名' },
                    values: { type: 'object', description: '按表名映射二维数组' },
                    verify: { type: 'boolean', description: '写后回读校验' },
                    spec: { type: 'string', description: '口径名' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'set_formula',
            description: '给单个单元格设公式。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '格地址' },
                    formula: { type: 'string', description: '=开头公式' }
                },
                required: ['address', 'formula']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'fill_formula',
            description: '区域批量填公式自动递增；占位{row}/{cell}/{colLetter}(须接行号)。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '目标区' },
                    template: { type: 'string', description: '公式模板如=A2*B2' },
                    anchor: { type: 'boolean', description: '引用转绝对' }
                },
                required: ['address', 'template']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'paste_values',
            description: '公式固化为静态值（排序公式表前必做）。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '如 A2:H381' },
                    to: { type: 'string', description: '写到别处（只给左上角）；留空=原地' },
                    createSheet: { type: 'boolean', description: '目标表不存在时新建' },
                    backup: { type: 'boolean', description: 'false 不备份' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'fill_series',
            description: '填数字序列（1、2、3…）。名次/编号列用它，比 =ROW()-1 稳。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '如 H2:H381' },
                    start: { type: 'number', description: '起始值，默认 1' },
                    step: { type: 'number', description: '步长，默认 1' },
                    direction: { type: 'string', enum: ['down', 'right'], description: '默认 down' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'clear_range',
            description: '清空区域内容或格式。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '目标区' },
                    book: { type: 'string', description: '簿名' },
                    formats: { type: 'boolean', description: 'true清格式' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'replace_cells',
            description: '查找替换（只改值不动公式），返回命中处数。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '如 Sheet1!A2:F5000' },
                    what: { type: 'string', description: '要找的文本' },
                    to: { type: 'string', description: '替换为；留空=删除' },
                    matchCase: { type: 'boolean', description: '区分大小写' },
                    wholeCell: { type: 'boolean', description: '整格匹配' }
                },
                required: ['address', 'what']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'remove_duplicates',
            description: '按列去重，保留首次出现。判重列可写表头名。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '数据区含表头，如 A1:F5000' },
                    columns: { type: 'array', description: '判重列 ["学号"] 或 ["A","B"] 或 [1,3]，默认全部列' },
                    header: { type: 'boolean', description: '首行是表头' },
                    backup: { type: 'boolean', description: 'false 不备份' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'filter_to_sheet',
            description: '筛选、多源合并去重或按列一键拆多表（纯值不动源表，勿用数组公式）。',
            parameters: {
                type: 'object',
                properties: {
                    source: { type: 'string', description: '单源区域' },
                    sources: { type: 'array', description: '多源合并数组', items: { type: 'string' } },
                    filter: { type: 'string', description: '条件如 省份="新疆"' },
                    splitBy: { type: 'string', description: '按列名一次拆多表' },
                    dedupeBy: { type: 'array', description: '跨源去重主键列', items: { type: 'string' } },
                    sourceColumn: { type: 'string', description: '追加来源表列名' },
                    target: { type: 'string', description: '目标表名(或总表名)' },
                    linkMode: { type: 'string', enum: ['static', 'filter', 'vstack'], description: '联动：filter总表→分表/vstack分表→总表' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'set_filter',
            description: '自动筛选：不给 criteria 只加下拉按钮；给了则按条件隐藏不匹配行。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '数据区，如 A1:F5000' },
                    on: { type: 'boolean', description: 'true 开，false 关' },
                    field: { type: 'number', description: '第几列（1 起）' },
                    criteria: { description: '条件值；省略只加按钮' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'format_range',
            description: '设数字格式、字体、颜色、对齐、列宽、边框与条件格式。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '簿名' },
                    address: { type: 'string', description: '区域' },
                    format: {
                        type: 'object',
                        description: 'numberFormat/bold/italic/size/fontName/color/bgColor(6位RGB)/align/wrapText/columnWidth/rowHeight/border/conditional'
                    }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'merge_cells',
            description: '合并或取消合并。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '要合并的区域，如 A1:C1' },
                    on: { type: 'boolean', description: 'true 合并，false 取消合并' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'list_sheets',
            description: '列出工作表与数据区；blocks:true 列已写块。',
            parameters: {
                type: 'object',
                properties: {
                    blocks: { type: 'boolean', description: '列已写块' },
                    compact: { type: 'boolean', description: '仅表名与规模' },
                    book: { type: 'string', description: '"*"看所有簿' },
                    sheet: { type: 'string', description: '筛选表名' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_sheet',
            description: '增删改名或列出工作表；delete 须 confirm:true。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['add', 'delete', 'rename', 'list'] },
                    book: { type: 'string', description: '簿名' },
                    name: { type: 'string', description: '表名' },
                    newName: { type: 'string', description: '新表名' },
                    confirm: { type: 'boolean', description: '删除确认' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'trace_formula',
            description: '公式血缘：precedents 查依赖，dependents 查引用波及。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域' },
                    book: { type: 'string', description: '簿名' },
                    mode: { type: 'string', enum: ['precedents', 'dependents'], description: '默认precedents' },
                    scope: { type: 'string', enum: ['book', 'sheet', 'all'], description: '扫描范围' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'lint_range',
            description: '公式体检：写死阈值、未锁区间、吞错与死分支。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域' },
                    book: { type: 'string', description: '簿名' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'read_format',
            description: '读版式：合并区、数字格式、列宽、条件格式与冻结。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域' },
                    book: { type: 'string', description: '簿名' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'verify_text_claims',
            description: '按 label 抽文字（表内区域 address 或表外内联 text）中的数字并与数据区核对。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '表内文字区（与 text 二选一）' },
                    text: { type: 'string', description: '表外内联文案（与 address 二选一）' },
                    book: { type: 'string', description: '簿名' },
                    checks: { type: 'array', description: '[{label,range,stat?,where?}]', items: { type: 'object' } }
                },
                required: ['checks']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'reconcile',
            description: '对账：汇总数 vs 分项之和，逐项报差额（查「汇总和分表对不上」）。',
            parameters: {
                type: 'object',
                properties: {
                    total: { type: 'string', description: '汇总区，一行或一列：汇总!B3:B10' },
                    parts: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '分项区：["行管!B3:B10","环工!B3:B10"]'
                    },
                    partsAt: { type: 'string', description: '简写：每张表都取这个地址，如 B3:B10' },
                    sheets: { type: 'array', items: { type: 'string' }, description: '配合 partsAt 的表名列表' },
                    sheetNamesFrom: { type: 'string', description: '配合 partsAt：表名写在哪个区域（如 汇总!A3:A23）' },
                    op: { type: 'string', description: 'sum(默认)/count/max/min' },
                    tolerance: { type: 'number', description: '绝对容差，默认 1e-6' },
                    labels: { type: 'string', description: '标签区；默认取汇总区左一列/上一行' },
                    book: { type: 'string', description: '工作簿名（可选）' }
                },
                required: ['total']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'recheck',
            description: '复检：体检+脏数据+结论+对账一次跑完，只回问题摘要。',
            parameters: {
                type: 'object',
                properties: {
                    ranges: {
                        type: 'array',
                        items: { type: 'string' },
                        description: '要体检的区域：["行管!A1:G244","环工!A1:G244"]'
                    },
                    claims: { type: 'object', description: '{address,checks:[{label,range}],tolerance}' },
                    reconcile: { type: 'object', description: '{total,partsAt,sheets|sheetNamesFrom|parts}' },
                    book: { type: 'string', description: '工作簿名（可选）' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'cleanup_backups',
            description: '列出或清理 _备份_* 表，默认仅预览。',
            parameters: {
                type: 'object',
                properties: {
                    keep: { type: 'number', description: '每表保留数' },
                    dryRun: { type: 'boolean', description: 'false才删' },
                    sheet: { type: 'string', description: '指定源表' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'restore_backup',
            description: '从 _备份_* 覆盖还原原区域或已删表。',
            parameters: {
                type: 'object',
                properties: {
                    backup: { type: 'string', description: '备份表名' },
                    sheet: { type: 'string', description: '源表名' },
                    to: { type: 'string', description: '目标地址' },
                    restoreMode: { type: 'string', enum: ['auto', 'formula', 'values'], description: '还原模式：auto=默认自动保公式与动态联动，formula=强制按 Formula2 恢复公式，values=仅恢复静态值' },
                    book: { type: 'string', description: '簿名' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'audit_range',
            description: '脏数据体检（只读）：重复/跨表重/文本数字/空格/必填空。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域，留空=整表' },
                    book: { type: 'string', description: '簿名' },
                    addresses: { type: 'array', items: { type: 'string' }, description: '多表区域数组' },
                    key: { type: ['string', 'array'], description: '判重主键列' },
                    header: { type: ['boolean', 'number', 'string'], description: '表头行1/2/auto' },
                    required: { type: ['string', 'array'], description: '必填列' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'coerce_numbers',
            description: '文本型数字转真数值（格式设 General）。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '如 G2:G500' },
                    backup: { type: 'boolean', description: '默认先备份；false 跳过' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'recalculate',
            description: '触发公式重算，full=true 全量重算。',
            parameters: {
                type: 'object',
                properties: { full: { type: 'boolean', description: '是否全量重算' } }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'inspect_sheet',
            description: '整表概览（按列统计样本并报主键冲突）。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '区域，留空=整表' },
                    maxRows: { type: 'number', description: '采样行数' },
                    header: { type: 'boolean', description: '首行表头' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'profile_range',
            description: '画像或分组聚合（支持多表 addresses 与条件过滤 where）。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '单表区域' },
                    book: { type: 'string', description: '簿名' },
                    addresses: { type: 'array', items: { type: 'string' }, description: '多表合并区域数组' },
                    groupBy: { type: ['string', 'array'], description: '分组列' },
                    aggs: {
                        type: 'array',
                        description: '[{column,fn:sum/count/avg/wavg/countif/sumif/avgif/min/max,weightColumn?,op?,value?,as?}]',
                        items: { type: 'object' }
                    },
                    sortBy: { type: 'string', description: '排序字段' },
                    sortDir: { type: 'string', description: 'asc|desc' },
                    topN: { type: 'number', description: '取前N' },
                    header: { type: ['boolean', 'number', 'string', 'array'], description: '表头行1/2/auto或数组' },
                    where: { type: 'array', description: '行过滤[{column,op,value}]', items: { type: 'object' } }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'analyze_sheet',
            description: '多表一站式：逐表聚合→写块→回读校验。',
            parameters: {
                type: 'object',
                properties: {
                    sheets: { type: 'array', items: { type: 'string' }, description: '表名数组' },
                    address: { type: 'string', description: '每表区域' },
                    groupBy: { type: ['string', 'array'], description: '分组列' },
                    aggs: { type: 'array', items: { type: 'object' }, description: '聚合规则数组' },
                    header: { type: ['boolean', 'number', 'string'], description: '表头行1/2/auto' },
                    out: { type: 'string', description: '落点J1或汇总!A1' },
                    spec: { type: 'string', description: '口径名' }
                },
                required: []
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'spec',
            description: '口径模板：list/define/get，多表用 spec:"名" 引用。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', description: 'list|define|get' },
                    name: { type: 'string', description: '口径名' },
                    book: { type: 'string', description: '簿名' },
                    spec: { type: 'object', description: '{groupBy,aggs,columns,block,header,out}' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'list_blocks',
            description: '列出写过的块（簿/表/区域/时间）。会话压缩后靠它找回位置；book:"*" 看所有簿。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '"*"=所有簿' },
                    sheet: { type: 'string', description: '只看这张表' },
                    limit: { type: 'number', description: '默认40，上限200' },
                    minutes: { type: 'number', description: '最近N分钟' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'calculate',
            description: '纯数字计算器（不支持表名/格引用），支持 expressions 批量算。',
            parameters: {
                type: 'object',
                properties: {
                    expression: { type: 'string', description: '单条算式' },
                    expressions: { type: 'array', items: { type: 'string' }, description: '批量算式数组(≤50)' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'find_cells',
            description: '查找文本，返回匹配地址。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '搜索范围，如 A1:F100' },
                    what: { type: 'string', description: '要找的文本' },
                    max: { type: 'number', description: '最多返回几个匹配，默认 50' }
                },
                required: ['address', 'what']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'locate_extent',
            description: '取数据最后一行、最后一列。',
            parameters: {
                type: 'object',
                properties: { address: { type: 'string', description: '起始单元格，默认 A1' } }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'sort_range',
            description: '按列稳定排序；区域自动扩到连续数据块并回报实际区域。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '数据区，如 A1:F100' },
                    column: { type: 'string', description: '列字母 C 或序号 3' },
                    order: { type: 'string', enum: ['asc', 'desc'], description: '默认 asc' },
                    keys: { type: 'array', description: '多键' },
                    header: { type: 'boolean', description: 'false=无表头' },
                    native: { type: 'boolean', description: '原生排序' },
                    backup: { type: 'boolean', description: 'false 不备份' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'insert_delete',
            description: '插入或删除整行/整列。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    address: { type: 'string', description: '定位基准，如 A5（在第 5 行处操作）' },
                    action: { type: 'string', enum: ['insert', 'delete'] },
                    axis: { type: 'string', enum: ['row', 'col'] },
                    count: { type: 'number', description: '默认 1' },
                    backup: { type: 'boolean', description: '删除时默认备份；false 跳过' }
                },
                required: ['address', 'action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'copy_range',
            description: '复制区域到别处（可跨表）。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '工作簿文件名；省略=当前簿' },
                    from: { type: 'string', description: '源区域，如 Sheet1!A1:F20' },
                    to: { type: 'string', description: '目标左上角，如 汇总!A1' },
                    onlyValues: { type: 'boolean', description: 'true 只搬值不带格式' },
                    createSheet: { type: 'boolean', description: '目标表不存在时新建' }
                },
                required: ['from', 'to']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'auto_fit',
            description: '自适应列宽或行高。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '簿名' },
                    address: { type: 'string', description: '区域' },
                    axis: { type: 'string', enum: ['col', 'row', 'both'], description: '默认col' }
                },
                required: ['address']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'freeze_panes',
            description: '冻结窗格（row/col/both/none/单元格）。',
            parameters: {
                type: 'object',
                properties: {
                    book: { type: 'string', description: '簿名' },
                    target: { type: 'string', description: 'row/col/both/none/B2' },
                    sheet: { type: 'string', description: '表名' }
                },
                required: ['target']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_chart',
            description: '创建、列出、检视、修改、删除或导出 WPS 图表（支持非相邻列选定、双轴组合图、自动排除学号/编号列、量纲混排告警与防重叠排布）。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['create', 'list', 'inspect', 'update', 'delete', 'export'], description: '默认 create；list=列出，inspect=检视真实系列/位置/重叠，update=就地修改，delete=删除，export=导出图片' },
                    address: { type: 'string', description: 'create/update 时的源数据区域（如 "汇总!A1:B8" 或多列明细区 "Sheet1!A1:E19"）' },
                    type: { type: 'string', enum: ['column', 'column_stacked', 'column_stacked_100', 'bar', 'line', 'line_markers', 'pie', 'doughnut', 'area', 'scatter', 'radar', 'combo'], description: '图表类型；create 默认 column；量纲不同请用 combo（双轴柱+折线），长中文/≥8 项推荐 bar（横向条形图）' },
                    categoryColumn: { type: 'string', description: '分类轴列名或列字母（如 "姓名" 或 "B"），省略时自动跳过学号/编号列' },
                    valueColumns: { type: 'array', items: { type: 'string' }, description: '要绘制的数值列名或列字母数组（支持非相邻列，如 ["平时总成绩"]），省略时自动排除学号/编号列' },
                    excludeColumns: { type: 'array', items: { type: 'string' }, description: '要排除的列名或列字母数组' },
                    series: { type: 'array', items: { type: 'object' }, description: '高级显式系列数组：[{name, values, categories, type, axis, color}]' },
                    secondarySeries: { type: 'array', items: { type: 'string' }, description: '挂到右侧副 Y 轴的系列名/列名/1-based 序号数组（如 ["出勤率"]）' },
                    secondaryType: { type: 'string', enum: ['line', 'line_markers', 'column', 'area'], description: '副轴系列图型，默认 line_markers' },
                    title: { type: 'string', description: '图表标题（传空串或 false 可隐藏标题）' },
                    targetSheet: { type: 'string', description: '放图表的目标表；省略=放在源数据所在表' },
                    anchor: { type: 'string', description: '左上角锚点单元格（如 "E2"）；create 省略=自动放到数据区右侧不遮挡，且自动避让已有图表' },
                    avoidOverlap: { type: 'boolean', description: '与同表已有图表重叠时是否自动下移避让，默认 true' },
                    left: { type: 'number', description: '左边距（磅）' },
                    top: { type: 'number', description: '顶边距（磅）' },
                    width: { type: 'number', description: '宽度（磅），省略按分类数智能放大' },
                    height: { type: 'number', description: '高度（磅），省略按类型与分类数智能放大' },
                    legend: { type: 'boolean', description: '是否显示图例；省略时单系列非饼图默认隐藏、多系列/饼图默认置底' },
                    legendPosition: { type: 'string', enum: ['top', 'bottom', 'left', 'right'], description: '图例位置，默认 bottom' },
                    dataLabels: { type: 'boolean', description: '是否显示数据标签' },
                    palette: { type: 'string', enum: ['business', 'soft', 'contrast', 'mono'], description: '配色方案，默认 business' },
                    colors: { type: 'array', items: { type: 'string' }, description: '自定义系列 6 位十六进制颜色数组' },
                    gridlines: { type: 'boolean', description: '是否显示主网格线，默认 true' },
                    categoryAngle: { type: 'number', description: 'X 轴分类标签倾斜角度（如 -45）' },
                    xTitle: { type: 'string', description: 'X 轴标题' },
                    yTitle: { type: 'string', description: '主 Y 轴标题' },
                    yMin: { type: 'number', description: '主 Y 轴最小值' },
                    yMax: { type: 'number', description: '主 Y 轴最大值' },
                    yMajorUnit: { type: 'number', description: '主 Y 轴主刻度间隔' },
                    yFormat: { type: 'string', description: '主 Y 轴数字格式（如 "0%" 或 "0.0"）' },
                    y2Title: { type: 'string', description: '副 Y 轴标题' },
                    y2Min: { type: 'number', description: '副 Y 轴最小值' },
                    y2Max: { type: 'number', description: '副 Y 轴最大值' },
                    y2Format: { type: 'string', description: '副 Y 轴数字格式（如 "0.0%"）' },
                    sheet: { type: 'string', description: 'list/inspect/update/delete/export 时的工作表名；省略=当前活动表' },
                    name: { type: 'string', description: '图表名称（create 时命名，inspect/update/delete/export 时定位）' },
                    newName: { type: 'string', description: 'update 时重命名图表' },
                    index: { type: 'number', description: 'inspect/update/delete/export 时按 1-based 序号定位' },
                    outputPath: { type: 'string', description: 'export 时的导出图片绝对路径（如 "C:\\\\out\\\\chart.png"）' },
                    format: { type: 'string', enum: ['PNG', 'JPG', 'GIF', 'BMP'], description: 'export 图片格式，默认按扩展名推断或 PNG' },
                    book: { type: 'string', description: '工作簿名；省略=当前簿' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'manage_image',
            description: '插入、列出、调整、删除 WPS 表格图片，或将指定单元格区域导出为图片（PNG/JPG/GIF/BMP）。',
            parameters: {
                type: 'object',
                properties: {
                    action: { type: 'string', enum: ['insert', 'list', 'update', 'delete', 'export_range'], description: '有 path 默认 insert，否则默认 list；export_range 将表格区域导出为图片' },
                    path: { type: 'string', description: 'insert 时的图片绝对路径或 URL' },
                    address: { type: 'string', description: 'insert/update 时可作锚点或贴合区域（如 "E2:G8"）；export_range 时为导出源区域（如 "A1:E10"）' },
                    anchor: { type: 'string', description: '图片左上角锚点单元格或贴合区域（如 "E2" 或 "E2:G8"）' },
                    fitCell: { type: 'boolean', description: '是否自动缩放贴合目标单元格/区域' },
                    padding: { type: 'number', description: 'fitCell 内边距（磅），默认 2' },
                    left: { type: 'number', description: '左边距（按 unit 解释）' },
                    top: { type: 'number', description: '顶边距（按 unit 解释）' },
                    width: { type: 'number', description: '宽度（按 unit 解释）' },
                    height: { type: 'number', description: '高度（按 unit 解释）' },
                    unit: { type: 'string', enum: ['pt', 'cm', 'mm', 'px'], description: '尺寸与坐标单位，默认 pt' },
                    keepAspect: { type: 'boolean', description: '是否锁定宽高比，默认 true' },
                    placement: { type: 'string', enum: ['move_and_size', 'move', 'free'], description: '停靠模式：随格移动缩放/仅移动/自由浮动' },
                    rotation: { type: 'number', description: '旋转角度（度）' },
                    name: { type: 'string', description: '图片名称（insert 命名，update/delete 定位）' },
                    newName: { type: 'string', description: 'update 时重命名图片' },
                    altText: { type: 'string', description: '替代文字说明' },
                    index: { type: 'number', description: 'update/delete 时按 1-based 序号定位' },
                    all: { type: 'boolean', description: 'delete 时是否清空全部图片（需配 confirm:true）' },
                    confirm: { type: 'boolean', description: 'delete all:true 时的二次确认开关' },
                    outputPath: { type: 'string', description: 'export_range 导出图片绝对路径' },
                    format: { type: 'string', enum: ['PNG', 'JPG', 'GIF', 'BMP'], description: 'export_range 图片格式，默认 PNG' },
                    sheet: { type: 'string', description: '目标工作表名；省略=当前活动表' },
                    book: { type: 'string', description: '工作簿名；省略=当前簿' }
                }
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'create_pivot',
            description: '基于明细表创建数据透视表；auto 优先原生透视表，宿主受限时自动生成可编辑交叉矩阵。',
            parameters: {
                type: 'object',
                properties: {
                    address: { type: 'string', description: '源明细区域（含表头，如 "销售明细!A1:F100"）' },
                    rows: {
                        type: 'array',
                        description: '行维度字段列名列表（如 ["部门"]）',
                        items: { type: 'string', description: '行字段列名' }
                    },
                    columns: {
                        type: 'array',
                        description: '可选列维度字段列名列表（如 ["季度"]）',
                        items: { type: 'string', description: '列字段列名' }
                    },
                    values: {
                        type: 'array',
                        description: '聚合值字段列表，如 [{"column":"销售额","fn":"sum"}]',
                        items: {
                            type: 'object',
                            properties: {
                                column: { type: 'string', description: '数值字段列名' },
                                fn: { type: 'string', enum: ['sum', 'count', 'avg', 'max', 'min'], description: '聚合方式，默认 sum' },
                                name: { type: 'string', description: '自定义显示名称' }
                            },
                            required: ['column']
                        }
                    },
                    filters: {
                        type: 'array',
                        description: '可选页筛选字段列名（仅 native 模式生效）',
                        items: { type: 'string', description: '筛选字段列名' }
                    },
                    filterValues: { type: 'object', description: 'matrix 模式前置等值筛选，如 {"部门":"华东区"}' },
                    target: { type: 'string', description: '透视表落点（如 "透视汇总!A1"）；省略=自动新建透视工作表' },
                    name: { type: 'string', description: '透视表名称' },
                    mode: { type: 'string', enum: ['auto', 'native', 'matrix'], description: 'auto=原生优先失败回退矩阵，native=仅原生，matrix=可编辑二维交叉表' },
                    book: { type: 'string', description: '工作簿名；省略=当前簿' }
                },
                required: ['address', 'values']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'link_formulas',
            description: '按列名语义生成零错位跨表联动公式（自动跳过表头/权重副行与末尾汇总行，杜绝数错列字母/漏行/引空得0）。',
            parameters: {
                type: 'object',
                properties: {
                    mode: { type: 'string', enum: ['columns', 'metrics', 'lookup', 'group_metrics'], description: 'columns=跨表直引列，metrics=指标汇总表，lookup=按主键INDEX/MATCH拉列，group_metrics=按分组键自动同步唯一键+COUNTIF/SUMIF/AVERAGEIF/MAXIFS动态看板（带keyDrift漂移检测）' },
                    source: { type: 'string', description: '源工作表名或区域（如 Sheet1 或 Sheet1!A1:AG28）' },
                    sourceBook: { type: 'string', description: '可选源工作簿文件名' },
                    target: { type: 'string', description: '目标表左上角地址（如 图表汇总!A1，不存在可自动新建）' },
                    groupBy: { type: 'string', description: 'group_metrics 模式：源表分组列名或列字母（如 "专业"）' },
                    sortBy: { type: 'string', enum: ['count', 'key'], description: 'group_metrics 模式排序字段（默认 count）' },
                    sortDir: { type: 'string', enum: ['asc', 'desc'], description: 'group_metrics 模式排序方向' },
                    includeTotal: { type: 'boolean', description: 'group_metrics 模式是否追加合计行（默认 true）' },
                    dryRun: { type: 'boolean', description: 'group_metrics 模式 true=仅检测源表与目标表键列漂移(keyDrift)，不修改工作表' },
                    columns: { type: 'array', items: { type: 'string' }, description: 'columns 模式：源表列名或列字母数组，如 ["姓名","平时总成绩"]' },
                    blankSafe: { type: 'boolean', description: 'columns 模式是否空值安全 =IF(源="","",源)（默认 true）' },
                    includeHeader: { type: 'boolean', description: '是否写入表头行（默认 true）' },
                    headers: { description: 'metrics 模式表头数组如 ["项目","数值"]，或 false 不写表头' },
                    metrics: {
                        type: 'array',
                        description: 'metrics 模式指标定义数组',
                        items: {
                            type: 'object',
                            properties: {
                                label: { type: 'string', description: '指标名' },
                                fn: { type: 'string', enum: ['avg', 'sum', 'max', 'min', 'count', 'counta', 'median', 'countif', 'sumif', 'avgif', 'ratio'], description: '汇总函数' },
                                column: { type: 'string', description: '源列名或列字母' },
                                fromColumn: { type: 'string', description: '多列矩形范围起始列（如 E）' },
                                toColumn: { type: 'string', description: '多列矩形范围结束列（如 U）' },
                                columnsRange: { type: 'string', description: '多列范围简写如 "E:U"' },
                                sumColumn: { type: 'string', description: 'sumif/avgif 的实际求和/均值列' },
                                criteria: { description: 'countif/sumif/avgif/ratio 条件（如 "√" 或 ">=60"）' },
                                denominatorCriteria: { description: 'ratio 分母条件' },
                                numeratorLabel: { type: 'string', description: 'ratio 引用上方某指标标签作为分子' },
                                denominatorLabel: { type: 'string', description: 'ratio 引用上方某指标标签作为分母' },
                                round: { type: 'number', description: 'ROUND 小数位数' },
                                numberFormat: { type: 'string', description: '数字格式如 "0.0%"' }
                            }
                        }
                    },
                    keyColumn: { type: 'string', description: 'lookup 模式：源表主键列名' },
                    targetKeyColumn: { type: 'string', description: 'lookup 模式：目标表主键列字母（如 A）' },
                    valueColumns: { type: 'array', items: { type: 'string' }, description: 'lookup 模式：要拉取的源表列名数组' },
                    headerRow: { type: 'number', description: '可选手工覆盖源表表头行' },
                    dataStartRow: { type: 'number', description: '可选手工覆盖源表数据首行' },
                    dataEndRow: { type: 'number', description: '可选手工覆盖源表数据末行' },
                    targetEndRow: { type: 'number', description: 'lookup 模式可选目标表结束行' },
                    createSheet: { type: 'boolean', description: '目标表不存在时自动新建（默认 true）' },
                    autoFit: { type: 'boolean', description: '写完自动自适应列宽（默认 true）' }
                },
                required: ['mode', 'source', 'target']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'word_bridge',
            description: '跨应用协同：读写当前打开的 WPS 文字（Word）文档，可查状态/读取/检索，或把表格区域推送为 Word 三线表/正文。',
            parameters: {
                type: 'object',
                properties: {
                    action: {
                        type: 'string',
                        enum: ['status', 'context', 'read', 'search', 'push_table', 'push_text'],
                        description: 'status/context/read/search 为只读；push_table 将表格区域插入 Word 表格；push_text 向 Word 插入文本或标题'
                    },
                    address: { type: 'string', description: 'push_table 时的表格源区域（如 汇总!A1:D6）' },
                    book: { type: 'string', description: 'push_table 时的源工作簿名（可选）' },
                    maxRows: { type: 'number', description: 'push_table/read 最大行数（默认 60）' },
                    startPara: { type: 'number', description: 'read 起始段号' },
                    endPara: { type: 'number', description: 'read 结束段号' },
                    query: { type: 'string', description: 'search 搜索关键词' },
                    text: { type: 'string', description: 'push_text 要插入的正文或标题文本' },
                    level: { type: 'number', description: 'push_text 可选标题级别 1~6' },
                    caption: { type: 'string', description: 'push_table 可选表题' },
                    style: { type: 'string', enum: ['three_line', 'grid', 'academic', 'modern'], description: 'push_table 表格样式（默认 three_line）' },
                    position: { type: 'string', enum: ['end', 'start', 'selection', 'after', 'before'], description: '插入位置（默认 end）' },
                    match: { type: 'string', description: '可选锚点文本' },
                    paraIndex: { type: 'number', description: '可选锚点段号' }
                },
                required: ['action']
            }
        }
    },
    {
        type: 'function',
        function: {
            name: 'batch',
            description: '多步批量执行 {tool,args}，transaction 失败回滚。',
            parameters: {
                type: 'object',
                properties: {
                    operations: {
                        type: 'array',
                        minItems: 1,
                        description: '步骤数组',
                        items: {
                            type: 'object',
                            properties: {
                                tool: { type: 'string', description: '工具名' },
                                args: { type: 'object', description: '参数' }
                            },
                            required: ['tool', 'args']
                        }
                    },
                    stopOnError: { type: 'boolean', description: 'true遇错即停' },
                    transaction: { type: ['boolean', 'string'], description: 'true自动/full全量/cells仅值' },
                    detail: { type: 'string', enum: ['compact'], description: '仅回摘要' }
                },
                required: ['operations']
            }
        }
    }
]

/** 工具名列表。 */
export const TOOL_NAMES = TOOL_SCHEMAS.map((t) => t.function.name)

/**
 * 始终可用的基础工具。
 *
 * 高频能力一旦被关键词裁掉，模型就会「想用但拿不到」。
 * ⚠ recalculate 必须常驻：用户从不提这个词，是模型读到 null 后**自己**要调它
 * 验证公式算没算 —— 靠关键词加载的话，等它需要时工具早已不在了。
 */
const ALWAYS_ON = [
    'read_range',
    'profile_range',
    'write_range',
    'set_formula',
    'clear_range',
    'fill_formula',
    'list_sheets',
    'manage_sheet',
    'format_range',
    'auto_fit',
    'freeze_panes',
    'calculate',
    'recalculate',
    'audit_range',
    /*
     * 多表任务的主力：没有它，21 张表就是 60+ 次调用，轮次必然不够。
     * 它的 schema 比「profile + write + read」三个工具的调用开销便宜得多。
     */
    'analyze_sheet',
    'filter_to_sheet',
    /* 口径是「多表一次做对」的前提，提示词里点名了，就必须随叫随到 */
    'spec',
    'batch',
    /*
     * 观察类工具必须常驻。
     *
     * 它们的触发词（血缘/阈值/版式/结论）用户几乎不会说 —— 真实原话是
     * 「改这张表会不会把别处弄错」「他这结论写得对不对」。靠关键词路由时，
     * 模型看得到问题却拿不到工具，只能包在 batch 里试，或者干脆跳过。
     * 「先看清再动手」是这套工具的核心价值，这四件不能按需。
     */
    'trace_formula',
    'lint_range',
    'read_format',
    'verify_text_claims',
    /* 备份清理与还原：出错退路与收尾清理都必须随叫随到，不能依赖用户说出特定关键词 */
    'restore_backup',
    'cleanup_backups'
]

/**
 * 意图 -> 追加工具。
 *
 * 7K 预算下的取舍：新增 analyze_sheet（多表一站式）后，常驻总量必须重新分配。
 * 留在常驻的是「几乎每个任务都会先用到」的读写与统计；
 * 结构类/版式类（插删行列、合并、冻结、筛选、固化、去重、替换）回到按需 ——
 * 它们的意图词在用户话里几乎必然出现，命中率有保障，而常驻要占 800+ token。
 *
 * 仍然按需的几种，理由是「有更常用的工具覆盖」或「意图词几乎必然出现」：
 *   inspect_sheet（profile_range + list_sheets 的 sheetMeta 已覆盖结构概览）、
 *   auto_fit / merge_cells（属美化，带格式词时命中）、
 *   find_cells / locate_extent / coerce_numbers / cleanup_backups（低频，各有规则）。
 * 不塞满的另一层原因：工具越多，模型挑错工具的概率越高。
 */
const INTENT_RULES = [
    { re: /口径|模板|台本|规范|统一定义|spec/i, names: ['spec'] },
    { re: /格式|样式|加粗|颜色|对齐|列宽|行高|边框|数字格式|美化|排版|报表|版式|合并|居中|跨列/, names: ['format_range', 'merge_cells', 'auto_fit', 'freeze_panes', 'read_format'] },
    /*
     * 公式血缘与体检。
     *
     * 「我改这张表会不会把别的格子弄错」是排序/插行前唯一该问的问题，
     * 但用户不会说「血缘」。命中这几个词时把 trace_formula 带出来，
     * 顺带 lint_range —— 固定阈值、未锁区间正是同一类隐患。
     */
    { re: /依赖|引用|波及|影响(到|哪些)|血缘|错位|排序.*(会不会|影响)|插行|删行|会变吗/, names: ['trace_formula', 'lint_range'] },
    /*
     * 对账：用户不会说「勾稽」，原话通常是
     * 「汇总的人数跟各专业加起来对不上」「合计是不是少了一张表」。
     */
    { re: /对账|勾稽|对不上|加起来.*(对|一致|不等)|总数.*(对|一致)|汇总.*(对不上|不一致|差了|少)|差(额|了几个|多少)|reconcile/i, names: ['reconcile'] },
    /* 「改完了，再确认一遍」——四个检查一次跑完，省掉三轮往返 */
    { re: /复检|再检查|重新检查|改完.*(确认|检查)|最后.*(确认|核对)|过一遍|终检|recheck/i, names: ['recheck'] },
    { re: /阈值|写死|硬编码|公式.*(问题|隐患|体检)|lint/i, names: ['lint_range', 'trace_formula'] },
    { re: /结论|文字|描述|声称|写的对不对|核对.*(数字|结论)/, names: ['verify_text_claims'] },
    { re: /填充|批量|序列|下拉|递增|编号|名次|rank|连续|一列序号/i, names: ['fill_formula', 'fill_series'] },
    { re: /固化|静态值|转成值|变成值|选择性粘贴|paste.?value/i, names: ['paste_values'] },
    { re: /查找|搜索|找到|在哪|定位/, names: ['find_cells', 'locate_extent'] },
    { re: /工作表|标签页|新建|建一张|加一张|重命名|改名|删表|sheet/i, names: ['list_sheets', 'manage_sheet'] },
    { re: /清空|擦除|删掉内容|覆盖|替换|重新写/, names: ['clear_range'] },
    { re: /重算|刷新|重新计算/, names: ['recalculate'] },
    { re: /公式|=sum|=if|=count|设公式|写公式|填公式/i, names: ['set_formula', 'fill_formula'] },
    { re: /排序|升序|降序|按.+排|arrange|sort/i, names: ['sort_range', 'paste_values', 'fill_series'] },
    { re: /写到哪|写到过|块清单|blocks|上次写/i, names: ['list_blocks', 'list_sheets'] },
    { re: /插(入|一|个)|删(除|掉|去)?(.*(行|列))|加一行|加一列|删一行|删一列|空一行|整行|整列/, names: ['insert_delete'] },
    { re: /复制|拷贝|搬到|移到|copy|搬移/, names: ['copy_range'] },
    { re: /冻结|锁定首行|固定表头|freeze/i, names: ['freeze_panes'] },
    { re: /概览|整体|全表|结构|长什么样|哪些列|有什么列|多少列|各列/, names: ['inspect_sheet', 'locate_extent'] },
    /*
     * 脏数据体检。
     *
     * 必须常驻：用户描述脏数据时未必带「重复/空格」这些词 ——
     * 实测原话是「表里可能有问题：学号重复的、GPA 存成文本的、姓名前后带空格的」，
     * 但更常见的说法是「帮我清洗一下」「这表有点脏」，一个关键词都不命中。
     * 常驻多花约 150 token，换掉的是「读 6 遍全表 + 4 次分组聚合」那 195 秒。
     */
    { re: /清洗|脏|脏数据|去重|重复|空格|文本型|异常|不一致|规范|整理|核对|空值|空白|分列|拆分|补全/, names: ['audit_range', 'coerce_numbers', 'replace_cells', 'remove_duplicates'] },
    { re: /统计|汇总|去重|多少|人数|个数|分布|平均|占比|count|distinct/i, names: ['profile_range', 'find_cells', 'remove_duplicates'] },
    /*
     * 计算器按需给，不进常驻。
     *
     * 它只在「要算一个数」时有用，而这场景几乎必然带着这些词；
     * 常驻则要多花一份 schema，而常驻预算本来就贴着上限。
     */
    { re: /算|计算|求和|总和|合计|加起来|平均|占比|百分比|多少|四舍五入|round|ratio|percent/i, names: ['calculate'] },
    { re: /排名|排位|排行|名次|榜单|top\s*\d|rank/i, names: ['sort_range', 'paste_values', 'fill_series', 'profile_range'] },
    { re: /替换|改成|改为|统一|查找|清除文本|replace/i, names: ['replace_cells', 'find_cells'] },
    { re: /筛选|过滤|filter|挑出|提取|另存|导出|单独|拆表|拆分|分表|分sheet|拆成|拉出来|各.*名单|按.*分|只看|只显示|隐藏/i, names: ['set_filter', 'filter_to_sheet'] },
    { re: /文本型|转成数|数值化|字符串数字|类型不对/, names: ['coerce_numbers'] },
    { re: /图表|画图|作图|组合图|双轴|柱状图|柱形图|条形图|折线图|趋势图|饼图|圆环图|散点图|面积图|雷达图|可视化|chart|combo|plot|graph/i, names: ['manage_chart'] },
    { re: /图片|插图|图像|照片|截图|logo|图标|贴图|导出图片|导出.*(?:png|jpg|jpeg|gif)|image|picture|photo|screenshot/i, names: ['manage_image'] },
    { re: /透视表|数据透视|交叉表|交叉汇总|二维汇总|pivot/i, names: ['create_pivot'] },
    /*
     * 备份相关：清理和还原经常一起被提到（「改错了」「退回去」「恢复原样」），
     * 所以同一条规则里都给 —— 只给 cleanup 的话，用户说「还原」拿到的是清理工具，
     * 模型只能看着 _备份_ 表却动不了它。
     */
    { re: /联动|跨表|引用|汇总|指标|同步|图表汇总|汇总表|公式|取数|漂移|分组联动|专业分析|link|formula|lookup|vlookup|index|match/i, names: ['link_formulas'] },
    { re: /word|文档|文字|报告|论文|汇报|docx|推送|同步.*文字|写进.*文档|写入.*文档|核对.*文档/i, names: ['word_bridge'] },
    { re: /备份|清理|删除临时|_备份_|积压|还原|恢复|回退|撤回|撤销|undo|rollback/i, names: ['cleanup_backups', 'restore_backup'] }
]

/**
 * 按需裁剪工具定义：只保留与当前任务相关的工具，降低 token 占用。
 *
 * @param {string} hint 用户输入
 * @param {object} [opt]
 * @param {boolean} [opt.keepAll] 强制保留全部
 * @param {boolean} [opt.readOnly] Chat 只读模式：仅保留读取、统计、审计与查询类工具
 * @returns {Array} 工具 schema 数组
 */
export function selectTools(hint, opt = {}) {
    const readOnly = !!opt.readOnly
    const isChatSchema = (name) => READ_ONLY_TOOLS.has(name) || name === 'spec' || name === 'batch' || name === 'manage_chart' || name === 'manage_image' || name === 'word_bridge'

    if (opt.keepAll) {
        return readOnly ? TOOL_SCHEMAS.filter((t) => isChatSchema(t.function.name)) : TOOL_SCHEMAS
    }
    const h = String(hint || '').toLowerCase()
    if (!h) {
        return readOnly ? TOOL_SCHEMAS.filter((t) => isChatSchema(t.function.name)) : TOOL_SCHEMAS
    }

    const picked = new Set(ALWAYS_ON)
    if (readOnly) picked.add('calculate')
    for (const rule of INTENT_RULES) {
        if (rule.re.test(h)) rule.names.forEach((n) => picked.add(n))
    }

    return TOOL_SCHEMAS.filter((t) => {
        const name = t.function.name
        if (!picked.has(name)) return false
        return !readOnly || isChatSchema(name)
    })
}

