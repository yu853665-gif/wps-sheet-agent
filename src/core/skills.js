/**
 * skills.js —— 技能库（按需加载）
 *
 * 设计目标：
 *  1. 技能只在命中明确任务关键词时注入，避免「专业/标题/规范」这类宽泛词把无关排版指南塞进上下文；
 *  2. 每个提及特定工具的技能声明 requiresTools，由 Agent 在注入前核验工具确已加载，
 *     杜绝「提示教了某工具、但函数清单里没有」的脱节问题。
 */

/** 单个技能正文的字符上限，防止某个技能吃掉过多预算。 */
const SKILL_MAX_CHARS = 1200

/**
 * 技能定义。
 * keywords 命中任一即视为相关；requiresTools 列出正文依赖的工具（全部在当前会话工具清单中才注入）。
 */
export const SKILLS = [
    {
        id: 'formula-basic',
        title: '公式基础写法',
        keywords: ['公式', 'formula', '求和', 'sum', '平均', 'average', '计数', 'count', '乘积'],
        body: `公式以 "=" 开头，函数名与逗号用半角英文，文本参数必须加双引号。
跨表：=Sheet2!A1；表名含空格用单引号：='销售 明细'!B2。绝对引用 $A$1、混合 $A1 / A$1。
常用：SUM/SUMIF(S)/SUMPRODUCT/COUNT(A/IF/S)/AVERAGE(IF)/IF(S)/IFERROR/VLOOKUP/INDEX+MATCH/ROUND/RANK/TEXT/LEFT/RIGHT/MID。`
    },
    {
        id: 'formula-lookup',
        title: '查找与匹配',
        keywords: ['查找', 'vlookup', 'index', 'match', '匹配', '关联', 'join', '对照'],
        body: `VLOOKUP(查找值, 区域, 列序号, FALSE) —— 第四参数务必写 FALSE 做精确匹配，查找区域用绝对引用（如 $A$2:$D$100）。
反向查找用 INDEX(返回列, MATCH(查找值, 查找列, 0))；查不到用 IFERROR(..., "未找到") 兜底。
按主键拼结果行时别手写多列（易同行错位），用 VLOOKUP/INDEX+MATCH 按主键取，写完抽查一行。`
    },
    {
        id: 'sort-rank',
        title: '排序与排名',
        keywords: ['排序', 'sort', '排名', '名次', '榜单', '升序', '降序', 'rank', 'top10'],
        requiresTools: ['sort_range', 'paste_values', 'fill_series'],
        body: `第一步直接走工具流（勿把数据读进大脑手排！放入 batch({transaction:true}) 会自动升级全量事务回滚）：
1) paste_values({ address:"源表!A1:E7", to:"新表!A1", createSheet:true }) 一次把公式固化为静态值并复制到新表（不动原表）；
2) sort_range({ address:"新表!A1:E7", column:"E", order:"desc" }) 稳定排序（多键用 keys:[{column,order}]）；
3) write_range 写名次表头 + fill_series({ address:"新表!F2:F7", start:1, step:1 }) 填名次（比 =ROW()-1 更稳；动态名次用 =RANK.EQ(D2,$D$2:$D$100)）。`
    },
    {
        id: 'formula-agg',
        title: '条件聚合与统计',
        keywords: ['统计', '汇总', '分组', '求平均', 'sumifs', 'countifs', '分类汇总'],
        requiresTools: ['profile_range'],
        body: `写进表内的条件汇总：单条件 SUMIF/COUNTIF，多条件 SUMIFS/COUNTIFS/AVERAGEIFS（条件区与求和区尺寸须一致，通配符用 *）。
只需查数或出汇总表时优先 profile_range（支持 groupBy、where、aggs 含 avg/wavg/countif/sumif/avgif），多张同构表直接传 addresses:[...]。`
    },
    {
        id: 'range-ops',
        title: '批量区域与填充',
        keywords: ['填充', '批量', '整列', '整行', '下拉', '序列', 'fill_formula'],
        requiresTools: ['fill_formula'],
        body: `批量填公式用 fill_formula：传首行公式 =A2*B2 到 C2:C100 会自动逐行递增（write_range 原样写入、不递增）。
占位符：{row}=当前行号、{cell}=当前完整地址（如 F2，本行本列直接用它）、{colLetter}=仅列字母（不含行号，后必须接行号或 $，如 =Sheet1!{colLetter}$2:{colLetter}$100）。
多行多列写入一律传二维数组。`
    },
    {
        id: 'format-ops',
        title: '格式与样式',
        keywords: ['格式', '样式', '对齐', '加粗', '边框', '颜色', '列宽', '行高', '数字格式'],
        requiresTools: ['format_range', 'read_format'],
        body: `设样式用 format_range：numberFormat（"0.00%"、"#,##0.00"、"yyyy-mm-dd"）、bold、align(left/center/right)、color/bgColor（6 位十六进制 RGB，如 DDEBF7）、border、columnWidth/rowHeight。
调整现有表样式前先用 read_format 查合并区与已有格式，避免误盖原版式。`
    },
    {
        id: 'sheet-struct',
        title: '工作表结构',
        keywords: ['工作表', '新建表', '建一张表', '重命名表', '删除表', '删表', '标签页'],
        requiresTools: ['manage_sheet'],
        body: `增删改工作表用 manage_sheet（action: add/delete/rename/list）。
删除工作表前先不带 confirm 调一次看引用数，确认无误再传 confirm:true（WPS 会弹窗提示用户确认）；删除被引用表会导致 #REF!。`
    },
    {
        id: 'safe-edit',
        title: '安全修改与回退',
        keywords: ['删除', '清空', '覆盖', '谨慎', '批量修改', '回退', '还原', '恢复'],
        requiresTools: ['read_range', 'restore_backup'],
        body: `清空、删除或覆盖已有数据前，先 read_range 确认目标区内容与边界；写错或结构操作异常时用 restore_backup 从 _备份_* 原样还原。
_备份_* 为自动备份表，只读勿写，除非用户要求不要清理。`
    },
    {
        id: 'data-clean',
        title: '数据清洗与去重',
        keywords: ['清洗', '去重', '重复', '空值', '空白', '分列', '拆分', '脏数据', '补全', '文本型'],
        requiresTools: ['audit_range', 'coerce_numbers', 'remove_duplicates', 'replace_cells'],
        body: `第一步直接调 audit_range 一次扫出重复行、文本型数字、首尾空格与缺失列（勿先全表 read_range）。
随后可一次 batch 依次执行：文本型数字用 coerce_numbers；替换文本用 replace_cells（不动公式）；按列去重用 remove_duplicates（返回 removed/kept 即已完成，无需重复调用 remove_duplicates）。`
    },
    {
        id: 'datetime',
        title: '日期与时间',
        keywords: ['日期', '时间', '年月', 'today', 'datedif', '工作日', '到期', '年龄', '月份', '星期'],
        requiresTools: ['format_range'],
        body: `日期本质为序列号（加 1 为次日，相减得天数）。常用：TODAY()、YEAR/MONTH/DAY、EOMONTH(A2,0)、EDATE(A2,N)、DATEDIF(A2,B2,"Y"/"YM")、NETWORKDAYS。
日期显示成 45000 整数时，用 format_range 设 numberFormat:"yyyy-mm-dd"，不要改公式。`
    },
    {
        id: 'conditional-format',
        title: '条件格式与预警着色',
        keywords: ['条件格式', '标红', '高亮', '着色', '预警', '颜色区分'],
        requiresTools: ['format_range', 'read_format'],
        body: `优先用 format_range 的 conditional 数据驱动着色（比手涂色更稳、随数值自动更新）：
整行预警用公式型规则：{ type:"formula", formula:"$G2<2.5", bgColor:"FFC7CE" }；清除旧规则传 conditional:"clear"。
静态配色建议：红 FFE0E0、黄 FFF2CC、绿 E2F0D9、灰 F2F2F2；动底色前先 read_format 检查原格式，大面积按连续区间一次设置。`
    },
    {
        id: 'cross-summary',
        title: '交叉汇总与多表合并',
        keywords: ['交叉', '矩阵', '汇总表', '多表合并', '分类汇总', '月度汇总', '跨表汇总'],
        requiresTools: ['analyze_sheet', 'profile_range'],
        body: `多张同构表求同一分布/合计：直接用 profile_range({ addresses:[...], groupBy:... }) 或 analyze_sheet({ sheets:[...], groupBy:..., out:"汇总!A1" })，不要逐表循环或复制拼临时表。
二维交叉公式用混合引用锁行列：=SUMIFS(金额列, 类别列, $A3, 月份列, B$2)；多表口径一致时先 spec({ action:"define" }) 再落块。`
    },
    {
        id: 'error-doctor',
        title: '公式诊断',
        keywords: ['报错', '#ref', '#n/a', '#div', '#value', '#name', '算错', '公式错误', '公式异常', '诊断'],
        requiresTools: ['read_range', 'lint_range'],
        body: `第一步永远是 read_range({ formula:true }) 读回公式原文核对地址，配合 lint_range 查未锁区间/硬编码阈值/IFERROR 吞错。
常见错因：#N/A 缺精确匹配 FALSE 或有首尾空格/类型不一致；#REF! 引用区被删；#DIV/0! 除零；#VALUE! 文本参与运算；#NAME? 函数拼错或文本缺双引号。`
    },
    {
        id: 'report-layout',
        title: '报表排版',
        keywords: ['报表', '排版', '美观', '美化', '页眉', '打印', '好看', '版式'],
        requiresTools: ['format_range', 'auto_fit', 'freeze_panes'],
        body: `标准报表排版（只改外观、不动数值与表头文字）：
1) 表头加粗 + 浅灰底 F2F2F2 + 居中；数据区统一数字格式（金额 #,##0.00、百分比 0.00%），文本左对齐、数字右对齐；
2) 末行合计加粗 + 上边框（公式用 =SUM）；
3) 用 auto_fit 自适应列宽，长表用 freeze_panes({ target:"row" }) 冻结首行。`
    },
    {
        id: 'reconcile-check',
        title: '多表对账与终检',
        keywords: ['对账', '勾稽', '对不上', '差额', 'reconcile'],
        requiresTools: ['reconcile'],
        body: `第一步直接调用 reconcile({ total:"总汇总!B2:B4", partsAt:"B2:B4", sheets:["华东","华北","华南"] }) 或配 sheetNamesFrom 逐项找差额 —— 严禁先逐表 read_range 摸底！
查出差额行后，只对出错的那几格调 read_range({ formula:true }) 看公式并用 set_formula/fill_formula 修复（保持公式联动，不要改成写死常数）。`
    },
    {
        id: 'recheck-final',
        title: '改后一站式复检',
        keywords: ['复检', '终检', '再检查', '重新检查', '过一遍', 'recheck'],
        requiresTools: ['recheck'],
        body: `修改收尾用 recheck({ ranges:[...], claims:{...}, reconcile:{...} }) 一次跑完公式体检、脏数据、文字结论与对账，只回问题摘要。`
    },
    {
        id: 'filter-extract',
        title: '条件筛选与导出',
        keywords: ['筛选', '过滤', 'filter', '挑出', '提取', '另存', '导出'],
        requiresTools: ['set_filter', 'filter_to_sheet'],
        body: `第一步直接用 filter_to_sheet 按条件筛选并一次导出静态新表（如 filter:'部门="研发部" && 月薪>=15000'，不动源表，勿先全表 read_range 手筛）；仅隐藏不匹配行用 set_filter。导出后可把 format_range + auto_fit + freeze_panes 合进一次 batch。`
    },
    {
        id: 'chart-pivot',
        title: '图表可视化',
        keywords: ['图表', '画图', '组合图', '双轴', '柱状图', '柱形图', '条形图', '折线图', '饼图', '圆环图', '散点图', '可视化', 'chart'],
        requiresTools: ['manage_chart'],
        body: `1) 多列表画图必须显式传 categoryColumn（如 "姓名"）和 valueColumns（如 ["平时总成绩"]），避免误画学号/编号列。
2) 严禁把量纲悬殊的指标（如百分比 96.1%、分数 85、人数 306）塞进同一张单轴图：要么拆成多张独立图，要么用 type:"combo" + secondarySeries:["出勤率"] 挂副轴。
3) 分类项 ≥ 8 或中文标签较长时优先用横向条形图 type:"bar" 防标签截断；饼图/圆环图仅用于占比且 ≤ 7 项。
4) anchor 留空或保持 avoidOverlap:true 让多张图自动错位不重叠；创建后务必查看返回的 series（min/max）、autoExcludedColumns 与 warnings，若有警告立即用 action:"update" 修正，检视用 action:"inspect"，导出用 action:"export"。`
    },
    {
        id: 'sheet-image',
        title: '表格图片与区域截图',
        keywords: ['图片', '插图', '图像', '照片', '截图', 'logo', '图标', '导出图片', 'image', 'picture'],
        requiresTools: ['manage_image'],
        body: `1) 插图：manage_image({ action:"insert", path:"...", anchor:"E2" })，需贴合单元格/区域传 fitCell:true（自动配 move_and_size）；尺寸支持 unit:"pt"|"cm"|"mm"|"px"。
2) 管理：action:"list" 查图片坐标/大小/锚点；action:"update" 调位置/尺寸/旋转/停靠模式；action:"delete" 按名或序号删除（all:true 需配 confirm:true）。
3) 区域导出图片：manage_image({ action:"export_range", address:"A1:E10", outputPath:"...png" })，自动通过临时图表导出并立即清理。`
    },
    {
        id: 'pivot-table',
        title: '数据透视表',
        keywords: ['透视表', '数据透视', '交叉汇总', '二维汇总', 'pivot'],
        requiresTools: ['create_pivot'],
        body: `create_pivot 默认 mode:"auto" 优先尝试 WPS 原生透视表，受限时自动生成带行列总计的可编辑 matrix 二维交叉表；若后续还要基于结果写公式或画图，直接用 mode:"matrix" 更稳。`
    },
    {
        id: 'multi-sheet-link',
        title: '总表与多张分表动态联动',
        keywords: ['联动', '同步', '实时更新', '跟着变', '自动更新', '总表', '分表', '省份表', 'vstack', 'filter'],
        requiresTools: ['filter_to_sheet'],
        body: `表格公式物理上不可双向联动（会循环引用），只能选定单向并一步调用 filter_to_sheet（严禁手写多层 IFERROR/INDEX/INDIRECT 或扫描 10 万行如 $2:$100000，也严禁 SMALL(IF) 数组公式）：
1) 总表 → 各分表（最推荐，改总表分表自动变）：
   · 若已有总表：filter_to_sheet({ source:"总表!A1:J2005", splitBy:"省份", linkMode:"filter" })
   · 若需先合源表建总表：filter_to_sheet({ sources:["团队报名!A1:H1791","个人报名!A1:H220"], dedupeBy:["学号","姓名"], splitBy:"省份", target:"总表", linkMode:"filter" })
   （工具自动建唯一总表，且每张分表仅在 A2 写 1 个 =FILTER 动态溢出公式，秒算零卡顿！）
2) 各分表 → 总表（改分表总表自动变）：
   · filter_to_sheet({ sources:["吉林","浙江","广东",...], target:"总表", linkMode:"vstack" })（仅在总表 A2 写 1 个 =LET+VSTACK+FILTER 溢出公式）。
3) 工具会自动探测 WPS 是否支持动态数组；若老版不支持（#NAME?），自动降级纯值同步并明确说明。`
    },
    {
        id: 'formula-linkage',
        title: '语义化跨表联动公式（优先用 link_formulas）',
        keywords: ['联动', '跨表', '引用', '同步', '图表汇总', '汇总表', '指标', '公式', 'link'],
        requiresTools: ['link_formulas'],
        body: `宽表（>12 列）或多行表头/权重副行场景下，严禁手数 AF/AG 列字母或肉眼猜行号！直接用 link_formulas 自动探测表头行与真实数据起止行（跳过权重行/空行/合计行）并生成带绝对引用与空值安全的公式：
1) 跨表直引列：link_formulas({ mode:"columns", source:"Sheet1", target:"图表汇总!A1", columns:["姓名","平时总成绩"] })（自动生成 =IF(源="","",源) 防空行显示 0）。
2) 指标汇总块：link_formulas({ mode:"metrics", source:"Sheet1", target:"图表汇总!D1", metrics:[{label:"平均平时总成绩",fn:"avg",column:"平时总成绩",round:1},{label:"最高平时总成绩",fn:"max",column:"平时总成绩"},{label:"最低平时总成绩",fn:"min",column:"平时总成绩"},{label:"出勤人次",fn:"countif",fromColumn:"E",toColumn:"U",criteria:"√"}] })。
3) 按主键拉列：link_formulas({ mode:"lookup", source:"源表", target:"汇总!B1", keyColumn:"学号", targetKeyColumn:"A", valueColumns:["姓名","总分"] })。
注意：多表拆表/合表动态数组溢出仍用 filter_to_sheet(linkMode:"filter"|"vstack")。`
    },
    {
        id: 'cross-host-word',
        title: '表格 ↔ Word 双宿主协同',
        keywords: ['word', '文档', '文字', '报告', '论文', '汇报', 'docx', '推送', '同步到文档', '写进文档'],
        requiresTools: ['word_bridge'],
        body: `可通过 word_bridge 直接读写当前打开的 WPS 文字（Word）文档（需 Word 端已打开「文档 Agent」面板连接）：
1) 查状态/核对报告：action:"status" / "context" / "read" / "search"（只读，Chat 模式也可使用）。
2) 一键推汇总表进 Word：action:"push_table"（传 address、caption、style:"three_line"，自动读取区域并建学术三线表）。
3) 推送结论或标题：action:"push_text"（传 text、可选 level:1~6）。`
    }
]

/**
 * 根据用户输入挑选相关技能。
 *
 * @param {string} text 用户输入
 * @param {object} [opt]
 * @param {number} [opt.max] 最多返回技能数
 * @param {Set<string>|string[]} [opt.availableTools] 当前可用工具集合（提供时会过滤掉依赖未加载工具的技能）
 * @returns {Array} 命中的技能
 */
export function matchSkills(text, opt = {}) {
    const max = opt.max ?? 3
    if (!text) return []
    const avail = opt.availableTools
        ? (opt.availableTools instanceof Set ? opt.availableTools : new Set(opt.availableTools))
        : null
    const lower = String(text).toLowerCase()
    const hits = []
    for (const s of SKILLS) {
        if (avail && Array.isArray(s.requiresTools) && s.requiresTools.some((t) => !avail.has(t))) {
            continue
        }
        let score = 0
        for (const kw of s.keywords) {
            const k = kw.toLowerCase()
            if (lower.includes(k)) score++
        }
        if (score > 0) hits.push({ skill: s, score })
    }
    hits.sort((a, b) => b.score - a.score)
    return hits.slice(0, max).map((h) => h.skill)
}

/**
 * 把技能渲染成系统提示片段。超长会被截断。
 *
 * @param {Array} skills 技能数组
 * @returns {string}
 */
export function renderSkills(skills) {
    if (!skills || !skills.length) return ''
    const parts = []
    for (const s of skills) {
        let body = s.body
        if (body.length > SKILL_MAX_CHARS) {
            body = body.slice(0, SKILL_MAX_CHARS) + '…'
        }
        parts.push(`【${s.title}】\n${body}`)
    }
    return parts.join('\n\n')
}
