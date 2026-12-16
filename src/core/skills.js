/**
 * skills.js —— 技能库（按需加载）
 *
 * 设计目标：技能上下文不宜过多。每个技能只在命中关键词时才注入系统提示，
 * 且单个技能正文有长度上限。这样初始上下文保持精简。
 */

/** 单个技能正文的字符上限，防止某个技能吃掉过多预算。 */
const SKILL_MAX_CHARS = 1200

/**
 * 技能定义。
 * keywords 命中任一即视为相关；正文为该技能的最小必要指导。
 */
export const SKILLS = [
    {
        id: 'formula-basic',
        title: '公式基础写法',
        keywords: ['公式', 'formula', '求和', 'sum', '平均', 'average', '计数', 'count', '乘积'],
        body: `公式以 "=" 开头，例如 =SUM(A1:A10)、=AVERAGE(B2:B20)、=COUNT(C1:C50)。
引用其它工作表：=Sheet2!A1。跨表带引号（表名含空格时必须）：='销售 明细'!B2。
绝对引用：$A$1。相对引用 A1。混合引用 $A1 / A$1。
常用函数：SUM SUMIF SUMIFS COUNT COUNTA COUNTIF AVERAGE IF IFERROR VLOOKUP INDEX MATCH
TEXT ROUND MIN MAX CONCAT LEFT RIGHT MID TODAY NOW YEAR MONTH DAY IFNA。`
    },
    {
        id: 'formula-lookup',
        title: '查找与匹配',
        keywords: ['查找', 'vlookup', 'index', 'match', '匹配', '关联', 'join', '对照'],
        body: `VLOOKUP(查找值, 区域, 返回列序号, FALSE) —— 第四参数务必写 FALSE 做精确匹配。
INDEX(区域, 行号, 列号) 配 MATCH(查找值, 区域, 0) 可替代 VLOOKUP 且更灵活，支持反向查找。
查不到时用 IFERROR(VLOOKUP(...), "未找到") 兜底，避免 #N/A 污染表格。
跨表匹配时区域需绝对引用。`
    },
    {
        id: 'sort-rank',
        title: '排序与排名',
        keywords: ['排序', 'sort', '排名', '名次', '榜', '升序', '降序', 'rank', 'top'],
        body: `排序三步走，别直接对公式表下手：
1) paste_values 固化（公式→值）。动态公式表排序会打乱 LARGE/SMALL 的 k 序，行与名次互相错位。
2) sort_range 排序，多键写成 keys:[{column:"G",order:"desc"},{column:"A",order:"asc"}]。
   它是稳定排序：主键并列的行保持原序，回报里的 tiedRows 就是并列行数。
3) fill_series 写名次列（1、2、3…），不要用 =ROW()-1，后者会被后续删行带偏。
为什么不要用 LARGE+MATCH 造排名表：MATCH 遇重复值只返回第一个匹配行，
并列的行会互相抢同一位置，一部分行被丢掉、一部分被重复取。
表格内名次用 =RANK.EQ(D2,$D$2:$D$100)（并列同名次）或 =RANK.EQ(...)+COUNTIF(...)（并列跳号）。`
    },
    {
        id: 'formula-agg',
        title: '条件聚合与统计',
        keywords: ['统计', '汇总', '分组', '透视', '求平均', 'sumifs', 'countifs', '分类'],
        body: `单条件用 SUMIF/COUNTIF；多条件用 SUMIFS/COUNTIFS/AVERAGEIFS。
SUMIFS(求和区域, 条件区域1, 条件1, 条件区域2, 条件2, ...)
条件区域与求和区域必须同尺寸。条件文本含通配符时用 * 匹配，例如 "*已签收*"。
按分类统计优先 SUMIFS + 下拉列表，而不是手工透视表。`
    },
    {
        id: 'range-ops',
        title: '批量区域与填充',
        keywords: ['填充', '批量', '区域', 'range', '整列', '整行', '下拉', '序列'],
        body: `区域地址写法：A1、A1:B10、A:A（整列）、1:1（整行）。
批量填充公式用 fillFormula，模板里 {row} 代表当前行号、{col} 代表列号、{rowAbs} 为 $行。
例：填充 C2:C100 用 "=A{row}*B{row}"，即 C2 写成 =A2*B2 并向下填充。
写入二维数组时按行列对应填充。`
    },
    {
        id: 'format-ops',
        title: '格式与排版',
        keywords: ['格式', '样式', '对齐', '加粗', '边框', '颜色', '列宽', '行高', '数字格式'],
        body: `数字格式是公式结果的呈现方式：百分比 "0.00%"、千分位 "#,##0.00"、货币 "#,##0.00"、日期 "yyyy-mm-dd"。
字体色/填充色用 6 位十六进制 RGB，例如 FF0000（红）、DDEBF7（浅蓝）。
对齐：left / center / right。列宽用 columnWidth，行高用 rowHeight。
批量处理前先读一次当前格式，避免重复设置。`
    },
    {
        id: 'sheet-struct',
        title: '工作表结构',
        keywords: ['工作表', 'sheet', '新建表', '重命名', '删除表', '标签页'],
        body: `工作表操作：新增、重命名、删除、切换。
跨表操作时地址写成 Sheet2!A1；表名含空格用单引号包裹：='第一季度 汇总'!A1。
删除工作表前确认该表不需要保留引用，否则公式会出现 #REF!。`
    },
    {
        id: 'safe-edit',
        title: '安全修改原则',
        keywords: ['删除', '清空', '覆盖', '谨慎', '安全', '批量修改'],
        body: `破坏性操作（清空、删除、覆盖已有值）执行前，先读取目标区域当前内容确认影响范围。
写入公式前确认不会破坏原有数据；必要时先写入空白列做验证。
遇到 #REF! #DIV/0! #VALUE! #N/A 通常是引用或公式写法问题，先读回公式检查。`
    },
    {
        id: 'data-clean',
        title: '数据清洗',
        keywords: ['清洗', '去重', '重复', '空值', '空白', '分列', '拆分', '脏数据', '补全', '统一格式'],
        body: `去重：辅助列写 =COUNTIF($A$2:A2,A2)，结果大于 1 即重复行，再按需删除。
空值：判定 =IF(TRIM(A2)="",1,0)；补填用 =IF(A2="",A1,A2) 或统一写 "—" 占位。
首尾空格一定要 TRIM 掉，否则 COUNTIF / VLOOKUP 匹配不上；不可见字符用 CLEAN 清。
分列：=LEFT(A2,FIND("-",A2)-1)、=MID、=RIGHT 先拆到新列，核对无误再替换原列。
文本型数字（左上角绿三角）用 =VALUE(A2) 转数值；日期是文本时用 =DATEVALUE(A2)。
清洗一律先写新列，人工核对后再覆盖原列 —— 不要就地改，出错没法回退。`
    },
    {
        id: 'datetime',
        title: '日期与时间',
        keywords: ['日期', '时间', '年月', 'today', 'datedif', '工作日', '到期', '年龄', '月份', '星期'],
        body: `日期本质是序列号，加 1 就是一天。今天 =TODAY()，此刻 =NOW()。
取部分 =YEAR / MONTH / DAY；拼文本 =YEAR(A2)&"年"&MONTH(A2)&"月"。
月初 =DATE(YEAR(A2),MONTH(A2),1)；月末 =EOMONTH(A2,0)；加 N 个月 =EDATE(A2,N)。
相差天数 =B2-A2；精确年月 =DATEDIF(A2,B2,"Y") 与 DATEDIF(A2,B2,"YM")。
年龄 =DATEDIF(A2,TODAY(),"Y")。
工作日 =NETWORKDAYS(开始,结束)。
按月份汇总 =SUMIFS(金额,日期,">="&DATE(年,月,1),日期,"<="&EOMONTH(DATE(年,月,1),0))。
日期列显示成 45000 这种整数，是数字格式没设：format_range 设 numberFormat="yyyy-mm-dd"。`
    },
    {
        id: 'conditional-format',
        title: '条件标记与上色',
        keywords: ['条件格式', '标红', '高亮', '标记', '着色', '预警', '数据条', '颜色区分'],
        body: `JSAPI 里直接配条件格式不稳，可靠做法是「公式判定 + 静态上色」两步：
1. 辅助列写判定，如 =IF(D2<60,"需补考","")，再 read_range 读回命中结果；
2. 对命中的行调 format_range 设 bgColor。
常用配色：红 FFE0E0 不达标、黄 FFF2CC 待确认、绿 E2F0D9 达标、灰 F2F2F2 作废。
大面积上色要按连续区间合并成一次调用，不要逐格调用 —— 每格一次跨进程开销很贵。
上色前先读一次 Interior.Color，别把用户原有的底色覆盖掉。
判定条件不要硬编码在颜色里，把阈值写进单独的单元格，用户才好调整。`
    },
    {
        id: 'cross-summary',
        title: '交叉汇总与多表合并',
        keywords: ['交叉', '透视', '矩阵', '汇总表', '合并', '对比', '分类汇总', '月度汇总'],
        body: `二维交叉表（行=分类，列=月份）单格公式：
=SUMIFS(金额列,类别列,$A3,月份列,B$2)
注意 $ 的位置：$A3 锁列不锁行、B$2 锁行不锁列 —— 填满整块矩阵靠的就是这个。
也可用 =SUMPRODUCT((类别列=$A3)*(月份列=B$2)*金额列)，条件更多时更灵活。
多表结构一致时：先把各表用 copy_range 且 onlyValues=true 汇到一张明细表，再统一汇总 ——
比写跨表 SUMPRODUCT 稳得多，出错也容易查。
汇总表用 manage_sheet 新建，write_range 写表头，fill_formula 填矩阵，末行合计用 =SUM 不要手写常数。
行列标题必须和明细里的写法完全一致，多一个空格就对不上。`
    },
    {
        id: 'error-doctor',
        title: '公式诊断',
        keywords: ['错误', '报错', 'ref', 'n/a', '不对', '算错', '异常', '诊断', 'value', 'name'],
        body: `第一步永远是 read_range 且 formula=true 读回公式原文，对照真实地址找偏移。
#N/A：VLOOKUP 找不到 —— 查是否漏了 FALSE、查找值有首尾空格、两边类型不一致（文本 vs 数字）。
#REF!：引用区域被删除，或整列被覆盖过。
#DIV/0!：分母为 0 或空 —— 用 =IF(B2=0,"",A2/B2) 或 IFERROR 包一层。
#VALUE!：把文本当数字算 —— 先用 VALUE 或 -- 转换。
#NAME?：函数名拼错、文本参数没加双引号、用了当前版本不支持的函数。
#NUM!：结果越界或不收敛。
整列只有个别格错：多半相对引用在填充时跑偏，检查 $ 的位置。
数值算对了但显示怪：那是数字格式问题，不要改公式。`
    },
    {
        id: 'report-layout',
        title: '报表排版',
        keywords: ['报表', '排版', '美观', '标题', '页眉', '打印', '专业', '好看', '规范'],
        body: `一份干净的报表：
第 1 行大标题：合并 A1:F1，字号 16、加粗、居中。
第 2 行表头：加粗、浅灰底 F2F2F2、居中。
数据区：统一数字格式（金额 #,##0.00、百分比 0.00%），文本左对齐、数字右对齐。
末行合计：加粗 + 上边框，用 =SUM 而非手算。
列宽用 auto_fit 自适应，关键列再手动设 columnWidth。
长表冻结首行：freeze_panes target="row"。
两万行以上不要做隔行底纹，会明显拖慢渲染。
排版只动外观，不碰数值和表头文字；改完要能一句话说清改了哪几处。`
    }
]

/**
 * 根据用户输入挑选相关技能。
 *
 * @param {string} text 用户输入
 * @param {object} [opt]
 * @param {number} [opt.max] 最多返回技能数
 * @returns {Array} 命中的技能
 */
export function matchSkills(text, opt = {}) {
    const max = opt.max ?? 3
    if (!text) return []
    const lower = String(text).toLowerCase()
    const hits = []
    for (const s of SKILLS) {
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
