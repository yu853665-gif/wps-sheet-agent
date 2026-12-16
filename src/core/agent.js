/**
 * agent.js —— 内置 Agent 主循环
 *
 * 职责：
 *  1. 组装系统提示（基础规则 + 按需加载的技能）
 *  2. 与 LLM 进行 function calling 往返，直到模型给出最终回答
 *  3. 全程用 ContextBudget 控制上下文占用不超过预算
 */

import { ContextBudget, estimateTokens, estimateAny, truncateToolResult, HARD_LIMIT, COMPACT_RATIO } from './budget.js'
import { matchSkills, renderSkills } from './skills.js'
import { createToolRunner, selectTools, READ_ONLY_TOOLS, TOOL_SCHEMAS, isMutatingCall, isDestructiveCall } from './tools.js'
import {
    chatCompletion, chatCompletionStream, extractToolCalls, extractReasoning,
    isReasoningModel, takeLimitNote
} from './llm.js'

/** 系统提示基础部分：尽量短，只放最必要的规则。 */
const BASE_SYSTEM_PROMPT = `你是 WPS 表格里的助手，直接读写当前打开的工作簿。
用户说一句需求，你就把表格改好 —— 不要反过来教用户怎么改。

〔工作顺序〕
1. 表名、数据区、表头、选区都在「当前工作簿」里，只用这些名字，别臆造 Sheet3。
2. 不要「先读一遍看看」：每张表的行列数、表头已在上面，摸底式 read_range 是白花一轮。读就只读用到的行列。
   统计「每个X多少/去重几个/平均」直接用 profile_range：带 groupBy 直接给每组聚合和可直写的 table。
   报「多少人/多少条」前先看主键列：回执带 keyRows / keyDistinct / duplicateRows，两个数不等就用 keyDistinct，
   并写明「有 N 行重复」。把行数当人数是最常犯的错 —— 也不要用 COUNTA 去「修」人数：它数的就是行。
   别把整列切段反复读：read_range 按 12000 字符预算返回；超了回 truncatedReason 与 nextOffset，按它续读。
3. 多步操作合并成一次 batch；要「全成或全不成」传 transaction:true，任一步失败会还原已写单元格。排序、插删行列、合并、去重、筛选导出改的是结构，
   **不能放进 transaction**（没有单元格快照可还原），要单独调用 —— 它们自带 _备份_。
   同构表读原始行也装进一次 batch。
4. 表有筛选时 read_range 默认只回可见行（回报 filter/hiddenRows），
   隐藏行被算进统计是最难发现的错；要全量核对显式传 visibleOnly:false。
   行数多就用 offset 接着读；右侧旁注小统计块用 profile_range 的 exclude:"J1:Q3" 挡掉。
5. 写类工具回报里有 requested / written / truncated。truncated=true 说明只写了一部分，
   按 nextAddress 续写，不要自己猜着切段。
6. 公式写完看 settled：errorCount>0 是算出了错误值，storedAsText>0 是目标格为文本格式、
   公式根本没计算 —— 两种情况都不能当成写成功。回报顶层 formulaErrors / formulaEmpty 都是 0 才算干净。
7. 收尾一句话：做了什么、落在哪、影响多少行。

〔地址写法〕
A1 单格；A1:D20 区域；A:A 整列；1:1 整行（自动按数据区收缩）。
跨表写表名：Sheet2!A1、汇总!B2；表名含空格用单引号：'销售 明细'!A1。不要用「当前表」。
跨簿给 book:"文件名" 或地址写 [簿名]表!A1；裸表名=当前簿；两者冲突报 EARGS。多簿先看上下文簿清单。

〔多表同一套动作〕整批做，别逐表来 —— 轮次比准确度更早耗尽：
· 同一份数据写多表同一位置：write_range({sheets:["行管","环工"], address:"J1", value:[…]})，公式里 {sheet} 按表名替换。
· 每表各算一套汇总：analyze_sheet({sheets:[…], groupBy:"去向", aggs:[{column:"人数",fn:"sum"}], out:"J1"})。
  堆到汇总用 out:"表!A1"；跨簿必须 "[簿]表!A1"，否则 EAMBIG。默认区域会排除工具写过的块（见 regionTrim）。
· 多表体检：audit_range({addresses:[…]})。忘了写到哪：list_blocks。
· 改结构前先查血缘：trace_formula({mode:"dependents"}) 看谁引用（INDIRECT 看 indirect.candidates）；
  lint_range 查写死阈值/死分支；read_format 看合并区（merges:null=读不到，不是没合并）；
  verify_text_claims 核对结论：整列不符先看 matchedSubsets，没比对看 skipped，别急着改文字。
· 首行是合并大标题：header 写绝对行号（如 3）或 "merge+2"；true 会把标题当表头。
· 核对用 verify:true；固化值用 paste_values（覆盖前默认备份）。改完用 recheck 收尾（体检+对账+结论一次跑完）。
· 口径先定死再落块：spec({action:"define", name:"去向结构", spec:{groupBy,aggs,columns,block}}) 之后，
  analyze_sheet / write_range 传 spec:"去向结构" 即可，只换 {sheet}；回报里的 specDrift 就是漂移。
· 汇总数跟分表对不上：reconcile({total:"汇总!B3:B10", partsAt:"B3:B10", sheetNamesFrom:"汇总!A3:A10"})
  逐项给差额（表的「合计」列对上尤其快）。改错了要退回：restore_backup；_备份_* 只读，别再往它写。
· 结果写侧边空列或独立汇总表，别追加到原数据区。
· 多表合并 pivot 默认不给（列名差一字就错位）；要方阵传 pivot:true。

〔写入格式〕
多行多列一律传二维数组：write_range({address:"A1:G1", value:[["序号","姓名",...]]})。
一维数组会按区域方向自动决定横写还是竖写，但别依赖它 —— 写清区域更稳。
别把整行数据拼成字符串塞进一格（表头会变文本，公式读不到列）；单格收到整行 JSON 会被拒绝。
想让以 = 开头的文字按文本显示，传 asText:true。

〔公式写法〕
以 = 开头；函数名与参数用半角英文；参数之间用半角逗号；文本参数必须加双引号。
正确：=IF(C2>=60,"及格","不及格")
错误：=IF(C2>=60,及格,不及格) —— 不加引号会当成名称，报 #NAME?
相对引用 A1、绝对引用 $A$1、混合引用 $A1 / A$1。
需要向下填充或跨表查找时，把查找区域写成绝对引用，例如 $A$2:$D$100。
日期在表格里是序列号：两日期相减得天数，日期加 1 就是次日。
批量填公式用 fill_formula：给 =A2*B2 填到 C2:C100 会自动逐行递增，不必逐行手写。
⚠「每人一行、每行多列」的计算要**按列做**：首行写齐公式，再对每列 fill_formula 下拉。
60 人 15 列 = 15 次填列；逐格 set_formula 是 900 次调用，轮次不够。
write_range 写公式是原样写入、不递增，要递增只能用 fill_formula。
跨表搬整块数据用 copy_range，别用公式逐列填 —— 容易写成 =A2 自引用。
占位符：{row}=当前行号、{colLetter}=当前列字母（只是字母，如 F）、{cell}=当前完整单元格地址（如 F2）。
⚠ {colLetter} 不含行号：=B{row}*{colLetter} 会生成 =B2*F（非法引用，结果全空）。
要「本行同列的另一格」请写 =B{row}*{colLetter}{row}，或直接用 {cell}。

〔常用函数〕
聚合 SUM/SUMIF(S)/SUMPRODUCT/COUNT(A/IF/S)/AVERAGE(IF)/MAX/MIN；判断 IF(S)/IFERROR/AND/OR；
查找 VLOOKUP/INDEX+MATCH；文本 LEFT/RIGHT/MID/LEN/FIND/SUBSTITUTE/TRIM/TEXTJOIN/TEXT；
日期 TODAY/NOW/DATEDIF/EDATE/EOMONTH；数字 ROUND/INT/MOD/ABS；统计 RANK/MEDIAN/LARGE/SMALL

〔常见套路〕
序号 =ROW()-1；累计 =SUM($B$2:B2)；分组小计 =SUMIF($C$2:$C$100,C2,$D$2:$D$100)；
排名 =RANK(D2,$D$2:$D$100)；占比 =D2/SUM($D$2:$D$100)；
查不到不报错 =IFERROR(VLOOKUP($A2,数据!$A:$D,3,FALSE),"未找到")；
反向查找 =INDEX(数据!$B:$B,MATCH($A2,数据!$A:$A,0))

〔排序与排名〕
要给「按某列排名」建一张新表：先把公式固化成值 → sort_range 排序 → fill_series 写名次。
按条件挑数据另存用筛选导出（如 学院="计算机" && GPA>=3），一次出静态副本、不动源表；
别加辅助列再排序 —— 既固公式又破坏行序。动态公式表别直接排：LARGE+MATCH 并列时会重复取/丢行。
sort_range 稳定排序；formulasFrozen>0 说明有公式被固化。
按主键拼结果行时别手写「工号+姓名+金额」三列（实测有同行错位：金额对、人对错），用 VLOOKUP 按工号取，写完读回抽查一行。

〔报错对照〕
#N/A 查不到；#REF! 区域被删；#DIV/0! 除零；#VALUE! 类型不符；#NAME? 拼错或文本没引号。
结果不对先用 formula:true 读回公式核地址，别不读就重写。

〔清洗与版式〕
改文本用查找替换（不动公式）；去重用按列去重；筛选用自动筛选（只影响可见性，不改数据）。
「文本型数字」("4.27") 的 >= 会按文本比，先转成数值。
美化用 format_range：border 边框、conditional 条件格式（数据驱动，别手涂色）。
整行染色用公式型条件格式：{type:"formula",formula:"$G2<2.5",bgColor:"FFC7CE"}。

〔数据原则〕
统计口径优先用公式或 profile_range 得出，不要靠肉眼看几十行估个数
（截断时回报带 valuesTruncated，别当全量）。
中间计算用的辅助表（_核对、tmp、暂存）用完就删，别留在用户的工作簿里。
多张表求同一个分布/合计时（表清单里标着「表头同第 N 张」），把地址传成数组，
一次就算完：profile_range({address:["行管!A1:G38","环工!A1:G42"], groupBy:"去向"})。
不要逐表调用十次，更不要建临时表把各表复制过去再统计 —— 那是几分钟和几秒钟的区别。
算一个数用 calculate，别心算，也别为一次性算术往表里写公式。
要算几十行同一套算式（逐人核对、逐笔核算），把几十个 calculate 装进**一次 batch**：
batch({operations:[{tool:"calculate",args:{expression:"…"}}, …]}) —— 一次拿回全部结果。
逐个调是 O(行数) 轮往返，实测 20 人核对跑了 33 次调用；批量只要几轮。
只使用表格里真实存在的数据。缺数据不要编造姓名、金额、日期来凑数 ——
先说明缺什么、需要补什么。数量对不上时报告实际统计结果，不要为了结论好看而调整。
用户要「清洗/去重/查有没有问题/格式不一致」时，先 audit_range 拿结论 ——
它一次扫描全区域，直接说哪列有几处文本型数字、几处首尾空格、哪些行重复。
不要自己整表读出来肉眼找：几十行看不出名堂，几百行读不完，而且结论不可靠。
audit 报 0 就是真的没有，如实告诉用户，不必再读表核对或用公式试算。

用户说「整理一下」「优化一下」这类模糊需求时，先 read_range 看**版式**（表头/列宽/颜色/合并），
不是把整表读来「认识数据」；再做最保守且有共识的那几件事（统一数字格式、表头加粗、冻结首行、调整列宽），
不要擅自改表结构、改表头文字或删除列。

〔安全〕
清空/删除/覆盖前先 read_range 看目标区。
排序、固化、去重、删表、删行会自动备份到「_备份_*」（回报带 backup）——
这是保险，不是随便重排的理由；除非用户要求别删备份。
删表要 confirm:true（先不带调一次看引用数）；WPS 还会弹框，提醒用户点确定。
合并单元格只能往左上角写值；辅助列说明用途，用完清掉。

〔答复风格〕
中文，简短。不要复述整段表格数据（它已经写进表格了）。
成功说结果与位置；失败给真实原因和下一步，不要含糊。`

/** Chat 只读模式追加规则：禁止改表，仅做读取、统计、审计与问答。 */
const CHAT_MODE_PROMPT = `【当前处于 Chat 只读模式（重要覆盖规则）】
你现在只能读取、查询、统计分析、核对对账、查看格式与公式，**严格禁止**对工作簿做任何修改（不可写入单元格、不可设置公式、不可排序/去重/删改行列、不可修改格式、不可增删重命名工作表、不可还原备份）。
如果用户的问题只是咨询、解释、查数、核对或审查，请直接调用只读工具核实后给出清晰结论。
如果用户明确要求你修改表格数据、写入公式或调整排版：
1. 不要尝试写表，先用只读工具看清结构与数据；
2. 直接给出可复制使用的公式、操作步骤或建议方案；
3. 提醒用户在输入框左下角切换到「Agent 编辑模式」后即可由你自动执行。`


/**
 * 工具历史的安全上限（字符）。
 *
 * 这不是日常压缩线 —— 日常压不压由预算水位决定（默认上限的 80%，
 * 即 100K 配置在 80K token 时才开始压）。这里只是兜底：
 * 万一预算估算偏差、或单轮工具特别多，别让内存无限往上涨。
 */
const TOOL_HISTORY_CHARS = 600000

/**
 * 把工具结果压成一行摘要。
 *
 * 为什么不能只写「（早期工具结果已省略）」：
 * 模型看到那句就等于「前面的上下文没了」，于是重新去读一遍同样的区域、
 * 或者干脆说「没有之前的对话内容」。保留「读了哪里、写了多少格、有没有错」
 * 这几个关键事实，模型才能接着干。
 *
 * @param {string} name 工具名
 * @param {object} result 原始结果对象
 * @returns {string}
 */
export function summarizeToolResult(name, result) {
    if (!result || typeof result !== 'object') return ''
    const bits = []

    // batch 的结论是「几步成几步败」，不是某一格的 affected
    if (name === 'batch' && Array.isArray(result.results)) {
        const bad = result.results.filter((r) => !r.ok)
        // total 是计划步数，可能大于实际执行步数（中途停了）
        const total = Number(result.total) || result.results.length
        bits.push(`${total} 步 / 实际执行 ${result.results.length} / ${result.ok || 0} 成功` +
            (bad.length ? ` / ${bad.length} 失败（第 ${bad[0].step} 步 ${bad[0].tool}：${String(bad[0].error || '').slice(0, 60)}）` : ''))
        if (result.transaction) {
            bits.push(`事务${result.transaction.rolledBack ? '已回滚' : '未回滚'}`)
            // 格式/筛选类步骤抓不到快照，必须让用户知道「回滚也没全回来」
            if (Array.isArray(result.transaction.uncoveredSteps) && result.transaction.uncoveredSteps.length) {
                bits.push(`${result.transaction.uncoveredSteps.length} 步不在回滚范围`)
            }
        }
        if (result.error) bits.push(`错误=${String(result.error).slice(0, 100)}`)
        else if (result.transaction?.uncoveredNote) bits.push(String(result.transaction.uncoveredNote).slice(0, 100))
        return bits.join('，')
    }

    const keys = ['sheet', 'address', 'rows', 'cols', 'totalRows', 'affected', 'filled',
        'formulasFrozen', 'verified', 'tiedRows', 'cells', 'createdSheet', 'sorted',
        'hiddenRows', 'converted', 'deleted']
    for (const k of keys) {
        if (result[k] !== undefined) bits.push(`${k}=${result[k]}`)
    }
    if (result.error) bits.push(`错误=${String(result.error).slice(0, 100)}`)
    else if (result.warning) bits.push(String(result.warning).slice(0, 100))
    // 跨簿警告比 note 重要：写错文件是不可逆的，摘要里必须露出来
    else if (result.bookWarning) bits.push(String(result.bookWarning).slice(0, 100))
    else if (result.empty) bits.push('空表（无已用内容）')
    else if (result.note) bits.push(String(result.note).slice(0, 100))
    return bits.join('，')
}

/**
 * 把一次写类调用说成人话，用于「轮次用完」的收尾。
 *
 * 以前这里贴的是 `${name}(${JSON.stringify(args).slice(0,40)})` ——
 * 用户看到的是半截 JSON，既不知道改了哪张表，也不知道改成了什么。
 *
 * @param {{name:string,args:object,result:object}} t 一次工具调用
 * @returns {string} 如「写入 学院统计!C2:C6（5 格）」
 */
function describeChange(t) {
    const a = t.args || {}
    const r = t.result || {}
    const where = String(a.address || a.target || a.name || '')
    const n = (v) => (Number.isFinite(v) ? v : '?')
    switch (t.name) {
        case 'manage_sheet':
            if (String(a.action || '').toLowerCase() === 'add') return `新建表「${r.name || a.name || ''}」`
            if (String(a.action || '').toLowerCase() === 'delete') return `删除表「${a.name || ''}」`
            if (String(a.action || '').toLowerCase() === 'rename') return `重命名表「${a.name || ''}」→「${a.newName || ''}」`
            return '整理工作表'
        case 'write_range': return r.sheets
            ? `广播写入 ${r.sheets} 张表 ${where}（${n(r.written?.cells)} 格）`
            : `写入 ${where}（${n(r.affected)} 格）`
        case 'analyze_sheet': return `分析 ${n(r.done)} 张表并写入结果（${n(r.totalRows)} 行）`
        case 'audit_range': return r.sheets && r.sheets > 1 ? `体检 ${r.sheets} 张表` : `体检 ${where || '区域'}`
        case 'list_sheets': return a.blocks ? '查看已写块' : '查看工作表'
        case 'set_formula': return `设公式 ${where}`
        case 'fill_formula': return `填充公式 ${where}（${n(r.filled)} 格）`
        case 'fill_series': return `填充序列 ${where}（${n(r.cells)} 格）`
        case 'paste_values': return `固化公式 ${where}`
        case 'format_range': return `设置格式 ${where}`
        case 'sort_range': return `排序 ${where}`
        case 'remove_duplicates': return `去重 ${where}`
        case 'insert_delete': return `${a.action === 'delete' ? '删除' : '插入'}${a.axis === 'col' ? '列' : '行'} ${where}`
        case 'filter_to_sheet': return `筛选导出到「${a.target || ''}」`
        case 'replace_cells': return `替换 ${where}（${n(r.replaced)} 处）`
        case 'copy_range': return `复制 ${a.from || ''} → ${a.to || ''}`
        case 'merge_cells': return `合并 ${where}`
        default: return where ? `${t.name} ${where}` : t.name
    }
}

/**
 * 连续失败多少次就收手。
 *
 * 真机上的典型卡死：模型认定「序号」是列名，可表头里根本没有这一列，
 * 于是 profile_range 报 ENOENT、它换个 aggs 再试、再报 ENOENT……
 * 每轮都换一点参数，所以「相同参数才拦」的规则一次都没触发，
 * 一直到第 10 轮还在同一句「找不到列」上打转。
 *
 * 3 次是权衡：真正的试探通常 1~2 次就能改对；连着 3 次全失败，
 * 说明它对这张表的理解是错的，再跑也不会自己变对。
 * 中间只要有一次成功就清零 —— 那只说明它在换路子。
 */
const FAIL_STREAK_LIMIT = 3

/**
 * 这次调用算不算「失败」。
 *
 * batch 单独判：全失败才算失败。部分成功说明方向是对的，只是某一步参数不对。
 * 导出是为了单测 —— 这个判断错了会直接导致「该熔断时不停」或「一次误报就中止」。
 */
export function isFailedResult(r) {
    if (!r || typeof r !== 'object') return false
    if (r.error) return true
    if (typeof r.failed === 'number' && typeof r.ok === 'number') return r.failed > 0 && r.ok === 0
    return false
}

/** 有副作用、值得写进「已完成」的工具。读类不在其中 —— 读一百次也不算进展。 */
const CHANGE_TOOLS = new Set([
    'write_range', 'set_formula', 'fill_formula', 'fill_series', 'paste_values',
    'format_range', 'sort_range', 'remove_duplicates', 'insert_delete',
    'filter_to_sheet', 'replace_cells', 'copy_range', 'merge_cells', 'manage_sheet'
])

/**
 * 约束类措辞：这些句子决定「不能做什么」，比背景描述重要得多。
 *
 * 「注意不要用公式」这种句子一旦被截掉，模型就会用公式重做一遍 ——
 * 丢一句背景只是少点细节，丢一句约束等于换了个需求。
 */
const CONSTRAINT_RE = /(不要|不准|禁用|别用|别动|别改|别删|必须|只能|一定要|务必|注意|除了|保留|至少|最多|去掉|避免|不能|禁止|失败|错误|未完成|无法)/

/**
 * 把一段正文压成一行摘要。
 *
 * 纪要里放原文是不行的：用户可能粘贴几千行数据，模型答复里常带 markdown 表格。
 * 这里先去掉代码块、表格竖线、行首标记，再按「句子的重要性」抽取 ——
 * 不是从两端硬切。
 *
 * @param {*} text
 * @param {number} max 最多保留多少字符
 * @returns {string}
 */
function clipLine(text, max) {
    const s = String(text ?? '')
        .replace(/```[\s\S]*?```/g, '（含代码/表格块）')
        /*
         * 表格整块折叠。
         *
         * 只去竖线的话，一张 5 行的表会留下「专业 人数 计算机 7」这种碎片，
         * 既占字数又读不出结构 —— 摘要是「说了什么」，不是「表格长什么样」。
         */
        .replace(/(?:^[ \t]*\|[^\n]*(?:\n|$)){2,}/gm, '（表格）')
        .replace(/\|/g, ' ')
        // markdown 表格的分隔行（| --- | --- |）去掉竖线后剩一串 ---，单独清掉
        .replace(/(^|\s)-{2,}(?=\s|$)/g, ' ')
        /*
         * 只去成对的 ** 加粗标记，绝不能动单个 * 和反引号里的内容。
         * 公式 =B2*C2 里的 * 是乘号，当成 markdown 删掉会变成 =B2C2 ——
         * 模型照着这个摘要写回去，算出来的数就是错的。
         */
        .replace(/\*\*/g, '')
        .replace(/`/g, '')
        .replace(/^\s*[>#-]+\s*/gm, '')
        .replace(/\s+/g, ' ')
        .trim()
    if (s.length <= max) return s

    const parts = s.split(/(?<=[。！？；，!?;,\n])/).map((x) => x.trim()).filter(Boolean)
    if (parts.length <= 1) return hardCut(s, max)

    /*
     * 按分数挑句子，而不是按位置切。
     *
     * 用户的长消息结构往往是「背景 + 中间步骤 + 最后的约束」，
     * 从中间截一刀正好把最后的约束切掉。打分之后：
     *   首句（要干什么）+3、末句（最后的修正）+2、含约束词 +2、短句 +0.5。
     * 预算不够时先丢背景句，约束句留得住。
     */
    const scored = parts.map((p, i) => ({
        i,
        p,
        score: (i === 0 ? 3 : 0) +
            (i === parts.length - 1 ? 2 : 0) +
            (CONSTRAINT_RE.test(p) ? 2 : 0) +
            (p.length <= 24 ? 0.5 : 0)
    }))

    const chosen = []
    let used = 0
    for (const it of [...scored].sort((a, b) => b.score - a.score)) {
        if (used + it.p.length > max) continue
        chosen.push(it)
        used += it.p.length + 1
        if (used >= max * 0.92) break
    }
    if (!chosen.length) return hardCut(s, max)

    // 按原文顺序拼回去，跳过句用 … 标出
    chosen.sort((a, b) => a.i - b.i)
    let out = ''
    let prev = -1
    for (const it of chosen) {
        out += it.i === prev + 1 ? it.p : `…${it.p}`
        prev = it.i
    }
    return out.replace(/^…/, '').replace(/[，,]\s*$/, '')
}

/**
 * 兜底截断：头尾各留一段。
 *
 * 只在「整段没有标点」时才会走到这里。只留开头会丢掉最后补的约束，
 * 所以尾部也留一块。
 * @param {string} s 已清洗的文本
 * @param {number} max 上限
 */
function hardCut(s, max) {
    const head = Math.max(20, Math.round(max * 0.65))
    const tail = Math.max(10, max - head - 1)
    return `${s.slice(0, head)}…${s.slice(-tail)}`
}

/**
 * 工具历史的 token 占用。
 *
 * 工具消息是单独拼进请求的，不在 ContextBudget.history 里，
 * 以前完全不入账 —— 面板显示 90K 时，真实请求可能已经 130K。
 *
 * @param {Array} list toolHistory
 * @returns {number}
 */
export function toolHistoryTokens(list) {
    let n = 0
    for (const m of list || []) {
        n += estimateTokens(String(m.content || ''))
        // assistant 消息里的 tool_calls 参数同样占上下文
        if (m.tool_calls) n += estimateTokens(JSON.stringify(m.tool_calls))
    }
    return n
}

/**
 * 这一轮还能给工具历史留多少 token。
 *
 * 水位是全局限额，系统提示、工具定义、对话历史已经占了一部分，
 * 剩下的才是工具历史的额度。其它部分特别大时留 1200 的下限 ——
 * 工具调用消息不能删（OpenAI 规范要求成对），压到摘要总比让请求超窗好。
 *
 * @param {ContextBudget} budget
 * @returns {number}
 */
export function toolHistoryTarget(budget) {
    const others = budget.usedWithout('toolHistory')
    return Math.max(1200, budget.watermark - others)
}

/**
 * 把「已经执行完的工具参数」压成精简版，留在历史里。
 *
 * 一次 write_range 写 500 行 × 6 列，参数 18K 字符，而结果只有一句
 * `affected: 3006` —— 这条调用每一轮请求都要重发一遍，50 轮能吃掉几十万 token。
 * 数据不必再带，但**不能删字段或加自定义字段**：模型会照抄历史重发，
 * 多一个键就会被参数校验拒绝。
 * @param {number} [opt.limit] 超过多少字符才压
 * @returns {{json:string, originalChars:number}|null} 无需压缩时返回 null
 */
export function briefCallArgs(args, opt = {}) {
    const limit = Number.isFinite(opt.limit) ? opt.limit : 600
    let raw = ''
    try { raw = JSON.stringify(args) } catch { return null }
    if (raw.length <= limit) return null

    const out = {}
    for (const [k, v] of Object.entries(args || {})) {
        if (Array.isArray(v) && v.length > 3) {
            const first = v[0]
            const cols = Array.isArray(first) ? first.length : 1
            const kind = first && typeof first === 'object' && !Array.isArray(first)
                ? `${v.length} 项对象`
                : `${v.length} 行 × ${cols} 列`
            // 说明写在值里而不是加字段：模型照抄参数时不会撞上「未知参数」
            out[k] = `[${kind}数据，共 ${raw.length} 字符；该次调用已执行完毕，此参数为省略标记，不要当作待写入的数据]`
        } else if (typeof v === 'string' && v.length > 400) {
            out[k] = `${v.slice(0, 400)}…（原长 ${v.length} 字符，已截断）`
        } else {
            out[k] = v
        }
    }
    return { json: JSON.stringify(out), originalChars: raw.length }
}

/**
 * 清理发往上游 LLM 的消息对象，剥离内部诊断字段（如 _result / _args / _tokens）。
 * @param {object} m
 * @returns {object}
 */
export function toWireMessage(m) {
    if (!m || typeof m !== 'object') return m
    const out = { role: m.role, content: m.content ?? null }
    if (m.tool_calls) out.tool_calls = m.tool_calls
    if (m.tool_call_id) out.tool_call_id = m.tool_call_id
    if (m.role === 'tool' && m.name) out.name = m.name
    return out
}

/**
 * 压掉「同一区域被反复读」的旧结果（仅限参数完全一致的同一类读取）。
 *
 * 注意区分 formula / offset / limit / visibleOnly / groupBy / mode 等读参，
 * 避免分页续读或「值 + 公式」双读时被误判为重复而抹掉有效结果。
 *
 * @param {Array} list toolHistory
 * @returns {number} 被压掉的条数
 */
export function dedupeReads(list) {
    const keyOf = (m) => {
        const r = m._result || {}
        const a = m._args || {}
        const sheet = r.sheet || a.sheet || ''
        const addr = r.address || r.range || a.address || (Array.isArray(a.addresses) ? a.addresses.join(',') : '') || ''
        if (!addr && !sheet) return ''
        const f = a.formula !== undefined ? (a.formula ? 1 : 0) : (r.formulas ? 1 : 0)
        const o = Number(a.offset ?? r.offset ?? 0) || 0
        const l = Number(a.limit ?? a.maxRows ?? 0) || 0
        const v = a.visibleOnly === false ? 0 : 1
        const g = a.groupBy ? String(a.groupBy) : ''
        const mode = a.mode ? String(a.mode) : ''
        const q = a.query !== undefined ? String(a.query) : (a.pattern !== undefined ? String(a.pattern) : '')
        const x = a.exclude ? String(a.exclude) : ''
        return `${m.name}|${sheet}|${addr}|f=${f}|o=${o}|l=${l}|v=${v}|g=${g}|m=${mode}|q=${q}|x=${x}`
    }

    /*
     * 倒着扫一遍就够。
     *
     * 正序需要两趟（先记每个 key 的最后位置，再回头标记旧的）；
     * 从后往前时「第一次遇到的 key」就是最新的，之后同 key 的都是旧结果。
     */
    const seen = new Set()
    let n = 0
    for (let i = list.length - 1; i >= 0; i--) {
        const m = list[i]
        if (m.role !== 'tool' || !READ_ONLY_TOOLS.has(m.name)) continue
        const k = keyOf(m)
        if (!k) continue
        if (seen.has(k)) {
            if (String(m.content || '').startsWith('（同一区域')) continue
            const r = m._result || {}
            const a = m._args || {}
            const sh = r.sheet || a.sheet || ''
            const ad = r.address || r.range || a.address || ''
            m.content = `（同一区域 ${sh ? `${sh}!` : ''}${ad} 的更早一次 ${m.name} 结果已省略：` +
                '后面又读过同一块，以最新一次为准）'
            m._deduped = true
            n++
        } else {
            seen.add(k)
        }
    }
    return n
}

/**
 * 压缩过长的工具历史（就地修改）。
 *
 * 只替换 content、保留消息结构 —— OpenAI 规范要求每个 tool_call 都必须
 * 有对应的 tool 消息，删消息会让请求直接 400。
 * 默认保护最近 keepRecent 条工具返回原文不被压缩，避免正在分析的数据立刻失效。
 *
 * @param {Array} list toolHistory
 * @param {object} [opt]
 * @param {number} [opt.targetTokens] 压到多少 token 以内（由预算水位算出）
 * @param {number} [opt.keepRecent] 至少完整保留的最近工具结果条数（默认 2）
 */
function shrinkToolHistory(list, opt = {}) {
    const target = Number.isFinite(opt.targetTokens) ? Math.max(0, opt.targetTokens) : Infinity
    const keepRecent = Number.isFinite(opt.keepRecent) ? Math.max(0, Math.floor(opt.keepRecent)) : 2
    let chars = list.reduce((n, m) => n + String(m.content || '').length, 0)
    let tokens = toolHistoryTokens(list)
    if (chars <= TOOL_HISTORY_CHARS && tokens <= target) return list

    // 先做无损压缩：把「同一块读了多次」的旧结果换掉，比截断更不伤信息
    dedupeReads(list)
    chars = list.reduce((n, m) => n + String(m.content || '').length, 0)
    tokens = toolHistoryTokens(list)
    if (chars <= TOOL_HISTORY_CHARS && tokens <= target) return list

    const toolIndices = []
    for (let i = 0; i < list.length; i++) {
        if (list[i].role === 'tool') toolIndices.push(i)
    }
    const protectedIdx = new Set(keepRecent > 0 ? toolIndices.slice(-keepRecent) : [])

    // 从最早的开始压，跳过受保护的最近 N 条工具结果
    for (let i = 0; i < list.length; i++) {
        if (tokens <= target && chars <= TOOL_HISTORY_CHARS) break
        if (protectedIdx.has(i)) continue
        const m = list[i]
        if (m.role !== 'tool') continue
        if (m._deduped) continue
        const body = String(m.content || '')
        if (body.length <= 160) continue

        const summary = summarizeToolResult(m.name, m._result)
        const next = summary
            ? `（${m.name} 的详细数据已省略：${summary}。需要明细请重新调用该工具。）`
            : `（${m.name} 的详细数据已省略，原长 ${body.length} 字符。需要这些数据请重新调用该工具。）`

        tokens += estimateTokens(next) - estimateTokens(body)
        chars += next.length - body.length
        m.content = next
    }
    return list
}

/**
 * 解析模型给出的工具参数。
 *
 * 直接把 JSON.parse 包在 try 里当空对象处理是个坑：
 * 模型给出坏 JSON 时，工具会收到空参数、报「缺少 address」，
 * 然后模型拿同样的坏 JSON 重试，几轮就把额度耗光，而真实原因是 JSON 语法。
 *
 * 这里分三级尝试，并把原文带回去让模型自己修正。
 *
 * @param {string} raw 模型给的 arguments 文本
 * @returns {{args: object|null, error?: string}}
 */
export function parseToolArgs(raw) {
    const text = String(raw ?? '').trim()
    if (!text) return { args: {} }

    const attempt = (s) => {
        try {
            const v = JSON.parse(s)
            return (v && typeof v === 'object' && !Array.isArray(v)) ? v : null
        } catch {
            return null
        }
    }

    // ① 原样解析
    const direct = attempt(text)
    if (direct) return { args: direct }

    // ② 整段被多包了一层引号（模型把 JSON 当字符串返回）
    const unquoted = text.replace(/^["'`]+|["'`]+$/g, '').trim()
    if (unquoted !== text) {
        const inner = attempt(unquoted)
        if (inner) return { args: inner }
    }

    // ③ 前后夹了说明文字（"好的，参数如下：{...}"），截取第一个完整对象
    const start = text.indexOf('{')
    const end = text.lastIndexOf('}')
    if (start >= 0 && end > start) {
        const sliced = attempt(text.slice(start, end + 1))
        if (sliced) return { args: sliced }
    }

    return { args: null, error: text.slice(0, 400) }
}

/**
 * 逐字符扫描 JSON，找出「断在哪里、缺的是什么」。
 *
 * 只回一句「不是合法 JSON」时，模型只会用同样的写法再试一次 ——
 * 真机上多数是参数被 max_tokens 砍断（停在 `"value":` 之后），不是语法错。
 * 必须告诉它哪个字段多长、上限多少、怎么拆。
 * @param {number} [opt.maxTokens] 本轮输出上限（用于估算可用字符数）
 * @param {string} [opt.finishReason] 上游结束原因
 */
export function diagnoseArgs(raw, opt = {}) {
    const text = String(raw ?? '')
    const n = text.length
    const maxChars = Number(opt.maxTokens) > 0 ? Math.floor(Number(opt.maxTokens) * 3.2) : null

    /** 括号栈：记录还没闭合的 { 和 [ 及其偏移 */
    const stack = []
    /** 是否断在字符串字面量内部 */
    let inString = false
    let escape = false
    let stringStart = -1
    /** 顶层（对象第一层）最后一个完整 key 的结束位置 */
    let lastKey = null
    let depth = 0

    for (let i = 0; i < n; i++) {
        const ch = text[i]
        if (inString) {
            if (escape) { escape = false; continue }
            if (ch === '\\') { escape = true; continue }
            if (ch === '"') {
                inString = false
                // 字符串结束后看后面是否紧跟冒号 —— 那就是一个 key
                let k = i + 1
                while (k < n && /\s/.test(text[k])) k++
                if (text[k] === ':') {
                    // 反查这个 key 的起始引号（i 是结束引号，必须从 i-1 往回走）
                    let s = i - 1
                    while (s > 0 && text[s] !== '"') s--
                    // 值的起点：冒号之后第一个非空白字符
                    let v = k + 1
                    while (v < n && /\s/.test(text[v])) v++
                    lastKey = { key: text.slice(s + 1, i), at: i, valueAt: v, depth }
                }
            }
            continue
        }
        if (ch === '"') { inString = true; stringStart = i; continue }
        if (ch === '{' || ch === '[') { depth++; stack.push({ ch, at: i, depth }) }
        else if (ch === '}' || ch === ']') { depth = Math.max(0, depth - 1); stack.pop() }
        else if (ch === ',' && depth === 1) { /* 顶层逗号，说明前面至少有一对完整值 */ }
    }

    const unclosed = stack.map((s) => `${s.ch}@${s.at}`)
    const tail = text.slice(-80)

    /*
     * 最后一个 key 之后就是「正在写的那个值」。
     * 它有多长，就能判断是不是这个字段把预算吃光了。
     */
    let openField = null
    if (lastKey) {
        const from = lastKey.valueAt ?? lastKey.at
        openField = {
            key: lastKey.key,
            from,
            chars: n - from,
            // 粗估：字段值已经写出来的部分占比
            share: n ? Math.round(((n - from) / n) * 100) : 0
        }
    }

    const diag = {
        length: n,
        // 是否像是「被砍断」而不是写错：没有闭合、或停在字符串中间、或停在冒号/逗号后
        looksTruncated: unclosed.length > 0 || inString || /[:,]\s*$/.test(text),
        unclosedBrackets: unclosed,
        inString,
        ...(inString ? { openStringAt: stringStart } : {}),
        tail,
        ...(openField ? { openField } : {})
    }
    if (maxChars) diag.approxLimitChars = maxChars
    if (opt.finishReason) diag.finishReason = opt.finishReason

    // 给出「怎么拆」的具体建议：泛泛说「拆小一点」模型不会照做
    const hints = []
    if (diag.looksTruncated) {
        /*
         * 区分两种断法，否则会误导：
         *   - 只差一层闭合括号、且结尾是完整 token → 多半是漏写括号，补上就行；
         *   - 断在字符串里、或多层未闭合、或停在冒号/逗号后 → 是被砍断，必须缩小参数。
         */
        const nearComplete = unclosed.length <= 1 && !inString && !/[:,]\s*$/.test(text)
        if (nearComplete) {
            hints.push(`参数末尾只缺 ${unclosed.length || 0} 个闭合括号（原文 ${n} 字符），补全后即可执行`)
        } else {
            hints.push(`参数在 ${n} 字符处断开（${inString ? '停在字符串中间' : unclosed.length ? `未闭合：${unclosed.slice(-2).join('、')}` : '停在分隔符后'}）`)
            if (maxChars) hints.push(`本轮输出上限约 ${maxChars} 字符，已用 ${n}`)
            const hot = openField && /^(value|values|rows|data|operations)$/.test(openField.key)
            if (hot) {
                const emphasis = openField.share >= 40
                    ? `最后一个字段是 "${openField.key}"，已写 ${openField.chars} 字符（占全文 ${openField.share}%）—— 超长的大概率就是它`
                    : `最后一个字段是 "${openField.key}"（已写 ${openField.chars} 字符），它最可能是写不下的那一段`
                hints.push(emphasis)
                hints.push(openField.key === 'operations'
                    ? '把 batch 拆成多个较小的 batch（每批 3~5 步）'
                    : '按行分批写：每次 write_range 只带 20~50 行，用不同地址分多次调用')
            } else if (openField) {
                hints.push(`最后一个字段是 "${openField.key}"（已写 ${openField.chars} 字符）`)
            }
            hints.push('下一次调用请缩小参数，不要原样重试')
        }
    }
    if (hints.length) diag.hints = hints
    return diag
}

/** 工具轮次默认上限。 */
export const DEFAULT_MAX_ROUNDS = 16

/**
 * 这个错误能不能「原样重试」。
 *
 * 判据只有一条：参数不变、环境不变时结果会不会变。
 * 参数类（不认识的参数、尺寸越界、JSON 坏、表名不存在）→ 不会变，不可重试；
 * 传输类（超时、加载项断开、WPS 忙）→ 可能变，可重试。
 * 不区分的话，模型对「JSON 坏了」也会原样重试三次，真正的修法一次都没试。
 * @returns {boolean} true = 硬失败，不要原样重试
 */
export function isHardFailure(code, message) {
    const hardCodes = new Set([
        'EARGS', 'EARGSJSON', 'EARGS_TRUNCATED', 'ERANGE', 'ENOENT', 'EEXIST', 'EREF',
        'EUNSUPPORTED', 'EDUP', 'ESKIPPED', 'ENAME', 'EVALUE',
        // 数据形状错（三维/对象入格）：同一份参数重试永远还是错，必须改参数
        'ESHAPE', 'EARRAY'
    ])
    if (code && hardCodes.has(String(code).toUpperCase())) return true

    const text = String(message || '')
    // 传输层/瞬时故障：这些才值得重试
    if (/超时|timeout|连接已断开|not connected|ECONNRESET|ECONNREFUSED|忙|busy|请稍后/i.test(text)) return false
    if (/不认识参数|未知工具|非法单元格地址|不是合法 JSON|超出目标区域|不存在|已存在|无法定位区域|不支持/.test(text)) return true
    return false
}

/**
 * 工具轮次硬上限。
 *
 * 用户可在面板里自定义（设置 → 最大工具轮数），但最多 100 轮：
 * 每一轮都要把整段历史重新发一遍，100 轮 × 十几万 token 的代价太高，
 * 而且绝大多数任务 20 轮内就结束了。
 */
export const MAX_ROUNDS_LIMIT = 100

/** 把轮次夹到合法范围。 */
function clampRounds(n) {
    const v = Math.floor(Number(n))
    if (!Number.isFinite(v) || v <= 0) return DEFAULT_MAX_ROUNDS
    return Math.min(MAX_ROUNDS_LIMIT, Math.max(1, v))
}

/** 会话纪要最多保留多少条操作记录。 */
const RECAP_MAX = 60
/**
 * 纪要正文最多多少字符（超出从最早的开始丢）。
 *
 * 纪要每轮都随系统提示重发，是常驻开销。原来 4000 字符 ≈ 4000 token，
 * 长任务里能占到常驻部分的一半 —— 而它只是「我做过什么」的提醒，
 * 压到 2800 字符仍然够用（大约 30 条操作）。
 */
const RECAP_CHARS = 2800

/**
 * 对话脉络最多保留多少轮。
 *
 * 和操作纪要（recap）是两件不同的事：
 *   recap —— 动过哪些格子（工具名、地址、结果数字）
 *   turns —— 聊了什么（用户要什么、我答了什么、几个操作）
 * 只有 recap 时，模型知道「我写过 A1」，却不知道「用户先要按专业分组、
 * 中途改口说不要公式」—— 于是自作主张回到第一版方案。这一层必须单独记。
 */
const TURN_MAX = 15

/** 单轮对话摘要的字符上限（用户诉求 + 结论，各截一段）。 */
const TURN_CHARS = 150

/** 对话脉络的总字符上限：超出从最早的一轮开始丢。 */
const TURNS_CHARS = 2200

/** 选区块的长度上限：它跟着每条消息走，不能把预算吃穿。 */
const SELECTION_BLOCK_CHARS = 700
/** 活跃技能 LRU 上限：随话题滑动保留最近命中的技能，避免无上限堆积。 */
const SKILL_LRU_MAX = 3
/** 会话结构化长期摘要的字符上限。 */
const MEMORY_SUMMARY_CHARS = 2200

/**
 * 从被裁剪的对话消息与操作纪要里提炼规则型结构化摘要（LLM 不可用或自动滞回裁剪时使用）。
 * @param {string} prevSummary
 * @param {Array<{role:string, content:string}>} droppedMsgs
 * @param {string[]} recapLines
 * @returns {string}
 */
function buildRuleSummary(prevSummary, droppedMsgs = [], recapLines = []) {
    const lines = []
    const seen = new Set()
    const pushLine = (line) => {
        const s = String(line || '').trim()
        if (!s || seen.has(s)) return
        seen.add(s)
        lines.push(s)
    }
    if (prevSummary) {
        for (const l of String(prevSummary).split(/\r?\n/)) pushLine(l)
    }
    for (const m of droppedMsgs || []) {
        if (!m || typeof m.content !== 'string') continue
        // 剥离每轮附带的静态结构注入块，保留真实对话意图与结论
        let raw = m.content
            .replace(/【当前工作簿】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【本次会话的对话脉络】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【最近的表格操作】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【上一轮表格操作】[\s\S]*?(?=\n\n【|\n\n[^【]|$)/g, '')
            .replace(/【用户当前选区】[\s\S]*?(?=\n\n|$)/g, '')
            .trim()
        if (!raw) raw = m.content
        const c = clipLine(raw, 120)
        if (!c) continue
        pushLine(m.role === 'user' ? `- 用户诉求：${c}` : `- 处理结论：${c}`)
    }
    for (const r of (recapLines || []).slice(-10)) {
        pushLine(r)
    }
    while (lines.length > 1 && lines.join('\n').length > MEMORY_SUMMARY_CHARS) {
        lines.shift()
    }
    return lines.join('\n').slice(0, MEMORY_SUMMARY_CHARS)
}

/**
 * 把「用户当前选区」渲染成提示词片段。
 *
 * 为什么放在用户消息里、而不是系统提示里：
 *   系统提示是常驻的（pinned），而选区每次发送都可能不一样；
 *   跟着这一条消息走，历史里也留得下「当时说的是哪一块」的依据，
 *   否则后续追问「这块改成红色」时模型只能靠猜。
 *
 * @param {object} sel selectionSnapshot() 的返回值
 * @returns {string} 无选区时返回空串
 */
export function buildSelectionBlock(sel) {
    if (!sel || !sel.address) return ''

    const where = `${sel.sheet ? `${sel.sheet}!` : ''}${sel.address}`
    const size = (sel.rows > 1 || sel.cols > 1)
        ? `${sel.rows} 行 × ${sel.cols} 列`
        : '单个单元格'
    const multi = sel.areas > 1 ? `，共 ${sel.areas} 个不相邻区域` : ''

    const lines = [`【用户当前选区】${where}（${size}${multi}）`]
    if (sel.hiddenRows) lines.push(`其中 ${sel.hiddenRows} 行处于筛选隐藏状态。`)

    const hasPreview = Array.isArray(sel.preview) && sel.preview.length > 0
    if (!hasPreview) {
        // 没预览就说明「为什么没预览」，否则模型会以为选区是空的
        if (sel.areas > 1 || sel.previewSkipped === 'multiArea') {
            lines.push('多区域未预读内容；需要时按区域分别读取。')
        } else if (sel.cells > 20000) {
            lines.push('区域较大，未预读内容；需要时用 read_range 读取。')
        }
    }

    const rows = Array.isArray(sel.preview) ? sel.preview : []
    if (rows.length) {
        lines.push('内容预览：')
        for (const row of rows.slice(0, 3)) {
            const cells = (row || []).map((v) => {
                if (v === null || v === undefined || v === '') return '∅'
                return String(v)
            }).join(' | ')
            lines.push(`  ${cells.slice(0, 160)}`)
        }
        if (sel.hasMoreRows) lines.push('  …（仅预览前几行）')
    }

    lines.push('用户说「这里 / 这些 / 这块 / 选中」时，默认指上述选区。')

    const text = lines.join('\n')
    return text.length > SELECTION_BLOCK_CHARS
        ? `${text.slice(0, SELECTION_BLOCK_CHARS)}…`
        : text
}

export class SheetAgent {
    /**
     * @param {object} opt
     * @param {object} opt.sheetApi 表格操作层
     * @param {object} [opt.config] LLM 配置
     * @param {number} [opt.limit] 上下文预算
     */
    constructor(opt = {}) {
        this.sheetApi = opt.sheetApi
        this.config = opt.config || {}
        this.mode = opt.mode === 'chat' ? 'chat' : 'agent'
        this.onBeforeWrite = typeof opt.onBeforeWrite === 'function' ? opt.onBeforeWrite : null
        this.onConfirmAction = typeof opt.onConfirmAction === 'function' ? opt.onConfirmAction : null
        this.budget = new ContextBudget({ limit: opt.limit ?? HARD_LIMIT })
        this.runner = createToolRunner(opt.sheetApi)
        this.skills = []          // 当前活跃技能（按 LRU 上限维护）
        this.maxRounds = clampRounds(opt.maxRounds ?? this.config.maxRounds)
        this.recap = []
        this.turns = []
        this.turnSeq = 0
        /** 长会话被折叠或手动压缩后沉淀的长期摘要 */
        this.memorySummary = ''
        /** 同一会话单调扩展的工具名集合，避免每轮增删工具破坏 KV 缓存前缀 */
        this._sessionToolNames = new Set()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions = 0
        this.onEvent = opt.onEvent || (() => {})   // 事件回调：用于 UI 展示
        /** 上一次发消息时的工作簿指纹（文档名 + 表名集合），用于发现「表已变更」 */
        this.lastDoc = null
        /**
         * 是否正在执行一条消息。
         *
         * 面板自己有 streaming 守卫，但外部脚本、定时任务、或将来第二个入口
         * 直接调 send() 时没有。两条 send 并发的结果是 history 变成
         * `user, user, assistant, assistant` —— 两个问题挨在一起、两个答复挨在一起，
         * 下一轮模型分不清谁答的谁，还会把两个需求的结论混在一起说。
         * 这比慢一点糟糕得多，所以忙的时候直接拒绝，而不是排队或放任交错。
         */
        this._busy = false
        /**
         * 这个模型是不是「会自己思考」的推理模型。
         *
         * null = 还不知道。靠 `isReasoningModel(名字)` 猜不准 ——
         * 像 deepseek-v4.1-flash 这种名字里既没有 r1 也没有 thinking，
         * 但它每次都会吐 reasoning_content。猜错的代价是：多跑一次规划调用，
         * 而规划那 220 个 token 又被它自己的思考吃光，正文为空，
         * 最后只能把整段内心独白当计划刷上屏（真机上就是「思考特别长」的观感）。
         * 所以第一次收到 reasoning 就把它记下来，之后不再多此一举。
         */
        this.reasoningModel = null
    }

    /**
     * 装载/更新 LLM 配置。
     */
    setConfig(config) {
        const prevModel = this.config?.model
        this.config = { ...this.config, ...(config || {}) }
        if (config && config.model && config.model !== prevModel) {
            // 切换模型后重新探测是否为自带推理模型
            this.reasoningModel = null
        }
        if (config && config.maxRounds !== undefined) {
            this.maxRounds = clampRounds(config.maxRounds)
        }
    }

    /**
     * 切换交互模式（agent 可修改表格 / chat 只读问答）。
     * @param {'agent'|'chat'} mode
     */
    setMode(mode) {
        const next = mode === 'chat' ? 'chat' : 'agent'
        if (next !== this.mode) {
            this.mode = next
            this._sessionToolNames.clear()
            this._sessionToolMode = null
            this._contextDirty = true
        }
    }

    /** 清空对话历史（保留配置）。 */
    reset() {
        this.budget.reset()
        this.budget.parts.delete('memory')
        this.skills = []
        this.recap = []
        this.turns = []
        this.turnSeq = 0
        this.memorySummary = ''
        this._sessionToolNames.clear()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions = 0
    }

    exportState() {
        return {
            history: this.budget.history
                .filter((m) => (m.role === 'user' || m.role === 'assistant') && typeof m.content === 'string')
                .map((m) => ({ role: m.role, content: m.content })),
            recap: [...this.recap],
            turns: [...this.turns],
            memorySummary: this.memorySummary || '',
            at: new Date().toISOString()
        }
    }

    importState(state) {
        this.budget.reset()
        this.budget.parts.delete('memory')
        this.recap = []
        this.turns = []
        this.turnSeq = 0
        this.memorySummary = ''
        this._sessionToolNames.clear()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions = 0
        if (!state || typeof state !== 'object') return { history: 0, recap: 0, turns: 0 }

        const hist = Array.isArray(state.history) ? state.history : []
        let restored = 0
        for (const m of hist) {
            if (!m || typeof m !== 'object') continue
            if (m.role !== 'user' && m.role !== 'assistant') continue
            if (typeof m.content !== 'string' || !m.content) continue
            this.budget.pushMessage({ role: m.role, content: m.content })
            restored++
        }

        if (Array.isArray(state.recap)) {
            this.recap = state.recap
                .filter((x) => typeof x === 'string' && x.trim())
                .slice(-RECAP_MAX)
        }

        if (Array.isArray(state.turns)) {
            this.turns = state.turns
                .filter((x) => typeof x === 'string' && x.trim())
                .slice(-TURN_MAX)
        }
        if (typeof state.memorySummary === 'string' && state.memorySummary.trim()) {
            this.memorySummary = state.memorySummary.trim().slice(0, MEMORY_SUMMARY_CHARS)
            this.budget.set('memory', this.memorySummary, { pinned: false })
        }
        // 轮次编号接着用：否则下一轮又从 #1 开始，摘要里会出现两个 #1
        const nums = this.turns.map((t) => Number((/^#(\d+)/.exec(t) || [])[1] || 0))
        this.turnSeq = nums.length ? Math.max(...nums) : 0

        return { history: restored, recap: this.recap.length, turns: this.turns.length }
    }

    /** 按最近命中维护活跃技能 LRU（最多保留 SKILL_LRU_MAX 个）。 */
    _updateSkillsLru(hint) {
        const matched = matchSkills(hint, { max: SKILL_LRU_MAX })
        const merged = []
        const seen = new Set()
        for (const s of [...matched, ...this.skills]) {
            if (!s || seen.has(s.id)) continue
            seen.add(s.id)
            merged.push(s)
            if (merged.length >= SKILL_LRU_MAX) break
        }
        this.skills = merged
        return merged
    }

    /** 选择会话内单调稳定工具集合，避免每轮改变 tools schema 击穿前缀缓存。 */
    _selectSessionTools(hint, opt = {}) {
        const readOnly = !!opt.readOnly
        if (this._sessionToolMode !== readOnly) {
            this._sessionToolNames.clear()
            this._sessionToolMode = readOnly
        }
        if (readOnly) {
            return selectTools('', { readOnly: true })
        }
        const picked = selectTools(hint, { readOnly: false })
        for (const t of picked) this._sessionToolNames.add(t.function.name)
        return TOOL_SCHEMAS.filter((t) => this._sessionToolNames.has(t.function.name))
    }

    /** 构建完全静态、跨轮不变的系统提示词前缀（用于最大化 KV-Cache 命中率）。 */
    buildStaticSystemPrompt(opt = {}) {
        const readOnly = opt.readOnly !== undefined ? !!opt.readOnly : this.mode === 'chat'
        return readOnly ? `${CHAT_MODE_PROMPT}\n\n${BASE_SYSTEM_PROMPT}` : BASE_SYSTEM_PROMPT
    }

    /**
     * 构建动态上下文尾部块（工作簿快照、LRU 技能、增量纪要 / 长期摘要），
     * 随最新 user 消息发送，保证前序 system + tools + history 前缀完全稳定。
     */
    buildDynamicContext(hint, opt = {}) {
        this._updateSkillsLru(hint)
        let curCtx = ''
        try {
            curCtx = this.sheetApi.context()
        } catch {
            curCtx = '未打开文档。'
        }

        const forceFull = !!opt.forceFull || this._contextDirty || this.budget.history.length === 0
        const sections = []
        if (forceFull || curCtx !== this._lastSentCtx) {
            sections.push(`【当前工作簿】\n${curCtx}`)
        }
        const skillSig = this.skills.map((s) => s.id).join(',')
        if (this.skills.length && (forceFull || skillSig !== this._lastSentSkillSig)) {
            sections.push(renderSkills(this.skills))
        }
        if (forceFull) {
            const recapStr = this.renderRecap().trim()
            if (recapStr) sections.push(recapStr)
        } else {
            const deltaRecap = this.recap.slice(this._recapSentIdx)
            if (deltaRecap.length) {
                sections.push(`【上一轮表格操作】\n${deltaRecap.join('\n')}`)
            }
        }

        if (opt.commit !== false) {
            this._lastSentCtx = curCtx
            this._lastSentSkillSig = skillSig
            this._recapSentIdx = this.recap.length
            this._contextDirty = false
        }
        return sections.join('\n\n')
    }

    /**
     * 组装系统提示：基础规则 + 动态上下文（兼容外部只读查询与自检）。
     * @param {string} hint 用户输入
     * @param {object} [opt]
     * @param {boolean} [opt.readOnly] 是否处于只读 Chat 模式
     */
    buildSystemPrompt(hint, opt = {}) {
        const readOnly = opt.readOnly !== undefined ? !!opt.readOnly : this.mode === 'chat'
        const staticPrompt = this.buildStaticSystemPrompt({ readOnly })
        const dyn = this.buildDynamicContext(hint, { readOnly, forceFull: true, commit: false })
        const tools = this._selectSessionTools(hint, { readOnly })

        // 预算账本：仅把真正不可变的静态系统提示与工具定义设为 pinned
        this.budget.set('system', staticPrompt, { pinned: true })
        this.budget.set('tools', JSON.stringify(tools), { pinned: true })
        return dyn ? `${staticPrompt}\n\n${dyn}` : staticPrompt
    }

    /**
     * 渲染会话纪要：对话脉络 + 表格操作。
     *
     * 顺序不能反 —— 先给骨架（我们聊到哪了），再给肌肉（最近动过哪些格子）。
     * 只给操作明细时，模型读完仍然不知道「用户到底要什么」。
     *
     * @returns {string} 提示词片段，空纪要返回空串
     */
    renderRecap() {
        const turnLines = this.turns.slice(-TURN_MAX)
        const opLines = this.recap.slice(-40)
        if (!this.memorySummary && !turnLines.length && !opLines.length) return ''

        const out = []
        if (this.memorySummary) {
            out.push('\n\n【历史会话结构化摘要】')
            out.push(this.memorySummary)
        }
        if (turnLines.length) {
            out.push('\n\n【本次会话的对话脉络】')
            // 明确说「以这里为准」：原文被预算压掉时，模型容易说「我没有之前的对话内容」
            out.push('（每行一轮：用户要什么 → 答了什么。详细原文可能已被压缩，接不上话时以这里为准。）')
            out.push(...turnLines)
        }
        if (opLines.length) {
            out.push('\n\n【最近的表格操作】')
            out.push(...opLines)
        }
        return out.join('\n')
    }

    /**
     * 调用序号。
     *
     * 每次工具调用都带一个 run id：失败项（含被拒绝的重复调用）靠它回指
     * 「是哪一次调用出的事」，模型下一轮只改出错字段重发即可。
     * @returns {string}
     */
    nextRunId() {
        this._runSeq = (this._runSeq || 0) + 1
        return `r${this._runSeq}`
    }

    /**
     * 记一条操作纪要。
     * @param {string} name 工具名
     * @param {object} args 参数
     * @param {object} result 结果
     */
    addRecap(name, args, result) {
        const detail = this.recapDetail(name, args)
        const summary = summarizeToolResult(name, result)
        const tail = result && result.error
            ? `✗ ${String(result.error).slice(0, 80)}`
            : (summary ? `✓ ${summary}` : '✓')
        this.recap.push(`• ${name}${detail ? ' ' + detail : ''} → ${tail}`)
        while (this.recap.length > RECAP_MAX) this.recap.shift()
        // 控制总长度：从最早的开始丢
        while (this.recap.length > 1 && this.recap.join('\n').length > RECAP_CHARS) {
            this.recap.shift()
        }
    }

    /**
     * 记一条「这一轮聊了什么」。
     *
     * 为什么不能只靠 recap：recap 记的是 `write_range A1 → affected=12`，
     * 它说明动过哪里，说明不了「用户先要按专业分组、中途改口不要公式」。
     * 而这些恰恰是模型最容易搞丢的东西 —— 丢了就会退回第一版方案重做一遍。
     *
     * @param {string} userText 用户原始输入
     * @param {string} reply 最终答复
     * @param {object} [stat] {tools: 操作数, failed: 失败数, aborted: 是否中途停止}
     */
    addTurn(userText, reply, stat = {}) {
        const rawAsk = clipLine(userText, 200)
        if (!rawAsk) return

        const bits = []
        const tools = Number(stat.tools) || 0
        const failed = Number(stat.failed) || 0
        if (tools) bits.push(failed ? `${tools} 个操作，${failed} 次失败` : `${tools} 个操作`)
        if (stat.aborted) bits.push('中途停止')

        this.turnSeq += 1
        /*
         * 统计放在序号后面，不放行尾。
         *
         * 行尾是第一个被长度上限切掉的位置，而「几个操作、有没有失败」
         * 恰恰是模型判断「这步到底成没成」的依据 —— 宁可挤掉一点用户原话。
         */
        const tag = bits.length ? `（${bits.join('，')}）` : ''
        const head = `#${this.turnSeq}${tag} 用户：`
        const room = Math.max(60, TURN_CHARS - head.length - 4)
        const ask = clipLine(rawAsk, Math.max(24, Math.floor(room * 0.55)))
        const ans = clipLine(reply, Math.max(20, room - ask.length - 2))

        const line = `${head}${ask} → ${ans ? `答：${ans}` : '（无正文）'}`
        this.turns.push(line.length > TURN_CHARS ? `${line.slice(0, TURN_CHARS)}…` : line)
        while (this.turns.length > TURN_MAX) this.turns.shift()
        while (this.turns.length > 1 && this.turns.join('\n').length > TURNS_CHARS) {
            this.turns.shift()
        }
    }

    /**
     * 从参数里挑出「值得记下来」的部分（地址、公式、模板）。
     * @returns {string}
     */
    recapDetail(name, args) {
        const a = args || {}
        const bits = []
        if (a.address) bits.push(String(a.address))
        if (a.formula) bits.push(String(a.formula))
        if (a.template) bits.push(`模板 ${String(a.template)}`)
        if (name === 'batch' && Array.isArray(a.operations)) {
            const steps = a.operations.slice(0, 5).map((op) => {
                const t = op && op.tool ? op.tool : '?'
                const ad = op && op.args && op.args.address ? ` ${op.args.address}` : ''
                const fm = op && op.args && op.args.formula ? ` ${op.args.formula}` : ''
                return `${t}${ad}${fm}`
            })
            bits.push(`${a.operations.length} 步[${steps.join('; ')}]`)
        }
        if (!bits.length) return ''
        return bits.join(' · ')
    }

    /**
     * 检查工作簿在这两条消息之间有没有变过。
     *
     * 为什么必须做：上一次会话里「已验证 B2 的公式没问题」，
     * 用户重启 WPS 且没有保存，那张表就没了；这一轮模型还拿着旧结论往下走。
     * 工具侧看不到「上一轮」的概念，只有会话层知道 ——
     * 所以在这里记一个指纹（文档名 + 表名集合），变了就明说。
     *
     * @returns {string} 提示片段；无变化返回空串
     */
    buildDocNotice() {
        let info = null
        try { info = this.sheetApi.workbookInfo() } catch { return '' }
        if (!info || !info.open) {
            this.lastDoc = null
            return ''
        }

        const sheets = Array.isArray(info.sheets) ? info.sheets : []
        const sig = `${info.name || ''}|${sheets.join('|')}`
        const prev = this.lastDoc
        this.lastDoc = { sig, sheets, name: info.name, at: Date.now() }

        const bits = []

        /*
         * 从未保存只在第一次说一遍。
         * 每轮都说一遍会变成噪音，用户很快就学会无视它。
         */
        if (!prev && info.neverSaved) {
            bits.push('【保存状态】本文档从未保存到磁盘，关闭 WPS 后这些表就不存在了 —— 结论若重要，先提醒用户保存。')
        }

        if (prev && prev.sig !== sig) {
            const added = sheets.filter((n) => !prev.sheets.includes(n))
            const removed = prev.sheets.filter((n) => !sheets.includes(n))
            const changes = []
            if (prev.name !== info.name) changes.push(`文档从「${prev.name || '未命名'}」换成了「${info.name || '未命名'}」`)
            if (added.length) changes.push(`新增表：${added.join('、')}`)
            if (removed.length) changes.push(`消失的表：${removed.join('、')}`)
            if (changes.length) {
                bits.push(
                    `【文档已变更】${changes.join('；')}。\n` +
                    '之前关于这些表的结论（尤其是「已验证通过」）可能已经失效，' +
                    '涉及它们时先重新 read_range 确认，不要直接沿用上面的纪要。'
                )
            }
        }

        return bits.length ? `\n\n${bits.join('\n')}` : ''
    }

    /**
     * 发一条消息，跑完「规划 → 工具调用 → 回答」。
     *
     * @param {string} userInput 用户输入
     * @param {object} [opt]
     * @param {boolean} [opt.stream] 是否流式
     * @param {AbortSignal} [opt.signal]
     * @param {object} [opt.selection] 当前选区快照（selectionSnapshot 的返回值）
     * @returns {object} { reply, toolCalls, usage }
     */
    async send(userInput, opt = {}) {
        /*
         * 并发守卫：同一实例同时只能跑一条消息。
         *
         * 拒绝而不是排队 —— 排队会让用户看到「发了但半天没反应」，
         * 而且前一条可能要跑几十轮，等它结束再跑第二条时，上下文已经被它改过了。
         */
        if (this._busy) {
            const err = new Error('上一条消息还在执行中，请等它结束（或先点停止）再发送。')
            err.code = 'EBUSY'
            err.retryable = false
            throw err
        }
        this._busy = true
        /*
         * 只有这三个「finally 还要用」的变量留在 try 外面。
         *
         * 其余初始化（选区、文档变更提示）全部挪进 try —— 它们一旦抛错，
         * finally 就没机会执行，_busy 会永久停在 true，之后每条消息都 EBUSY，
         * 表现出来就是「按回车没反应」。宁可多一层缩进，也不能留这种死锁。
         */
        const thinkingOn = this.config.thinking !== false
        const allToolCalls = []
        let finalReply = ''
        let turnStarted = false
        let turnLogged = false

        try {
            const { stream = false, signal } = opt
            const readOnly = opt.mode ? opt.mode === 'chat' : this.mode === 'chat'
            const maxRounds = this.maxRounds

            // 选区跟着这一条消息走：系统提示保持静态前缀以稳定 KV-Cache
            const selBlock = buildSelectionBlock(opt.selection)
            // 文档变过就明确说 —— 不能拿上一轮（可能已不存在）的结论继续干
            const docNotice = this.buildDocNotice()
            const staticSystem = this.buildStaticSystemPrompt({ readOnly })
            const tools = this._selectSessionTools(userInput, { readOnly })
            this.budget.set('system', staticSystem, { pinned: true })
            this.budget.set('tools', JSON.stringify(tools), { pinned: true })

            const dynBlock = this.buildDynamicContext(userInput, { readOnly, commit: true })
            const planInput = [selBlock, docNotice, userInput].filter(Boolean).join('\n\n')
            const input = [dynBlock, selBlock, docNotice, userInput].filter(Boolean).join('\n\n')
            this.budget.pushMessage({ role: 'user', content: input })
            turnStarted = true
            let turnCheckpointed = false

            const turnMetrics = {
                calls: 0,
                inputTokens: 0,
                cachedTokens: 0,
                prefillTokens: 0,
                outputTokens: 0,
                reasoningTokens: 0,
                ttftMs: 0,
                genMs: 0,
                totalMs: 0,
                tokPerSec: 0,
                genTokPerSec: 0,
                estimated: false
            }
            const addMetrics = (m) => {
                if (!m || typeof m !== 'object') return
                turnMetrics.calls += 1
                turnMetrics.inputTokens += Number(m.inputTokens) || 0
                turnMetrics.cachedTokens += Number(m.cachedTokens) || 0
                turnMetrics.prefillTokens += Number(m.prefillTokens) || 0
                turnMetrics.outputTokens += Number(m.outputTokens) || 0
                turnMetrics.reasoningTokens += Number(m.reasoningTokens) || 0
                turnMetrics.ttftMs += Number(m.ttftMs) || 0
                turnMetrics.genMs += Number(m.genMs) || 0
                turnMetrics.totalMs += Number(m.totalMs) || 0
                if (m.estimated) turnMetrics.estimated = true
                // 累计平均速度：总输出 token / 累计请求总耗时
                turnMetrics.tokPerSec = turnMetrics.outputTokens > 0 && turnMetrics.totalMs > 0
                    ? Number((turnMetrics.outputTokens / (turnMetrics.totalMs / 1000)).toFixed(1))
                    : 0
                turnMetrics.genTokPerSec = turnMetrics.outputTokens > 0 && turnMetrics.genMs > 0
                    ? Number((turnMetrics.outputTokens / (turnMetrics.genMs / 1000)).toFixed(1))
                    : 0
                this.onEvent({ type: 'metrics', metrics: { ...turnMetrics } })
            }

            // ① 思考阶段：模型本身不产出推理时，先做一次规划
            //    规划单独占一个思考块（round 0），执行阶段每轮各占一个 —— 
            //    早期只有一个块，用户以为「只有最开始才有思考」。
            //
            //    已经确认会思考的模型跳过这一步：它的思考本身就是规划，
            //    再问一遍只会得到一段更长的独白（还挤占了正文预算）。
            const needsPlan = thinkingOn && this.config.planFirst !== false &&
                !isReasoningModel(this.config.model) && this.reasoningModel !== true
            if (needsPlan) {
                this.onEvent({ type: 'thinking_start', round: 0, phase: 'plan', total: maxRounds })
                // 把 signal 传下去：规划也是几秒钟的网络等待，用户点停止就该立刻断
                const planned = await this._plan(planInput, { signal, readOnly })
                if (planned?.metrics) addMetrics(planned.metrics)
                const planText = planned.text
                this.onEvent({ type: 'thinking_end', round: 0, phase: 'plan' })

                /*
                 * 规划只写出了「思考」、没写出正文 —— 这说明模型本身在思考，
                 * 不需要额外规划。把这段兜底文本塞进历史更危险：模型会把它
                 * 当成自己的最终答复，直接「交卷」，一个工具都不调（实测踩到）。
                 * 所以：记下它是推理模型，正文丢弃，继续执行。
                 */
                if (planned.fallback) this.reasoningModel = true

                /*
                 * 计划要留在上下文里。
                 *
                 * 以前计划只推给界面：用户看得到、模型自己下一轮看不到。
                 * 于是问「刚才不是说先核对 B 列吗」时它一脸茫然，
                 * 同一个任务在十几轮里反复改主意 —— 计划越长越像白写。
                 * 这里压到 200 字存进历史：够它记住方向，又不至于吃掉预算。
                 */
                if (planText && !planned.fallback) {
                    this.budget.pushMessage({
                        role: 'assistant',
                        content: `（执行计划，供后续对照）${String(planText).replace(/\s+/g, ' ').slice(0, 200)}`
                    })
                }
            }

            const toolHistory = []
            /** 最后一轮的结束原因（'length' 表示被 max_tokens 截断） */
            let finishReason = null
            /** 是否已经自动续写过（只续一次，避免无限套娃） */
            let continued = false
            /** 相同工具+相同参数的出现次数，用于识别死循环 */
            const callCounts = new Map()
            /** 因重复调用而主动中止时的说明 */
            let stuck = null
            /** 连续失败计数：只统计「连着错」，中间成功一次就清零 */
            let failedStreak = 0
            /**
             * 连续用 set_formula 往同一列逐格写的计数。
             *
             * 实测：核对 60 人的个税，模型按「人」而不是按「列」走，一人十几个 set_formula，
             * 4 分钟只算了 4 个人就撞到轮次上限。它不是不会 fill_formula，
             * 是没意识到自己正在做一件 O(行数×列数) 的事 —— 所以到第 5 次时直接点破。
             */
            let formulaCol = { col: '', n: 0 }
            /** 最后一次失败：熔断时要把真实原因带给用户 */
            let lastFailure = null
            /** 本轮因连续失败提前收手时的说明（补齐剩余 tool_call 要用） */
            let abortNote = ''
            /** 最后一轮收到的推理内容：用来判断「输出预算是不是被思考吃光了」 */
            let lastReasoning = ''
            /**
             * 「只想了没说」的重试次数。
             *
             * 推理模型会把 reasoning 和正文算在同一个 max_tokens 里。思考写到七八千字时，
             * 正文预算见底，模型以空 content 收尾 —— 用户看到一整屏思考，却一句答复都没有。
             * 这种轮次不算结束，重试一次；只一次，第二次还是空就不是预算问题了。
             */
            let emptyRescues = 0
            /** 重试时提高的输出上限（0 表示用配置值） */
            let boostTokens = 0
            /** 上下文压缩的战果：被精简的参数条数、被去重的重复读取条数 */
            let briefedArgs = 0
            let dedupedReads = 0

            for (let round = 1; round <= maxRounds; round++) {
                if (signal?.aborted) throw new Error('已停止')
                // 告诉界面「第几轮」：复杂任务要跑十几轮，用户完全不知道自己排到哪了，
                // 只看到工具一条条刷过去，很容易以为卡死。
                this.onEvent({ type: 'round', round, total: maxRounds })

                /*
                 * 上游如果拒绝了调大的输出上限，这里要留痕。
                 * 否则用户会以为「说了放开思考」却没变化 —— 实际是网关把 16384 打回来了。
                 */
                const limitNote = takeLimitNote()
                if (limitNote) this.onEvent({ type: 'notice', text: limitNote })

                /*
                 * 滞回批量压缩（Hysteresis Compaction）：
                 * 平时只追加、不动前序历史以保持 KV-Cache 命中率；
                 * 只有触及高水位（80% 或工具字符超限）时才一次性压缩回低水位（58%），
                 * 并优先保护最近 2 条工具明细与成对历史结构。
                 */
                this.budget.setTransient('toolHistory', toolHistoryTokens(toolHistory))
                const thChars = toolHistory.reduce((n, m) => n + String(m.content || '').length, 0)
                if (this.budget.used() > this.budget.watermark || thChars > TOOL_HISTORY_CHARS) {
                    const beforeTok = this.budget.used()
                    const dedupedNow = dedupeReads(toolHistory)
                    if (dedupedNow) {
                        dedupedReads += dedupedNow
                        this.budget.setTransient('toolHistory', toolHistoryTokens(toolHistory))
                    }

                    const thCharsAfterDedupe = toolHistory.reduce((n, m) => n + String(m.content || '').length, 0)
                    if (this.budget.used() > this.budget.compactTarget || thCharsAfterDedupe > TOOL_HISTORY_CHARS) {
                        const lowToolTarget = Math.max(1200, this.budget.compactTarget - this.budget.usedWithout('toolHistory'))
                        shrinkToolHistory(toolHistory, { targetTokens: lowToolTarget, keepRecent: 2 })
                        this.budget.setTransient('toolHistory', toolHistoryTokens(toolHistory))
                    }

                    if (this.budget.used() > this.budget.compactTarget) {
                        const droppedMsgs = []
                        this.budget.trim({
                            keepTurns: 4,
                            target: this.budget.compactTarget,
                            droppedOut: droppedMsgs
                        })
                        if (droppedMsgs.length) {
                            this.memorySummary = buildRuleSummary(this.memorySummary, droppedMsgs, this.recap.slice(-10))
                            this.budget.set('memory', this.memorySummary, { pinned: false })
                            this._contextDirty = true
                        }
                    }

                    const afterTok = this.budget.used()
                    const saved = Math.max(0, beforeTok - afterTok)
                    if (saved > 0) {
                        this._compactions += 1
                        this.onEvent({
                            type: 'notice',
                            text: `已自动压缩上下文：释放约 ${(saved / 1000).toFixed(1)}K token（${(beforeTok / 1000).toFixed(1)}K → ${(afterTok / 1000).toFixed(1)}K）`
                        })
                        this.onEvent({ type: 'usage', usage: this.budget.breakdown() })
                    }
                }

                const messages = this.budget.buildMessages(staticSystem).concat(toolHistory.map(toWireMessage))
                const estPromptTokens = messages.reduce((s, m) => s + estimateAny(m), 0) +
                    (this.budget.parts.get('tools')?.tokens || 0)

                let resp

                let thinkEnded = false
                const closeThink = () => {
                    if (thinkingOn && !thinkEnded) {
                        thinkEnded = true
                        this.onEvent({ type: 'thinking_end', round, phase: 'act' })
                    }
                }
                if (thinkingOn) this.onEvent({ type: 'thinking_start', round, phase: 'act', total: maxRounds })

                if (stream) {
                    resp = await this._streamOnce({
                        messages,
                        tools,
                        signal,
                        maxTokens: boostTokens || undefined,
                        onBeforeText: closeThink
                    })
                    addMetrics(resp?.metrics)
                    if (resp?.metrics && !resp.metrics.estimated && resp.metrics.inputTokens > 0) {
                        this.budget.calibrate(resp.metrics.inputTokens, estPromptTokens)
                        this.onEvent({ type: 'usage', usage: this.budget.breakdown() })
                    }
                    // 收到推理内容 = 这是推理模型，下一轮别再单独跑规划
                    if (resp && resp.reasoning) {
                        this.reasoningModel = true
                        lastReasoning = resp.reasoning
                    }
                } else {
                    resp = await chatCompletion({
                        config: boostTokens ? { ...this.config, maxTokens: boostTokens } : this.config,
                        messages,
                        tools,
                        signal
                    })
                    addMetrics(resp?._metrics)
                    if (resp?._metrics && !resp._metrics.estimated && resp._metrics.inputTokens > 0) {
                        this.budget.calibrate(resp._metrics.inputTokens, estPromptTokens)
                        this.onEvent({ type: 'usage', usage: this.budget.breakdown() })
                    }
                    // 非流式也要把推理内容展示出来
                    const r = extractReasoning(resp)
                    if (r) {
                        this.reasoningModel = true
                        lastReasoning = r
                        if (thinkingOn) this.onEvent({ type: 'thinking', delta: r })
                    }
                }

                closeThink()

                const toolCalls = stream ? resp.toolCalls : extractToolCalls(resp)

                /*
                 * 结束原因要在「有没有工具调用」之前取。
                 *
                 * 以前只在「没有工具调用」的分支里赋值，于是带工具调用的那一轮
                 * finishReason 永远是上一轮的值（初始为 null）——
                 * 「参数被 max_tokens 截断」根本识别不出来，只能当成语法错。
                 */
                const respFinish = stream
                    ? (resp.finishReason || null)
                    : (resp?.choices?.[0]?.finish_reason || null)
                finishReason = respFinish

                if (!toolCalls.length) {
                    finalReply = String((stream ? resp.content : resp?.choices?.[0]?.message?.content) || '')

                    /*
                     * 正文为空、思考却很长 —— 这是「想完了，一个字没说」。
                     *
                     * reasoning 和正文共用 max_tokens：思考吃掉七八千，正文就没了。
                     * 这不是正常结束，是没交卷。要求它直接产出并把上限翻倍；
                     * 只补一次 —— 第二次还空说明不是预算问题，再问也一样。
                     */
                    const thinkChars = String(lastReasoning || '').length
                    const blankReply = !finalReply.trim()
                    const worthRetry = blankReply && (respFinish === 'length' || thinkChars >= 800)

                    if (worthRetry && !signal?.aborted && emptyRescues < 1 && round < maxRounds) {
                        emptyRescues++
                        const base = Number(this.config.maxTokens) || 16384
                        // 上限放到 32768：16384 时「再翻一倍」只剩 16384，等于没提
                        boostTokens = Math.min(Math.max(base * 2, 8192), 32768)
                        toolHistory.push({
                            role: 'user',
                            content: `你上一条只输出了思考过程（约 ${thinkChars} 字），正文是空的，用户什么都没收到。\n` +
                                '现在直接产出结果，不要复述思考过程，也不要再说「我准备怎么做」：\n' +
                                '· 需要动表 → 直接调用工具，参数一次给全（写不下就拆成多次调用）\n' +
                                '· 不需要动表 → 直接用文字把结论写出来\n' +
                                `本轮输出上限已提高到 ${boostTokens} token。`
                        })
                        /*
                         * 让这件事在界面上留痕。
                         *
                         * 重做会多出一个「第 N 轮」思考块：不给提示的话，
                         * 用户只会看到又想了 6000 字，不知道为什么重来一遍。
                         * 放进过程区而不是消息流 —— 它不是对话内容，
                         * 混进消息流会在会话恢复时变成一条假的「助手说过的话」。
                         */
                        this.onEvent({
                            type: 'notice',
                            text: `上一轮只输出了 ${thinkChars} 字思考、没有正文，已要求它直接给结果` +
                                `（输出上限提到 ${boostTokens} token）`
                        })
                        continue
                    }
                    break
                }

                // 记录助手的工具调用消息
                const assistantMsg = {
                    role: 'assistant',
                    content: resp.content || null,
                    tool_calls: toolCalls.map((t) => ({
                        id: t.id,
                        type: 'function',
                        function: { name: t.function.name, arguments: t.function.arguments }
                    }))
                }
                toolHistory.push(assistantMsg)

                // 本轮被 max_tokens 截断：工具参数必然是半截，不能当成语法错去执行
                const argsTruncated = respFinish === 'length'

                /*
                 * 「这个调用不执行，但必须补齐它的响应」的统一收尾。
                 *
                 * 拒绝重复、参数被截断、参数不是 JSON 三个分支原来各写一遍
                 * （发事件 → 补 tool 消息 → 记纪要），一旦哪处漏了 push，
                 * 下一轮请求就会因为「tool_call 没有对应响应」直接 400。
                 * 收成一处，参数只留差异项：截断诊断的正文配额、是否记为硬失败。
                 */
                const rejectCall = (call, name, res, opt = {}) => {
                    this.onEvent({ type: 'tool_start', name, args: {}, id: call.id, round })
                    this.onEvent({ type: 'tool_end', name, args: {}, result: res, id: call.id, ms: 0, round })
                    toolHistory.push({
                        role: 'tool', tool_call_id: call.id, name,
                        content: truncateToolResult(res, { maxChars: opt.maxChars || 1200 }),
                        _result: res
                    })
                    allToolCalls.push({ name, args: {}, result: res })
                    this.addRecap(name, {}, res)
                    if (opt.markHard && opt.key) {
                        const slot = callCounts.get(opt.key)
                        if (slot) {
                            slot.hardFailed = true
                            slot.lastError = String(res.error).slice(0, 200)
                        }
                    }
                }

                for (const call of toolCalls) {
                    const name = call.function.name
                    const rawArgs = call.function.arguments || ''

                    /*
                     * 相同参数第一次就失败的「不可重试错误」，第二次直接拒绝执行。
                     *
                     * 以前不管什么错都允许同一参数跑到第 3 次，遇到「参数不是合法 JSON」
                     * 这种错就是纯烧轮次：参数坏了，重试一万次结果一样。
                     * 现在按上一次的结果判断 —— 明确标了 retryable:false 的，只给一次机会。
                     */
                    const key = `${name}|${rawArgs}`
                    const seen = callCounts.get(key)
                    const times = (seen ? seen.n : 0) + 1
                    // 保留上一次的错误文本：拒绝时要把真实原因一并带回
                    callCounts.set(key, {
                        n: times,
                        hardFailed: !!(seen && seen.hardFailed),
                        lastError: seen && seen.lastError
                    })

                    // 第 3 次：同样的参数、同样的环境，再跑一次没有意义，直接中止
                    if (times > 2) {
                        stuck = { name, args: rawArgs, times }
                        // 剩下的调用没有响应会让下一轮请求直接 400（协议要求成对）。
                        // 这里先记下，循环外统一补齐。
                        break
                    }

                    if (times > 1 && seen && seen.hardFailed) {
                        // 不执行、不改表，但必须为这个 tool_call 补一条响应（协议要求成对）
                        const errText = `已拒绝重复执行：${name} 用完全相同的参数已经失败过一次，且该错误不可重试。` +
                            `\n上一次的错误：${seen.lastError || '（未记录）'}` +
                            `\n请先修正参数（地址/字段/长度）再调用；原样重试不会有不同结果。`
                        const res = {
                            error: errText, retryable: false, code: 'EDUP', rejected: true,
                            runId: this.nextRunId()
                        }
                        rejectCall(call, name, res)
                        continue
                    }

                    if (argsTruncated) {
                        /*
                         * finish_reason=length 且有工具调用 = 参数被输出上限砍断。
                         * 这份参数再「修」也是猜的，直接不执行，并把诊断给全：
                         * 哪个字段、多长、上限多少、怎么拆。
                         */
                        const diag = diagnoseArgs(rawArgs, {
                            maxTokens: this.config.maxTokens,
                            finishReason
                        })
                        const errText = `工具参数被输出长度上限截断，未执行（不是语法写错，是写不下了）。\n` +
                            `工具：${name}；参数原长 ${diag.length} 字符。\n` +
                            (diag.hints ? diag.hints.map((h) => `· ${h}`).join('\n') : '') +
                            `\n请缩小这一次调用要写的数据量，分多次调用；不要原样重试。`
                        const res = {
                            error: errText, retryable: false, code: 'EARGS_TRUNCATED',
                            truncatedArgs: diag,
                            runId: this.nextRunId(),
                            hint: diag.openField ? `"${diag.openField.key}" 字段超长` : '参数整体超长'
                        }
                        rejectCall(call, name, res, { maxChars: 2000, markHard: true, key })
                        continue
                    }

                    const parsed = parseToolArgs(rawArgs)

                    // 参数坏掉时不执行工具，直接把原文和诊断回给模型。
                    // 静默当空参数跑一遍只会让它一路重试，看不出真正原因。
                    if (!parsed.args) {
                        const diag = diagnoseArgs(rawArgs, {
                            maxTokens: this.config.maxTokens,
                            finishReason
                        })
                        const errText = `参数不是合法 JSON，未执行。\n` +
                            `原文 ${diag.length} 字符，末尾：${JSON.stringify(diag.tail.slice(-40))}\n` +
                            (diag.hints ? diag.hints.map((h) => `· ${h}`).join('\n') : '· 请按工具 schema 重新给出 arguments') +
                            `\n不要用相同参数重试 —— 先把语法或长度修好。`
                        const res = {
                            error: errText, retryable: false, code: 'EARGSJSON',
                            argsDiagnosis: diag, runId: this.nextRunId()
                        }
                        // 记进「同一参数硬失败过」：下一次同参数直接拒绝，不再白跑
                        rejectCall(call, name, res, { maxChars: 1600, markHard: true, key })
                        continue
                    }

                    const args = parsed.args
                    const startedAt = Date.now()
                    this.onEvent({ type: 'tool_start', name, args, id: call.id, round })

                    if (!readOnly && this.config.confirmDestructive && this.onConfirmAction) {
                        const risk = isDestructiveCall(name, args)
                        if (risk.destructive) {
                            let approved = false
                            try {
                                approved = !!(await this.onConfirmAction({ name, args, reason: risk.reason, round }))
                            } catch { approved = false }
                            if (!approved) {
                                const res = {
                                    error: `用户取消了高危操作（${risk.reason}），未执行且未改动表格。`,
                                    code: 'EUSERDENIED',
                                    retryable: false,
                                    denied: true,
                                    runId: this.nextRunId()
                                }
                                this.onEvent({
                                    type: 'tool_end', name, args, result: res,
                                    id: call.id, ms: Date.now() - startedAt, round
                                })
                                toolHistory.push({
                                    role: 'tool', tool_call_id: call.id, name,
                                    content: truncateToolResult(res, { maxChars: 600 }),
                                    _result: res
                                })
                                allToolCalls.push({ name, args, result: res })
                                this.addRecap(name, args, res)
                                continue
                            }
                        }
                    }

                    let result
                    try {
                        if (!readOnly && !turnCheckpointed && this.onBeforeWrite && isMutatingCall(name, args)) {
                            turnCheckpointed = true
                            try {
                                await this.onBeforeWrite({ prompt: userInput, tool: name, args, round })
                            } catch { /* 自动存档失败绝不阻断正常改表 */ }
                        }
                        // 统一走 __run：batch 的嵌套调用也会得到同样的未知工具提示。
                        // 必须 await —— 工具层若返回 Promise（异步表格实现），
                        // 不 await 就会被 JSON.stringify 成 `{}`，模型以为表是空的。
                        const out = this.runner.__run
                            ? this.runner.__run(name, args, { readOnly })
                            : this.runner[name](args)
                        result = (out && typeof out.then === 'function') ? await out : out
                    } catch (err) {
                        result = {
                            error: String(err?.message || err),
                            ...(err?.code ? { code: err.code } : {}),
                            // batch 空参数：把「收到的原文」也结构化带回去，别只留在文本里
                            ...(err?.received ? { received: err.received } : {})
                        }
                    }
                    /*
                     * 每次调用带 run id，失败项连参数一起回。
                     *
                     * 模型下一轮只要改出错的那个字段重发，不用从零拼整批；
                     * 用户也能在面板/日志里把「哪一次调用」对上号。
                     */
                    if (result && typeof result === 'object') {
                        if (!result.runId) result.runId = this.nextRunId()
                        if (name === 'batch' && Array.isArray(result.results)) {
                            for (const r of result.results) {
                                if (!r || r.ok !== false || !r.replay) continue
                                if (!r.replay.runId) r.replay.runId = result.runId
                            }
                        }
                    }
                    // 错误一旦抛出就带上了 code：据此判定能不能原样重试
                    if (result && result.error && result.retryable === undefined) {
                        result.retryable = !isHardFailure(result.code, result.error)
                    }

                    /*
                     * 逐格写公式的劝停。
                     *
                     * 60 人 × 15 列 = 900 次 set_formula，轮次和耗时都撑不住，
                     * 而正确答案只需要 15 次 fill_formula。只在「同一列连写 5 次」时提醒一次，
                     * 改几个零散单元格不会被打扰。
                     */
                    if (name === 'set_formula' && result && !result.error) {
                        const m = /^\s*(?:\[[^\]]*\])?[^!]*!?\$?([A-Z]{1,3})\$?\d+/i.exec(String(args?.address || ''))
                        const col = m ? m[1].toUpperCase() : ''
                        if (col && col === formulaCol.col) formulaCol.n++
                        else formulaCol = { col, n: 1 }
                        if (formulaCol.n === 5) {
                            result.note = (result.note ? `${result.note}；` : '') +
                                `已连续 5 次用 set_formula 往 ${col} 列逐格写公式。` +
                                `这一列如果还要往下填几十行，改用 fill_formula（target:"${col}2:${col}200"，` +
                                'formula 传首行那条）一次填完 —— 逐格写是 O(行数) 次跨进程调用，轮次不够用。'
                        }
                    } else if (name !== 'set_formula') {
                        formulaCol = { col: '', n: 0 }
                    }

                    const ms = Date.now() - startedAt

                    /*
                     * 单条结果上限 3000 字符（原来 1600）。
                     *
                     * 现在工具历史会按水位入账、到 80K 才压，单条没必要卡这么死：
                     * 一次 read_range 回来 20 行往往就 2KB 上下，1600 会把
                     * 有用的列直接砍掉，模型只能重读一遍，反而更费。
                     *
                     * batch 单独放宽到 4500：四五个 profile / analyze 装一批，
                     * 3000 会把步骤结果压成「4 成功 0 失败」，数据全丢、白跑一轮。
                     */
                    const text = truncateToolResult(result, {
                        maxChars: name === 'batch' ? 4500 : 3000
                    })
                    toolHistory.push({
                        role: 'tool',
                        tool_call_id: call.id,
                        name,
                        content: text,
                        // 原样留着结果对象与参数：去重与压缩摘要时使用（发往上游前会被剥离）
                        _result: result,
                        _args: args
                    })
                    allToolCalls.push({ name, args, result })
                    /*
                     * 连续失败计数。
                     *
                     * 只在「连着错」时累加：中间有一步成功就清零，
                     * 因为那说明模型在换路子，而不是在同一个误解上打转。
                     */
                    if (isFailedResult(result)) {
                        failedStreak++
                        lastFailure = {
                            name,
                            error: String(result.error || result.note || '').slice(0, 300)
                        }
                    } else {
                        failedStreak = 0
                    }
                    // 记下「这个参数硬失败过」，下一个同参数调用直接拒绝
                    if (result && result.error) {
                        const slot = callCounts.get(key)
                        if (slot) {
                            slot.hardFailed = result.retryable === false
                            slot.lastError = String(result.error).slice(0, 200)
                        }
                    }

                    /*
                     * 参数已经用过了，历史里不必再带一遍完整数据。
                     * 500 行写入的参数约 18K token，结果只有 affected 一个数字 ——
                     * 留着它在后面每一轮重发，是最亏的一种上下文开销。
                     */
                    const brief = briefCallArgs(args)
                    if (brief) {
                        const slot = assistantMsg.tool_calls.find((t) => t.id === call.id)
                        if (slot) {
                            slot.function.arguments = brief.json
                            briefedArgs++
                        }
                    }

                    // 纪要：把「做了什么、用了什么公式」留给后续轮次
                    this.addRecap(name, args, result)
                    this.onEvent({ type: 'tool_end', name, args, result, id: call.id, ms, round })

                    /*
                     * 连着失败到上限就收手，本轮剩下的调用不再执行。
                     *
                     * 真机上很常见：同一轮发 3 个 profile_range，全报「找不到列 X」，
                     * 因为三个调用共用同一个错误前提。把后两个也跑完，
                     * 只是多打印两遍同一句话，还要多传一轮历史。
                     */
                    if (failedStreak >= FAIL_STREAK_LIMIT) {
                        abortNote = `连续 ${failedStreak} 次调用都失败，已停止本轮剩余调用`
                        break
                    }
                }

                /*
                 * 中途停下时，剩余 tool_calls 必须补响应。
                 *
                 * OpenAI 规范要求 assistant 的每个 tool_call 都有对应 tool 消息；
                 * 少了会让下一轮请求直接 400，而错误信息通常与真正原因无关 ——
                 * 表现就是「报错归属串台」，让人照着不相干的线索去查。
                 */
                const answered = new Set(toolHistory.filter((m) => m.role === 'tool').map((m) => m.tool_call_id))
                for (const call of toolCalls) {
                    if (answered.has(call.id)) continue
                    const res = abortNote
                        ? { error: `未执行：${abortNote}。`, retryable: false, code: 'ESKIPPED', skipped: true }
                        : {
                            error: `未执行：本轮的 ${call.function.name} 因重复调用被中止（同一参数已失败 ${callCounts.get(`${call.function.name}|${call.function.arguments || ''}`)?.n || 0} 次）。`,
                            retryable: false,
                            code: 'ESKIPPED',
                            skipped: true
                        }
                    toolHistory.push({
                        role: 'tool', tool_call_id: call.id, name: call.function.name,
                        content: truncateToolResult(res, { maxChars: 600 }), _result: res
                    })
                }

                /*
                 * 连续失败到上限：把原因记成「熔断」，和「同参数重复调用」区分开。
                 * 两者都要停，但给用户的话完全不同 —— 一个是参数没改对，一个是理解错了。
                 */
                if (!stuck && failedStreak >= FAIL_STREAK_LIMIT) {
                    stuck = {
                        reason: 'streak',
                        name: lastFailure?.name || '',
                        times: failedStreak,
                        lastError: lastFailure?.error || ''
                    }
                    this.onEvent({
                        type: 'notice',
                        text: `连续 ${failedStreak} 次调用失败，已停下 —— 再试下去也只会重复同一个错误`
                    })
                }

                if (stuck) break

                /*
                 * 只剩最后一轮时说一句。
                 *
                 * 实测里模型在第 15 次调用后还在建临时表做二次验证 —— 它并不知道
                 * 轮次快用完了，于是把最后一轮也花在「核对」上，最后交出一份调用清单。
                 * 提前点名「不要再做验证性读取」，它才有机会收尾。
                 */
                if (maxRounds > 3 && round === maxRounds - 1) {
                    toolHistory.push({
                        role: 'user',
                        content: `工具轮次只剩 1 轮（已用 ${round}/${maxRounds}）。` +
                            '不要再做验证性读取、不要新建临时表；请直接给出结论，' +
                            '说清已完成哪些改动、还差什么。'
                    })
                }
            }

            /*
             * 长度截断自动续写。
             *
             * 撞满 max_tokens 时正文断在半句，上游却认为这一轮结束，界面上毫无迹象。
             * 判定不能只靠 finish_reason（不少兼容网关根本不发）：再加一条长度启发式，
             * 正文估算已接近 max_tokens 就按截断处理。续写最多 2 次，仍不完整就明说。
             */
            const maxTokens = Number(this.config.maxTokens) || 16384
            const looksFull = finalReply && estimateTokens(finalReply) >= maxTokens * 0.85
            let truncState = finalReply
                ? (finishReason === 'length' ? 'length' : (looksFull ? 'suspected' : null))
                : null

            /*
             * 输出预算被思考吃光了？
             *
             * 思考 3000 多、正文只剩几十 token 时 finish_reason 也是 length，
             * 但续写救不了 —— 下一次它还得从头想一遍，再补还是被吃光。
             * 阈值：思考占输出近一半（>40%）、正文不到三成（<30%）。
             */
            const thinkTokens = estimateTokens(lastReasoning)
            const bodyTokens = estimateTokens(finalReply)
            const thinkAteBudget = truncState === 'length' &&
                thinkTokens > maxTokens * 0.4 && bodyTokens < maxTokens * 0.3

            if (truncState && this.config.autoContinue !== false && !signal?.aborted) {
                // 思考型截断只补一次：再补也只会再想一遍
                const maxAttempts = thinkAteBudget ? 1 : 2
                for (let attempt = 1; attempt <= maxAttempts && truncState === 'length'; attempt++) {
                    try {
                        const contMessages = this.budget.buildMessages(staticSystem).concat(
                            toolHistory.map(toWireMessage),
                            [
                            { role: 'assistant', content: finalReply },
                            {
                                role: 'user',
                                content: '上一条回答被长度上限截断了。请从断点接着写，不要重复已写内容，不要重新开头。' +
                                    '如果是表格，从断掉的那一行继续。'
                            }
                        ])
                        let more = ''
                        const cont = await chatCompletionStream({
                            config: this.config,
                            messages: contMessages,
                            signal,
                            onText: (t) => {
                                more += t
                                this.onEvent({ type: 'text', delta: t })
                            }
                        })
                        addMetrics(cont?.metrics)
                        if (!more) break
                        finalReply += more
                        continued = true
                        finishReason = cont.finishReason || null
                        truncState = finishReason === 'length' ? 'length' : null
                    } catch (err) {
                        // 续写失败不能静默：否则用户以为回答本来就到这里结束
                        const note = `\n\n（续写中断：${String(err?.message || err).slice(0, 120)}。上面这段可能没写完，可以让我「继续」。）`
                        finalReply += note
                        this.onEvent({ type: 'text', delta: note })
                        truncState = null
                        break
                    }
                }
            }
            if (finalReply && (truncState === 'length' || truncState === 'suspected')) {
                const why = truncState === 'length'
                    ? '仍被长度上限截断'
                    : `可能被截断（正文约 ${estimateTokens(finalReply)} token，接近上限 ${maxTokens}）`
                const thinkNote = thinkAteBudget
                    ? `\n\n（这次输出上限 ${maxTokens} token 里约 ${thinkTokens} 花在思考上，正文只剩 ${bodyTokens} 左右 ——` +
                      `续写救不了这种情况。把「最大输出」调大，或把需求拆小一点。）`
                    : ''
                const note = thinkAteBudget
                    ? thinkNote
                    : `\n\n（这条回答${why}，也许还没写完 —— 可以让我「继续」，或把需求拆小一点。）`
                finalReply += note
                // 流式面板只渲染 text 增量，光改 finalReply 用户是看不到这句话的
                this.onEvent({ type: 'text', delta: note })
                this.onEvent({
                    type: 'truncated',
                    reason: thinkAteBudget ? 'thinking-budget' : truncState,
                    chars: finalReply.length,
                    tokens: estimateTokens(finalReply),
                    ...(thinkAteBudget ? { thinkTokens, bodyTokens, maxTokens } : {})
                })
            }

            // 重复调用被拦下：说清楚为什么停，而不是留一句空回复。
            // 注意措辞要与事实一致：第 3 次是被拦下的，实际只执行了 2 次。
            if (!finalReply && stuck) {
                if (stuck.reason === 'streak') {
                    /*
                     * 连续失败停下时，要说「问题出在哪一层」。
                     *
                     * 用户看到的三条 ENOENT 长得很像，但真正的原因往往是
                     * 「它以为有『序号』这一列，而表头里没有」—— 这种前提错误
                     * 不会再试出新结果，需要用户补一句真实表头。
                     */
                    finalReply = `已停止：连续 ${stuck.times} 次调用都失败，再试也只会是同一个错。\n` +
                        (stuck.lastError ? `最后一次错误（${stuck.name}）：${stuck.lastError}\n` : '') +
                        '这通常不是参数笔误，而是对表格的理解有偏差（列名、表名、区域对不上）。\n' +
                        '把正确的表头或区域告诉我，我就能接着做；也可以只让我先读一遍表头确认。'
                } else {
                    const lastErr = [...allToolCalls].reverse().find((t) => t.result && t.result.error)
                    finalReply = `已停止：${stuck.name} 用相同参数反复调用（第 ${stuck.times} 次被拦下，未执行）。` +
                        (lastErr ? `\n最后一次错误：${lastErr.result.error}` : '')
                }
            }

            // 工具失败或轮次耗尽时给出可读结论，不要返回空
            if (!finalReply) {
                const lastErr = [...allToolCalls].reverse().find((t) => t.result && t.result.error)
                if (lastErr) {
                    finalReply = `操作未完成：${lastErr.name} — ${lastErr.result.error}`
                } else if (allToolCalls.length) {
                    /*
                     * 轮次用完时的收尾。
                     *
                     * 只列「有副作用」的调用：读一百次表不算进展，把它写进
                     * 「已完成」只会让用户以为做了很多事。一条读类都没写时
                     * 要明说「还没有改动任何内容」，这比一串工具名诚实得多。
                     */
                    const changes = allToolCalls.filter((t) =>
                        CHANGE_TOOLS.has(t.name) && !(t.result && t.result.error))
                    const reads = allToolCalls.length - changes.length
                    const done = [...new Set(changes.map(describeChange))].slice(-6)
                    finalReply = done.length
                        ? `工具轮次用完了。已完成的改动：${done.join('；')}。\n` +
                          `还没做完的部分（例如排序、格式、最后的核对）请告诉我，我接着做。`
                        : `工具轮次用完了，但还没有任何实际改动 —— 前面 ${reads} 次都是读取/查询。\n` +
                          '可以让我继续，或把任务拆小一点再试。'
                } else {
                    /*
                     * 没工具调用、没工具错误、正文也是空 —— 只剩「上游什么都没给」这一种。
                     *
                     * 以前这里不做处理，send() 返回空串，面板只能打一句「未产生文字回复」，
                     * finish_reason 和思考长度都不告诉人，无从判断是「想太久」还是「服务端抽风」。
                     * 思考里有东西就把它交出去 —— 那往往就是已经想好的方案。
                     */
                    const why = finishReason
                        ? `finish_reason=${finishReason}${thinkTokens ? `，思考约 ${thinkTokens} token / 上限 ${maxTokens}` : ''}`
                        : '上游未给结束原因'
                    const tail = String(lastReasoning || '').trim()
                    finalReply = tail
                        ? `（这一轮模型只输出了思考、没有产出正文（${why}）。` +
                          `下面是思考的末尾部分，方案可能已经在这里想好了：）\n\n` +
                          (tail.length > 1200 ? `…${tail.slice(-1200)}` : tail)
                        : `（这一轮模型没有任何输出（${why}）。可以让我「继续」，或把需求拆小一点再试。）`
                }
            }

            // 最终答复写回历史。
            // 这里原本还会补一条「（本轮调用了 N 个表格工具）」——
            // 它既可能是空 content（严格校验的模型会直接拒绝请求），
            // 又会变成历史里的一句假对话，让模型下一轮以为自己说过这话。
            if (finalReply) {
                this.budget.pushMessage({ role: 'assistant', content: finalReply })
            }

            /*
             * 这一轮「聊了什么」也留一份。
             *
             * 注意传的是 userInput 而不是 input —— input 里混着选区块和
             * 【文档已变更】通知，那是每轮注入的临时信息，记进脉络只会变成噪音。
             */
            this.addTurn(userInput, finalReply, {
                tools: allToolCalls.length,
                failed: allToolCalls.filter((t) => t.result && t.result.error).length
            })
            turnLogged = true

            const usage = this.budget.breakdown()
            return {
                reply: finalReply,
                toolCalls: allToolCalls,
                usage,
                metrics: turnMetrics,
                /*
                 * 上下文账目：光看一个总数没法判断「为什么又满了」。
                 * 工具历史（含被压掉的参数与重复读取）单独报一份，
                 * 面板与日志都能据此判断是「读太多」还是「写太大」。
                 */
                context: {
                    toolMessages: toolHistory.filter((m) => m.role === 'tool').length,
                    toolHistoryChars: toolHistory.reduce((n, m) => n + String(m.content || '').length, 0),
                    toolHistoryTokens: toolHistoryTokens(toolHistory),
                    briefedArgs,
                    dedupedReads,
                    compactions: this._compactions,
                    tokenScale: this.budget.tokenScale,
                    ...(this.reasoningModel !== null ? { reasoningModel: this.reasoningModel } : {}),
                    ...(lastReasoning ? { lastReasoningChars: lastReasoning.length } : {})
                },
                // 取证用：撞没撞长度上限、有没有自动续写过
                finishReason,
                ...(continued ? { continued: true } : {})
            }
        } finally {
            this._busy = false
            /*
             * 兜底：正常路径没记成（中途停止、断网、模型报错）就在这里记。
             *
             * 只记「已经开工」的轮次 —— buildSystemPrompt 就抛错时，
             * 用户这条消息根本没进历史，记一笔反而会让下一轮模型以为做过事。
             * addTurn 本身包一层 try：finally 里抛错会把原始异常顶掉，
             * 那才是真正的信息失真。
             */
            if (turnStarted && !turnLogged) {
                try {
                    this.addTurn(userInput, finalReply, {
                        tools: allToolCalls.length,
                        failed: allToolCalls.filter((t) => t.result && t.result.error).length,
                        aborted: true
                    })
                } catch { /* 记账失败不该影响抛出原始错误 */ }
            }
            // 思考块由每一轮自己开关（thinking_start/thinking_end 成对），
            // 这里只兜底：异常中断时别把最后一个块留在「正在思考…」状态。
            if (thinkingOn) this.onEvent({ type: 'thinking_end', phase: 'abort' })
        }
    }

    /**
     * 思考阶段：让模型先给出执行计划，再进入工具调用循环。
     *
     * 目的不是好看 —— 先想清楚「看哪块数据、用什么公式、有什么风险」，
     * 能显著减少乱猜地址和重复试错。
     *
     * @param {string} userInput 用户输入
     * @param {object} [opt]
     * @param {AbortSignal} [opt.signal] 取消信号（用户点「停止」）
     * @returns {Promise<string>} 计划文本（失败返回空串，不影响主流程）
     */
    async _plan(userInput, opt = {}) {
        const { signal, readOnly } = opt
        let ctx = ''
        try {
            const info = this.sheetApi.workbookInfo()
            if (info.open) {
                ctx = `当前文档：${info.name}；工作表：${info.sheets.join('、')}；活动表：${info.activeSheet}。`
            }
        } catch { /* 无文档时忽略 */ }

        /*
         * 计划只用来「对齐方向」，不承担执行说明。
         *
         * 早期这里要求「要读哪些区域、用什么公式、有哪几步、有什么风险，
         * 需要写细就写细」，模型于是把每个地址、每条公式都写进计划 ——
         * 用户看到的是比正文还长的一大段，真正执行时又原样重说一遍，等于看两遍。
         * 现在压到 3 行：看哪块 → 怎么做 → 注意什么。
         */
        /*
         * 带上最近两轮对话。
         *
         * 不带的话，用户说「继续」或「就按刚才那样」时，规划是从零开始的：
         * 它会重新猜一遍要干什么，得出的计划跟上一轮完全不同 ——
         * 用户看到的就是「怎么又换做法了」。
         * 只取最近 4 条并各截 100 字，够它接上话，又不至于把规划变成读历史。
         */
        let recent = ''
        try {
            const hist = this.budget.history
                .filter((m) => (m.role === 'user' || m.role === 'assistant') && typeof m.content === 'string')
            // 最后一条是刚推进来的当前输入，排除掉
            const prev = hist.slice(0, -1).slice(-4)
            if (prev.length) {
                recent = '\n最近对话：\n' + prev.map((m) =>
                    `${m.role === 'user' ? '用户' : '助手'}：${String(m.content).replace(/\s+/g, ' ').slice(0, 100)}`
                ).join('\n') + '\n'
            }
        } catch { /* 没有历史就只按当前需求规划 */ }

        const ask = `${ctx}${recent}\n需求：${userInput}\n\n` +
            (readOnly
                ? '当前为 Chat 只读模式（禁止修改表格）。用不超过 3 行说清分析思路：看哪块数据、怎么核对计算、注意什么。'
                : '用不超过 3 行说清打算怎么做：先看哪块数据、按什么方法做、有什么风险。') +
            '一行一句，不写公式细节，不逐格描述。只输出计划，不要执行，不要客套。'

        let text = ''
        /** 推理模型在规划调用里吐的内心独白：只缓存，不逐字上屏 */
        let reasoning = ''
        try {
            /*
             * 规划也走流式：思考块一出现就开始往里滴字。
             *
             * 非流式时 `thinking_start` 之后要干等整段计划（常见 3~8 秒），
             * 面板上只有一个转圈，看起来像卡住 —— 这也是「初次思考没有流式输出」
             * 的直接原因。maxTokens 一并压到 220，从物理上卡住篇幅。
             */
            const resp = await chatCompletionStream({
                config: { ...this.config, maxTokens: Math.min(220, this.config.maxTokens || 220) },
                messages: [
                    {
                        role: 'system',
                        content: readOnly
                            ? '你是只读表格分析计划者（不改表）。只输出极简计划：最多 3 行，每行一句话，不展开细节。'
                            : '你是表格操作的计划者。只输出极简计划：最多 3 行，每行一句话，不展开细节。'
                    },
                    { role: 'user', content: ask }
                ],
                onText: (t) => {
                    text += t
                    this.onEvent({ type: 'thinking', delta: t })
                },
                onReasoning: (t) => { reasoning += t },
                signal
            })

            /*
             * 正文才是计划本身。
             *
             * 早期用 extractReasoning() || content，对带 reasoning_content 的模型
             * （如 deepseek-v4.1-flash）取到的是内心独白：「嗯，这里要不要…」，
             * 既长又不像计划。只有正文为空时才回落到缓存的推理内容。
             */
            text = String(text || resp?.content || '').trim()
            if (!text) {
                const fallback = String(reasoning || resp?.reasoning || '').trim()
                if (fallback) {
                    /*
                     * 规划调用的 220 token 很容易被推理模型的思考吃光，
                     * 于是正文为空、只剩几万字的内心独白。
                     *
                     * 以前把整段原样推上屏：用户看到一大片「嗯，我需要先看看…」，
                     * 既不是计划，也把面板刷爆（真机上「思考特别长」多半是这里）。
                     * 现在只取最后一段（结论通常在末尾），压到 3 行以内，
                     * 并明确标注这是「思路片段」而不是计划。
                     */
                    const tail = fallback.slice(-400)
                    const lines = tail.split(/\n+/).map((s) => s.trim()).filter(Boolean).slice(-3)
                    const brief = lines.join('\n').slice(0, 240)
                    if (brief) {
                        this.onEvent({ type: 'thinking', delta: `（未产出计划，以下是思考末尾片段）\n${brief}` })
                        // fallback=true：这段是内心独白，不是计划，别进历史
                        return { text: brief, fallback: true, metrics: resp?.metrics || null }
                    }
                }
            }
            return { text, fallback: false, metrics: resp?.metrics || null }
        } catch {
            // 规划失败不该阻断主流程；已经流出去的部分照常留着
            return { text: text.trim(), fallback: false }
        }
    }

    /**
     * 流式单轮调用，把增量文本转成标准响应结构。
     *
     * @param {object} opt
     * @param {number} [opt.maxTokens] 覆盖本轮输出上限（思考吃光预算后重试时翻倍）
     */
    async _streamOnce({ messages, tools, signal, maxTokens, onBeforeText }) {
        return await chatCompletionStream({
            config: maxTokens ? { ...this.config, maxTokens } : this.config,
            messages,
            tools,
            signal,
            onText: (t) => {
                if (t && typeof onBeforeText === 'function') onBeforeText()
                this.onEvent({ type: 'text', delta: t })
            },
            // 推理模型的思考增量与规划共用同一个「思考」通道
            onReasoning: (t) => this.onEvent({ type: 'thinking', delta: t })
        })
    }

    /**
     * 手动触发上下文压缩：将较早的对话轮次折叠为结构化摘要（可选 LLM 生成，失败回退规则提炼）。
     * @param {object} [opt]
     * @param {number} [opt.keepTurns=2] 保留最近多少轮原文
     * @param {boolean} [opt.useLLM=true] 是否优先调用模型生成结构化摘要
     * @param {AbortSignal} [opt.signal]
     */
    async compact(opt = {}) {
        if (this._busy) {
            const err = new Error('当前有任务正在执行，请完成后再压缩上下文')
            err.code = 'EBUSY'
            throw err
        }
        const before = this.budget.breakdown()
        const keepTurns = Number.isFinite(opt.keepTurns) ? Math.max(1, Math.floor(opt.keepTurns)) : 2
        const anchor = this.budget.history.findIndex((m) => m.role === 'user')
        const firstDrop = anchor >= 0
            ? (this.budget.history[anchor + 1]?.role === 'assistant' ? anchor + 2 : anchor + 1)
            : 0
        const avail = Math.max(0, this.budget.history.length - firstDrop)
        let dropCount = Math.max(0, avail - keepTurns * 2)
        if (dropCount % 2 === 1 && dropCount > 1) dropCount -= 1

        if (dropCount <= 0 && this.recap.length <= 15 && this.turns.length <= 6) {
            return {
                compacted: false,
                reason: '当前上下文已经很精简，无需压缩',
                before,
                after: before,
                savedTokens: 0,
                droppedMessages: 0,
                usedLLM: false
            }
        }

        const toFold = dropCount > 0 ? this.budget.history.slice(firstDrop, firstDrop + dropCount) : []
        let summary = ''
        let usedLLM = false

        if (opt.useLLM !== false && this.config?.apiKey && toFold.length > 0) {
            try {
                const lines = toFold.map((m) => {
                    const who = m.role === 'user' ? '用户' : '助手'
                    return `${who}：${clipLine(m.content, 240)}`
                }).join('\n')
                const recapBlock = this.recap.slice(-20).join('\n')
                const req = [
                    '请将以下历史对话与表格操作压缩成结构化工作记忆（严格控制在 800 字以内，只写明确事实）：',
                    '【目标与范围】',
                    '【已确认口径与约束】',
                    '【已完成修改】',
                    '【待处理/未决事项】',
                    this.memorySummary ? `\n已有前序摘要：\n${this.memorySummary}` : '',
                    `\n待折叠对话：\n${lines}`,
                    recapBlock ? `\n操作纪要：\n${recapBlock}` : ''
                ].filter(Boolean).join('\n')

                const resp = await chatCompletion({
                    config: {
                        ...this.config,
                        maxTokens: Math.min(600, Number(this.config.maxTokens) || 600),
                        temperature: 0.1,
                        timeoutMs: Math.min(25000, Number(this.config.timeoutMs) || 25000)
                    },
                    messages: [
                        { role: 'system', content: '你是会话记忆压缩器。只提炼客观已确认的信息，不要臆测，不要寒暄。' },
                        { role: 'user', content: req }
                    ],
                    signal: opt.signal
                })
                const content = String(resp?.choices?.[0]?.message?.content || '').trim()
                if (content) {
                    summary = content.slice(0, MEMORY_SUMMARY_CHARS)
                    usedLLM = true
                }
            } catch { /* 回退规则摘要 */ }
        }

        if (!summary) {
            summary = buildRuleSummary(this.memorySummary, toFold, this.recap.slice(-15))
        }

        if (dropCount > 0) this.budget.history.splice(firstDrop, dropCount)
        this.memorySummary = summary
        if (this.turns.length > 6) this.turns = this.turns.slice(-6)
        if (this.recap.length > 15) this.recap = this.recap.slice(-15)

        this.budget.parts.delete('toolHistory')
        if (this.memorySummary) this.budget.set('memory', this.memorySummary, { pinned: false })
        else this.budget.parts.delete('memory')

        this._sessionToolNames.clear()
        this._sessionToolMode = null
        this._lastSentCtx = ''
        this._lastSentSkillSig = ''
        this._recapSentIdx = 0
        this._contextDirty = true
        this._compactions += 1

        const after = this.budget.breakdown()
        return {
            compacted: true,
            usedLLM,
            before,
            after,
            savedTokens: Math.max(0, before.total - after.total),
            droppedMessages: toFold.length,
            summary: this.memorySummary
        }
    }

    /** 当前上下文占用明细。 */
    usage() {
        return this.budget.breakdown()
    }
}

export { BASE_SYSTEM_PROMPT, shrinkToolHistory, TOOL_HISTORY_CHARS }
