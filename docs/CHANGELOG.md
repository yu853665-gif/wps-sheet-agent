# 演进记录与实测踩坑志（CHANGELOG）

本文件归档自原 `README.md` 的历轮真机实测记录、WPS COM 踩坑与 Harness 修复明细（完整保留，供排障与架构复盘查阅）。核心使用说明请见 [README.md](../README.md)，REST 接口文档请见 [docs/API.md](./API.md)。

---

## [Unreleased] - 2026-12-27（安全加固、可靠性与可维护性三大批整改）

### P0 安全加固（第一批）
- `GET /config` 真脱敏、`POST /config` 移出 `AUTH_EXEMPT` 并支持字段校验与密钥保留；新增 `useSavedKey: true` 同源校验代管。
- 默认生成持久化随机 Bearer Token（`agent-token`，`0600`）；收窄 `AUTH_EXEMPT`；未鉴权 `/health` 仅返回最小存活字段；`timingSafeEqual` 常量时间比对。
- WebSocket `/bridge` 增加 Origin 白名单校验、`maxPayload`（8MB）与 `pending` 队列上限（64）。
- `/llm/chat` 增加 SSRF 防护（硬拦云元数据/link-local，默认拦截私网 LAN，防自身端口回环）、上游超时与非流式 4MB 响应上限。
- 移除 `createToolRunner` / `createWordToolRunner` 裸 `...ops` 展开，限制 `window.sheetApi` / `window.wordApi` 只读子集；导出写文件操作移出只读集合；`daemon.js stop` 增加项目进程身份校验。
- 新增 `.github/workflows/ci.yml`（GitHub Actions `lint` + `build` + 全套测试门禁）；对齐 `README.md` / `docs/GUIDE.md` / `docs/API.md` / `SKILL.md` 口径。

### P1 正确性与韧性（第二批）
- 幻觉拦截升级：新增 `collectSucceededToolCalls` 与 9 类具体动作的 `CLAIM_ALIGNMENT_RULES` 宣称-工具对齐校验（跳过否定语境）。
- 动态上下文游标改为首轮 LLM 成功后提交，无工具失败回滚悬空 `user` 消息，有工具中途中断补齐 `assistant` 占位。
- `llm.js` 结构化错误（`status`/`code`/`retryable`/`retryAfterMs`）、429/5xx 指数退避重试，以及 SSE 流异常 `reader.cancel()`。
- Sheet `batch` 未开启事务显式返回 `transaction: { enabled: false }`；Sheet/Word/REST 三处 `batch` 均执行前预检禁止嵌套；Word `batch` 修复首步半改抛错漏回滚；向模型收回 `skipUndo` 与破坏性工具 `backup: false`。
- `serveStatic` 增加 `decodeURIComponent` / `\0` / 敏感文件黑名单 / `realpathSync` 符号链接越界拦截，且令牌注入仅限本机回环；`/admin` 支持 `Token` 手填与 `#token=` 解析。
- 修复全部根 `.bat` 脚本的 `pause` 覆盖 `%errorlevel%` 问题，优先使用 `npm ci`；`docs/API.md` 补齐全部 **103** 路由分类索引。

### P2 可维护性与诊断（第三批）
- 抽出双宿主共享模块 `src/core/common.js`（`codedError` / `toBgr` / `isValidColor` / `fromBgrToHex` / `assertKnownArgsFromSchemas` / `safeStorage*` / `createRecoveryCatchTracker`）；清理死代码 `CHANGE_TOOLS`、`last_row`/`last_column` 与未使用导入。
- `budget.js` 升级按码点计算 CJK 扩展 B–G、假名与韩文 token 权重；新增 `resetCalibration()`（切换模型自动重置倍率）；修复 `truncateToolResult(undefined)` 抛错与超限兜底返回合法 JSON。
- 无环 DAG 模块化拆分：`word-tools.js` → `word-tool-schemas.js`、`sheet/read.js` → `sheet/profile.js`、`sheet/write.js` → `sheet/sheet-ops.js`、`server/server.js` → `server/{static,guardian}.js`，并拆分 `SheetAgent.send()` 巨型方法。
- 新增 `src/core/tool-registry.js` 单一真相源工具注册表与 `verifyToolRegistryConsistency()` 一致性校验（补齐 4 个缺失的 `describeChange` 文案）。
- 关键恢复路径（`batch-tx.js`、`checkpoint.js`、`backup.js`、`word/doc.js`）接入 `createRecoveryCatchTracker()` 分级透出 `swallowedErrors` 与 `restoreWarnings`。

## [1.0.1] - 2026-12-25

- 工程瘦身与 GitHub 发布就绪：拆分 `README.md` 与 `docs/GUIDE.md`、嵌入 4 张 16:9 JPG 展示图、合并 `bench/deep-read.mjs`（423 项）与 `bench/multi-book.mjs`（166 项）为子进程隔离套件、精简发布打包脚本 `pack-release.py`。

## [1.0.0] - 2026-12-24

- 首个双宿主公开发布版本：WPS 表格（ET）45 工具 + WPS 文字（Word）38 工具 = 83 工具、四层上下文压缩、FactLedger 事实账本、存档中心与对话级回退。

---

## 第二十一轮：工程瘦身与核心巨石文件无环拆分

- **清理冗杂与公共底座收口**：删除一次性旧脚本 `server/auto-rebuild.mjs` / `server/rebuild-rank.mjs`；抽出 `server/utils.js` 统一 8 个服务端脚本的 PID/探活/原子写 JSON 工具函数；抽出 `src/core/http-client.js` 统一 `checkpoints.js` 与 `session.js` 的 HTTP 客户端；精简 `pack-release.py` 默认用户包（排除 `scripts/`、`types/`、`doctor.js`、`pack-release.py`、`server/{selftest,verify,fakewps}.js`）；收敛 `src/core/` 下 74 处仅内部使用的无用 `export`；将历史迭代志归档至 `docs/CHANGELOG.md`。
- **五大核心巨石文件模块化拆分（严格无环 DAG，100% 导出向后兼容）**：
  1. `src/core/sheet/write.js`（4,240 → 2,941 行）→ 拆出 `src/core/sheet/backup.js`（动态数组公式/快照备份/还原）与 `src/core/sheet/format.js`（样式/合并/边框/条件格式/冻结/列宽）。
  2. `src/core/agent.js`（3,037 → 2,199 行）→ 拆出 `src/core/agent-guards.js`（幻觉/回执一致性防线与结果摘要）与 `src/core/agent-compaction.js`（四层微压缩/历史裁剪/规则摘要）。
  3. `src/core/tools.js`（2,823 → 800 行）→ 拆出 `src/core/tool-schemas.js`（43 工具 Schema 与按意图筛选）与 `src/core/batch-tx.js`（批处理参数解析、结果打包与 cells/full 事务回滚引擎）。
  4. `src/ui/taskpane.js`（2,399 → 2,153 行）→ 拆出 `src/ui/welcome-view.js`、`src/ui/selection-bar.js`、`src/ui/doc-status.js`。
  5. `server/selftest.js`（6,265 → 76 行调度器，支持 `--only <过滤词>`）→ 拆为 `tests/unit/01-sheet-core.mjs` ~ `05-harness-audit-latest.mjs` 五个领域测试套件。

---

## 历轮表格实测与内核演进（第 2–20 轮）

## 公式语义的三个坑（第二轮实测暴露，已修）

这三条都属于「工具回报成功、结果却是坏的」，比直接报错更伤人，所以单独记一笔。

### ① 错误值读回是 null，不是 `#DIV/0!`

WPS 的 `Range.Value2` 读错误格返回 **null**，和「空格子」完全无法区分；
错误文案只在 `Range.Text` 里。早期实现只读 Value2，于是 `=1/0` 写进去、
读回来是空，模型据此判断「公式没生效」或「这列没数据」，接着算出一串看似正常的数。

现在的做法（`patchErrorCells`）：值模式下若矩阵里存在空格子，
就对同一区域**整块补读一次 `Text`**（一次跨进程调用，不是逐格），
把 `#DIV/0!`、`#N/A`、`#NAME?`、`#VALUE!`、`#REF!`、`#NUM!`、`#NULL!`
映射成文本；同时兼容部分版本直接返回负整数错误码的情况。
命中后 `read_range` 会额外给出 `errorCells: ["A1=#DIV/0!"]`。

配套：`recalculate` 原本只在用户说「重算/刷新」时才加载，
现在进了**常驻工具清单** —— 真实触发场景恰恰是模型自己读到空值后想验证，
而那时它已经被关键词裁剪掉了。

### ② 写入后不重算，同一轮读不到值

`fill_formula` 因为内部切了手动计算再统一 `Calculate()`，写完能立刻读到值；
`write_range` 却没有这一步，于是「同一 batch 里写完立刻读」拿到 null，
隔一轮再读才有数 —— 同一种操作两种时序，模型只能靠试错。

现在 `write` 写完公式会主动 `Calculate()`，并在回报里给
`recalced: true` 与 `settled: {probed, blankAfterCalc, errors?}`，
让「写了 → 算了 → 值是多少」在同一轮闭环。

### ③ `{colLetter}` 只是列字母，不含行号

模板 `=B{row}*{colLetter}` 填到 F2:H4，实际生成的是 `=B2*F` ——
`F` 没有行号，WPS 不报错，只是把整列结果算成空值。

现在 `fill_formula` 在**模板层**就拦住这种写法（`assertColLetterUsable`）：
`{colLetter}` 后面必须紧跟 `{row}`、行号数字或 `$`，否则直接报
`EFORMULA` 并给出两种正确写法。填充是靠 `Range.Formula` 整块写的，
所以不会留下半张坏表。

| 想要 | 写法 |
|---|---|
| 本行本列的完整地址（F2） | `{cell}` |
| 本行 + 指定列（H6） | `{colLetter}{row}` |
| 固定行、逐列变化（`F$2`） | `{colLetter}$2` |

---

## 第三轮实测：静默错行与「看起来成功」（已修）

这一轮的问题有个共同点：**操作确实执行了，但结果是错的，而回报说一切正常**。
比报错更难查，所以修法统一是「要么拦住，要么把真相写进回报」。

### 区域完整性：只给一列排序会把整行拆散

`sort_range B8:B11` 只排 B 列，A/C/D 原地不动 —— 排完「组」和「值」就错位了，
而且当时还回报 `verified:true`。现在：

- 区域会先向外扩成**连续数据块**（逐行逐列看外侧有没有非空格），按整行排序；
- 回报 `expandedFrom` / `expandedTo` / `expandNote`，明确说扩了什么；
- `verified` 改成**真校验**：既要求按键有序，也要求排序前后「每行的值组合」多重集一致，
  两项都过才给 `true`，否则连同 `warning` 一起给出。
- 排序默认方向改为**升序**（原来默认降序，传了 `column` 不给 `order` 会得到相反结果）。

### 覆盖、自引用、区域漂移

- `fill_formula` / `write` 覆盖非空格会回报 `overwritten` + `overwrittenSamples`；
- 公式引用自身（含落在引用区域里）直接报 `EFORMULA` —— 循环引用在 WPS 里不报错，只会算出 0；
- 整块区域型公式（`=SUM(C2:C5)`）下移时给 `rangeShift` 提示；
  要「每行都引用同一块数据」传 `anchor:true`，先把引用锚成绝对地址再填。

### 空值与口径

- `paste_values` 的真空保持真空（写 `null` 而不是 `""`），并回报 `blankCells`、`cells` 只数非空格；
- `read_range` 空值统一为 `null`（以前同一张表两种读法会得到 `null` / `""` 两种结果）；
- `profile_range` 表头统一排除并回报 `headerRow`，`topN` 严格生效（并列用 `tieOverflow` 说明），
  同值异型标 `typeMixed`，支持 `header:false`；
- 浮点按 12 位有效数字收敛：`311.90999999999997` → `311.91`。

### 参数与批量

- 未知参数直接报 `EARGS` 并列出可用参数（以前静默忽略，用户以为改了口径）；
- `batch` 默认 `stopOnError:false`（出错继续），收尾给 `ok` / `failed` 汇总；
- `write_range` 单格收到数组时按形状自动扩区（文档一直这么承诺，实现却报 ERANGE）；
- `format_range` 回报 `applied` / `skipped` 列表，条件格式回规则原文；
- `inspect_sheet` 改成真正的概览：列名、类型、空值数、去重数、样本，不再整块灌原始值。

## 第四轮实测：不可逆操作、抽样与「筛选导出」（已修）

这一轮的起因是一次真实事故：在 4986 行的表上直接 `sort_range`，
辅助列公式被固化、原行序彻底丢失，而回报里只有一句 `formulasFrozen`。
问题不在「没提示」，而在**动手前没有留退路**。

### 破坏性操作自动快照

`sort_range` / `paste_values`（原地）/ `remove_duplicates` / `manage_sheet delete` /
`insert_delete delete` 在动手前会把原区域复制到一张新表：

```
_备份_<源表名>_<月日-时分秒>        # 例如 _备份_毕业生明细_1206-193012
```

- 用 `Range.Copy` 原生复制，几千行一次调用完成，**公式和格式都保留**（不是只存值）；
- 每张源表最多保留 3 份快照，更早的在能静默删表时清理；删不掉就留着，绝不弹框卡住请求；
- 备份后会把**活动表还原**回操作前那张 —— 新建工作表默认会激活，
  不还原的话紧接着「不带表名」的读写全都会落到备份表上（e2e 里踩过）；
- 回报里带 `backup: {sheet, address, rows, cols, cells}` 和 `backupNote`；
- 确认不需要备份时传 `backup:false`，回报会明确写 `backupSkipped`，不会装作备过；
- 备份失败**直接中止操作**（`EBACKUP`），不会「删了才发现没备份」。

跨表 `paste_values` 只备份**目标区已有内容**的区域；目标为空时不制造空备份表。

### `filter_to_sheet`：条件筛选 → 静态副本

以前「筛出某个学院的学生另存」只能加辅助列 → 排序 → 按行号引用，
既固公式又破坏原表。现在一步完成，源表一个格子都不动：

```js
filter_to_sheet({
  source: '毕业生!A1:H4987',
  filter: '学院="计算机" && C2>=3',      // 列可写字母或表头名
  target: '计算机学院',                  // 不存在则新建
  columns: ['姓名', '学号', 'GPA']       // 可选，默认全部
})
```

条件语法（够用且好解释）：

| 写法 | 含义 |
|---|---|
| `C2>=60`、`D2<3.5` | 数值/文本比较（空值一律不匹配大小比较） |
| `学院="计算机"`、`GPA>=3` | 左侧可以写表头名；带数字的才是列引用 |
| `备注 contains "定向"` | 也支持 `startsWith` / `endsWith` / `not contains` |
| `备注 is blank` / `is not blank` | 空值判断 |
| `A条件 && B条件`、`A条件 || B条件` | `&&` 优先；不支持括号，复杂逻辑分两次导 |

回报 `scanned / matched / skipped / columns / cells`；
目标表已有内容会先备份再覆盖；目标表**不能是源表本身**（会直接报错，
早期把它当成本表地址解析，结果一次「导出」把源表清了）。

### 写入类回报：请求 / 实际 / 截断

`write_range`、`fill_formula`、`fill_series`、`paste_values` 统一带：

```json
"requested": { "rows": 183, "cols": 7, "cells": 1281 },
"written":   { "rows": 183, "cols": 7, "cells": 1281 },
"truncated": false
```

超过单次上限（20000 格）不再抛错，而是**填到上限为止**并给出：

```json
"truncated": true, "remainingRows": 66,
"nextAddress": "数据!A119:G184"
```

用户不用再猜「上限是多少、我该切几段」。

### 抽样必须写在明面上

`inspect_sheet` 的回报新增：

| 字段 | 含义 |
|---|---|
| `sampleRows` | 实际参与统计的行数 |
| `dataRows` | 区域内数据行总数 |
| `sampled` | 是否只看了样本 |
| `sheetRows` / `sheetNote` | 整张表实际用到第几行（区域给小时提示「表比样本大」） |

样本不完整时 `note` 会明确写「统计只基于前 N 行样本（全表 M 行）」，
并建议改用 `profile_range` —— 避免再次出现「以为表不大，直接排序」的误判。

### 排序语义不再含糊

`sort_range` 的 `sorted` 容易被读成「排了几行」，新增：

- `sortKeys`：排序键个数（原 `sorted` 保留兼容）
- `rowsSorted`：实际排序的数据行数
- `cellsMoved`：移动的单元格数
- `distinctKeys`：主键有多少个不同取值
- `tiedRows`：键值并列所涉及的**总行数**（不是「只排了这么多行」），配 `tiedNote` 说明

## 第五轮：省轮次（一次说清，别让人重跑）

一次工具调用没把话说清，就要多跑一整轮 —— 而每一轮都要把整段历史重发一遍。
这一轮只做一件事：**让报错和回报自带「你传了什么、错在哪、下一步怎么改」**。

### batch：空参数与漏包数组

| 情况 | 过去 | 现在 |
|---|---|---|
| 忘了 `operations` | 「必须是非空数组」+ 正确示例 | 回显 `实际收到：undefined（没有 operations 字段）` |
| 传了 `[]` | 同上 | 回显 `[]（空数组）` |
| 只传一个 `{tool,args}` | 报错，白跑一轮 | 自动包成 1 步执行，并回 `autoWrapped + autoWrapNote` |
| 把 tool/args 摊在根上 | 报错 | 同上（按 1 步执行） |
| operations 是 JSON 字符串 | 报错 | 能解析就先结构化 |

schema 侧同步收紧：`minItems: 1`、每项 `required: ["tool","args"]`，
让不合规的调用在模型侧就被约束，而不是发到后端再拒。

### 三维数据：报错要指到格

以前只回 `不支持写入 [object Array]` —— 11×11 里哪一行嵌了数组全靠猜。

```
[ESHAPE] 数据形状不对：期望 11 行 × 11 列的二维数组，
实际第 3 行第 2 列是数组（数据是三维的）（位置 汇总!B5）。
```

`ESHAPE` / `EARRAY` 归入「不可重试」：同一份参数再调一次结果一样，
必须先改参数。非数组的「行」（会被 toRect 静默丢掉）也在这里拦下。

### 跨簿：写到哪本必须说清

- 目标簿 ≠ 当前活动簿 → `bookWarning`（并在面板过程卡直接显示）
- 地址不带 `[簿名]` 且别的簿里有同名表 → `ambiguousSheet`，含
  `alsoIn` / `usedBook` 与正确写法 `[工作簿(2).xlsx]汇总!A1`
- 读空表 / 空区域 → `empty: true` + `emptyNote`，明确「不是读取失败」

### 备份表折叠

`_备份_*` 是排序/去重前的自动快照，不该混进「有哪些表」：
`list_sheets` 的 `sheets` 只给业务表，备份单独放 `backupSheets` / `backupCount`，
`allSheets` 保留全量供事务判断「哪些表是本次新建的」。上下文里只留一句
「已折叠 N 张备份表」。

### 截断字段统一

`read_range` / `write_range` / `fill_formula` / `profile_range` / `format_range`
统一用：`truncated`、`nextAddress`、`nextOffset`（分页时）、`truncatedNote`。
不再出现「读用 offset、写用 nextAddress、统计用 sampled」三套说法。

### 事务边界、易失函数、可重放

- `transaction:true` 的回报里新增 `uncoveredSteps`：格式/筛选/冻结这类
  「改了但抓不到快照」的步骤逐个点名，避免 `rolledBack:true` 被读成「整批还原」。
- `write_range` / `fill_formula` 写完统计易失函数（`INDIRECT`/`OFFSET`/`NOW`…），
  回报 `volatile: {count, names}` + 一句「全簿重算会变慢」。
- 每次工具调用带 `runId`；batch 失败步骤回 `replay: {step, tool, args, hint}`，
  参数过大时退化为 `argsSummary`，下一轮改一个字段即可重发。

## 第六轮：代码梳理与精简（零行为变更）

目标不是「删功能」，而是把重复实现收成一处、把错位的注释归位。验收标准是
**代码行逐字不变**，只允许「同一段逻辑换个地方住」。

做法与收获：

1. **空值判断统一**：`isBlankValue()` 早就存在，但仍有 13 处手写
   `v === null || v === undefined || v === ''`、4 个局部 `isBlank` 副本。
   全部改为调用同一函数 —— 这种重复最危险：改一处忘了另一处，
   就会出现「有的工具认为 0 是空、有的不认为」。
2. **抽出 9 个共用件**（原来各自抄一遍）：
   `countOccupied`（write / fill_formula 的覆盖统计）、
   `bookHead`（4 个写类工具的跨簿回报头）、
   `shrinkToUsed`（read / fill_formula / clipToUsed 的整列收缩）、
   `capToFillLimit` + `fillLimitTail`（两个填充工具的截断）、
   `volatileTailOf`（易失函数提示）、`applyCondStyle`（两个条件格式分支）、
   `splitBackups`（4 处「备份表折叠」）、`rejectCall`（3 个拒答分支）。
3. **`dedupeReads` 两遍循环改倒序单遍**：从后往前，「第一次遇到的 key」
   就是最新那次，语义不变、少一半代码。
4. **删零引用**：`ContextBudget.drop/remaining`、`sheetTolerant` 包装、
   `PLUGIN_VERSION`、测试里的 `wsT` / `mrOut`。
5. **修 4 处注释错位与 4 处重复 JSDoc**：`manageSheet` / `read` / `readMatrix` /
   `fillFormula` 的文档被后来插入的常量挤到了 100 行以外；`clipLine` /
   `dispatch` / `runOne` / `updateUsage` 各有一份旧 JSDoc 留在上面。
   这类问题不影响运行，但会让人（和模型）读错函数职责。
6. **压缩叙事型注释**：保留「结论 + 一条原因」，删掉「试了几次、当时怎么错」
   的过程细节。代码行数不变，注释减少约 320 行。

结果：`sheet.js` 5575 → 5348 行、`agent.js` 1974 → 1919、
`tools.js` 1291 → 1278，四个文件合计 -322 行；重复 4 行块 21 → 3
（剩下的是 `numToCol` 跨进程无法共享、两处参数摘要显示口径不同）。
**测试 509 + 163 + 173 = 845 项全过，代码行与精简前逐字一致。**

## 第七轮：真模型实测三轮迭代（分组聚合、公式归因）

这一轮换了不必开 WPS 的跑法：`harness-local.mjs` 用内存替身提供表格层，
其余（agent / tools / 提示词 / 真模型）完全一致。换来可重复的实验条件 ——
同一份数据、同一组任务，改完再跑就能对比。

### 第一轮：没有「分组聚合」，模型自己建临时表

任务：按学院统计人数与平均 GPA，建表、排序、加粗、两位小数。

实测 23 次调用 / 108 秒 / **轮次耗尽**，最终回答是一串
`profile_range({"address":"_tmp计算机!E1:E241"...` 的调用流水账，
还留下 5 张 `_tmp<学院>` 垃圾表。根因很清楚：`profile_range` 只能对单列给频次，
没有「按 A 分组算 B」的能力，模型只能「建临时表 → 筛选 → 再画像」手工拼。

改法：给 `profile_range` 加参数（不新增工具，避免模型在两个画像工具间犹豫）：

```js
profile_range({
  address: "学生信息!A1:H1201",
  groupBy: "学院",                                  // 或 ["课程","学期"]
  aggs: [{column:"GPA", fn:"avg", digits:2, as:"平均GPA"},
         {column:"学号", fn:"count", as:"人数"}],
  sortBy: "平均GPA", sortDir: "desc"
})
```

返回 `groupCount / groups / coverage`，并默认给 `table`（首行表头，可直接当
`write_range` 的 `value`）。同一任务改成 **5 次调用 / 20 秒**完成。

### 第二轮：多列分组与透视

任务：每个「课程」在每个「学期」的平均分和人数，做成二维表。

单列分组不够用：它先用单列拿课程、再单独画像学期、然后两次 8 步 batch 写
`AVERAGEIFS`、反复 `recalculate` 与回读，20 次调用没算出来。

改法：`groupBy` 接受数组；**两列分组时自动附 `pivot`**（行=第一列、列=第二列、
空位 `null`），模型直接拿 `pivot.table` 写表。
同时补了两处容错：
- 模型会把数组序列化成字符串传（`groupBy: '["课程","学期"]'`），自动 `JSON.parse`；
- `sortBy` 接受分组列名 / 列字母 / 序号 / 函数名 / 聚合别名，全部映射到 `key`。

### 第三轮：公式算不出时，别把锅甩给用户

实测里模型写 `AVERAGEIFS`，替身环境不支持 → 读回空白 → 反复重算与回读 →
最后**留一行空公式**、手填一个估计值 `3000`，并在回答里说「你的表算不出」。

改法（`settled` 增加两个归因字段）：
- `unsupportedFunctions: ["AVERAGEIFS"]` —— 只对 `#NAME?` 生效；
- `blankFormulaCells: {count, samples}` —— 有公式但算完是空。

配套文案明确三件事：**这不代表用户的表格有问题**、不要留空公式、不要用估计值
填充；按维度汇总改用 `profile_range({groupBy,aggs})` 算完写静态值。
`profile_range` 的描述里也加了一条硬规则：「『每个X的Y』先用它，别搭
SUMIFS/AVERAGEIFS 交叉表」—— 纠偏要么在选工具之前，要么就晚了。

### 效果（同一份数据、同一批任务）

| 任务 | 改前 | 改后 |
|---|---|---|
| 按学院统计（一维） | 23 次 / 108s / 未完成 / 5 张垃圾表 | 5 次 / 20s / 完成 |
| 课程×学期交叉表 | 20 次 / 162s / 公式算不出 | 14 次 / 118s / 完成（静态值） |
| 排序 + 取前三 | — | 10 次 / 30s / 完成 |

另加两处体验修正：轮次只剩 1 轮时提前提醒「不要再做验证性读取」；
轮次耗尽时的收尾从「工具名 + 半截 JSON」改成「已完成的改动」人话摘要
（只列有副作用的调用，读一百次表不算进展）。

测试 520 + 163 + 173 = **856 项全过**。真机 `real.mjs` 未跑：实测期间 WPS 加载项
未连接，本轮验证都在替身 + 真模型上完成。

## 第八轮：真机跑通后暴露的四处缺口

加载项接上之后（`clients:1`），`real.mjs` 54 项一次全过。但**契约测试过 ≠ 真模型能干活** ——
把 harness 切到真机，第一个任务就撞了四个在替身上永远看不到的问题。

### ① `profile_range` 在 REST 通道上根本不存在

模型第一轮就收到 `sheetApi.groupSummary is not a function`。原因很实在：分组聚合只注册在
加载项的 `bridge.js`（面板内直接调 `sheet.js`），REST 侧只有 `/api/profile`，没有聚合。
于是模型退化成「读整表 → 手写 COUNTIF/AVERAGEIF」，5 次调用 30 秒。

修法是补一条链路而不是补一份实现：`bridge.js` 加 `group_summary` op → `server.js` 加
`POST /api/group-summary` → `harness.mjs` 加代理。三条路走的是同一份 `sheet.js`，
不会出现「面板算 3.00、脚本算 2.99」。

### ② 系统提示里的表清单是 `[object Promise]`

`buildSystemPrompt` 里是 `ctx = this.sheetApi.context()`，不会 await；harness 的代理是
`async`，于是【当前工作簿】整段变成 `[object Promise]`。模型读到这行不知道有哪些表，
**每轮开头都先盲调一次 `list_sheets`**（4~5 秒）。

`workbookInfo()` / `context()` 改成同步快照（`bookCache` / `ctxCache`），每次 REST 调用后
`refreshBook()` 刷一次，两次往返 ~40ms。顺带踩到一个坑：`/api/context` 只注册了 POST，
刷新时不带 body 会落到 GET 404 —— 缓存永远是空的，症状和没修一样。

### ③ 知道表多大，却不知道有哪几列

`context()` 原本只说「Sheet1（数据区 A1:F25，25 行 × 6 列）」。模型知道规模，不知道列名，
仍然要先 `read_range` 摸一眼表头。

抽了个 `headPreview(ws, b)`（前 8 列、每格 12 字、最多 6 项，取不到返回 null），
`context()` 里拼成「｜表头：姓名、学院、年级、GPA…」，`list_sheets` 的 `sheetMeta.head`
也改用它 —— 同一件事只写一份，两处口径不会分叉。

### ④ 提示词自己在鼓励盲读

〔工作顺序〕第 2 条原文是「动手前先看清楚。地址不确定就先 read_range（不传 address =
读整张已用区域）」。模型读到的就是「先读一遍整表」，表头写进提示也照读不误。

改成给判据：「上面已写明几行几列、表头是什么 —— 仅为了解结构去读是白花一轮；只有确实
需要某一格的值时才读，且只读用到的行列。」同一处还删了〔数据原则〕里与它重复的一句。

配套把 `groupSummary` 的 `tableNote` 说明白：`table` 就是结果，用户没要求「随源表自动更新」
时直接写值，别改写成公式，也别自行加合计行（实测模型爱加）。

### 效果（真机 + deepseek-v4.1-flash，同一份 24 行数据）

| 任务 | 改前 | 改后 |
|---|---|---|
| 按学院统计人数和平均 GPA | 5 次 / 30.5s / 聚合直接报错 | 3 次 / 13.3s |
| 学院×年级 交叉表 | 20 次 / 162s（上轮） | 2 次 / 15.5s |
| 排序取前三 | 10 次 / 30s（上轮） | 2 次 / 13.2s |

「学×年」这次模型还把 `groupBy` 序列化成了字符串 `"[\"学院\",\"年级\"]"`，被容错逻辑
解析回数组，一次拿到 6 个组合的 pivot —— 上一轮那 20 次调用里，有 8 次是它在为这件事兜圈子。

代价是常驻提示涨了一点：表头让 `system` 从 2575 → 2739（3 张表 +64 token）。表多时按
每表 ~26 字线性增长，12 张表上限约 +240 token。换来的是每个任务少一整轮往返。

测试 **520 + 163 + 174 = 857 项**（新增 1 条契约：系统提示表清单必须带表头），
真机 `real.mjs` **54 项**全过。

## 第九轮：给模型一个计算器

### 为什么需要

实测里模型会「心算一长串小数」：把 8 个 GPA 手动连加，
`2.3+2.67=4.97, +3.04=8.01…` 一路写进思考过程，最后差 0.01。
它也会为了算一个数往表里写公式 —— 留下一个 `=` 开头的格子，用户看到的不是数字，
还得再 `paste_values` 固化一次。

所以需要一个「只算数、不碰表格」的出口：`calculate({expression})`。

### 为什么不是 eval

表达式是模型生成的，属于不可信输入。`constructor.constructor('return process')()`
放在 eval 里就是一条从「算式」直达 Node 权限的路。所以 `src/core/calc.js`
只做词法分析 + 递归下降，运算符与函数名全部来自白名单，全程没有动态代码执行。

测试里专门有一组注入断言，要求这些串**一律被拒、且不返回值**：

```
constructor.constructor("return process")()
process.exit(1)      globalThis          this.constructor
require("fs")        (()=>1)()           1;process
```

### 支持范围（刻意压到「最基本」）

四则、乘方 `^`、括号、百分号 `%`（后缀，`200*5%`=10）、一元负号（`-2^2`=-4）、
`abs round floor ceil sqrt mod pow min max sum avg`、常量 `pi` `e`。
取模走 `mod(a,b)` 而不是 `%` —— `%` 在计算器语境里是百分号，两者混用只会让模型猜。

两处「模型习惯」的容错：
- 全角符号：`（3+4）÷2` 直接算成 3.5，而不是报「不认识的字符」；
- 浮点尾巴：`0.1+0.2` 返回 `0.3` 而不是 `0.30000000000000004`（按 12 位有效数字取整）。
  不处理的话模型会认为自己算错了，甚至把这个尾巴写进单元格。

### 常驻预算怎么腾出来的

加一个常驻工具要 126 token，而常驻当时只剩 12 token 余量（4988/5000）。做法不是提高标准，
是把 `set_formula` 移出常驻：它本质是 `write_range(formula:true)` 的别名，
写类工具已经覆盖，而且它不在系统提示里点名 —— 不会出现「提示让用、工具却没有」。
`recalculate` 保留常驻（它曾因关键词裁剪而消失，有专门的回归断言）。

结果：常驻 **4970 → 4993**，仍在 5000 以内。`filter_to_sheet` 一度试着移出，
被「提示词点名的工具必须常驻」这条断言拦下 —— 它确实出现在提示的排序工作流里，
说明这条断言有用。

### 效果

真机：`用 calculate 算出 3.79、3.78、3.67 的平均值，保留4位小数` →
模型自己写成 `round(avg(3.79,3.78,3.67),4)`，1 次调用 5.7 秒，返回 `3.7467`。

测试 **543 + 163 + 174 = 880 项**（新增 23 条计算器断言，其中 1 条是注入拒绝）。

## 第十轮：预算放宽到 7K

常驻上限从 5000 提到 7000（用户指定）。标准落在 `selftest.js` 的一条断言上，
改的是断言与注释，不是硬上限 —— `TARGET_LIMIT`（100000）和动态裁剪逻辑都没动。

新增的额度没有全用来堆工具，只把「说出来就该做到」的五个放回常驻：

| 工具 | token | 之前为什么被移出 |
|---|---|---|
| `set_formula` | 100 | 只是 `write_range(formula:true)` 的别名 |
| `clear_range` | 91 | 写空被禁止后，清空只能靠它 |
| `copy_range` | 134 | 低频，有「复制/搬移」规则 |
| `insert_delete` | 140 | 低频，有「插删行列」规则 |
| `freeze_panes` | 112 | 低频，有「冻结」规则 |

常驻 **4993 → 5568 / 7000**，22 个工具，余量 1432。

余量故意不塞满：工具越多，模型挑错工具的概率越高。仍按需的几种都是「有更常用的工具
覆盖」或「意图词几乎必然出现」——`inspect_sheet`（`profile_range` + `sheetMeta` 已覆盖概览）、
`auto_fit`/`merge_cells`（美化，随格式词命中）、`find_cells`/`locate_extent`/
`coerce_numbers`/`cleanup_backups`（低频，各有规则）。

真机冒烟：`写个三行小表 + 冻结首行 + 复制到新表` → 3 次调用 20 秒，
`write_range` / `freeze_panes` / `copy_range` 全部按预期执行。
测试 **543 + 163 + 174 = 880 项**全过。

## 第十一轮：合并到底缺在哪

用户的表有个大标题没跨列合并。面板里的回答是「工具不支持 merge，你手动合并吧」——
可 `merge_cells` 明明存在，`real.mjs` 里也测过合并。这不是缺功能，是**报错把模型劝退了**。

真实链路：模型把 `merge_cells` 放进了 `transaction:true` 的 batch 里
（它以为「多步操作合并成一次 batch」+「全成或全不成」是好习惯）。
事务必须拒绝 —— 合并改的是结构，单元格快照还原不了。于是报：

```
transaction 不支持结构操作：merge_cells。这些操作…请拆成单独调用…
```

模型读到的主语是「不支持」，后半句「请拆成单独调用」没给它可执行的东西，于是它放弃了。

三处修法：

1. **报错主语换成工具名，并给出可直接照抄的调用**：
   ```
   merge_cells 不能放进 transaction —— 合并/排序/插删行/去重/筛选导出都会改结构，没有单元格快照可还原。
   把它拿出来单独调一次：merge_cells({"address":"A1:N1"})
   其余步骤可以继续留在 batch 里，去掉 transaction 即可（那些写入本身可重入）。
   ```
2. **系统提示第 3 条把「合并/去重」补进不在事务内的清单**（原来只写了排序/插删行）。
3. **`merge_cells` 加回常驻**。「合并标题」是常见需求，但用户可能只说「标题跨列居中」，
   一个「合并」字都不带 —— 靠关键词命中太脆。常驻 5697/7000。

真机复现：`把[工作簿1]学生绩点表第1行标题合并成跨列单元格并居中` →
4 次调用 21 秒，`merge_cells` 返回 `merged:true`，标题文字未丢。
它还主动发现「表实际是 14 列（A–N），合并到 L 会剩两列」—— 这个观察是对的，
最终按 A1:N1 合并。

测试 **544 + 163 + 174 = 881 项**（新增一条：结构操作被拒时必须给出可重放的调用）。

## 第十二轮：思考上限与「一直报错」的体验

用户看了两处不顺手的地方：思考被截断，以及一个错误反复重试十几轮才停。

### 思考上限 8192 → 16384

推理模型把 `reasoning` 和正文算在同一个 `max_tokens` 里。8192 时真机上出现过
「思考 11328 字、正文只剩半句」——它想完了，但没地方说结论。

改动：
- `DEFAULT_LLM_CONFIG.maxTokens` 4096 → **16384**，配置文件同步；
- 所有 `|| 4096` 兜底值一并改掉（散在 agent.js / llm.js / server.js 三处，
  漏一处就有一条路径仍然用旧值）；
- 「只想不说」的补救上限 `boostTokens` 从 16384 提到 **32768** ——
  否则 base=16384 时「翻一倍」还是 16384，等于没提；
- 上游不支持这么大时**自动折半重试**，并在过程区说明「已自动降到 N」。
  静默降级会让用户以为「放开了但没变化」，这跟没做一样。

面板侧：`THINK_DOM_LIMIT` 2 万 → **4 万**字符。不放宽的话，
一屏思考写到 3 万字，点开只能看到前 2 万 —— 等于界面上没放开。

### 连续失败熔断：3 次就停

截图里模型认定「序号」是列名，可表头里没有这一列，于是 `profile_range` 报 ENOENT、
换个 `aggs` 再试、再报 ENOENT…… 每轮都换一点参数，所以「相同参数才拦」的规则
一次都没触发，一直到第 10 轮还在同一句话上打转。

新增 `FAIL_STREAK_LIMIT = 3`：
- 只统计「连着错」，中间成功一次就清零（那说明它在换路子，不是在打转）；
- `batch` 只在**全失败**时算失败（部分成功说明方向对，只是某步参数不对）；
- 达到阈值时**本轮剩余调用不再执行**，并补齐响应（否则下一轮请求会 400）；
- 收尾文案区分两种停下：参数笔误（原来的「同参数反复调用」）和
  理解偏差（新的「连续 N 次都失败，通常是对表格的理解有偏差」）。
  后者会明说「把正确的表头或区域告诉我」，而不是让用户对着一句 ENOENT 猜。

真机验证：16384 被上游接受（无降级提示），
`用 calculate 算 3.79/3.78/3.67 的平均值` → 1 次调用 5.6 秒，结果 3.7467。

测试 **550 + 163 + 180 = 893 项**（新增 6 条熔断判定单测 + 6 条源码契约）。

## 第十三轮：自测发现假对象把「写完的内容」读成空白

按惯例自测一轮：跑一个多表分析任务（学生信息按学院、课程成绩按课程，汇总成一张表）。
第一次跑出 **12 次调用 / 52 秒**，后半段明显在返工：

```
r3 batch(11 步) → r4 read 汇总 → r5 clear_range 汇总 → r6 write_range 汇总 → r7 batch(10 步)
```

r4 明明读到了正确内容，模型却把整块清掉重写。翻 r8 才看出问题：

```
r8 read_range({"address":"汇总!A1:G6","formula":true})
   → {"empty":true,"emptyNote":"空区域：A1:G6 全部为空白"}
```

**刚写完的常量区，用 formula:true 读回来是空的。**

根因在假对象 `fakewps.js`：单格 `.Formula` 写的是
`cells.get(key)?.formula ?? ''` —— 常量格没有 `formula` 字段（它存在 `value` 里），
于是返回空串。而真实 WPS/Excel 的语义是：**常量格的 Formula 就是它自己的值**。

模型看到「一片空白」的最自然解释是「写入没生效」，于是清空重写。

修法是照抄真机语义：

```js
if (rec.formula !== undefined) return rec.formula      // 公式格：返回 = 开头的原文
return rec.value ?? ''                                  // 常量格：返回值本身
```

**效果（同一任务、同一份数据、同一个模型）**：

| | 前 | 后 |
|---|---|---|
| 调用次数 | 12 | **4** |
| 耗时 | 52s | **16s** |
| 返工 | 读→清空→重写 | 无 |

新流程干净得可以直接念出来：2 个 `profile_range` 并行 → 1 个 9 步 batch（建表+写+格式）
→ 1 次 read 核对。

### 这轮还验了熔断不会误伤

故意给一个不存在的列（「绩点等级」）：

```
r1 ✗ profile_range  [ENOENT] 找不到列「绩点等级」
r2 ✓ write_range    （临时标记）
r3 ✓ clear_range / read_range
```

它**失败一次就改口**，没触发熔断，最后回答「这表没有这一列，表头是…；请告诉我分档规则，
我可以加一列再算」—— 还顺手把临时写的内容清掉了。3 次阈值没有误伤这种一次就更正的路径。

顺带记一笔：这个假对象的缺陷只在 `harness-local` 里存在，真机一直是对的。
但它意味着**此前所有 harness-local 的实验数据都偏悲观**（模型会多跑几轮"确认写入成功"）。
好在那些结论的方向都是对的，只是绝对轮次被高估了。

测试 **554 + 163 + 180 = 897 项**（新增 4 条假对象保真断言）。

## 第十四轮：五轮自测，两个「静默错误」

按顺序跑了五个不同类型的任务，只有第三个翻车，而翻车的根因有两层。

| 轮次 | 任务 | 结果 |
|---|---|---|
| 1 | 美化（加粗/隔行/边框/冻结/列宽） | 2 次 / 13s，数据没动，还主动指出「A 列学号是文本型数字」 |
| 2 | 3000 行筛选导出到新表 | 1 次 / 7s，325 条记录一步到位 |
| 3 | 插一列「绩点等级」并填 A/B/C | **18 次 / 88s，没做完** → 修完 **5 次 / 14s** |
| 4 | 按 GPA 降序 + 加排名 | 6 次 / 21s，还先读了「说明」页了解统计口径 |
| 5 | 纯问答（几张表、几个学院） | 1 次 / 8s，0 次写操作 |

### 第一层：`fill_formula` 没有公式体检

`write_range` 早就有 `settled`（算出来没有、有没有 #NAME?），`fill_formula` 没有。
于是模型填完 60 个公式，拿不到任何结论，只能自己验：

```
r5 read → r6 read(formula) → r7 recalculate → r8 read → r9 read
```

五次读之后它还是不确定，跑到旁边的空列 `H2` 写 `=IF(1=1,"A","B")` 去试函数能不能用，
试完再清掉 —— 又三次调用，还在表上留下了肉眼可见的中间状态。

修法是把 write 里那 110 行体检抽成 `probeFormulaHealth(ws, box)`，
两条写公式的路径共用一份（顺带把 `warning` 文案也统一了）。

### 第二层：假对象根本不会算 IF

体检接上之后仍然不对：模型报「回读到的结果是逻辑值 FALSE」。

因为 `fakewps.js` 的 `evalFormula` **没有 IF 分支**——
`=IF(E2>=3.5,"A",IF(E2>=3,"B","C"))` 掉进比较式，
左边解成 `"IF(E2"`、右边解成 `3.5,"A",IF(...))`，两边都取不到数，
`undefined >= undefined` → `false`。整列显示 FALSE。

模型看到的是「公式算错了」，于是换 IFS、LOOKUP、UPPER(IF(...)) 各种写法，
每一种都同样失败。这是本次最贵的一处：**静默给出错误答案，比报错危险得多**。

三处修法：
1. `evalFormula` 支持 `IF(cond, a, b)`，参数用 `splitArgs` 按**顶层**逗号拆
   （`split(',')` 会把嵌套 IF 拆散），递归带深度上限防爆栈；
2. 不认识的函数一律 `#NAME?`，不再掉进算术分支算出 `false`；
3. `SUM/AVERAGE/...` 的参数拆分也换成 `splitArgs`，嵌套函数不再拆错。

### 第三层（文案）

`settledNote` 原来只说「不必再读一遍验证」。模型于是换个方式验证。
补成「不必再读一遍验证，**也不要另找空列做公式试验**；要核对写法看 preview 就够」。

### 净效果

同一个插列任务：**18 次 / 88 秒 → 5 次 / 14 秒**，且结果正确（A 19 / B 19 / C 22）。

测试 **558 + 163 + 180 = 901 项**（新增 4 条 IF 保真断言）。

## 第十五轮：一个多表任务，四处硬伤

用户在 25 张表的工作簿上跑「10 个专业表的去向汇总」，首轮思考 150 秒、整单 4 分 11 秒。
拆开看，慢的不是模型，是四处本可避免的返工。

### ① 表头预览只到第 8 列

`headPreview` 里写死 `Math.min(b.col2, 8)` 和 `.slice(0, 6)`。那张表 18 列，
要用的列在 I/J/K/L —— 正好在视野外，模型只好一次一次读 `I1:J5`、`I1:J22`、`K1:J22`
去摸表头，单次 20~47 秒。

顺带修了一个更隐蔽的错：原来用 `.filter(Boolean)` 去掉空表头，
**中间空一列会让后面所有列名整体前移一位**，模型据此建的列映射是错的，
而且错得无声无息（算出来的数看着正常）。现在空位保留占位并标列字母（`G:GPA`）。

### ② 十来张表的表头一模一样，却重复了十来遍

25 张表里 10 张部门表结构完全相同。每张重复一遍表头，光这一项就吃掉三四百 token，
而常驻预算有硬上限。现在按「表头签名」合并（比对前先把表名从表头里抹掉，
否则「▍行管 就业分析」这种小标题永远对不上），后面的一律写「表头同第 2 张」。

**上下文 1129 → 977 字符（同时把宽度从 8 列加到 12 列）**，总量 6863/7000。
另加一道字符预算兜底：清单超过 900 字符就收尾成「另有 N 张」，防止「张数 × 列宽」双向膨胀。

### ③ `remove_duplicates` 逐格写回，929 行直接超时

它是唯一一处 `for 行 × for 列` 逐格 `Value2` 的写入路径 —— 929 行 × 3 列 = 2787 次
跨进程调用，真机上撞 15 秒超时（「等待加载项响应超时」），整个去重失败。
其他写入路径一直是整块 `Range.Value2 = matrix`，这里漏了。
现在先花一次读确认「这区里有没有公式」，没有就走整块写；有公式才回退逐格（公式格不能覆盖）。

顺带：`remove_duplicates` 的判重列原来只认列字母和序号，不认表头名 ——
而 `profile_range` 的 groupBy 认。同一个概念两套写法，模型必然试错一轮。现在统一。

### ④ `profile_range` 只认单区域，`topN` 根本没实现

10 张表求同一个分布，模型只能逐表 `copy_range` 到临时表、写 927 行 COUNTIF、
排序、再去重。现在 `address` 之外多一个 **`addresses` 数组**，一次算完；
列按表头名对齐，某张表列顺序不同也不会把「学院」的数并进「专业」。

为什么是独立参数而不是 `type:["string","array"]`：后者是联合类型，
模型一次都没传过数组 —— 它不知道那个槽能放数组。换成 `addresses: {type:"array"}` 后
第一次就传对了。

`topN` 的问题更离谱：分组模式**完全没实现**它，传了被忽略，回来的是插入顺序的前 200 组。
模型问「人数最多的 5 个」，拿到 5 个随机组，判定工具没照做，于是 `sortBy`、`topN:8`、
拆成两半各算一次 —— 一个本该一次调用的问题跑了 7 次。现在按频次降序真截断，
并回报「共 N 组，只返回前 M 组」。

### 效果（真机，同一份 10 张表数据）

| 任务 | 改前 | 改后 |
|---|---|---|
| 5 张表合起来去重计数取前 3 | 逐表读 + 建临时表，约 4 分钟 | **2 次调用 / 13 秒** |
| 多表只读问答（行数 + 表头是否一致） | 8 次调用 | **1 次调用 / 12 秒** |

`remove_duplicates` 在 REST 侧 929 行已不超时。

### 诚实说明

模型对 `addresses` 的采用**不稳定**：同一个提示，4 次里有 2 次照做（13 秒），
2 次仍走「建临时表」的老路（3~5 分钟）。能力已经具备且可验证（REST 直调 5 张表 66ms），
但弱模型在工具选择上的方差是这条链路上剩下的主要不确定性 —— 不是靠再加提示词能消除的。

测试 **580 + 163 + 188 = 931 项**（新增 9 条：表头宽度/空列占位/同构合并/字符预算/
含上下文的 7K 断言/多表对齐/topN/去重整块写回）。


## 第十六轮：面板的「跑完就收」与流式卡顿

### 一、对话结束后自动收起

一次任务十几二十步，每步一张过程卡片、每轮一块思考，跑完全摊在对话流里，
想看结论得往下翻好几屏。现在任务结束（`send()` 的 `finally`）统一折成一行：

- 过程卡片：只留 `✓ 工具名 · 地址/公式 · 耗时` 一行，点开还是完整的参数与结果
- 思考块：只留 `思考 · 第 N 轮 · X 字（点开查看）`，点开才填正文
- 恢复历史会话时也收一遍 —— 存档里可能带着 `open`（出错的卡片会序列化这个属性）

只收**本次任务**产生的块（`data-live` 标记）。用户在翻历史时展开了一张卡片，
恰好又发了一条消息，任务结束不该把他正在看的那张合上。

### 二、卡顿：三笔开销叠在一起

正文流式原来是 `streamBubble.textContent += ev.delta`，每个 delta 都在做三件事：

1. 重建整个文本节点（O(n²)）
2. `syncSaved(streamBubble.innerHTML)` —— 把整棵树序列化成字符串
3. `autoScroll()` —— 读 `scrollHeight` 触发同步布局

推理模型一轮回复上万字、几百个 delta，这三笔叠加就是「越写越卡」。现在：
`appendData` 追加 + 存档 200ms 节流 + 滚动 rAF 合帧。

**实测**（`bench/stream-bench.html`，同一页面内对照，12000 字 / 200 个增量，跑三次）：

| | 旧写法 | 新写法 |
|---|---|---|
| 第 1 次 | 339.8ms | 42.4ms |
| 第 2 次 | 283.3ms | 39.1ms |
| 第 3 次 | 267.0ms | 34.5ms |

约 **7~8 倍**。基准是同步计时（后台标签不跑 rAF），测的是单位工作量，不是真实帧率。

### 三、长思考不再常驻 DOM

流式期间只把**最近 8000 字**渲染进文本节点，完整文本存 `thinkFull`；
结束后把正文从 DOM 摘掉、挂到 `details._fullText`，点开瞬间才填充（`fillThinkBody`）。
DOM 里文本长度恒定 → 重排成本不随字数增长，点开上限也从 4 万放宽到 6 万。

实测「12 个 4 万字思考块折叠着留在 DOM vs 只留摘要」滚动 120 次：
0.9~2.2ms vs 0.7ms。**差距不大**（`details` 关闭时内容本就 `display:none`），
这条主要是把「展开上限」放开、并避免长任务里堆积几百万元素。

### 四、顺手修的三处

- `appendMsg` 增加 `noScroll`：恢复几十条历史消息时不再一条一滚（几十次强制布局）
- 思考计时器每秒重建 `summary.innerHTML` → 改成一个文本节点
- 统一 `scheduleScroll()`：高频路径一帧最多滚一次

测试 **580 + 163 + 197 = 940 项**（新增 9 条面板契约：无整段重写、合帧、
存档节流、收尾 flush、统一折叠、历史收起、展开填充、只绑一次 toggle）。


## 第十七轮：薪酬场景的多工作簿五轮实测

新增 `harness-payroll.mjs`：四本工作簿、真实的社保与个税口径，专门测
**单簿数据集测不到的能力**（跨簿寻址、跨表关联、阶梯查表、按主键拼装）。

| 工作簿 | 表 | 内容 |
|---|---|---|
| 2026年工资表.xlsx | 1月 / 2月 / 3月 | 60 人 × 15 列，含社保个人部分与累计预扣个税 |
| 员工花名册.xlsx | 在职 / 离职 | 工号、身份证、社保基数、银行卡 |
| 社保参数.xlsx | 缴费参数 | 基数上下限 6821 / 35283，单位与个人比例 |
| 个税参数.xlsx | 税率表 / 专项附加扣除 | 7 级累进 + 每人每月附加扣除 |

数据里埋了五类薪酬工作最常见的脏点：基数低于下限 2 人、养老扣款不符 2 人、
部门改名不一致 2 人、工资表与花名册工号互缺 4 人、个税多算 50 元 3 人、3 月降薪 3 人。

### 五轮结果

| 轮次 | 任务 | 结果 |
|---|---|---|
| 1 | 2 月工资表 × 花名册核对差异 | 6 次 / 23.8s，6 条差异全对（含 2 条部门改名） |
| 2 | 3 月个税累计预扣核对（20 人） | 17 次 / 218s，A008 +50 元，正确；**60 人版本 15 分钟未完成** |
| 3 | 社保基数与养老扣款核对 | 11 次 / 72.9s，7 条全对（含 3 条我标准答案漏掉的超上限） |
| 4 | 三个月合并按部门汇总 | 7 次 / 21.4s，7 个部门人次与金额全对 |
| 5 | 3 月实发环比降幅 > 20% | 11 次 / 42.3s，3 人全对（含工号姓名部门） |

### 五处真问题（都是「换个数据集才暴露」的）

**① 多簿上下文只说「几张贴」，不说表名**
社保核对第一轮去读「社保参数.xlsx」的 `Sheet1`，报「工作表不存在：Sheet1。该簿有：缴费参数」——
它已经知道这个簿开着，只是不知道里面叫什么。补上表名后，同一任务从 **5'54" 降到 72.9s**。

**② 逐格写公式是 O(行数×列数)**
个税核对时模型按「人」而不是按「列」走，一人十几个 `set_formula`，4 分钟只算完 4 个人。
现在两处兜底：提示里写明「按列做，60 人 15 列 = 15 次 fill_formula」，
以及运行时的劝停（同一列连写 5 次就返回一条「改用 fill_formula」的说明）。

**③ 批量 calculate 没人用**
`batch` 里能装 `calculate`（一次 60 个表达式），但提示里只说了「算一个数用它」。
模型于是逐个调：20 人核对跑了 33 次调用。补上「把几十个 calculate 装进一次 batch」后降到 17 次。

**④ 跨表意图写成 `=A2`，连撞三列后熔断**
模型想从 2 月取数，往 `_tmp!A` 列填 `=A2` → 自引用 → EFORMULA ×3 → 熔断，整个任务作废。
原来的提示是「把引用指向别的列」，等于没说；改成先点破「跨表必须带表名：='2月'!A2」。

**⑤ 按主键拼结果行会同行错位（最危险）**
降幅异常任务 3 次里 2 次出现「金额对、人对错」：
表里写 `A049 吴明 9921.44`，而 9921.44 其实是 A042 李杰的；另一次写成 `A014 朱敏`，
朱敏是 A015。口头汇报看起来完全正常 —— 靠 `--dump` 把表读回来才看出来。
提示里加了一条「别手写工号+姓名+金额三列，用 VLOOKUP 按工号取，写完读回抽查一行」。

### 没解决的

- **60 人个税核对 15 分钟未完成**：20 人 3.6 分钟，线性外推约 11 分钟，已超出单次任务合理时长。
  这是任务规模问题，不是代码问题 —— 真实工作里也该分批。
- **同行错位只能降低不能消除**：LLM 生成数组时串行内字段，属模型侧随机错误。
  目前靠提示 + 人工抽查兜底。
- **1 分钱尾差被判为异常**：模型把 `+0.01` 也列进结果，虽然标注了「属四舍五入尾差」。
  口径里应写明「差额绝对值 > 0.01 才算错」。

测试 **580 + 163 + 203 = 946 项**（新增 6 条契约：多簿表名、跨表公式提示、
批量 calculate、逐格劝停、主键抽查、辅助表清理）。


## 第十八轮：四层上下文压缩重构与中石油 2,420 人薪酬全量实测

针对真机 2,009 行 30 省拆分日志中暴露的「上下文反复震荡（`86.6K→63.5K` / `104.0K→67.4K` / `102.8K→67.3K`）与顶栏幽灵占用（`54.4K/100K`）」，参考 `dsh-sieve` / Claude Code `microCompact` / Codex 对 `src/core/budget.js` 与 `src/core/agent.js` 进行系统重构，并构建 **中国石油集团 2026 年 12 月薪酬核算总账** 基准（`bench/cnpc-payroll-eval.mjs`：2,420 人 × 4 张表 × 8 家二级单位 × 4 大板块）。

### 六处上下文引擎根因与修复

1. **量纲错配**：`ContextBudget.rawBudgetFor(name, scaledTarget)` 按 `tokenScale` 折算回未缩放 raw 额度，避免 `shrinkToolHistory` 目标偏高。
2. **超大双读锁死**：`shrinkToolHistory` 新增 `maxRecentTokens`（按条数 + Token 预算双封顶尾部保护，超限退化为结构化摘要），彻底根除两张 35K `read_range` 把水位死锁在 67K 以上的震荡。
3. **BPE 精准估算**：`estimateTokens` 区分中文（`1.0`）、密集 JSON 标点与数字（`0.34`）、普通 ASCII（`0.25`），在 `qwen4-35b-a3b` 2,420 行薪酬表实测 `tokenScale` 稳定落在 **`0.985–1.037`**。
4. **`memory` 单点注入 + 瞬态清理**：`buildMessages` 将 `memory` 直接并入 system 消息、`buildDynamicContext` 不再重复拼入 `history`，并在 `send()` 正常结束与 `finally` 清理瞬态 `toolHistory`，消除回合末幽灵 token 残留。
5. **Tier 0–3 四层防线**：`truncateToolResult` 增加 `hardMaxChars` 硬顶（≤窗口 22%）→ Tier 1 `microCompactToolHistory`（去重读 + 旧写回执单行凭证化 + 旧长叙述收拢）→ Tier 2 预算感知工具历史压缩 → Tier 3 `isContextOverflowError` / `extractModelContextLimit` 捕获上游 HTTP 400/413 超窗后自动降限重压重试。
6. **实测连带修复**：`profile_range` 容错 SQL 风格 `{ fn: "count" }` 省略 `column` 或 `column: "*"`；修复 `read(..., { noBudget: true })` 仍被默认 12K 预估行数截断至 235/250 行的问题。

### 中石油 2,420 人薪酬场景 `qwen4-35b-a3b` 实测结果（5/5 全通）

| 场景 | 内容 | 实测结果 | 关键上下文指标 |
|---|---|---|---|
| C1 | 2,420 行双表体检（合并大标题 + 跨表 12 人重复 + 8 文本数字 + 4 空格）与清洗 | ✅ PASS（15.0s，2 调用，0 错） | peak 9.4K，`tokenScale` ~1.03 |
| C2 | 2,000 行按 4 大业务板块汇总应发/实发 + ≥20,000 高薪人数落新表美化 | ✅ PASS（24.2s，8 调用，0 错） | peak 11.3K，`tokenScale` ~1.01 |
| C3 | 核对总部审计汇报两句结论，精准修正多写 50 万元的塔里木油田数字与文字 | ✅ PASS（24.7s，7 调用） | peak 12.7K，真值 6,317,900 精确命中 |
| C4 | 2,420 行双源异构合并 + 跨表去重 + `filter_to_sheet` 一键拆 8 家二级单位表 | ✅ PASS（38.6s，6 调用，0 错） | **精确 2,408 人**，0 串行，0 公式，`tokenScale` 0.998 |
| C5 | 极紧预算（`limit=14K`）4 轮连续长会话在线四层压缩与抗失忆压测 | ✅ PASS（82.2s，19 轮 25 调用，0 错） | **7 次压缩 + 1 次微压缩 + 2 次去重**，peak 12.6K/14K，`tokenScale` 0.991，仍牢记 26.5% 且导出 311 行 |

回归：`npm test` **1,349 项全绿**（含 `selftest [32]` 10 项四层压缩回归 + `[33]` 7 项底座瘦身/事实账本/异构表头/批量计算回归）+ `word-real-sim.mjs` **252 项全绿** + `test:bench` **23/23 全绿** + 全工具 Fuzz **0 异常**。

### 第十九轮：底座深度瘦身（-34%）、零成本结构化事实账本与异构多源聚合

1. **常驻底座深度瘦身（零能力删减）**：保留全部 24 个 `ALWAYS_ON` 工具与全部护栏，精炼 `BASE_SYSTEM_PROMPT` 与工具 Schema，常驻 `system + tools` 从 **`6,891 → ~4,555 token`（降幅 33.9%，省约 2,336 token/轮）**，释放超 50% 小窗口可用空间。
2. **零成本结构化事实账本（`FactLedger`）**：`extractToolFacts` 从已验证的工具结果中确定性沉淀关键参数（如 `26.5%`）、体检异常、分组结果与清洗/导出计数，仅在回合首/压缩后/导入时同步进单点 `memory` 槽（回合内零破坏 KV-Cache 前缀），随 `exportState`/`importState` 完整持久化。
3. **`profile_range` 多源异构表头原生兼容**：`mergeRegions` 支持 `header:"auto"`、每表独立数组 `header:[2,1]`、以及 `A2:N… + A1:J…` 混传 `header:2` 自动保护，并按规范化列名并集对齐异构列。
4. **`calculate` 原生批量求值**：新增 `expressions` 数组（单次最多 50 条，兼容全角标点归一与 `label` 标签），把多笔零散算术从多轮往返压成 1 轮。
5. **真实 WPS 桌面压测种子**：新增 `tests/make-cnpc-seed.py`，一键生成带合并大标题、样式与埋雷数据的 `tests/种子表-中石油2026年12月薪酬核算总账_2420人.xlsx`。
6. **瘦身后 `qwen4-35b-a3b` 对比实测**：`C1`–`C5` 全部 38 次工具调用 **0 报错（0.0%）**；`C1`/`C2`/`C3`/`C4`/`C5` 峰值 token 全面下降 `0.8K–2.7K`，`C5` 14K 下从 19 轮 25 调用骤降至 **11 轮 10 调用（peak 11.2K，未触发压缩即一次跑完）**；进一步压至极限 **`11K` 窗口** 仍稳定触发 10 次压缩（`9.0K→7.4K`）+ 8 次读去重、peak `10.7K/11K`、0 报错、不失忆全绿通过。

### 第二十轮：P0–P2 全仓地基加固（安全边界 / XSS / Word 底座瘦身 / 模块化拆分 / 零警告构建）

1. **P0 安全与可靠性加固**：
   - `server/server.js` 收紧 CORS（移除 `Access-Control-Allow-Origin: *`，仅放行 `127.0.0.1` / `localhost` / `::1` 与 WPS WebView 来源，第三方跨站直接 `403` 防偷明文 Key 与跨站改表）；`POST /llm/chat` 增加 `http/https` 协议校验与客户端断连 `AbortController` 立即中止上游 LLM 生成；`agent-config.json` 与 `agent-blocks.json` 升级临时文件 + `renameSync` 原子写入。
   - `src/ui/md.js` 补齐 `escapeHtml` 双/单引号转义并阻断 Markdown 链接 `href` 属性逃逸 XSS；新增 `sanitizeSavedHtml` 净化历史会话回灌 HTML。
2. **P1 运行时体验与 Word 双宿主齐平**：
   - `src/ui/taskpane.js` 恢复历史气泡统一走 `sanitizeSavedHtml`；生产态默认关闭 5 秒开发期热重载轮询（显式 `?dev=1` 或 `localStorage['wps-agent-dev-reload']==='1'` 才开启），避免频繁扫盘及误刷清空 Word 撤销栈。
   - `src/core/word-tools.js` 修复常规对话兜底吐全部 38 工具的膨胀问题并精简 `format_paragraphs` Schema，Word 常驻底座从 **`14,078 → 5,668 token`（降幅 59.7%）**。
3. **P2 架构清理与工程基建**：
   - 从 `agent.js` / `tools.js` 拆出 `src/core/fact-ledger.js`、`src/core/args-diag.js`、`src/core/tool-normalize.js`（零破坏向后兼容重导出），累计瘦身 ~746 行。
   - 新增零依赖静态检查 `npm run lint`（`scripts/lint.mjs`：全仓 106 文件语法、相对导入、安全基线与双 Mock 契约校验）；对齐 `fakewps.js` / `wps-mock.js` 的 `ScreenUpdating` / `Calculation` 属性；通过 `vite.config.js` 后置注入经典入口脚本彻底消除 Vite 构建警告。
   - 回归：`npm run lint` **0 错误 0 提示** + `npm run build` **0 告警** + `npm test` **1,382 项全绿**（含 `selftest [34]` 地基加固、`[35]` 30 省动态联动及 `[36]` 四路深度代码逻辑自审 48 项缺陷全覆盖回归）+ `word-real-sim.mjs` **252 项全绿** + `test:bench` **23/23 全绿** + Fuzz **0 异常** + 真模型 `qwen4-35b-a3b` 30 省动态联动 **1 次调用 0 报错跑通**。
   - **四路全仓主动逻辑自审 48 项深度根治**：
     - **Sheet 内核**：修复 `mergeAreasOf` 多格误判整表合并、6 处 `wb.Sheets.Item(newName)` 真实 COM 抛错（统一 `hasSheet`）、`createPivot`/`loadSpecs` 漏传 `noBudget:true` 导致 12KB 截断、`find()` 改用 `FindNext(cur)`、外层包裹动态数组公式（`IFERROR(FILTER(...))`）与 `fillFormula`/检查点全链路走 `Formula2`、`shiftRelativeRefs`/`anchorRefsIn` 保护表名数字/科学计数法/函数名并兼容小写引用、`formulaRefs`/`parseTarget` 兼容 `'[book]Sheet'!A1` 与 `''` 转义、`filter_to_sheet(linkMode:"filter")` 非连续 `columns` 防错位、`styleExportedSheet` 修复 `freezePanes`/`autoFit` 入参、`auditMany` `headerSpec` 修正、`checkpoint.js` 大表增量 `sp.addr` 修复、`reconcile` 补 `probe.rows`/跨簿防自比及 `auditRange` 脏单元格全量真实计数。
     - **Agent/工具/LLM/计算**：`batch` 前置统一解包 `arguments`/单对象闭环防绕过高危确认与事务升级、广播/跨簿/`copy_range`/`paste_values({to})` 事务回滚补齐、`FactLedger` 忽略已回滚事务并支持写后 `invalidateSheet`、`needsPlan` 不再注入孤立尾随 `assistant`、`llm.js` 代理路径补齐 400 自动降级与 SSE 内嵌错误捕获/缺 `tc.index` 兼容/跨分片 CRLF 处理、`normalizeExcelFormula` 保护单引号中文括号表名与引号内中文弯引号、`normalizeToolArgs` 保留读类 `{sheet}` 整表语义、`dedupeReads` 补齐 `book`/`where`/`aggs`/`what`、`calc.js` 修复 `round(1.005,2)=1.01` 与安全整数精度、`DEFAULTS.llm.maxTokens` 对齐 16384。
     - **Server/桥接/UI**：修复服务端拒绝全部 Word 存档（支持 `kind:"word"`）、`runManualCompact` 删未定义 `scheduleSave()` 必崩、`SessionStore` 持久化 `session.run`、`initSessions` 竞态防覆盖、解耦 `streaming` 互斥锁与 `useStream`、WS `dispatch` 改单目标路由防多窗口重复写、`/api/read` 等路由透传 `book` 与 `SLOW_OPS` 对齐真实 op 名、`--token` 透传 `/llm/chat`、`timeline.js` 进工具重置 `textRendered` 防吞终轮回复、拒绝 `Origin: null` 与硬化 `sanitizeSavedHtml`/`escAttr`。
     - **Word 内核与跨应用**：`readAllParagraphs` 改 O(N) `Next()` 链式遍历且 `context()` 启用 `fastIfLarge:true`、拦截无损保护破坏原生表格的全文重写回退、`setParagraphBodyText` 适配 `\r\u0007` 单元格尾标、`delete_paragraphs` 禁删表格段、`cleanRangeToRawRange` 精确映射 `\u0002` 隐藏字符偏移防错位覆盖、`replace_doc_text` 捕获组展开修后行断言与表内零长正则防破坏、`applyTableStyle` 仅第 1 行设 `HeadingFormat=-1`、`format_thesis(master)` 补偶数页并去双分页、`auditDoc` 支持 `[1-3]`/`[4,5]` 范围引用、`read_doc(includeFormat)` 与文档指纹防过时缓存、`batch` 原子撤回与 `pull_sheet_data` 透传 `book` + 超时保护。
   - **30 省 + 总表动态联动专项根治 & 主动代码逻辑自审 7 项修复**：`write.js` 新增 `assertNoMonsterCrossSheetFormula`（拦截 ≥5 层跨表嵌套 `IFERROR` / 超长跨表公式 / 跨表 ≥5 万行扫描 `$2:$100000`）及 `setCellFormulaSmart`（动态数组公式优先写 `Range.Formula2`，彻底避免 WPS 365 静默降级为 `@FILTER`/`@VSTACK` 隐式交集）；`filter_to_sheet` 原生新增 `linkMode: "filter"`（总表→各分表单格 `=FILTER(...)` 动态溢出）与 `linkMode: "vstack"`（各分表→总表单格 `=LET+VSTACK+FILTER`，自动取非空率最高的前 3 列联合判空、并在合并前强制校验多表列序一致防静默串列）；同步修复 `autoFit` 置于重算完成后执行、`probeDynamicFormulaCell` 双检 `.Text`/`.Value2` 及 `@` 降级、裁剪过宽范围尾随幽灵空列，并将 `filter_to_sheet` 等慢操作纳入 `server/server.js` `SLOW_OPS`（60s 超时）；补齐 `multi-sheet-link` 按需技能。真模型 `qwen4-35b-a3b` 复测从 26 步怪物公式熔断降至 **5 调用 0 报错一次跑通**。

---

## Word Agent 真机踩坑与历轮修复明细

### 真机 WPS Writer COM 踩过的坑（均已写进源码注释）

| 现象 | 根因（真机实测） | 当前处理（代码位置） |
|---|---|---|
| 替换一段文字把下一段合并了 | `para.Range.Text` 包含段尾 `\r`，整段赋值会删掉换行标记 | `setParagraphBodyText` 排除末尾 `\r`（`word/base.js`） |
| 设横向得到 `landscape + 21×29.7` | WPS 赋值 `Orientation=1` 时自动互换宽高，再手工对调会二次翻回 | `applyOrientationSafe` 仅在方向与宽高大小关系冲突时交换（`word/base.js`） |
| 页脚 `— 3 —` 变成 `3 —` | 页眉/页脚内 `Collapse` + `InsertAfter` 混插文本和域会反转顺序 | `writeHeaderFooterSegments` 先写唯一占位模板，再倒序 `SetRange` + `Fields.Add`（`word/base.js`） |
| 文末插入吞字或粘连 | 末段非空时 `InsertAfter(lines + "\r")` 会接在末行或裁掉末字 | `insertText` 探测文末非空后改用 `"\r" + lines`（`word/edit.js`） |
| 添加超链接后书签消失 | WPS `Hyperlinks.Add(rng, ...)` 会删除与 `rng` 重叠的既有书签 | `manageHyperlinks(add)` 备份并在挂链后恢复；`restoreDocCheckpoint` 先恢复超链接再恢复书签（`word/objects.js` / `word/doc.js`） |
| 对新建未保存文档调 `save` 卡死 | WPS 弹出模态「另存为」窗口锁死单线程 JSAPI 桥接直至超时 | `manageDoc(save)` 与 `close(save:true)` 检测到无磁盘路径直接报 `[EARGS]` 并指引 `save_as`（`word/doc.js`） |
| 修订模式下删段/刷目录异常 | `Delete()` 只留删除痕迹不移出列表；刷新目录产生几十条修订 | `deleteParagraphs` 明确告警 `trackRevisionsActive:true`；`withTrackingPausedForFields` 更新域时临时暂停修订（`word/edit.js` / `word/layout.js`） |
| 批注回复没抛错却没内容 | 部分 WPS 版本 `Replies.Add` 静默无操作 | 校验 `Replies.Count` 是否真的增长，未变则回退追加 `\n[回复] ...`（`word/review.js`） |
| 目录重建后书签从 10→16→24 持续膨胀 | WPS 每次 `TablesOfContents` 重建都会新建 `_Toc\d+` 内部书签且不清理旧的 | `countBookmarkBreakdown` 拆分用户/内部书签；`pruneOrphanTocBookmarks` 自动清理孤立 `_Toc*`；`manage_bookmarks(prune_toc)` 可手动清理（`word/base.js` / `layout.js` / `objects.js`） |
| 删 0 字空行被高危门禁以“0 字涉及目录域”拦住 | 只要空段 Range 碰到目录域就触发 `ECONFIRM_REQUIRED` | 拆分 `tocContentAffected` 与 `tocEmptyAdjacent`；仅目录标题或非空目录条目强制确认（`word/edit.js`） |
| `audit_doc`/`fieldsStatus` 被 3000 字裁剪丢掉明细 | `truncateToolResult` 默认按 3000 字符压缩，且 `STRUCT_KEYS` 不含 `issuesSummary`/`entries` | `audit_doc` 置顶 `issueCount`/`issuesSummary`/`issues` 并声明 `_maxChars: 8000`；`budget.js` 扩充 `STRUCT_KEYS`（`word/review.js` / `layout.js` / `budget.js`） |
| `format_paragraphs` 漏传定位参数静默改全文 | 原先 `resolveTargetList(doc, opt, true)` 默认作用于全文 | 改为 `!!opt.all`，漏传目标段落直接报 `[EARGS]`，确需全篇格式化显式传 `all:true`（`word/layout.js`） |
| `insert_text` 锚点落进目录域继承「目录 1」 | 在目录首条前 `before` 插入会写进 TOC 域内污染目录 | `assertNotInsideToc` 默认拦截 `[EARGS]`（`insideToc:true`），确需写入时传 `allowInsideToc:true`（`word/edit.js`） |
| 标题带自动编号致目录双重编号（「三． 一、引言」） | WPS 把 `ListFormat.ListType > 0` 的编号拼进目录条目文本 | `readTocAndFieldDetails`/`audit_doc` 检出 `autoNumberedHeadings` 与 `auto_numbered_heading_duplicate` 并指引 `manage_lists(remove)`（`word/base.js` / `review.js`） |
| 「参考文献：」带冒号致【1】全被判悬空 | 正则只认无标点结尾，导致 `refSectionIdx=-1` | `REF_TITLE_RE` 等章节标题正则兼容尾部 `[：:]?`；同时 `proofread_doc` 与 `audit_doc` 在参考文献区跳过 GB/T 7714 半角标点误报（`word/review.js` / `thesis.js`） |
| `read_doc` 25 段被裁成 4 项；`toc.Range.End` 越界混入「标题 1」 | `read_doc` 未声明 `_maxChars` 且 `word-tools.js` 展开对象丢失不可枚举属性；WPS 目录域末尾略微覆盖紧随标题段 | `readDoc` 声明 `_maxChars` 并支持 `includeAll:true`，`word-tools.js` 透传 `_maxChars`；`readTocAndFieldDetails` 排除非目录样式的标题段；`audit_doc` 增 `checkedSummary` 覆盖计数；`insert_toc(insert)` 直接返回 `autoNumberedHeadings` 与 `manage_lists` 建议 `warning`（`word/doc.js` / `base.js` / `layout.js` / `review.js`） |
| `batch` 收到省略标记文本；正常流程被误判第 3 次重复；中断回执含糊 | `briefCallArgs` 把 `batch.operations` 压成占位字符串且失败调用也被压缩；写操作未区分连续死循环与穿插流程；`stuck` 混报读写且缺 `未回滚`/`currentState`/`docDelta` | `briefCallArgs` 保留 `batch.operations` 为对象数组（仅压内层大数据），失败调用跳过压缩，`runBatch`/`assertKnownWordArgs` 拦截省略标记占位符；写操作连续同参第 3 次拦下、穿插其他写操作放宽至 4 次（防震荡）；`stuck` 回执区分读写、标明「未回滚」、细化 `manage_lists`/`insert_toc` 动作与 `docDelta` 并附当前文档快照（`agent.js` / `word-tools.js`） |
| 书签/超链接混计目录内部项；`footerPreviews` 看不出域类型；`inspect` 误触第 3 次拦截 | `bookmarksCount` 易被误读为总数；目录自带 `_Toc*` 超链接混入正文链接数；页脚预览未输出域类型；只读核验沿用写操作 2 次上限 | 统一暴露 `userBookmarksCount`、`userHyperlinksCount`/`internalTocHyperlinksCount`/`totalHyperlinksCount`（`manage_hyperlinks` 支持 `includeInternal:false`）；`footerPreviews` 增加 `fieldTypes`/`hasPageField`/`hasNumPagesField`；纯只读核验上限放宽至 6 次（`word/base.js` / `doc.js` / `objects.js` / `review.js` / `agent.js`） |
| 目录超链接 `text` 混入 `\u0013 PAGEREF \u00141\u0015`；页脚 `PAGE` 预览值在两次调用间出现 `1` / `5` 波动 | `TextToDisplay` 未剥离域控制符；`audit_doc` 与 `inspect` 虽同源调用 `readTocAndFieldDetails`，但 WPS 对动态 `PAGE` 域的 `Range.Text` 只返回视图/缓存页值 | 新增栈式 `parseWordFieldDisplay` 剥离控制符；`manage_hyperlinks(list)` 拆出 `text`/`page`/`fieldCode`；`footerPreviews` 与 `getSectionOutline` 共用清理逻辑，并补充 `textTemplate`（如 `{PAGE}`）、`fieldResults`、`isDynamicPageField` 与说明（`word/base.js` / `objects.js` / `layout.js`） |
| 4 处页脚输出不一且 `text:"5"` 与 `fieldResults:"1"` 矛盾；`totalChars`/`words`/书签/超链接跨工具口径分裂 | `ComputeStatistics(2)` 后 WPS 的页脚 `Range.Text` 漂移为 `5` 而 `Field.Result.Text` 稳定为 `1`；`manage_doc(stats)` 与 `audit_doc`/`read_doc` 各算各的；书签集合按字典序返回 | 抽取统一 `readHeaderFooterSlot`（单 `PAGE` 域以 `Result.Text` 为准，差异另附 `rawRangeText`）供 4 入口复用，`get_section_outline` 隐藏未启用空槽；`audit_doc` 补 `estimatedPages`/`fieldsBreakdown` 与扩展 `checkedSummary`；`manage_doc(stats)` 对齐 `totalChars`/`visibleChars`/`words`/`wordCount`/用户与目录书签超链接计数；`manage_bookmarks(list)` 按文档偏移升序并附 `paraIndex`/`paraRef`；空撤销栈/删分页符/尾注数/`docVersion` 补说明（`word/base.js` / `doc.js` / `layout.js` / `objects.js` / `review.js` / `edit.js` / `word-tools.js`） |
| 校对把正常词判错 | 「迟迟」「个个」「不同同学」「无感感知」误触叠字规则 | 白名单 + 跨词边界过滤（`word/review.js`） |
| 撤销把书签/超链接/目录抹掉 | 旧回滚只写段落且撤销栈仅 8 条，超深淘汰静默发生 | 段落未变不碰 `doc.Content`；全量恢复保留 TOC/书签/超链接/页面/页眉页脚；栈扩至 50 步并报 `droppedCount`（`word/doc.js`） |

### 对齐表格 Agent 的 Harness 与报错修复

1. **`codedError` 补齐 `[CODE]` + `→ hint` + `retryable: false`**：修复此前 Word `codedError` 丢弃 `extra.hint` 导致提示对模型不可见、且确定性错误未标不可重试导致白烧轮次的问题（`word/base.js`）。书签/表格/多文档/列名找不到时直接列出真实可选项。
2. **未知参数硬拦截（`assertKnownWordArgs`）**：传错参数名（如 `heading_level`）直接报 `[EARGS]` 并列可用参数，不再静默忽略报成功（`word-tools.js`）。
3. **`insert_toc` 幂等与原子保护**：同参数就地 `Update()`；替换重建失败或 `tocCount===0` 自动恢复旧目录并抛 `ETOC_FAILED`；全动作附带 `fieldsStatus`（`word/layout.js`）。
4. **`batch` 容错、回放与回滚状态**：支持 JSON 字符串/单对象/根级 `tool+args` 的 `autoWrapped`；失败步骤返回 `replay`；预检 `[EARGS]` 与运行时失败均返回 `appliedSteps`、`rolledBack`、`docUnchanged` 与 `currentState`（`word-tools.js`）。
5. **消除盲猜与漏检**：`insert_text`/`delete_paragraphs` 返回区间与漂移量；`format_paragraphs`/`copy_format` 返回 `affected`/`skipped`；`format_thesis` 返回 `planDetails`/`conflicts` 与保留开关（且不再对已有长标题误触发护栏，布局/表格/分节/页眉页脚异常均写入 `warnings`）；`audit_doc` 补齐目录残余空段、域错误、孤立静态目录行、空/过期目录与未刷新 `0` 页码域检测；`read_doc` 按章节读完时准确标出 `hasMore:false` 与 `docHasMoreAfterSection`，空文档返回 `empty:true`；`context()` 对未落盘文档主动提醒 `save_as`；`get_section_outline` 纳入常驻核心工具；`dedupeReads` 区分 `section`/`includeOffsets`/`regex`；`manage_word_table` 的 `write_data`/`sort` 回报 `skippedCells`。

### 诚实说明

- **真机 2,009 行 30 省拆表卡死事故专项根治（`selftest [31]` + `T21` 实测）**：针对真机处理 `团队报名(1790行)` + `个人报名(219行)` 按省拆分 30 张工作表时耗时 15 分钟、写入 61,830 格 `SMALL(IF(...))` 传统数组公式导致串省错数与 WPS 卡死的根因完成全链路修复：① **升级 `filter_to_sheet` 为多源合并+去重+按列一键拆多表引擎**（`transform.js` / `tools.js`）：支持 `sources` 多源异构表头自动对齐合并、`dedupeBy` 跨表复合主键去重、`sourceColumn` 追加来源表标记、`splitBy` 一次拆成 N 张独立表（支持覆写已有旧表 + 自动表头美化/冻结/列宽自适应），全程在 `withCalcOff({ recalc: false })` 纯静态值落盘，并纳入 `ALWAYS_ON` 常驻清单与拓宽意图词（「单独拉出来」「分 sheet」等必命中）；② **CSE 数组公式硬拦截（`ECSE_ARRAY`）**：`write.js` `fillFormula` / `setFormula` 新增 `assertNoLegacyCseArrayFormula`，首次尝试写 `SMALL(IF(...))` / `LARGE(IF(...))` / `INDEX+MATCH(1,(...)*(...),0)` 立即拦截并引导改用 `filter_to_sheet`；③ **消除删建表全簿重算卡死**：`withCalcOff(fn, { recalc })` 支持纯结构/纯值免重算模式并接入 `addSheet` / `deleteSheet` / `filterToSheet`；④ **补齐多表跨表主键判重与防分页搬运**：`audit.js` `auditRanges` 新增 `crossSheetDuplicates`（自动排除单纯局部行号 `序号`），`read.js` 截断提示与 `agent.js` 首步直达规则明确禁止分页搬运千行。实测对比（真实 `qwen4-35b-a3b` 复现 2,009 行 30 省 + 5 跨表重复 `T21`）：原事故 **15+ 分钟 / 310+ 次调用 / 61,830 错公式 / 卡死** → 优化后 **9.7 秒 / 3 轮 / 3 次调用 / 0 报错 / 30 省 2,004 人零串省**。全量验证：`vite build` `359ms` + `npm test` **1,332/1,332** + `bench/word-real-sim.mjs` **252/252** + `npm run test:bench` **23/23** + 80 工具 Fuzz **0 findings**。*(注：重载 WPS 表格面板后生效；对已存在的 30 张旧省份表可直接重新拆表覆写清洗。)*
- **双宿主 28 场景（20 Sheet + 8 Word）`qwen4-35b-a3b` 实测驱动的全链路发散优化（`selftest [30]` + `bench/small-model-eval.mjs` + `bench/word-small-model-eval.mjs`）**：将 Sheet 小模型测评扩充至 20 个高难对抗场景（新增双工作簿联动 `T13`、30 行脏乱宽表+筛选隐藏行+重复主键 `T14`、插列公式事务 `T15`、核对修正假数字 `T16`、Chat 只读严格模式 `T17`、嵌套 IF+SUMIFS `T18`、5 表广播 `T19`、复合公式报错排错 `T20`），并新建 8 场景 Word 实测基准（`W1`–`W8`：模板填槽、大纲目录、修订校对批注、GB/T 论文排版、三线表改格、页面页眉页脚、删段撤销、Word Chat 只读）。根据实测暴露的真问题完成四层深度加固：① **Word 引擎与工具层**：修复 `thesis.js` 识别 `关键词：` / `Key words:` 后未退出摘要区导致后续章节标题与正文被吞进 `abstractZhBody` 的核心缺陷（并允许显式学术章节号跳出摘要区）；升级 `edit.js` `smartFillField` 支持短关键字匹配带后缀下划线（如 `甲方`→`甲方名称：____`）与冒号后 `{{...}}`/`【...】` 占位符，并回传新 `paraRef`；升级 `review.js` `proofreadDoc(autoFix)` 回传刷新后的 `updatedParagraphs[].paraRef`（消除改字后批注 `ENOENT`）；在 `word-tools.js` 新增 `normalizeWordToolArgs` 参数容错归一化与 `WORD_SKILLS` 的 `requiresTools` 只读门禁；② **Sheet 工具层**：`tools.js` 新增 `normalizeExcelFormula`，自动修正小模型在公式/`calculate` 中偶发的全角标点（`＝`/`（`/`）`/`，`/`“`/`”`）与反引号包裹（严守 `asText:true` 不动字面值）；`fakewps.js` 补齐跨工作簿 `[簿名]表!A1:B2` 范围求值及 `IFNA`/`AND`/`OR`/`SUMIFS`/`COUNTIFS`/`AVERAGEIFS`；③ **Agent 核心层**：`agent.js` 升级 `parseToolArgs` 容忍 markdown 代码块与尾逗号；升级 `hallucinationRescues` 同时拦截「仅调只读工具却声称已完成」的假回执（双宿主措辞）；④ **LLM 客户端层**：`llm.js` 新增流式/非流式内联 `<think>...</think>` 分流器（`splitInlineThink` / `createThinkTagSplitter`），兼容不拆 `reasoning_content` 的网关且支持标签跨 chunk 切分。实测成效（真实 `qwen4-35b-a3b`）：**Sheet 20/20 (100%)、78 次调用、0 报错（0%）、170.7s（均 8.5s / 3.8 轮）**（其中 `T13` 从 10 轮/9 调用降至 3 轮/2 调用）；**Word 从 6/8 (75%) / 88.0s / 1 错 → 8/8 (100%)、33 次调用、0 报错（0%）、66.3s（-25%）**；双宿主合计 **28/28 (100%)、111 次调用 0 报错**。离线全量验证：`vite build` `349ms` + `npm test` **1,326/1,326**（`selftest` 759 + `e2e` 175 + `verify` 380 + `ui-timeline` 12）+ `bench/word-real-sim.mjs` **252/252** + `npm run test:bench` **23/23** + 80 工具 Fuzz **0 findings**。*(注：28 场景为真实 `qwen4-35b-a3b` 驱动离线 Mock 宿主实测；在真机 WPS 表格/文字中重载面板即可生效。)*
- **小参数模型（`qwen4-35b-a3b`）12 张实验表实测驱动的系统性优化（`selftest [29]` + `bench/small-model-eval.mjs`）**：构建 12 张高仿真实验表（建表公式美化、合并大标题+重复主键+加权平均、脏数据清洗去重、VLOOKUP 排错、4 表一次性合并汇总、固化→排序→名次+条件格式、多表对账修复、筛选导出+纯算术、24 行二维透视矩阵、预算汇总+柱状图、模糊「整理一下」安全保护、两轮删表→反悔重建还原），基于真实 `qwen4-35b-a3b` 连续 6 轮实测迭代：① `llm.js` `isReasoningModel` 纳入 `qwen3`/`qwen4`，跳过多余 `_plan()` 规划调用（消除每会话 1 次无效往返与假计划污染）；② `tools.js` 新增 `normalizeToolArgs` 宽容归一化小模型高频参数失误（`sheet`+`address`/`range`/`target` 合并、`fill_formula.formula`→`template`、`write_range.data`/`rows`/非广播数组 `values`→`value`、`format_range` 顶层样式提升进 `format` + 去 `#` 色号前缀 + `middle`→`center`、`where` 单对象包装、`aggs` 别名、`sort_range.order` / `freeze_panes.target` / `remove_duplicates.column` 自然语言兼容、`batch.steps` & `arguments` & 字符串 `args` 解析），并为 8 个地址类工具补齐 `book` 参数兼容；③ `agent.js` 新增**首步直达路由表**（明确 `profile_range({addresses})` 多表合并 vs `analyze_sheet({sheets})` 分表落块区别、禁空表/多表/对账前盲目 `read_range`）与**运行时幻觉执行拦截救援**（拦截小模型 0 次工具调用却口头声称「已恢复/已完成 ✅」的幻觉并强制真实执行一次）；④ 增强工具回执防重调：`fill_formula` 附带计算值 `preview.value` 与「填新公式列漏写表头」自动预警 `headerWarning`（同步透传至 `batch.headerWarnings`）；`remove_duplicates` 附 `actualRange` 与防重调 `note`；`calc.js` 对表名/区域引用给出改用 `profile_range` 的精准提示；`read.js` 放行多区域 `profile_range` 显式传 `header:1`；⑤ 同步升级 `fakewps.js` 补齐 `Sheets.Add` 继承 `_evaluate` 及 `ROUND`/`COUNTA`/`COUNTIF`/`SUMIF`/`AVERAGEIF`/`RANK` 与跨表四则/内嵌函数求值。实测成效（真实 `qwen4-35b-a3b`）：原 8 表基线 **5/8 (62.5%)、60 轮、69 次调用、152.5s** → 终版 12 表全部验证通过（全套 12 表第 5/6 轮 **11/12**，修正 `header:1` 后 `T5`/`T10` 复验 **2/2 0 报错**，全 12 项均已实机过关；平均仅 **~3.3 轮/任务、~9s/任务、工具报错率 0%–2%**）。离线全量套件：`vite build` `396ms` + `npm test` **1,312/1,312** + `bench/word-real-sim.mjs` **252/252** + `npm run test:bench` **23/23** + 80 工具 Fuzz **0 findings**。*(注：12 张实验表在 `fakewps.js` 内存宿主上调用真实 `qwen4-35b-a3b` 实测通过；在真机 WPS 表格中重载「表格 Agent」面板即可生效。)*
- **全量结构 + 格式事务回滚与删表一键重建还原（`selftest [28]`）**：解决 `batch(transaction:true)` 仅还原单元格值、格式与结构变更无法回滚的短板：① `checkpoint.js` 新增 `captureRangeFormat`/`restoreRangeFormat`（字体/底色/数字格式/对齐/换行/边框/条件格式/列宽行高/合并区）与 `captureViewState`/`restoreViewState`（冻结窗格 + 自动筛选），并增强 `captureWorkbookCheckpoint`/`restoreWorkbookCheckpoint` 支持富样式、视图状态还原与中途 `_备份_*` 清理（同步惠及 UI「存档中心」一键回退）；② `tools.js` `batch` 支持 `transaction: true`（自动事务：纯写值走轻量 `mode:"cells"`，只要混入 `format_range`/`auto_fit`/`freeze_panes`/`set_filter`/`merge_cells`/`sort_range`/`insert_delete`/`remove_duplicates`/`filter_to_sheet`/`manage_sheet delete|rename`/`analyze_sheet`/`create_pivot`/`manage_chart create` 或 `clear_range(formats:true)` 自动升级 `mode:"full"` 全工作簿+格式+结构+图表回滚）、显式 `transaction:"full"` 与轻量 `transaction:"cells"`，超单表 5 万格/全簿 10 万格前置 `ETX_TOO_LARGE` 拒执不留半成品；③ `write.js` `restoreBackup` 升级支持还原已被 `manage_sheet(delete)` 删除的工作表（检测到 `_备份_<表名>_*` 时自动重建原表并写回数据，返回 `recreatedSheet`）。全量验证：`vite build` `356ms` + `npm test` **1,300/1,300** + `bench/word-real-sim.mjs` `[A]`–`[AR]` **252/252** + `npm run test:bench` **23/23** + 80 工具 Fuzz **0 findings**。*(注：为离线模拟宿主回归验证，在 WPS 中重载「表格 Agent」面板即可生效。)*
- **Sheet 初始提示词、工具清单与技能门控整体重构（`selftest [27]`）**：针对真机评审暴露的提示词与函数清单脱节、指令自相矛盾、无关技能误注入与防震荡语义模糊问题做全链路收口：① `ALWAYS_ON` 扩充 6 个高频工具（`calculate` / `manage_sheet` / `format_range` / `auto_fit` / `freeze_panes` / `restore_backup`，17→23），同时将 `BASE_SYSTEM_PROMPT` 精简约 40%（`3564 → 2129 token`，含 23 工具总常驻 `6057 token < 7000`），确保系统提示词点名的所有工具 **100% 落入 `ALWAYS_ON`**（零幻影工具），按需专项工具统一归入按需技能与意图路由；② 消除三条矛盾：统一「禁止摸底全读 vs 覆盖已有数据前/排错前必读」边界、厘清「列统计用公式/`profile_range` vs 一次性纯算术用 `calculate`（含批量 `batch`）」分工、为「明确要求模拟/示例/测试数据」增加合规例外（须标注「模拟数据」）；③ 重写 `skills.js`：剔除 `report-layout` 的 `'专业'`/`'标题'`/`'规范'` 误触发词（不再对学生专业表误注入排版指南），修正 `fillFormula` 拼写与 `conditional-format`/`data-clean`/`cross-summary` 陈旧/冲突写法，为技能声明 `requiresTools` 并在 `SheetAgent`（含 Chat 只读模式）按当前可用工具门控注入；④ 升级防震荡熔断：参数规范化排序后按「工具名 + 参数完全相同」计数（修改参数即重置），补充 Sheet 实时工作簿状态摘要（`buildSheetStateSummary`）、明确非 `batch(transaction:true)` 回滚语义与 `restore_backup`/存档中心下一步指引，并顺带修掉 `formulaCol` 提示中 `target`/`formula` 参数名笔误；⑤ 统一 `read_range` 预算口径（默认 `12000` / 上限 `40000`）、优先推荐 `{cell}` 占位符、为 `tools.js` 补齐 `read_range.where` 与 `profile_range.where`/`skipEmpty` 透传、未知工具规范抛出 `ETOOL` (`retryable:false`)。上述全部改动已在离线全量套件（`vite build` `350ms` + `npm test` **1,292/1,292** + `bench/word-real-sim.mjs` `[A]`–`[AR]` **252/252** + `npm run test:bench` **23/23** + 80 工具 Fuzz **0 findings**）验证通过。*(注：本轮为离线自动化与契约回归验证，在 WPS 中重载「表格 Agent」面板即可生效。)*
- 上述 8 项 Harness 修复、报错/护栏升级、三轮体验优化、第二至十六波真机反馈修复、前后两批各五轮全面自提升、第十八至二十一波真机修复、前端性能优化、第二十二至三十二波加固、50 页大文档性能重构（`[AQ]`：`docInfo({ fast:true })` 纯 O(1) 读取且 `>500` 段跳过 `ComputeStatistics`，轮询放宽至 `10s` 并加 `>500ms` 退避；`selectionSnapshot()` 原生 O(1) 定位，兜底轮询放宽至 `4s`；`readAllParagraphs()` 缓存单次 `p.Range` 与 `paraStyleName`、表范围完备时跳过 `Information(12)` 并支持窗口切片；大表跳过逐行 `rowEndStarts`；`resolveParaIndex` 数字 O(1)；`docInfo` 15s 指纹缓存；`context()` 采样封顶 40 段）及深度性能优化（`[AR]`：新增 `tryBulkParagraphTexts` 单次 `doc.Content.Text` 批量快路径，1500 段 `searchDoc`/`findPositions` 纯 JS 扫描、0 命中 0 次 `Paragraphs.Item`；`_paraScanCache` 3s 段落全量缓存并配合 `invalidateDocCaches()` 在写操作/切文档/撤销恢复时精准失效，供 `captureDocCheckpoint`/`auditDoc`/`manageComments`/`format_thesis`（合并双扫为单扫）复用；`countListParagraphs` 优先走 O(1) `doc.ListParagraphs.Count`；`docInfo({ fastIfLarge:true })` 在 `>300` 段走 O(1) 快路径，接入 `workbookInfo`/`buildWordStateSummary`/`read_doc`/`formatParagraphs`/`insertToc`；`insertBreak` 在 `>250` 段改从 `Content.Text` 计分页符；大文档 `>400` 段自动撤销栈封顶 10 步、超 300 单元格跳过逐格转储并缓存 `_byteSize`；`ContextBudget.set` 记忆化未变条目；`taskpane.js` 缓存文档名 `_cachedDocName` 并改用 `getSessionMetricsCached`）已在离线全量套件（`vite build` `404ms` + `bench/word-real-sim.mjs` `[A]`–`[AR]` **252/252**（含 1500 段 50 页大文档 COM 调用计数断言）+ `npm test` **1,274/1,274** + `npm run test:bench` **23/23** + 80 工具 Fuzz **0 findings**）验证通过。*(注：`[AQ]`/`[AR]` 性能重构为离线调用计数验证，重载 WPS 任务窗格后即可在真机 50 页文档实测。)*
- 早期 4 项真机缺陷（方向双翻转、页脚乱序、假目录、全对象撤销）与 5 轮真模型联调（`文字文稿4`–`18`）已在真机 WPS Writer 上验证过；最新 `src/core/word/*` 改动在 WPS 中重载「文档 Agent」面板后即可生效。

---

---

## 早期题库验收改动

### 第一轮验收跑出来的改动（v1.1）

拿题库跑 A1/B1，模型两次报「人数按数据行计算」：35/32/27、合计 94，
真值是 32/29/24、合计 85。它还建议 `=COUNTA(A3:A37)` 让汇总「不再过期」——
把写死的错数升级成公式化的错数。更刺眼的是结构摘要里写着「备注整列为空」，
而三张表的备注列各有 3 行「重复录入」。

改了三处：

1. **`profile_range` / `inspect_sheet` 直接给三个数**
   列名像主键（学号 / 工号 / 身份证 / 单号…）且行数 ≠ 去重数时，
   回执里带 `keyRows` / `keyDistinct` / `duplicateRows`，配一句
   「报人数用 32，不要用行数 35」。`inspect_sheet` 还提到顶层 `keyConflict`——
   这条会推翻「本表有多少人」，不该埋在列级字段里。
   只认强主键名：手机号、邮箱不进名单，一家人共用一个号码是常态。

2. **首行是合并大标题时，表头自动下移一行**
   这是主键检测之前的一层：默认 `header:true` 会把大标题当表头，
   真表头那行反而被当成数据 —— 35 行的表报成 36 行，列名全空，
   按列名做的判断一个都触发不了。判据很保守（首行 ≤1 格、次行 ≥3 格且六成是文字），
   命中就回 `titleRowSkipped` + `titleRowNote`；显式写了 `header:1` 就不动。

3. **常驻上限 7000 → 8000**
   提示词加了两句（报人数前对主键去重数；别用 COUNTA 修人数）。
   当前 **7084 / 8000**，余量 916。

回归：`bench/key-dup.mjs`（24 项）+ verify 279 → 285 项，全绿。
B1 从此是回归门 —— 再报 94 就不是模型波动，是提示词被无视。
