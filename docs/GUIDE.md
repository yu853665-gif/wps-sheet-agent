# WPS 表格 & 文档双宿主 Agent — 详细使用与开发手册

本手册从精简版 [README.md](../README.md) 拆分而来，保留完整的工具说明、防错红线、事务语义、上下文控制明细、多工作簿约定、Word 引擎概览、Windows 编码注意事项、服务自启机制与常见问题排查。

> 相关文档：[README.md](../README.md)（总览与快速开始）· [docs/API.md](./API.md)（REST 接口完整参考）· [docs/CHANGELOG.md](./CHANGELOG.md)（历轮真机踩坑与演进志）

---

## 目录

- [内置 Agent 详解](#内置-agent)
  - [思考过程与过程上下文](#思考过程每轮一个块)
  - [选中单元格联动](#选中单元格就是这块)
  - [上下文保留与工作表上下文](#上下文保留跨轮不丢)
  - [停止、重试保护与 `{row}` 占位](#停止与重试保护)
  - [表格工具一览](#工具一览)
  - [九类会静默给错结论的地方](#九类会静默给错结论的地方)
  - [`batch` 事务与错误归属](#batch-事务全成或全不成)
  - [上下文控制与明细](#上下文控制)
- [会话持久化](#会话对话不再丢可以开多条可以归档)
- [REST API 与多工作簿](#rest-api)
- [Word Agent（WPS 文字）38 工具速览](#word-agentwps-文字工具真机踩坑与-harness-修复)
- [服务管理与稳定性保障](#服务管理)
- [Windows 编码陷阱](#两个-windows-编码陷阱已踩过)
- [兼容性说明与常见问题](#兼容性说明)

---

## 内置 Agent

### 用法

在面板里直接说需求：

```text
给 D2 写 =SUM(B2:C2)
把 D2:D100 填充成 =B{row}*C{row}
统计每个部门的人数，写到汇总表
给 A1 加粗并设置浅蓝底色
查找所有包含"已签收"的单元格
按总分从高到低排序
把 A1:F20 复制到汇总表，只要值
在第 5 行上面插一行，填上"合计"
冻结首行，方便滚长表
清掉 E 列所有看不清的空格
```

一次含糊的「整理一下这个表」，它会先读现状，再做最保守的几件事（统一数字格式、表头加粗、冻结首行、自适应列宽），不擅自改结构。

### 思考过程（每轮一个块）

发消息后，面板里会出现可折叠的思考块：**规划一次、每一轮工具调用各一个**。

- **规划阶段**：模型本身不带推理（如 `deepseek-chat`）时触发，额外一次轻量调用（流式 SSE，最多 3 行，`max_tokens` 压到 220）。
- **原生推理**：模型自带思考（如 `deepseek-reasoner`、`-r1`、`thinking`、`o1`、`o3`、`qwq` 或首次返回 `reasoning_content`）时直接透传推理内容，自动跳过规划调用。
- 思考内容不进对话历史，也不回传给模型，既省 token 又避免推理模型报字段错误。

设置里提供两个开关：**显示思考过程**（关掉跳过）、**先规划再执行**（仅对非推理模型生效）。

### 过程上下文：公式不再藏在下面

每一次工具调用都会在对话流里插一张可展开卡片，展示工具名、目标地址、公式与回执摘要，耗时与结果一目了然：

```text
▸ ✓ set_formula   Sheet1!I2  =H2+2
     公式   =H2+2
     结果   sheet=Sheet1, address=I2, affected=1
```

### 选中单元格，就是「这块」

用户在表里选中区域后，输入框上方实时显示选区芯片（如 `▣ 明细!A1:C4 · 4 行 × 3 列`）。拖动时只做 3~4 次轻量 JSAPI 调用，发送时才预览前 3 行，并随用户消息注入模型上下文。

| 情况 | 行为 |
|---|---|
| 多区域（`A1:B2,D1:E2`） | 保留逗号、不预读内容，提示词点明「共 N 个不相邻区域」 |
| 超大区域（如整列） | 只给地址，提示模型按需 `read_range` 读取 |
| 点击 `×` | 仅忽略当前选区，切换选区后自动恢复跟随 |

监听采用 `SelectionChange` 事件 + 2.5s 轮询双通道，流式执行期间暂停刷新。外部脚本可通过 `POST /api/selection {"preview":true,"maxRows":3}` 读取。

### 上下文保留：跨轮不丢

| 机制 | 做法 |
|---|---|
| 对话脉络（`turns`） | 每轮记录用户意图与结果摘要（最多 15 轮 / 2200 字符），按句子打分保留首句、约束词句与末句 |
| 工具操作（`recap`） | 每次工具调用记录操作、公式与结果摘要（上限 2800 字符） |
| 工具历史压缩 | 超出预算水位（默认上限 100K、水位 80K）时压早期工具结果，保留关键摘要 |
| 对话轮次保留 | 预算裁剪时至少保留 8 轮对话，且始终保护首条用户需求不被 `shift()` 删除 |

设置中支持自定义「最大工具轮数」（1–100，默认 16）。

### 工作表上下文与新建工作表

每次对话会将当前工作簿结构与打开的工作簿清单注入系统提示，模型不会臆造不存在的表名。`list_sheets` / `manage_sheet` 常驻工具集，支持：

- 先 `manage_sheet({action:"add", name:"毕业统计"})` 建表再写；
- 或直接 `write_range({address:"毕业统计!A1", value:[...], createSheet:true})`。

### 停止与重试保护

- **停止**：点击「停止」立刻中止当前模型请求与工具循环，已写入内容保留。
- **重复调用保护**：同一工具 + 同一参数连续调用会被拦截熔断，不可重试错误（`retryable:false`）第二次直接返回 `EDUP`。
- **并发保护**：同一 Agent 同时只跑一条消息，重复提交返回 `EBUSY`。

### 批量填充的 `{row}` 占位

| 占位 | 含义 | 示例 |
|---|---|---|
| `{row}` | 当前行号 | 第 3 行 → `3` |
| `{col}` | 当前列号（数字） | C 列 → `3` |
| `{colLetter}` | 当前列字母 | C 列 → `C` |
| `{colLetter+1}` | 列字母偏移 | C 列 → `D` |
| `{rowAbs}` | 绝对行引用 | 第 3 行 → `$3` |
| `{colLetterAbs}` | 绝对列引用 | C 列 → `$C` |
| `{cell}` | 当前单元格地址 | → `C3` |

`fill_formula` 同时支持占位符写法（`=A{row}*B{row}`）与首行公式自动递增（`=A2*B2`），`$` 绝对引用与双引号内文本不参与平移。

### 工具一览

表格侧工具按八组组织（共 43 个原生工具）：

| 分组 | 主要工具 | 说明 |
|---|---|---|
| 读取与探索 | `read_range` `inspect_sheet` `find_cells` `locate_extent` `list_sheets` `profile_range` `audit_range` | 支持 `book` 跨簿、`offset` 分页、筛选默认仅读可见行（`visibleOnly:false` 读全部）、`exclude` 排除旁注区、脏数据体检与 `header` 绝对行号定位 |
| 分析与口径 | `analyze_sheet` `spec` `reconcile` `list_blocks` | 多表一站式分组聚合、`_口径` 模板共享、跨表/跨簿勾稽对账与已写块登记查询（`book:"*"`） |
| 写入与填充 | `write_range` `set_formula` `fill_formula` `fill_series` `paste_values` `clear_range` | 支持 `sheets:[...]` 广播、动态公式写后回算验真与 CSE 旧式数组公式拦截 |
| 清洗与转换 | `replace_cells` `remove_duplicates` `coerce_numbers` `filter_to_sheet` `set_filter` | 查找替换（跳过公式格）、去重备份与公式位移、文本型数字转真数值、筛选导出联动分表 |
| 结构与版式 | `sort_range` `insert_delete` `copy_range` `manage_sheet` `merge_cells` `format_range` `auto_fit` `freeze_panes` | 稳定多键排序、跨表/跨簿复制、删表影响预检二次确认、条件格式与冻结窗格 |
| 图表与视觉 | `manage_chart` `manage_image` `create_pivot` | 原生/矩阵双模图表、图片嵌入与管理、数据透视表创建 |
| 血缘与核验 | `trace_formula` `lint_range` `read_format` `verify_text_claims` `link_formulas` | 公式血缘追踪与 `INDIRECT` 候选、死分支/硬编码阈值体检、版式回读、文字结论数据对账、`group_metrics` 分组联动与 `keyDrift` 键漂移检测 |
| 编排与备份 | `batch` `recalculate` `cleanup_backups` `restore_backup` `manage_workbook` | `batch` 事务回滚、强制重算、`_备份_*` 预览清理与还原、多工作簿开关管理 |

### 九类会静默给错结论的地方

1. **筛选后的隐藏行**：`Range.Value2` 默认仍含隐藏行，现 `read_range` 默认仅返回可见行并标注 `hiddenRows`（`visibleOnly:false` 读全部）。
2. **分页与截断**：`read_range` 带 `nextOffset`/`hasMore`，`profile_range` 带 `valuesTruncated`/`omittedValues`/`rowsTruncated`。
3. **旁注区污染**：`profile_range` 支持 `exclude:"J1:Q3"` 跳过右侧统计小块。
4. **文本型数字**：`read_range`/`profile_range` 主动标出 `numericText`，用 `coerce_numbers` 修复。
5. **写错的公式 / 存成文本**：写后全量回读 `settled`，区分公式错误与 `storedAsText`，并同步抽样独立 JS 回算验真。
6. **筛选下的 `profile_range`**：默认仅统计可见行，回报 `skippedHiddenCells` 或 `visibilityWarning`。
7. **筛选字段号越界**：直接报 `ERANGE` 并给出 `1~N` 合法范围。
8. **`find` 的 50 条上限**：超限时显式返回 `truncated:true` 并引导改用 `profile_range`。
9. **删行删过头**：超出数据范围报 `overrun:true`，超出工作表边界直接 `ERANGE` 拒绝。

### `batch` 事务：全成或全不成

传入 `transaction:true` 时：
- 每步修改前抓取「值 + 公式」快照（`captureCells`），失败按反序还原（`restoreCells`）；
- 新建工作表（`createSheet:true` 或 `manage_sheet(add)`）回滚时自动删除新表（`droppedSheets`）；
- 排序、插删行、去重、筛选导出、合并、删表/改名不支持内存事务，需拆开执行（已有 `_备份_*` 保障）；
- 单步超 5 万格拒绝内存快照，提示分块。

### 错误处理与长输出防护

- **错误归属**：工具行与卡片严格按 `tool_call.id` 记账，不串台、带耗时 `ms`。
- **结构化裁剪**：工具结果超长时先裁大数组（标 `valuesTruncated`/`omittedRows`），再裁长字符串，始终保持合法 JSON。
- **参数截断诊断**：`finish_reason:"length"` 截断工具参数时不执行，定位断点和未闭合字段并引导分批写入。
- **文档变更感知**：记住文档名与表名集合，检测到表消失或未保存状态时主动提醒先重读确认。
- **回答/思考预算保护**：正文被 `length` 截断时自动续写最多 2 次；思考耗尽预算导致正文为空时提高输出上限并重做 1 次；DOM 增量采用 `requestAnimationFrame` + `Text.appendData` 避免卡顿。
- **排名表防错**：避免 `LARGE + MATCH` 在并列时错乱，统一走 `paste_values` → `sort_range` → `fill_series`（也可使用 `node server/rebuild-rank.mjs --source Sheet1 --target 软工排名 --major 软工 --key GPA`）。

### 上下文控制

| 机制 | 做法 | 效果 |
|---|---|---|
| 四层分级压缩 | Tier 0 单输出硬顶 → Tier 1 零成本微压缩（读去重、旧写回执凭证化）→ Tier 2 预算感知工具历史压缩 → Tier 3 上游 HTTP 400/413 自动降限重试 | KV-Cache 高命中，极窄窗口也能稳跑 |
| 常驻系统提示 | 约 1.0K token（规则 + 公式速查 + 套路） | 静态前缀稳定命中缓存 |
| 常驻工具与技能 | 高频工具常驻，其余按意图注入；技能按需加载、单条截断 1200 字符 | 常驻总量 `<5000` token |
| BPE 校准估算 | 密集 JSON 标点/数字按 `0.34 tok/char`、中文 `1.0`、常规 ASCII `0.25` | 实测 `qwen4-35b-a3b` 偏差 `<3%` |
| 滞回压缩水位 | 默认上限 100K，达 80% 触发压缩回 58% | 留出安全余量，避免每轮抖动 |

---

## 会话：对话不再丢，可以开多条、可以归档

会话完整保存在 `<数据目录>/sessions/`（默认 `%APPDATA%\kingsoft\wps\jsaddons\sessions\`）：

```text
sessions/
├── index.json        列表索引（缺失时自动按目录重建）
└── <会话id>.json     完整会话：messages（气泡）+ agent.history/turns/recap（模型上下文）
```

- 面板支持新建、切换、改名、归档、恢复与清空归档；按 `sheet` / `word` 宿主隔离保存。
- 保存使用 600ms 防抖 + Promise 串行链，避免快速切换互相覆盖；空会话与已归档会话不落盘。
- 切换会话时同时替换气泡与 Agent 状态（`history` / `turns` / `recap`），工具消息不跨会话恢复。

---

## REST API

服务默认监听 `127.0.0.1:8787`。配置 token 后请求需带 `Authorization: Bearer <token>` 或 `X-Agent-Token: <token>`。完整参数与返回值见 **[docs/API.md](./API.md)**。

### 多工作簿：同时看到，分别修改

所有打开的工作簿均在 `context()` 与 `list_sheets` 中可见（★ 标记活动簿）。

1. **写/改类工具均支持 `book:"文件名"`**，也可在地址前写 `[文件名]Sheet!A1`（省略扩展名可自动匹配）。
2. **落点明确可核对**：返回体一律带 `book`；同名表在多本簿存在时报 `ambiguousSheet`；`address` 内 `[簿]` 与 `book` 冲突报 `EARGS`。
3. **跨簿堆叠 `out` 必须点名簿**：多簿来源而 `out` 未写 `[簿]` 时直接报 `EAMBIG`，避免覆盖活动簿同名表。
4. **备份与回滚跟随目标簿**：`_备份_*`、`captureCells` / `restoreCells`、事务回滚均按所属簿执行。

`spec` 口径模板与 `list_blocks` 块登记同样支持跨簿（`list_blocks({book:"*"})`）；`localStorage` 不可用或被清时可回退至服务端 `agent-blocks.json`。

---

## Word Agent（WPS 文字）：工具、真机踩坑与 Harness 修复

Word 侧采用严格无环的 7 模块内核：`src/core/word/{base,doc,edit,layout,objects,review,thesis}.js`。

### 38 个 Word 工具速览

| 分组 | 工具 | 说明 |
|---|---|---|
| 读取与定位 | `read_doc` `read_range` `search_doc` `find_positions` `read_word_table` `get_section_outline` `audit_doc` `pull_sheet_data` | `read_doc` 支持 `docVersion`、`inTable`、`includeFormat` 与游标续读；`pull_sheet_data` 可直连当前打开的 WPS 表格拉取汇总数据 |
| 编辑与模板 | `insert_text` `replace_paragraph` `replace_range` `replace_doc_text` `delete_paragraphs` `insert_heading` `smart_fill_field` `manage_lists` | 增删返回 `insertedRange` / `shiftDelta` / `neighbors`；支持 `paraRef` 稳定定位 |
| 排版、论文与布局 | `format_paragraphs` `format_text_range` `copy_format` `apply_doc_preset` `format_thesis` `set_page_setup` `manage_header_footer` `insert_break` `insert_toc` | `format_thesis` 覆盖摘要/关键词/三线表/参考文献合规体检与 `preserveExisting*`；`insert_toc` 幂等且带失败回滚 |
| 表格与富对象 | `insert_word_table` `manage_word_table` `manage_bookmarks` `insert_image` `manage_hyperlinks` `manage_notes` `manage_captions` | 原生表格增删行列/合并拆分/三线表/排序/列宽回读；书签与超链接位置安全映射 |
| 校对、审阅与撤销 | `proofread_doc` `track_changes` `manage_comments` `undo_doc` `batch` | 本地零 API 中文校对；50 步撤销栈（跨文档隔离）；`batch` 预检、回滚状态与失败 `replay` |

完整 WPS Writer 真机 COM 踩坑与演进记录见 **[docs/CHANGELOG.md](./CHANGELOG.md)**。

---

## 服务管理

```bash
npm start                # 一键：启动服务 + 注册 + 打开 WPS
npm run daemon           # 后台常驻启动
npm run daemon:status    # 查看状态与健康检查
npm run daemon:stop      # 写入停止闸门并彻底停止
npm run daemon:restart   # 干净重启
npm run server           # 前台调试运行
npm run doctor           # 9 项运行环境体检（scripts/doctor.js）
```

日志位置：`%APPDATA%\kingsoft\wps\jsaddons\agent-server.log`。

### 稳定性与自启机制

- **三层保障 + 双向互活**：`server/watchdog.js` 持续探活并在连续失败后重启服务；`server.js` 反向守护 watchdog；全局 `uncaughtException`/`unhandledRejection` 兜底防止单请求异常退出进程。
- **开机自启**（`setup-task.bat`）：优先注册 Windows 计划任务（XML 带 `<UserId>` → 无 Principal → `/SC ONLOGON`），无管理员权限时自动降级为启动文件夹纯 ASCII `.vbs`（只保留单一路径，避免多路竞抢端口）。
- **`OnAddinLoad` 安全铁律**：严禁在 `OnAddinLoad` 中同步调用 JSAPI（会导致 WPS 主线程死锁），只能排队延迟定时器与读写 `PluginStorage`（`server/verify.js` 静态检查守门）。

### 两个 Windows 编码陷阱（已踩过）

1. **`.bat` 与 `.vbs` 统一纯 ASCII**：避免中文版 Windows 按 GBK 解码 UTF-8 注释/路径导致乱码或弹窗报错。
2. **启动不经过 `cmd.exe`**：`server/launch.js` 直接用 Node `spawn` `server.js`，避免含中文用户名路径被 `%~dp0` 错误解码。

### 后台可视化控制台

服务启动后访问 `http://127.0.0.1:8787/admin`，可查看服务状态、PID、连接数、工具清单、快捷探测操作、REST 接口列表与实时 `[op]` / `[queue]` 操作日志。

---

## 兼容性说明

- 基于 WPS 加载项 JSAPI（`window.Application`），非浏览器扩展；支持 WPS 12.1.0.16910+。
- 颜色使用 6 位十六进制 RGB（内部按 WPS BGR 顺序转换）。
- 数字格式遵循 WPS/Excel 规范（`0.00%`、`#,##0.00`、`yyyy-mm-dd`）。
- 面板 `/src/**` 模块直接从工程目录按 `no-cache` 托管，修改源码后空闲 5 秒自动检测重载；修改 `server/` 代码需运行 `restart.bat` 或 `npm run daemon:restart`。

---

## 常见问题

**功能区没有「表格 Agent」页签**
1. 确认本地服务已运行：`npm run daemon:status` 或 `curl http://127.0.0.1:8787/health`。
2. **完全退出 WPS**（含托盘残留进程）后重启，WPS 仅在启动时扫描加载项。
3. 运行 `npm run register` 并检查 `%APPDATA%\kingsoft\wps\jsaddons\publish.xml`。
4. 查看 `%APPDATA%\kingsoft\wps\jsaddons\agent-server.log` 是否收到 `GET /ribbon.xml -> 200`。
5. 检查 WPS 信任中心是否启用所有加载项，且未在「已禁用的项目」中。

**API 返回「没有已连接的 WPS 加载项」**
打开「表格 Agent → 打开 Agent 面板」，等待顶栏显示「已连接」后再调用。

**面板显示「服务未连接」或模型报错**
先在右上角 ⚙ 确认 Base URL、API Key 与模型名匹配并点「测试连接」。代理返回 4xx/5xx 时不再回落直连，错误信息即为真实上游原因。

**上下文占用一直很高**
点击顶栏预算浮层使用「AI 摘要压缩 / 极速裁剪」，或清空当前会话重新开始。

**生成压测种子工作簿**

```bash
python tests/make-seed.py        # 8 张雷点验收表 -> tests/种子表-2026春季学分绩点.xlsx
python tests/make-cnpc-seed.py   # 2,420 人 × 4 表薪酬总账（已加入 .gitignore，按需生成）
```
