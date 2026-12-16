# WPS 表格 Agent（WpsSheetAgent）

[![WPS Office](https://img.shields.io/badge/WPS%20Office-JSAPI%20Add--in-2563EB)](#快速开始)
[![Node.js](https://img.shields.io/badge/Node.js-18%2B-16A34A)](#快速开始)
[![Tests](https://img.shields.io/badge/Automated%20Tests-1183%20Passing-0F7B57)](#测试与验证)
[![Context Budget](https://img.shields.io/badge/Context%20Budget-%3C100K%20KV--Cache%20Friendly-7C3AED)](#上下文控制)

一个**直接运行在 WPS 表格任务窗格内**的 AI Agent 加载项：用自然语言直接读写单元格、批量填充公式、多表对账、脏数据体检与格式排版；同时对外暴露 **REST API**，任何外部脚本或其它 Agent 都能直接操作当前打开的 WPS 工作簿。

---

## 核心特性

- **40 个专业表格工具**：覆盖区域读写、公式批量填充（`{row}` 占位与回读校验）、分组聚合与跨表/跨簿汇总（`profile_range` / `analyze_sheet`）、脏数据体检（`audit_range`）、公式血缘与静态检查（`trace_formula` / `lint_range`）、多表对账（`reconcile`）与 `batch` 事务回滚。
- **三层安全护栏**：
  - **Chat 只读模式**：UI 切换 + 提示词约束 + 工具层 `EREADONLY` 硬拦截，放心问答分析、绝不误改原表。
  - **存档中心 & 时间点回退**：首次改表前自动落盘检查点（含值、公式、轻量数字格式与合并区；超 5 万格自动降级局部快照），支持 Diff 预览与一键回退（回退前自动再存一份防反悔快照）。
  - **高危操作二次确认**：删表、清空区域、排序、去重、插删行列等破坏性操作弹窗确认后再执行。
- **KV-Cache 友好的上下文压缩引擎**：
  - 静态系统前缀 + 会话单调工具集 + 动态上下文尾部注入，大幅提升 DeepSeek / OpenAI 兼容网关的提示词缓存命中率；
  - 80% → 58% **滞回批量压缩**、真实 `prompt_tokens` 动态校准、参数级读去重（区分公式/分页/可见行）、活跃技能 LRU 淘汰，以及顶栏浮层一键 **AI 摘要压缩 / 极速裁剪**。
- **全链路过程可视化与性能监控**：
  - 推理模型思考链按轮分块流式输出并自动跟滚；
  - 实时统计并展示每次/累计 **输入 Token、缓存命中率、新增 Prefill (`+N`)、输出 Token 与平均输出速度（tok/s）**；
  - 顶栏支持**快捷切换模型**（最近使用 + 主流服务商预设 + 自定义输入）。
- **多会话持久化 & 离线预览**：
  - 会话、操作纪要与结构化摘要由本地服务落盘保存，重开 WPS 或切换工作簿不丢失；
  - 内置 `wps-mock.js` 模拟层，脱离 WPS 也能在浏览器里通过 `npm run dev` 直接预览和调试 UI。

---

## 架构与目录

```
   你 / 外部程序 / 其它 Agent
            │
            │  ① 对话（任务窗格内的 Agent 面板）
            ▼
   ┌────────────────────────────────────────────────┐
   │  WPS 加载项（运行在 WPS 进程内 / 浏览器 Mock） │
   │   ├─ Agent 引擎（agent.js / budget.js / skills）│
   │   ├─ 工具与只读护栏（tools.js / calc.js）       │
   │   ├─ 表格内核 8 模块（src/core/sheet/*）        │
   │   └─ 任务窗格 UI（timeline / archive / modals） │
   └────────────────────────────────────────────────┘
            ▲                    ▲
            │ ② WebSocket 桥接   │ ③ HTTP 托管 + LLM 代理
            │                    │
   ┌────────┴────────────────────┴──────────────────┐
   │  本地服务（Node，127.0.0.1:8787）              │
   │   ├─ REST API（给外部程序调用）                 │
   │   ├─ 静态托管（加载项页面 + /admin 控制台）     │
   │   ├─ 会话与存档中心存储（sessions / checkpoints）│
   │   └─ LLM 代理（绕开浏览器 CORS）                │
   └────────────────────────────────────────────────┘
```

**为什么需要本地服务？** 只有运行在 WPS 进程内的代码才能操作当前打开的文档，所以对外 REST API 必须有一层 WebSocket 转发；同时通过 `http://127.0.0.1:8787/` 同源托管加载项页面，可彻底绕开 `file://` 下的 ES 模块与 CORS 限制。

<details>
<summary>项目核心目录一览</summary>

```text
wps-sheet-agent/
├─ src/core/
│  ├─ agent.js            # Agent 主循环、滞回压缩、技能 LRU、语义折叠
│  ├─ budget.js           # 上下文预算账本、prompt_tokens 校准、成对裁剪
│  ├─ tools.js            # 40 个表格工具定义、参数校验、只读/高危判定
│  ├─ llm.js              # OpenAI 兼容流式/非流式客户端与指标统计
│  ├─ sheet.js            # 表格操作门面（向下聚合 sheet/* 8 个无环模块）
│  ├─ sheet/              # base / read / formula / write / audit / transform / analyze / checkpoint
│  ├─ wps-mock.js         # 离线浏览器预览与演示工作簿模拟层
│  └─ config.js / session.js / checkpoints.js / bridge.js / skills.js
├─ src/ui/
│  ├─ taskpane.{html,css,js}  # 任务窗格主界面（顶栏切模型、上下文预算浮层、Chat/Agent 切换）
│  ├─ timeline.js         # 思考/过程/正文时间线状态机
│  ├─ archive-modal.js    # 存档中心（Diff 预览、时间点回退、表内备份管理）
│  ├─ session-modal.js / settings-modal.js / metrics-ui.js / md.js / ribbon.js
├─ server/
│  ├─ server.js           # HTTP 托管 + WS 桥接 + REST API + LLM 代理
│  ├─ sessions.js / checkpoints.js / daemon.js / register.js / install-task.js
│  └─ selftest.js / verify.js / fakewps.js
└─ pack-release.py        # 一键打包精简交付包 / 完整开发包
```

</details>

---

## 快速开始

### 环境要求

- **Windows 10/11** + **WPS Office 表格**
- **Node.js 18+**（运行本地服务与构建）

### 一键启动（推荐）

首次使用先安装依赖并注册加载项（或直接双击 `install.bat`）：

```bash
npm install
npm start
```

也可以直接双击 `start.bat`。它会自动完成：**启动后台本地服务 → 注册 WPS 加载项 → 打开 WPS 表格**。打开后在顶部功能区点击 **「表格 Agent」→「打开 Agent 面板」** 即可使用。

> **服务必须常驻**。加载项页面由本地服务（默认 `127.0.0.1:8787`）提供，服务未运行时 WPS 无法加载页签。可随时用 `npm run daemon:status` 查看状态，或双击 `setup-task.bat` 配置开机自启。

### 无 WPS 离线预览 UI（开发 / macOS / ARM64 调试）

```bash
npm run dev
# 浏览器打开 http://localhost:3889/src/ui/taskpane.html（自动启用内置演示工作簿）
```

<details>
<summary>手动步骤</summary>

#### 1. 安装依赖

```bash
cd wps-sheet-agent
npm install
```

#### 2. 构建并注册到 WPS

```bash
npm run build
npm run register              # 只注册
node server/register.js --port 8787 --launch   # 注册并启动 WPS
```

或者双击 `install.bat`（自动完成依赖安装、构建、注册）。

注册会在 `%APPDATA%\kingsoft\wps\jsaddons\` 下写入
`publish.xml` 与 `jsplugins.xml`，指向 `http://127.0.0.1:8787/`。

卸载：`npm run unregister`

#### 3. 启动本地服务

```bash
npm run daemon            # 后台常驻，脱离终端
npm run server            # 前台运行（调试用，Ctrl+C 停止）
npm run daemon:status     # 查看状态
npm run daemon:stop       # 停止
```

可选参数：

```bash
node server/server.js --port 9000 --token my-secret-token
```

也可用环境变量 `WPS_AGENT_PORT` / `WPS_AGENT_HOST` / `WPS_AGENT_TOKEN`，
或在 `server/config.json` 里写：

```json
{ "port": 8787, "host": "127.0.0.1", "token": "my-secret-token" }
```

#### 4. 打开 WPS 表格

**完全退出 WPS Office**（关闭所有窗口，任务栏托盘里的图标也要退出），
再重新打开 WPS 表格。

功能区会出现 **「表格 Agent」** 页签，点「打开 Agent 面板」。

> 为什么必须完全退出？WPS 只在启动时扫描一次加载项目录，
> 后台残留的进程会让你以为没装上。

</details>

### 配置模型

点击面板右上角 ⚙ 打开设置，**选择服务商预设 + 填写 API Key** 即可（也支持在顶栏点击模型名快速切换最近使用的模型与预设）：

| 项 | 说明 | 示例 |
|---|---|---|
| 服务商 | 下拉选择，自动带出 Base URL 与默认模型 | OpenCode / DeepSeek / OpenAI / 智谱 / 通义 / Moonshot / SiliconFlow / 自定义 |
| API Key | 服务商密钥 | `sk-...` / `oc_sk_...` |
| API Base URL | OpenAI 兼容端点 | `https://api.deepseek.com/v1` |
| 模型 | 模型名 | `deepseek-chat` / `deepseek-v4.1-flash` |
| 上下文上限 | token 上限（默认 80% 触发滞回压缩回 58%） | `100000` |
| 高危操作确认 | 删表/清空/排序/去重等是否弹窗二次确认 | 默认开启 |

配置自动持久化在 `%APPDATA%\kingsoft\wps\jsaddons\agent-config.json`（不进入 Git 仓库），重开 WPS 或切换工作簿无需重填。点击「测试连接」可即时验证 Key 与模型是否可用。

---

## 测试与验证

项目内置完整的离线自动化测试套件（不依赖真机 WPS，基于 `fakewps.js` 模拟宿主）：

```bash
npm test              # 运行全部核心套件（selftest 637 + e2e 175 + verify 361 + ui-timeline 10 = 1183 项）
npm run test:unit     # 核心内核、工具、预算与压缩单元测试
npm run test:e2e      # 端到端 HTTP/WS/会话/高危确认集成测试
npm run test:verify   # 静态与模块契约校验
npm run test:ui       # 时间线流式状态机与 DOM 顺序校验
```

---

## 打包与 Release 发布

```bash
npm run build         # Vite 构建（目标 chrome80，输出到 dist/）
npm run pack:release  # 调用 pack-release.py 生成精简用户交付包 -> release/wps-sheet-agent-<日期>.zip
python pack-release.py --full  # 生成完整源码开发包（含 tests/ 与 bench/）
npx wpsjs publish     # WPS 官方加载项在线发布打包
```

---

## 内置 Agent

### 用法

在面板里直接说需求：

```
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

一次含糊的「整理一下这个表」，它会先读现状，再做最保守的几件事
（统一数字格式、表头加粗、冻结首行、自适应列宽），不擅自改结构。

### 思考过程（每轮一个块）

发消息后，面板里会出现可折叠的思考块：**规划一次、每一轮工具调用各一个**。

```
▸ 思考 · 计划 · 86 字（点开查看）
  当前文档：分组表.xlsx；工作表：Sheet1、汇总
  1. 先读 Sheet1 的 A1:F40，确认列结构和行数
  2. 按「部门」列聚合计数，公式用 COUNTIF
  3. 结果写到「汇总」表 B2 起，避免覆盖表头

▸ 思考 · 第 3 轮 · 42 字（点开查看）
  ……第 3 轮模型自己的推理……
```

早期整段对话只有一个思考块，用户以为「只有最开始才有思考」，
后面十几轮全是空白。现在按轮次分块，标题带轮次号，一眼看出模型走到哪一步。

两种来源，同一个展示位置：

| 来源 | 触发条件 | 说明 |
|---|---|---|
| 规划阶段 | 模型本身不带推理（如 `deepseek-chat`） | 额外一次轻量调用，**最多 3 行**，同样流式逐字上屏 |
| 原生推理 | 模型自带思考（如 `deepseek-reasoner`） | 直接透传 `reasoning_content`，逐字流式输出 |

规划这条支线以前是**非流式**的：思考块先亮出来，然后干等 3~8 秒才一次性
蹦出整段计划，看着像卡死。现在改走 SSE，第一句话开始就往外滴。
篇幅也在两处一起收口：提示词要求「一行一句、最多 3 行」，`max_tokens` 压到 220 ——
计划只用来对齐方向，细节留给执行轮自己说。

模型名匹配 `reasoner` / `-r1` / `thinking` / `o1` / `o3` / `qwq` 时自动跳过规划调用 —— 它自己会思考，不必花两次钱。

设置里两个开关：

- **显示思考过程** —— 关掉则完全跳过，省一轮调用
- **先规划再执行** —— 只对不带原生推理的模型生效

规划失败不会阻断主流程（比如 Key 错时只会少一段思考，正文照常报错）。

> 思考内容不进对话历史，也不回传给模型 —— 既省 token，也避免推理模型报
> 「不支持 reasoning_content」的错。

### 过程上下文：公式不再藏在下面

每一次工具调用都会在**对话流里**插一张卡片，写了什么公式、改了哪块区域、
结果如何，展开就能看全文：

```
▸ ✓ set_formula   Sheet1!I2  =H2+2
     公式   =H2+2
     结果   sheet=Sheet1, address=I2, affected=1
```

早前所有工具调用都堆在底部那条窄日志里，参数还被截到 80 字符，
公式根本看不见 —— 现在「用了什么公式」是过程的一部分，而不是脚注。

### 选中单元格，就是「这块」

用户在表里选中一块区域，输入框上方立刻出现一条选区：

```
▣ 明细!A1:C4 · 4 行 × 3 列                                        ×
```

- **只做 3~4 次 JSAPI 调用**（`Selection.Address()` / `Rows.Count` / `Columns.Count` / 活动表名）
  就能画出来，所以拖动选区时是跟手的；
- 发送时**才**去读内容，而且只读前 3 行 —— 每选一次就把整块读回来会把 WPS 的
  JS 线程拖慢，而用户大多数时候只是路过点了一下；
- 这条选区会拼进用户消息（不是系统提示），历史和追问里都留得下依据：

```
【用户当前选区】明细!A1:C4（4 行 × 3 列）
内容预览：
  姓名 | 学院 | GPA
  甲 | 计算机 | 3.8
  …（仅预览前几行）
用户说「这里 / 这些 / 这块 / 选中」时，默认指上述选区。
```

三个容易翻车的边界都收口了：

| 情况 | 行为 |
|---|---|
| 多区域（`A1:B2,D1:E2`） | 地址原样保留逗号，**不预读**内容（按首区域读回来的行列会骗人），提示词里点明「共 N 个不相邻区域」 |
| 超大区域（整列 104 万格） | 只给地址，并告诉模型「需要时用 read_range 读」，绝不搬一遍 |
| 不想带这一块 | 点 × 只忽略**当前这一块**；换个选区自动恢复跟随 |

监听是「事件 + 轮询」两条腿：`SelectionChange` 负责立刻，2.5 秒轮询负责「一定」——
个别 WPS 版本对不认识的监听名不报错、只静默失效，只靠事件的话失灵时看起来就是「功能没做」。
执行期间（流式）跳过刷新，免得把工具自己的选区变动当成用户新选区。

外部脚本也能问：`POST /api/selection {"preview":true,"maxRows":3}`。

### 上下文保留：跨轮不丢

| 机制 | 做法 |
|---|---|
| 对话脉络（`turns`） | 每轮记一行「用户要什么 → 答了什么（几个操作、有没有失败）」，随系统提示给模型（最多 15 轮 / 2200 字符） |
| 工具操作（`recap`） | 每次工具调用记一行「做了什么 + 用了什么公式 + 结果摘要」，同样随系统提示（2800 字符） |
| 工具历史压缩 | 超过预算额度（默认上限 100K、水位 80K）时压缩早期结果，但**保留摘要**（读了多少行、写到哪、有没有错），而不是一句「已省略」 |
| 对话轮次保留 | 预算裁剪时至少保留 8 轮对话（早前是 2 轮） |

两份纪要分工不同，缺一不可：`recap` 说明「动过哪些格子」，`turns` 说明「为什么这么动」。
只有 `recap` 时，模型会退回第一版方案重做 —— 它知道写过 A1，但不知道用户中途
说过「不要用公式」。

`turns` 的压缩不是从两端硬切，而是**按句子打分抽取**：首句（要干什么）、
含约束词的句子（不要 / 只能 / 必须 / 注意）、末句（最后的修正）优先保留。
硬切最坏的后果是语义反转 ——「注意不要用公式」从「不要」后面切一刀，
摘要就变成「…用公式」，模型照着半句反话做。公式里的 `*` 也不会被当成
markdown 加粗删掉（`=B2*C2` 不会变成 `=B2C2`）。

效果：跑到第 15 轮时，模型仍然知道「前面写过哪些公式、在哪些区域、用户改过什么主意」，
不会再说「我没有之前的对话内容」而从头再来一遍。

### 轮次上限可自定义

设置里新增「最大工具轮数」，范围 1–100（硬上限），默认 16。
每一轮都要把整段历史重新发一遍，轮数越多 token 越贵，所以上限卡在 100。

### 工作表上下文与新建工作表

每次对话，真实的工作簿结构会随系统提示一起送进模型：

```
【当前工作簿】
文档：分组表_终版.xlsx
工作表（共 2 张）：
  1. Sheet1（数据区 A1:F24，24 行 × 6 列） ← 当前
  2. 汇总（数据区 A1:C8，8 行 × 3 列）
当前选区：$B$2:$D$8（7 行 × 3 列）
```

带上当前选区后，用户说的「这里」「这个区域」才有明确指向。

模型据此知道有哪些表、数据到哪，**不会臆造 `Sheet3` 这类名字**。

需要往新表写数据时（模型会自动选一种）：

- 先 `manage_sheet({action:"add", name:"毕业统计"})` 建表，再写
- 或直接 `write_range({address:"毕业统计!A1", value:[...], createSheet:true})`

`list_sheets` / `manage_sheet` 现在是**常驻工具**，不靠关键词命中 —— 之前它们只在你说「工作表」
「新建表」时才出现，导致「往新表写数据」这种隐含需求拿不到建表工具。

如果目标表确实不存在，报错会直接告诉你下一步：

```
工作表不存在：Sheet3。当前工作簿有：Sheet1、汇总。
若确实要新建，请先调用 manage_sheet 且 action="add", name="Sheet3"，
或给 write_range 传 createSheet=true。
```

### 停止与重试保护

- **停止**：发送后按钮变成「停止」，点了立刻中断当前的模型请求与工具循环，
  已写入的内容保留，不会继续跑。
- **重复调用保护**：同一工具 + 同一参数连续第 3 次时自动中止，并说明原因与最后一次错误 ——
  之前模型会把 8 轮额度全花在同一个必定失败的调用上。
- **失败也有答复**：工具全部失败或轮次耗尽时，会返回「操作未完成：write_range —
  工作表不存在：Sheet3…」这类可读结论，而不是空白。
- **并发**：同一 Agent 同时只跑一条消息。第二条会立刻收到 `EBUSY`「上一条还在执行中」，
  而不是排队或放行 —— 放行会让历史变成 `user, user, assistant, assistant`，
  两个问题、两个答复各自挨在一起，下一轮模型分不清谁答的谁。

### 批量填充的 `{row}` 占位

`fill_formula` 用的模板里：

| 占位 | 含义 | 展开示例 |
|---|---|---|
| `{row}` | 当前行号 | 第 3 行 → `3` |
| `{col}` | 当前列号（数字） | C 列 → `3` |
| `{colLetter}` | 当前列字母 | C 列 → `C` |
| `{rowAbs}` | 绝对行引用 | 第 3 行 → `$3` |
| `{colLetterAbs}` | 绝对列引用 | C 列 → `$C` |
| `{cell}` | 当前单元格地址 | → `C3` |

两种写法都支持：

```js
// ① 占位符
fill_formula({ address: "C2:C100", template: "=A{row}*B{row}" })

// ② 直接给首行公式，按 Excel 填充直觉自动逐行递增
fill_formula({ address: "C2:C100", template: "=A2*B2" })
```

第二种更贴近人的习惯：给 `=A2*B2` 填 `C2:C100`，C2 得 `=A2*B2`、C3 得 `=A3*B3`……
`$` 绝对引用保持不动，双引号内的文本也不参与平移。

### 工具一览

Agent 能调的工具共 37 个，分八组：

**读**（`read_range` `inspect_sheet` `find_cells` `locate_extent`）

| 工具 | 作用 |
|---|---|
| `read_range` | 读值或公式；**`book:"学院A.xlsx"`** 指到别的簿（等价于 `[学院A.xlsx]行管!A1`）。`address` 留空 = 整张已用区域。**有筛选时默认只返回可见行**，并回报 `filter` / `hiddenRows`；`visibleOnly:false` 读全部；`offset` 分页（回报 `nextOffset` / `hasMore`）。**读取按预算返回**：默认 12000 字符（`maxChars` 可调，上限 4 万；`maxCells` 按格数给预算），超了回 `truncatedReason` + `budget` + `nextOffset`，不再出现「rows:52 却只回 3 行」。`verify:true` 逐格核对「有公式但值为空」 |
| `inspect_sheet` | 整表概览，适合先摸清结构 |
| `find_cells` | 按文本找单元格，返回地址 |
| `locate_extent` | 数据最后一行、最后一列 |
| `profile_range` | 列画像；`exclude:"J1:Q3"` 把右侧旁注小统计块整格排除；`valuesTruncated` / `omittedValues` 说明频次榜被砍过；`header` 支持 `1` / `2` / `"auto"`（合并标题行下面才是真表头时用 2）。**多表 `addresses` 合并时默认不给 `pivot`**：列名差一个字符就会整体错位，而错位方阵会被直接写进表，所以只回长表 `table`；确实要方阵传 `pivot:true`，键有同值异型会拒绝输出并给 `keyVariants`。两级分组还会回报 `keyConflicts`（同一子项挂在多个父项下） |
| `analyze_sheet` | **多表一站式**：`{sheets:["行管","环工"], groupBy:"去向", aggs:[...], out:"J1"}` 内部完成分组聚合 → 写块 → 回读校验，每表只回一行摘要。21 张表从 60+ 轮压到 1 轮。**`book`** 指定整批所在的簿；跨簿堆叠时首列写「簿!表」，不会把两本簿的同名专业混成一组。可传 **`spec:"口径名"`** 让 groupBy/aggs 从口径表读；写出的表头与口径不符时回报 `specDrift` |
| `spec` | **口径模板**：`spec({action:"define", name:"去向结构", spec:{groupBy, aggs, columns, block, address, header, out, unit}})` 写进工作簿的 `_口径` 表；之后 `analyze_sheet({spec:"名称"})`、`write_range({spec:"名称", sheets:[…]})` 都引用同一份定义，只替换 `{sheet}`。块模板首行必须与口径列同名同序，派生列（占比/排名）可追加在后 |
| `list_sheets` | 列出工作表与数据区；**`sheets` 永远是全量**（不受结果裁剪影响），`compact:true` 回名字清单 + 各表 `used/rows/cols`（摸底一次到位）。`blocks:true` 改列已写块，见下一行 |
| `list_sheets({blocks:true})` | 列出本工具写过的块（表 / 区域 / 时间 / 来源）；`book:"*"` 看所有打开的工作簿（每条带 `book`）。会话压缩后靠它找回「上一轮写到哪」，不必逐表重探。每簿保留最近 200 条；本地 localStorage 与服务端落盘（`%APPDATA%/kingsoft/wps/jsaddons/agent-blocks.json`）取并集，书名被读成乱码时按后缀合并同族键 |
| `audit_range` | 脏数据体检（只读）：重复行 / 文本型数字 / 首尾空格 / 同值异型 / **必填列为空**。`required:["状态"]` 直接给出行号（专治「总人数差 1」）；`addresses` 一次扫多表（可配 `book`），整列引用先收缩到数据区并回报实际范围，`bySheet[].book` 区分同名表，并带 `headerRow/headerOk/mergeCount`（多表体检一次看清哪张有合并标题、哪张表头取错）。**`header` 数字按工作表绝对行号**（`A3:N23` + `header:3` 就是第 3 行），也可写 `"merge+2"`（跳过合并标题）或 `"rel:2"`；表头取成数字行时回 `headerWarning` |

**写**（`write_range` `set_formula` `fill_formula` `fill_series` `paste_values` `clear_range`）

| 工具 | 作用 |
|---|---|
| `write_range` | 写值/公式，支持二维数组；**`book`** 指定目标簿（广播时整批落这本，`sheets` 里各自带 `[簿]` 的以自带为准）；`createSheet:true` 可自动建表。数组入参被字符串化时会**结构化还原**，解析不了直接报错，不会降级成文本。**`sheets:[...]` 广播**：同一份数组一次写多张同构表，块内 `{sheet}` 按表名替换；每张表数据不同时用 **`values:{"行管":[…],"环工":[…]}`**（可加 `"*"` 作默认）；**`verify:true`** 写后自读首末行比对；`address` 只给左上角时按数组尺寸自动扩区 |
| `set_formula` | 给单元格设公式 |
| `fill_formula` | 整区域填公式，占位符或自动递增两种写法。`{colLetter}` 随列递增，还支持 `{colLetter+1}` 偏移；返回逐列公式预览便于自检 |
| `fill_series` | 填数字序列（1、2、3…），名次/编号列用它，比 `=ROW()-1` 稳 |
| `paste_values` | 公式固化为静态值（公式→值）。排序动态公式表前必须先做这一步 |
| `clear_range` | 清内容或清格式 |

**结构**（`sort_range` `insert_delete` `copy_range` `manage_sheet` `list_sheets` `merge_cells`）

| 工具 | 作用 |
|---|---|
| `sort_range` | 按列排序，**稳定**（并列行保持原序）、支持最多 3 个键、默认首行是表头；排序后回读自检并回报并列行数 |
| `insert_delete` | 插入/删除整行或整列 |
| `copy_range` | 复制到别处（可跨表），`onlyValues` 只搬值 |
| `manage_sheet` | 新建 / 删除 / 重命名 / 列出工作表；**`book`** 可在指定的簿里改结构；delete 需 `confirm:true`（先不带调一次看数据量与公式引用）；失败带错误码（`EEXIST` / `ENAME` / `EPERM` / `EREF` / `ENOENT`） |
| `list_sheets` | 列出工作表与数据区；`blocks:true` 改列已写块 |
| `merge_cells` | 合并或取消合并 |

**版式**（`format_range` `auto_fit` `freeze_panes`）

| 工具 | 作用 |
|---|---|
| `format_range` | 数字格式、字体、颜色、对齐、列宽行高 |
| `auto_fit` | 自适应列宽或行高 |
| `freeze_panes` | 冻结首行 / 首列 / 指定单元格 |

**看清**（`trace_formula` `lint_range` `read_format` `verify_text_claims`）

| 工具 | 作用 |
|---|---|
| `trace_formula` | 公式血缘。`precedents` 解出依赖谁（支持 `[簿]表!A1`）；`dependents` 默认扫**所有打开的簿**，并识别 **「逐行硬对齐」**（`A4=汇总!A3`、`A5=汇总!A4`…）：这种结构一排序就整列错位且不报错，回报里直接点名。**`INDIRECT` 会给候选**（`indirect.candidates`：哪一格的值拼出哪张表、取哪个区域），明确标 `confidence:"candidate"`、不计入 `hits` |
| `lint_range` | 公式体检：`hardcodedThreshold`（`0.60` 这种两位小数也报）、`deadBranch`（按同行实际取值逐行代入，条件从不成立；**表头/空行/文本行逐行跳过，不再整块放弃**；支持 `>=53.43%` 这类百分比字面量，也支持 `IF(条件,…)` 没有 AND/OR 的裸条件）、`relativeRange`、`swallowedError`。回执分开给「查过多少行/条件」与「跳过多少行次」；判不了的条件进 `deadBranchUnverified`，不静默。公式格读回空值时自动重算一次 |
| `read_format` | 读版式：合并区、数字格式（多点采样）、列宽、条件格式、冻结。**读不到时 `merges:null` + `mergeStatus:"unknown"`** —— null 是未知，不是「没有合并」；其余读不到的项进 `unavailable` |
| `verify_text_claims` | 核对手写结论。按 `label` 抽数字与数据区比，但**先分清是不是同一个指标**：①结论只针对某一类时，整列不符会自动找匹配子集（`matchedSubsets`：按哪一列哪一类、多少行）；②也支持显式 `where:{col,eq}` / `where:{col,in:[…]}` / `where:{col,header:true,eq}` / `subset:"E4:E24=升学型"`；③`思政3.76、俄语3.62` 这种顿号并列值不当区间比（`skipped`）；④量级差 5 倍以上（如 GPA 对升学率）进 `needsReview`，**不判文字错**；⑤单值只要求落在区间内；⑥区间连接符认 `– — ~ ～ - － ﹣ 至 到`，先取 min/max 再比。`byLabel` 逐项给 `ok/mismatch/skipped/otherMetric`，`whereApplied` 给命中与排除行数 —— 没比对的不许沉默 |

**编排**（`batch` `recalculate`）

| 工具 | 作用 |
|---|---|
| `batch` | 一次执行多步，每步 `{tool, args}`；`stopOnError:true` 遇错即停；`transaction:true` 任一步失败就把前面写入的单元格还原。结果超体积时**逐步压缩而不是整块丢弃**：结论字段全留、**读取步骤至少保 5 行**并标 `valuesTotal/valuesOmitted`；`detail:"compact"` 只回摘要 —— 直接省略 `values` 键（不回空数组），保留 `rows/truncated/nextOffset/valuesTotal/valuesOmitted` |
| `recalculate` | 触发重算 |
| `cleanup_backups` | 列出 / 清理 `_备份_*` 表，默认只预览（`dryRun:true`），确认后 `dryRun:false` 才删 |

`batch` 是效率关键：写表头 + 填公式 + 设格式原本要三轮调用，合并成一轮即可。
每多一轮往返，整段对话历史都要重传一次，所以它同时也是最省 token 的做法。

### 九类会静默给错结论的地方

这些事的共同点是：表看起来完全正常，结果却悄悄算错。

**① 筛选后的隐藏行。** 开筛选后 `Range.Value2` 仍然返回全部行，读起来和没筛选一模一样。
用户先手动筛过、再让 Agent 统计，隐藏行会被一起算进去，而且不报任何错。
现在 `read_range` 默认只返回可见行，回报里带：

```json
"filter": { "on": true, "filterMode": true, "criteria": [{ "column": 2, "criteria": "计算机" }] },
"hiddenRows": 12,
"hiddenNote": "本区域有 12 行被筛选隐藏，默认不返回……"
```

要全量核对时显式传 `visibleOnly:false` —— 这个参数不会因为「检测到筛选」而失效。

**② 分页与截断。** `read_range` 之前只有 `maxRows`，超出就只给前 200 行；
`profile_range` 的频次榜被砍到 21 条时，字段里看不出「这里砍过」。
现在 `read_range` 支持 `offset` 并回报 `nextOffset` / `hasMore`；
`profile_range` 每列回报 `listed` / `valuesTruncated` / `omittedValues`，行被截时报 `rowsTruncated`。

**③ 旁注区。** 表右侧常驻一块小统计（J1:Q3），它会把 UsedRange 撑到 Q 列，
M、Q 这类占位列于是也进了采样，样本里出现「380」「4986」。
`profile_range` 现在支持 `exclude:"J1:Q3"`（多个用逗号分隔），整格跳过并回报 `excluded`。

**④ 文本型数字。** GPA 列存成文本时读回来是 `"4.27"`，看起来正常，
但 `>=3.5` 在公式里按文本比较，结果可能全真或全假。
`read_range` 与 `profile_range` 都会点名 `numericText` / `numericTextSamples`；
要修就用 `coerce_numbers`（顺手把单元格格式设成 General，否则写数字进去还是文本）。

**⑤ 写错的公式。** 以前写后体检只探测左上角 3×3，错误公式不在角落就一个都报不出来；
单元格是文本格式时公式会被存成文本，值恒为空，看起来像「公式没算」。
现在按写入区域全量回读，`settled` 里分开三种病：

```json
"settled": {
  "probed": 8, "formulaCells": 8,
  "errorCount": 1, "errors": [{ "cell": "H1", "formula": "=1/0", "error": "#DIV/0!" }],
  "storedAsText": 2, "storedAsTextSamples": ["B3", "B4"]
}
```

并且结论会写进 `warning` —— 只放在 `settled` 里，模型很容易整段略过。

**⑥ 筛选下的 `profile_range`。** `read_range` 早就只返回可见行，`profile_range` 却把整列
（含隐藏行）一起算进 min/avg/去重 —— 屏幕上筛出「90 分以上」，统计却说最低 60。
现在筛选开启时只统计可见行，回报 `filter.hiddenRows` / `visibleRows` / `skippedHiddenCells`；
读不到可见性时给 `visibilityWarning`，绝不假装知道。

**⑦ 筛选字段号越界。** `field:9` 打到一张 3 列的表上，多数版本不报错，而是筛出一个空结果，
回报里只有「隐藏了全部行」—— 看起来像「这一列确实没有 90 分」。
现在直接报 `ERANGE` 并给出 1~N 的合法区间，也不会被包成一句「打开筛选失败」。

**⑧ `find` 的 50 条上限。** 1 万行里「甲院」有 3333 个，以前只回 50 条、字段里毫无迹象，
模型当成「一共 50 个」去算比例。现在超限时带 `truncated:true` / `shown`，
并提示改用 `profile_range` 或 `count_greater` 精确计数。

**⑨ 删行删过头。** `count:9999` 打到一张 5 行的表上不会报错，它会真的删掉 9999 行、
把下方内容一起移走。现在超出数据范围时给 `overrun:true` + `countNote`（多删的是空行），
超出工作表边界（1048576 行）直接 `ERANGE` 拒绝。

### batch 事务：全成或全不成

`batch` 以前只是「依次调用」：第 3 步失败时，前两步的写入留在表上，回报里只有一句 error。
现在传 `transaction:true`：

- 每步动手前抓一份「值 + 公式」快照（`captureCells`），失败时按相反顺序写回（`restoreCells`）；
- 回滚结果在 `transaction.rolledBack` / `restoredSteps` 里，回滚失败的步骤单独列 `failedRestores`；
- 排序、插删行、去重、筛选导出、合并**不能**进事务 —— 它们会改变「行号 → 数据」的对应关系，
  把值写回原地址只会得到错位的表。遇到这类步骤直接报错让你拆开（它们本来就有 `_备份_*`）；
- 单步超过 5 万格不做内存快照，直接报错建议拆小块。

**新表也能进事务了。** 以前事务预检会去抓快照，而新表还不存在，
于是 `createSheet:true` 一律被判「表不存在」并整批回滚 —— 建表 + 写数据永远不能放在一起。
现在新表没有旧数据要还原，跳过快照、只登记名字，回滚时**把这张新表删掉**：

```json
"transaction": {
  "enabled": true, "rolledBack": true, "restoredSteps": 1,
  "droppedSheets": ["二次汇总"]
}
```

`manage_sheet` 在事务里也分开了：`add` 可以（回滚 = 删掉新表），
`delete` / `rename` 仍然拒绝 —— 它们动的是已有数据和引用关系，快照还原不了。
`droppedSheets` 里出现 `{ name, error }` 说明有表没删掉，回滚不算干净。

### 错误不会串台，也不会被无意义地重试

这一组修的都是「信息失真」——功能缺失可以绕，照着错的线索去改才是真事故。

**① 错误归属。** 面板结束一个工具时，以前拿「最后一行」兜底：
当前工具的错误被写到上一条工具行上，`read_range` 失败却显示上一轮 `batch` 的「表不存在」。
现在事件带 `tool_call` 的 `id`，工具行与过程卡片都按 id 记账；找不到对应行就不写，绝不改写别人的行。
`tool_end` 还带 `ms`，耗时不用再靠猜。

**② 不可重试的错误只试一次。** 参数坏了（不是合法 JSON、字段不认识、区域越界、表名不存在）
时，原样重试一万次结果都一样。现在工具结果带 `retryable`：

- `retryable:false` → 同一参数第二次调用**直接拒绝**（`code:"EDUP"`），并把上一次的真实错误带回去；
- 超时、加载项断开这类瞬时故障仍是 `retryable:true`，重试有意义。

**③ 参数被截断会说清楚。** `finish_reason:"length"` 且有工具调用，说明参数被输出上限砍断，
再「修」也是猜的。现在不执行，并给出字段级诊断：

```
工具参数被输出长度上限截断，未执行（不是语法写错，是写不下了）。
工具：write_range；参数原长 51 字符。
· 参数在 51 字符处断开（未闭合：[@34、[@47）
· 本轮输出上限约 2560 字符，已用 51
· 最后一个字段是 "value"（已写 17 字符），它最可能是写不下的那一段
· 按行分批写：每次 write_range 只带 20~50 行，用不同地址分多次调用
```

只差一个闭合括号（`{"address":"A1"`）时不会误判成数据超长，而是提示「补全即可」。

**④ 工具结果裁剪后仍是合法 JSON。** 以前按字符切，`read_range` 回来 20 行会变成
`{"rows":20,"values":[["姓名","人数"],` 这种半截 JSON —— 模型读到的既不是数据也不是错误。
现在对象走结构化裁剪：先砍大数组（并标 `valuesTruncated`/`omittedRows`），再砍长字符串，
最后只留结论字段（`error`/`code`/`retryable`/`address`/`rows`…），结构始终完整。

**⑤ 文档变了会提醒。** 上一次说「已验证 B2 没问题」，用户重启 WPS 没保存，表就没了 ——
这一轮模型还拿旧结论往下走。会话层记住「文档名 + 表名集合」，变了就在消息前注入：

```
【文档已变更】消失的表：汇总。之前关于这些表的结论（尤其是「已验证通过」）可能已经失效，
涉及它们时先重新 read_range 确认，不要直接沿用上面的纪要。
```

文档从未保存过时也会明确说一句（只在第一条消息里，避免变成噪音）。

### 删表要二次确认

删表是唯一「不可逆且影响跨表」的操作，以前直接执行：既不报有多少行数据，
也不报被几个公式引用，删完才发现汇总表全是 `#REF!`。

现在不带 `confirm:true` 只回报影响，不删：

```json
{
  "action": "delete", "deleted": false, "needsConfirm": true,
  "dataRows": 2, "dataCells": 4, "usedRange": "A1:B2",
  "formulaRefs": 3, "referencingSheets": ["汇总"], "refSamples": ["B2: =VLOOKUP(...)"],
  "warning": "尚未删除。「待删表」有 4 个非空格（A1:B2）；3 个公式引用了它……"
}
```

确认要删再带 `confirm:true`。引用扫描只找「含公式的格子」（`SpecialCells(-4123)`），
不逐格读全表，2 万格后停止并标 `refsTruncated`。

### 布尔值返回布尔，不是文本

`=X2>15` 这类逻辑公式经 `Value2` 读回来是 JS 布尔。以前把它统一成 `"TRUE"`/`"FALSE"` 字符串，
模型拿到字符串塞进 `IF` / 比较式，一律按文本处理，判断直接反了。
现在返回 JSON 布尔 `true`/`false`，并带 `booleanNote` 说明；写回时原样传布尔即可。

### `affected` 不再骗人

`write_range` 的 `affected` 现在等于「这次调用碰过多少格」，**包含被清空的格**。
以前只数非空格，清空 12 格回 `affected:0`，看起来像什么都没写进去。
要判断真正写了多少，看 `written.cells`；`cleared` 单独报，`clearedNote` 会把这个口径说清楚。

### 备份表不会只增不减

备份覆盖的是**扩区后的实际写入区**（`address:"A1"` + 3×3 矩阵 → 备份 A1:C3，不再只存左上角一格）；
备份名在本会话内不复用，早先回执里的名字不会指向后来新建的内容。

排序 / 去重 / 固化 / 删表都会生成 `_备份_<表名>_<月日-时分秒>`。每张源表自动保留最新 3 份，
但之前没有主动清理的口子，而规则又说「不要删备份」，迭代几轮就满地都是。
`cleanup_backups` 默认 **只预览**：

```json
{ "scanned": 7, "dryRun": true, "keep": 1, "kept": ["_备份_Sheet1_1206-1930"], "wouldDelete": [...] }
```

确认后传 `dryRun:false` 才真删；关不掉 WPS 的删表确认框时会返回 `blocked:true` 并一张都不删
（绝不为了清理把加载项卡死在模态框上）。

### 回答被长度截断时

`max_tokens` 撞满时正文会在半句话处断掉（真机上见过「看完 Sheet3 里这」，
以及只写了半截的 markdown 表头「| | 人数 |」），上游认为这一轮已结束，界面没有任何迹象。

- 判定不只看 `finish_reason`：不少兼容网关根本不发这个字段。
  正文估算 token 已达 `max_tokens` 的 85% 时也会按「疑似截断」处理；
- `length` → 自动补「从断点继续」，**最多 2 次**（一段长结论被砍成三截也够接上），
  拼进同一条回答；续写时明确要求「从断掉的那一行继续」，避免重新开头；
- 补完仍是 `length` → 在回复末尾追加说明（走流式输出，流式面板也能看到）；
- 续写本身失败（网络断）不再静默：会写「续写中断：xxx，可以让我继续」，
  否则用户以为回答本来就到这里结束；
- `send()` 的返回值里带 `finishReason` 与 `continued`，`truncated` 事件带 `reason`/`chars`/`tokens`，可事后取证。

### 思考很长的时候

推理模型（deepseek-v4.1-flash 这类）会把 `reasoning_content` 一起算进 `max_tokens`。
思考一长，会连着出三个问题，这一轮把它们分别处理了。

**① 思考把输出预算吃光，续写救不回来。**
思考写到 3000 多、正文只剩几十个 token，`finish_reason` 同样是 `length`，
但下一次请求它还得从头想一遍 —— 补两次、两次都被吃光，用户看到的还是半句话。
现在识别这种情况（思考 > 输出上限 40% 且正文 < 30%），只补一次，然后直接说清原因：

```
（这次输出上限 4096 token 里约 2640 花在思考上，正文只剩 3 左右 ——
  续写救不了这种情况。把「最大输出」调大，或把需求拆小一点。）
```

`truncated` 事件的 `reason` 会标成 `thinking-budget`，并带 `thinkTokens` / `bodyTokens`。

**② 规划调用的思考会被当成计划。**
规划只给 220 token，推理模型光思考就用光了，正文为空 ——
以前把整段内心独白当计划刷上屏，用户看到一大片「嗯，我需要先看看…」。
现在：只取思考末尾 3 行、压到 240 字，并标注「以下是思考末尾片段」；
另外**第一次收到 reasoning 就记住这是推理模型**，之后不再多跑一次规划调用
（`isReasoningModel()` 靠名字猜，`deepseek-v4.1-flash` 这种名字它猜不出来）。

**③ 几千个 delta 把面板拖卡。**
一轮思考能有几千个流式片段。以前每个片段都 `textContent +=` + `scrollTop = scrollHeight`，
前者是 O(n²)、后者每次都强制重排，几万字下来面板就明显卡顿。
现在：

- 增量先攒在缓冲区，`requestAnimationFrame` 一帧只写一次，用 `Text.appendData` 追加；
- 滚动只在「用户本来就在底部」时跟随，往上翻就停止（发送新消息时强制回底）；
- 思考正文最多往 DOM 里放 2 万字，超出只累计字数，标题里显示「共 N 字，只显示前 20k」；
- 进会话记录时只存前 2000 字 —— 否则 16 轮就是几十万字符，保存会话会明显变慢。

**④ 干脆一个字都不说：正文为空。**
最难受的一种。思考写到 9000 多字，正文是空字符串，也没有工具调用 ——
`finish_reason=length`，但**没有断点**，续写无从下手。
以前这种轮次被当成正常结束，面板只剩一句「未产生文字回复」：
用户看着一整屏思考，方案其实已经想好了，却什么都没拿到。

现在把这种轮次当成「没交卷」而不是「交卷了但short」：

- 判定：正文 `trim()` 后为空，且（`finish_reason=length` 或思考 ≥ 800 字）；
- 重做一次，指令说清「你上一条只输出了思考过程，正文是空的」，
  要求它**直接产出**：要动表就直接调工具，不动表就直接写结论，不要复述思考；
- 同时把输出上限翻倍（`min(max(2×, 8192), 16384)`）—— 不提高的话它再想一遍又吃光，
  会陷入「每次都只想不说」的死循环；
- 只重做一次。第二次还是空，就把**思考的末尾交给用户**（并注明这不是正文），
  而不是返回空串；连思考都没有时，报出 `finish_reason` 与 token 拆分；
- 重做这件事会发一条 `notice` 事件，显示在过程区（不是消息流 ——
  它不是对话内容，混进去会在会话恢复时变成一句假的「助手说过的话」）。

真机验证（deepseek-v4.1-flash，`max_tokens=600` 强压）：

```
A) finish_reason=length，正文 0 字，思考 1379 字      ← 复现
B) 带重做指令、上限 8192 → finish_reason=stop，正文 1812 字   ← 救回
```

代价是慢：重做那一轮它仍会想 8000 多字（约 90 秒）。
所以**根本解还是把「最大输出」调大**（4096 → 8192），一次就能写完。

### 排名表：为什么不能用 LARGE + MATCH

用 `=IFERROR(INDEX(列,MATCH(LARGE(辅助列,n),辅助列,0)),"")` 在表里「动态算排名」，
在有并列值时必然错乱：

- `MATCH` 遇到重复值**永远返回第一个匹配行** —— 并列的行互相抢同一个位置，
  一部分行被重复取、一部分行被丢掉；
- 排序动作本身会改变 `LARGE` 的 k 序，行与名次互相错位
  （真机实测：名次 1 的 GPA 是 3.22，名次 2 是 3.32，名次 3 是 3.69）。

正确姿势（也是 Agent 被提示的固定流程）：

1. `paste_values` —— 把公式固化成静态值；
2. `sort_range` —— 稳定多键排序（主键降序，并列按次键升序，原序兜底）；
3. `fill_series` —— 写名次列（1、2、3…）。

一次性重建整张排名表：

```bash
node server/rebuild-rank.mjs --source Sheet1 --target 软工排名 --major 软工 --key GPA
# 先看统计不写表：加 --dry-run
```

脚本会读源表 → 按专业筛选 → 内存稳定排序 → 写回静态值 → 填名次 → 回读校验
（校验 `GPA` 是否单调递减、名次列是否连续），任何一项不过就以非零码退出。

### 上下文控制

长任务真正的成本不在对话，而在「工具调用留下的东西」。这一轮盯住了三处：

**① 写类调用的参数（最大的一笔）。**
一次 `write_range` 写 500 行 × 6 列，参数 19.8K 字符（约 18K token），
而结果只有一句 `affected: 3006`。这条调用留在历史里，**每一轮请求都要重发一遍**。
现在执行完就把历史里那份参数换成精简版：

```
"value":"[500 行 × 3 列数据，共 19818 字符；该次调用已执行完毕，此参数为省略标记，不要当作待写入的数据]"
```

实测：30 轮压力测试里 10 次大写入，第二轮请求体从 31.8K 降到 12.2K 字节。
精简版仍是合法 JSON、不新增字段（模型照抄参数重发时不会撞上「未知参数」）。

**② 同一块被反复读。**
`read A1:C20` → 换个写法学再读一次 → 改两格再读一次。现在每轮做一次无损去重：
旧的换成「同一区域 S!A1:C20 的更早一次 read_range 结果已省略，以最新一次为准」，
写类工具不参与（否则模型会以为没写过）。

**③ 第一句需求被 trim 掉。**
`trim()` 原来从头部一路 `shift()`，跑到第 40 轮时「用户到底要干什么」已经被删了 ——
模型于是自作主张改方向，或者反问「你想做什么」。
现在第一条 user 消息受保护，只从它后面开始删。

顺带：会话纪要上限从 4000 字符压到 2800（它每轮都随系统提示重发）；
`batch` 的摘要改成「3 步 / 实际执行 2 / 2 成功 / 1 失败（第 2 步 b：区域越界），事务已回滚」，
原来这种调用摘要里是空的。

`send()` 的返回值多了一份 `context` 账目，面板顶栏的 tooltip 会显示
「本轮工具消息 N 条，其中 X 条调用参数已精简、Y 条重复读取已省略」。

### 上下文控制明细

| 机制 | 做法 | 效果 |
|---|---|---|
| 常驻系统提示 | 一次性约 1.0K token（规则 + 公式速查 + 常见套路） | 该说的说透，不靠模型猜 |
| 常驻工具 | 11 个高频工具常驻，其余 8 个按意图加入 | 常驻部分约 2.5K token |
| 技能按需加载 | 13 个技能按关键词命中，最多注入 3 个 | 无关输入不占技能上下文 |
| 技能正文截断 | 单技能上限 1200 字符 | 单个技能无法独吞预算 |
| 工具结果截断 | 单次结果上限 3000 字符（结构化裁剪，仍是合法 JSON） | 大块读取不撑爆上下文 |
| 工具历史入账 | 每轮把工具调用历史登记进预算 | 面板显示的数字才等于真实请求大小 |
| 压缩时机 | 到上限的 **80%**（默认 100K → 80K）才开始压 | 不到水位一个字不裁，尽量多留上下文 |
| 压缩顺序 | 先压早期工具结果（留摘要）→ 再丢最旧对话轮次 | 优先牺牲最不值钱的部分 |
| 预算水位 | 目标 80K 触发 / 硬上限 100K | 始终留出 20K 安全余量 |

常驻部分（提示词 + 工具）实测约 **2.5K token**，只占 4K 初始预算，
离 80K 的压缩水位还很远 —— 这一点有单元测试钉住（提示词 > 800 token 且常驻总量 < 5000）。

> 提示词点名的工具**必须**在常驻集里，否则模型会去调一个已被裁掉的工具。
> 这条也有测试守着：常见请求下，提示词提到的工具名都必须在可用清单中。

面板右上角实时显示占用，形如 `12.4K / 100K`，超过 80% 变黄预警。

---

## 会话：对话不再丢，可以开多条、可以归档

### 为什么不在面板里存

面板是 WPS 内嵌网页，每次打开都是新的上下文。早期把消息 HTML 塞进
`sessionStorage`，只能扛住「面板自己 reload」——关掉 WPS、换文档、清缓存就全丢。
更麻烦的是：那只恢复了**气泡**，模型侧的上下文根本没存，重开之后界面看着有历史，
一问「刚才那张表」它完全不知道在说什么。

现在两样一起存，放在本地服务的数据目录：

```
<数据目录>/sessions/
├── index.json        列表索引（只读它，不扫目录）
└── <会话id>.json     完整会话：messages（展示）+ agent.history/recap（模型上下文）
```

`<数据目录>` 就是放 `agent-config.json` 的那个目录（默认
`%APPDATA%\kingsoft\wps\jsaddons`）。session 文件是普通 JSON，可以直接看、
可以直接备份，索引丢了还会按目录里的文件自动重建 —— **文件才是真相，索引只是派生**。

### 用法

- 顶栏下方是会话条：显示当前会话标题，点开就是列表；右边 `＋` 直接新建。
- 列表分「进行中 / 已归档」两个页签。行内可以打开、改名、归档、删除。
- 归档**不是删除**：只是从进行中列表收起来，随时「恢复」，或者手动「清空归档」。
- 每个会话按更新时间倒序，带条数、文档名，鼠标悬停显示最后一句用户输入。
- 新会话的标题自动取第一条用户消息（去掉「帮我/请」这类前缀，截断 24 字），
  手动改过之后就不再自动覆盖。

### 切换会话时发生了什么

不只是换一屏气泡，而是把模型上下文一起换掉：

```js
agent.reset()
agent.importState(session.agent)   // history: user/assistant 文本 + turns 对话脉络 + recap 操作纪要
```

工具调用消息（`assistant.tool_calls` + `role:tool`）**不**跨会话恢复：
它们与当轮请求的 `tool_call_id` 绑定，硬塞回去只会让模型看到一串无主的工具结果。
真正需要延续的信息（聊过什么、写过什么公式、动过哪个区域）在 `turns` 与 `recap` 里，
够用且便宜。旧会话文件没有 `turns` 字段也能直接读，只是那一版之前的对话没有逐轮摘要。

### 几个实现上的取舍

| 问题 | 做法 | 原因 |
|---|---|---|
| 什么时候写盘 | 每条消息防抖 600ms + 一轮任务结束立即写 | 连续刷屏不写几百次，但任务完成必须落盘 |
| 并发写同一文件 | 保存串成一条 Promise 链 | 快速切换时后改的必须后写，否则会被覆盖 |
| 空会话 | 不写盘 | 否则每点一次「新会话」多一条垃圾记录 |
| 已归档会话 | 不再写 | 否则会把服务端的 `archived` 覆盖回 false |
| 会话 id | 只允许 `[A-Za-z0-9_-]{4,48}` | 防止 `../` 路径穿越 |
| 容量 | 单会话 400 条消息、单条 120KB；总数超 500 只清理最旧的**已归档** | 绝不按时间删进行中的会话 |
| 列表性能 | 只读 `index.json` | 几十条会话时逐文件解析会让面板打开变慢 |

### 接口

```
GET  /api/sessions                 列表（进行中 + 已归档 + activeId）
GET  /api/sessions?id=<id>         单个会话全文
POST /api/sessions                 {action: save|archive|unarchive|rename|delete|active|purge-archived}
```

会话接口免鉴权（和 `/config` 一样），面板直接调用；外部程序也可以用它做备份或迁移。

---

## REST API

服务默认监听 `127.0.0.1:8787`。配置了 token 时，需带
`Authorization: Bearer <token>` 或 `X-Agent-Token: <token>`。

所有接口返回 `{"ok": true, "result": ...}`；出错返回 `{"ok": false, "error": "..."}`。
`/health` 与 `/status` 直接返回顶层字段。

### 元信息

| 方法 | 路径 | 说明 |
|---|---|---|
| GET | `/health` | 健康检查，含已连接加载项数 |
| GET | `/status` | 连接详情（连接时间、文档名、工作表） |
| GET | `/api/sheets` | 列出工作簿的工作表 |

### 读写表格

| 方法 | 路径 | 请求体 | 说明 |
|---|---|---|---|
| POST | `/api/read` | `{address, formula?, maxRows?, offset?, visibleOnly?, verify?}` | 读区域。`offset` 分页（回报 `nextOffset`）；有筛选时默认只回可见行，`visibleOnly:false` 读全部 |
| POST | `/api/write` | `{address, value, formula?}` | 写值/公式。字符串以 `=` 开头按公式写 |
| POST | `/api/formula` | `{address, formula}` | 设置单元格公式 |
| POST | `/api/fill-formula` | `{address, template}` | 批量填充公式（`{row}` / `{colLetter}` / `{colLetter+1}`） |
| POST | `/api/fill-series` | `{address, start?, step?, direction?}` | 填数字序列（名次/编号列） |
| POST | `/api/paste-values` | `{address, to?, createSheet?}` | 公式固化为静态值 |
| POST | `/api/clear` | `{address, formats?}` | 清空内容（或格式） |
| POST | `/api/replace` | `{address, what, to?, matchCase?, wholeCell?}` | 查找替换（跳过公式格，返回命中数） |
| POST | `/api/dedupe` | `{address, columns?, header?, backup?}` | 按列去重（默认先备份） |
| POST | `/api/filter-to-sheet` | `{source, filter, target, columns?, header?}` | 按条件筛选导出到新表（源表不动） |
| POST | `/api/filter` | `{address, on?, field?, criteria?}` | 自动筛选开关；给 `field`+`criteria` 会真的按条件隐藏行并回报 `hiddenRows` |
| POST | `/api/format` | `{address, format}` | 设置格式 |
| POST | `/api/merge` | `{address, on}` | 合并/取消合并 |
| POST | `/api/recalculate` | `{full?}` | 重算 |
| POST | `/api/inspect` | `{address, maxRows?}` | 区域内容概览 |
| POST | `/api/profile` | `{address?, topN?, exclude?}` | 列画像：去重值+频次+数值 min/max/avg；`exclude:"J1:Q3"` 排除旁注区 |
| POST | `/api/coerce-numbers` | `{address, backup?}` | 文本型数字转真数值（同时把格式设为 General） |
| POST | `/api/cleanup-backups` | `{keep?, dryRun?, sheet?}` | 列出/清理 `_备份_*` 表；默认只预览 |
| POST | `/api/context` | `{}` | 工作簿结构文本（与面板 Agent 看到的完全一致） |
| POST | `/api/find` | `{address, what, max?}` | 查找文本 |
| POST | `/api/extent` | `{address?}` | 末行/末列位置 |
| POST | `/api/selection` | `{preview?, maxRows?}` | 当前选区；`preview:true` 才带前几行内容 |
| POST | `/api/sheet` | `{action, name?, newName?}` | 新增/删除/重命名/列出工作表（失败带错误码） |

### 结构与版式

| 方法 | 路径 | 请求体 | 说明 |
|---|---|---|---|
| POST | `/api/sort` | `{address, column?, keys?, order?, header?, native?, backup?}` | 排序，最多 3 个键；默认稳定排序并**自动备份**原区域 |
| POST | `/api/insert-delete` | `{address, action, axis?, count?}` | 插入/删除整行整列 |
| POST | `/api/copy` | `{from, to, onlyValues?, createSheet?}` | 复制区域，可跨表 |
| POST | `/api/autofit` | `{address, axis?}` | 自适应列宽/行高 |
| POST | `/api/freeze` | `{target, sheet?}` | 冻结窗格：`row`/`col`/`both`/`none`/`B2` |
| POST | `/api/batch` | `{operations, stopOnError?}` | 一次跑多步，每步 `{method, path, body}` |
| POST | `/api/probe` | `{}` | 加载项环境诊断（API 能力 + 关键调用耗时） |
| POST | `/api/reload` | `{}` | 让面板重新载入（改完代码免手动重开） |

### 会话

| 方法 | 路径 | 请求体 | 说明 |
|---|---|---|---|
| GET | `/api/sessions` | — | 会话列表：进行中 + 已归档 + `activeId` |
| GET | `/api/sessions?id=` | — | 单个会话全文（含 `messages` 与 `agent`） |
| POST | `/api/sessions` | `{action}` | `save` / `archive` / `unarchive` / `rename` / `delete` / `active` / `purge-archived` |

`address` 支持 `A1`、`A1:B10`、`Sheet2!A1`、`'销售 明细'!A1`、
以及跨工作簿的 `[文件名]Sheet2!A1`。

### 多工作簿：同时看到，分别修改

以前所有操作都走 `ActiveWorkbook` —— 用户同时开着三个表，
模型只能看见最前面那个，想读另一本就只能回「我看不到其他文件」。

现在 `Application.Workbooks` 里打开的书都认得：

- **看得见**：`context()` 会把同时打开的工作簿列出来（★=当前），随系统提示一起给模型；
  `list_sheets` / `GET /api/sheets` 的返回里也有 `books` 清单（每本的名字、工作表、保存状态）。
- **指得准**：给工具传 **`book:"学院A.xlsx"`** 比手写前缀稳（漏方括号就会静默落到当前簿）。
  也仍然支持地址前加 `[文件名]`：`[成本表.xlsx]明细!B2`；文件名可省扩展名，
  只写 `[成本表.xlsx]` 表示该簿的活动表。地址已带 `[..]` 时以地址为准。
- **不串台**：读写结果里都带 `book` 字段；批量操作的 `perSheet[].book` / `perSheet[].sheet`
  分开给，不会出现 `book: "[学院A.xlsx]行管"` 这种整串表名。
- **同名表不静默**：裸表名在多本簿里都存在时，顶层回报 `ambiguousSheets`
  （列出哪几本簿），批量操作里也不会只警告第一张。
- **写错有救**：表名不在目标簿、但在另一本里存在时，报错直接给
  `[学院B.xlsx]思政!A1` 或 `book:"学院B.xlsx"`；簿名写错会给近似候选。
- `createSheet:true` 也在目标簿里建表，不会建到当前簿。
- `manage_sheet`（新增/删除/重命名）支持 `book`，可以在**指定的簿**里改结构。

```bash
# 读另一本（非活动簿）——两种写法等价
curl -X POST $BASE/api/read -d '{"address":"行管!A1:C3","book":"学院A.xlsx"}'
curl -X POST $BASE/api/read -d '{"address":"[工作簿1]Sheet1!A1:C3"}'
# 写另一本
curl -X POST $BASE/api/write -d '{"address":"[成本表.xlsx]明细!B2","value":12000}'
```

批量跨簿（一次调用写几本簿的不同表）：

```js
write_range({
  address: "J1",
  sheets: ["[学院A.xlsx]行管", "[学院B.xlsx]思政"],   // 也可以 book + 裸表名，一批全落同一本
  values: { "行管": [["去向","合计"],…], "思政": [["去向","合计"],…] },  // 键可带簿前缀
  verify: true
})
// → perSheet[].book / .sheet 分开给；books:2 提示这批动了两个文件
```

真机验证过：活动簿是 A 时读写了 B 的单元格，回读正确、`book` 标注正确、
B 的改动不会出现在 A 里。

### 跨簿三条容易坏的地方，现在都拦住了

1. **`{sheet}` 生成的引用**：同簿优先用裸表名（`=SUM(行管!D2:D2)`），
   跨簿才写成 `'[学院A.xlsx]行管'!D2:D2`。以前广播一律加簿名，
   等于让每张表都通过外部链接引用自己 —— 文件改名/移动后整块集体 `#REF!`，
   打开时还多一条「更新链接」提示。
2. **公式体检取错表**：跨簿广播写完后的公式体检，以前用 `sheet(表名)` 从**当前簿**取 ——
   要么报「工作表不存在」，要么在另一本簿的同名表上体检，`formulaErrors` 永远 0。
   现在按 `book` 定位。
3. **外部引用依赖没打开的簿**：写公式时扫描 `[xx.xlsx]` 引用，回报
   `externalRefs: { open, missing }`；`missing` 会明确说「会算成 #REF! 或弹更新链接」。

### 跨簿的四条硬约定（实测逼出来的）

1. **写/改类工具都认 `book`**：除 `read_range` / `write_range` 外，`format_range`、`merge_cells`、
   `auto_fit`、`replace_cells`、`remove_duplicates`、`set_filter`、`sort_range`、`insert_delete`、
   `copy_range`（指来源）、`paste_values`（指来源）都接受 `book:"文件名"`。
   只写裸表名时一律落到**当前活动簿**。
2. **落点必须能核对**：写类返回一律带 `book`（整块快路径也不例外）；`copy_range` / `filter_to_sheet`
   的 `to` / `target` 补全 `[簿]`；目标表名在多本簿里都有时回报 `ambiguousSheet`。
   `address` 里的 `[簿]` 与 `book` 参数不一致时直接 `EARGS`，不静默选一个。
3. **跨簿堆叠的 `out` 必须点名簿**：`analyze_sheet({book:"学院A", out:"汇总!A1"})` 跟随 `book`；
   结果来自多本簿而 `out` 没写 `[簿]` 时直接 `EAMBIG` —— 否则会落到碰巧活动的那本，
   把它的同名汇总表整块覆盖。堆叠首列统一写实际簿名（`学院A.xlsx!行管`），
   简写 `book:"学院A"` 与全名 `sheets:["[学院A.xlsx]行管"]` 不会产生两种键。
4. **备份与回滚落在「被操作的那本簿」**：`_备份_*`、`captureCells` / `restoreCells`、批量事务
   都按表所属簿定位。`filter_to_sheet` 只清「写入起点到右下角」这块矩形，
   不再清整张已用区 —— 往 `思政!P1` 导出不会把 A 列的学号姓名一起清掉。

块登记也按同一套规则：`list_blocks` 的 `book` 容忍省略扩展名 / 全路径；
活动簿没有块时会自动看一眼别的簿并回报 `notActiveBook`（避免「没写过」的假否定）；
本地存储写满时写表仍成功，但返回 `blockDurable:false`。

### 口径与块登记也跨簿

- 口径可以定义在指定簿：`spec({action:"define", name:"[总表.xlsx]去向结构", …})`；
  引用时写全名 `spec:"[总表.xlsx]去向结构"`。只写裸名时先找当前簿，
  找不到再找其他簿（唯一定位才采用），并回报 `specFrom`。
- 当前簿有、别的簿也有同名口径且版本/列名不同 → 回报 `otherCopies`，
  不会默默用一份过期定义。
- `list_blocks({book:"*"})` 一次列出所有簿写过的块，每条带 `book`；
  统计按「簿!表」计数，同名表不会混成一条。
- `_口径` 不再出现在业务表清单里（`toolSheets` 单独归类），
  避免模型把它当数据表去读或分组。

排序的高级用法：

```bash
# 单键：按第 2 列降序，首行当表头
curl -X POST $BASE/api/sort -H 'Content-Type: application/json' \
  -d '{"address":"A1:F100","column":"2","order":"desc"}'

# 多键：先按班级升序，班内按分数降序
curl -X POST $BASE/api/sort -H 'Content-Type: application/json' \
  -d '{"address":"A1:F100","keys":[{"column":"A","order":"asc"},{"column":"D","order":"desc"}]}'
```

批量操作：

```bash
curl -X POST $BASE/api/batch -H 'Content-Type: application/json' -d '{
  "operations": [
    {"method":"POST","path":"/api/write","body":{"address":"汇总!A1","value":["姓名","分数"]}},
    {"method":"POST","path":"/api/format","body":{"address":"汇总!A1:B1","format":{"bold":true}}},
    {"method":"POST","path":"/api/autofit","body":{"address":"汇总!A1:B1"}}
  ]
}'
```

返回 `{executed, total, stopped, results[]}`；任意一步失败默认即停，
`results` 里能直接看到第几步、报了什么错。

### 调用示例

```bash
BASE=http://127.0.0.1:8787

# 写公式
curl -X POST $BASE/api/formula \
  -H 'Content-Type: application/json' \
  -d '{"address":"D2","formula":"=SUM(B2:C2)"}'

# 批量填充
curl -X POST $BASE/api/fill-formula \
  -H 'Content-Type: application/json' \
  -d '{"address":"D2:D100","template":"=B{row}*C{row}"}'

# 读区域
curl -X POST $BASE/api/read \
  -H 'Content-Type: application/json' \
  -d '{"address":"B2:D5","formula":true}'
```

Node 里调用：

```js
const res = await fetch('http://127.0.0.1:8787/api/formula', {
  method: 'POST',
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify({ address: 'D2', formula: '=SUM(B2:C2)' })
})
const { ok, result } = await res.json()
```

> **前提**：WPS 表格必须已打开文档，且 Agent 面板已打开（面板负责建立桥接连接）。
> 没有加载项连接时，接口会返回明确错误而不是静默失败。

---

## 目录结构

```
wps-sheet-agent/
├── manifest.xml              加载项清单
├── ribbon.xml                功能区定义
├── main.js                   加载项入口（引入 ribbon.js）
├── index.html                加载项首页
├── vite.config.js            构建配置
├── src/
│   ├── core/
│   │   ├── sheet.js          表格操作层（公式读写核心）
│   │   ├── agent.js          Agent 主循环
│   │   ├── budget.js         上下文预算管理
│   │   ├── skills.js         技能库（按需加载）
│   │   ├── tools.js          工具定义与按意图裁剪
│   │   ├── llm.js            LLM 客户端（OpenAI 兼容 + 流式）
│   │   ├── bridge.js         桥接客户端
│   │   ├── session.js        会话客户端（列表/保存/归档/改名）
│   │   └── config.js         配置存储
│   └── ui/
│       ├── ribbon.js         功能区回调
│       ├── taskpane.html     Agent 面板
│       ├── taskpane.js       面板交互
│       └── taskpane.css      面板样式
├── src/functions.js          自定义函数（=WpsSheetAgent.count_greater 等）
├── server/
│   ├── server.js             本地服务：REST API + 静态托管 + WebSocket + LLM 代理
│   ├── paths.js              运行时路径与端口的唯一出处（日志/PID/闸门）
│   ├── sessions.js           会话存储（index.json + 每会话一个 JSON）
│   ├── daemon.js             守护进程：后台常驻/停止/状态
│   ├── launch.js             脱离式启动（绕开 cmd 的 ANSI 编码问题）
│   ├── watchdog.js           看门狗：按端口探活，挂了或卡死就重拉
│   ├── install-task.js       安装/卸载开机自启（计划任务优先，单一路径）
│   ├── register.js           写入 publish.xml + jsplugins.xml 完成 WPS 注册
│   ├── open-wps.js           定位并启动 WPS 表格
│   ├── wait.js               等 /health 真正应答（启动链路的同步点）
│   ├── tail.js               打印日志尾部（bat 里也能用，不受外部命令限制）
│   ├── selftest.js           核心逻辑自检
│   ├── verify.js             工程结构校验
│   ├── fakewps.js            WPS 对象模型假实现（自检与端到端共用）
│   ├── rebuild-rank.mjs      排名表重建（一次性脚本，见「排名表」章节）
│   └── auto-rebuild.mjs      等面板连上后自动跑一次重建（省得人守着等）
├── admin/index.html          控制台（功能目录 + 实时操作日志）
├── e2e.mjs                   端到端链路验证（假 WPS + 真 HTTP）
├── harness.mjs               把面板 Agent 搬到 Node 里跑（排查卡在哪一步）
├── battery.mjs               真实任务跑批（多需求连跑）
├── real.mjs                  真机验收（打当前打开的表格）
├── doctor.js                 一键体检（服务/连接/注册/自启）
├── start.bat                 一键启动（服务 + 注册 + 打开 WPS）
├── install.bat               一键安装（依赖 + 构建 + 注册）
├── setup-task.bat            注册 Windows 计划任务（开机自启）
└── docs/API.md               API 详细文档
```

---

## 服务管理

服务需要常驻 —— 加载项页面由它提供。

```bash
npm start                # 一键：启动服务 + 注册 + 打开 WPS
npm run daemon           # 后台启动
npm run daemon:status    # 查看状态（含健康检查）
npm run daemon:stop      # 停止
npm run server           # 前台运行（调试用）
```

日志：`%APPDATA%\kingsoft\wps\jsaddons\agent-server.log`
里面会记录每个请求，能直接看出 WPS 有没有来拉资源。

### 想让它开机自启

```bash
setup-task.bat
```

会注册一个 Windows 计划任务 `WpsSheetAgentServer`，登录时自动启动服务。
卸载：`setup-task.bat --remove`。

### 「开 WPS 就能用」：为什么不用点 start.bat

自启是三段拼起来的，缺一段都不行：

| 环节 | 谁负责 | 状态 |
|---|---|---|
| ① 本地服务常驻 | 开机自启的 **watchdog**（计划任务，单一路径）拉起 `server.js`，挂了自动重拉 | 已装 |
| ② 加载项页面能加载 | Ribbon 本身就是从 `http://127.0.0.1:8787` 加载的 —— 加载成功本身就说明 ① 在跑 | 自动 |
| ③ 任务窗格自动弹出 | `ribbon.js` 的 `OnAddinLoad` 里**只排一个 8 秒后的定时器**，到点由 `autoOpenPane()` 建面板 | 自动（可在设置里关） |

所以正常用法是：**双击 WPS 表格 → 面板自己出来 → 直接说话**，全程不用碰 `start.bat`。

#### ⚠️ `OnAddinLoad` 里绝不能调用 JSAPI（真机卡死事故）

有一版在这里同步订阅 `ApiEvent.AddApiEventListener('WorkbookOpen')`，而此时
WPS 的事件桥还没就绪 —— 主线程直接死锁在 `OnAddinLoad` 里，**功能区图标都没渲染**
（日志特征：`ribbon.js` 之后再没有 `/images/*.svg`），整个 WPS 卡死，只能强关。

现在这个函数里只允许赋值和 `PluginStorage`，每步都包 `try`。
`server/verify.js` 有一条静态检查守着这条线：函数体里出现
`ApiEvent` / `CreateTaskPane` / `InvalidateControl` / `Selection` / `ActiveWorkbook` 等直接判失败。

#### 自动打开的三道保险

| 保险 | 做法 |
|---|---|
| 开关 | 面板设置里的「启动 WPS 时自动打开面板」，存在服务端配置 `autoOpenPane`；`ribbon.js` 启动时用纯 HTTP 读它 |
| 熔断 | 建面板前打标记 `agent_auto_pending=1`，面板脚本跑起来才清除。下次启动标记还在 = 上次自动打开没走完（卡死/崩溃）→ **这次不再自动打开**，日志写明原因。手动点一次「打开 Agent 面板」即恢复 |
| 礼貌 | 用户手动关过面板 → 本次会话不再弹；没有文档时不弹（最多等 60 秒） |

每个 JSAPI 调用之间都隔一拍（60ms），让主线程喘口气；`InvalidateControl` 放在最后。

自动打开的每一步（跳过 / 成功 / 失败及原因）都会往服务端日志写一行
`[client:op] addon — …`，可以在 `/admin` 控制台或日志里确认这条链路到底走到了哪。

---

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


## 两个 Windows 编码陷阱（已踩过）

**① `.bat` 文件必须用 ASCII，或存成 GBK**

cmd.exe 按系统 ANSI 代码页（中文系统是 GBK）解码 `.bat`。
若文件是 UTF-8，中文注释会变成乱码，cmd 会把它当命令执行，报
`'xxx' 不是内部或外部命令`。

本工程的 `.bat` 因此统一写成**纯英文**。同理，Node 脚本里
`console.log` 的中文输出在 cmd 里也是乱码，所以 CLI 输出全部改为英文。

**② 不要让 cmd 传递含中文的路径**

本机用户目录含中文（`橙子来咯`）。经 cmd 传路径时 `%~dp0` 会按 GBK
误解码成 `姗欏瓙鏉ュ挴`，后续操作全部指向不存在的目录。

因此服务启动**不经过 cmd.exe**，由 `server/launch.js` 直接用 Node spawn
`server.js` —— 路径以 UTF-16 语义传递，不存在编码问题。
计划任务同样直接指向 `node.exe "server\watchdog.js"`（install-task.js 写入的是
`process.execPath` 的绝对路径），不经过任何 `.bat`。

**③ `.vbs` 必须纯 ASCII（开机弹窗的元凶）**

Windows Script Host 读 `.vbs` 同样按系统 ANSI 代码页（GBK）解码。
早期版本把含中文的绝对路径（用户名 `橙子来咯`）写进启动用的 `.vbs`、又用 utf8 落盘，
于是开机登录时脚本被按 GBK 解释，中文路径变成乱码，第 7 行找不到目录，直接弹
「Windows Script Host：系统找不到指定的路径。错误 80070003」。

现在生成的 `.vbs` 有三条硬规矩：

1. 正文**纯 ASCII**（注释也用英文），落盘编码固定 `ascii`；
2. 路径靠 `%WPS_SHEET_AGENT_HOME%` / `%USERPROFILE%` 展开，不在脚本里写死中文；
3. 开头 `On Error Resume Next` + 逐项存在性检查 —— 任何异常都静默退出，**绝不弹框**。

（`install-task.js` 里还有 `assertAscii()` 兜底：脚本里一旦混进非 ASCII 字符就直接报错，
不会把乱码雷写进启动文件夹。）

### start.bat：启动 + 控制台

```
start.bat              启动（dist 缺失才 build）
start.bat --rebuild    强制重新构建后启动
start.bat --stop       停止（并且保持停止，不会被看门狗复活）
start.bat --restart    停再起，确保跑最新服务端代码
start.bat --status     一屏看清：服务 / 看门狗 / 自启方式 / 健康
start.bat --doctor     跑 9 项体检
```

启动路径做四件事：

1. `dist\index.html` 不存在才 `npm run build`（有就跳过，几秒内启动）；
2. **先 stop 再 start** 本地服务，确保跑的是最新代码（以前「已在运行」会静默沿用旧进程）；
3. 用 `server/wait.js` 轮询 `/health`，**确认端口真的在应答**再去注册 —— 以前进程刚 spawn 就去开 WPS，
   加载项页面可能扑空，表现成「页签空白 / 面板不连」；
4. 检查自启项是否存在（没有就提示跑一次 `setup-task.bat`），然后刷新注册并打开 WPS。

失败时不再让用户自己找日志：直接 `node server\tail.js --lines 15` 打出尾部。
bat 里还加了 `chcp 65001`，否则 Node 输出的中文在 GBK 控制台里全是乱码
（之前那个 `错误: 拒绝访问` 显示成一串问号就是这个原因）。

> 重要：加载项的 `/src/**` 模块现在**直接读工程源码**（以前只从 `dist\` 托管）。
> 改完 `src/` 不用 build 就生效，面板还会每 5 秒比一次源码指纹，空闲时自动重载。

---

## 控制台（可视化后台）

服务启动后打开 **http://127.0.0.1:8787/admin** —— 一页看清「有什么功能、现在什么状态、刚才卡在哪」：

| 区块 | 内容 |
|---|---|
| 服务状态 | 进程 PID、启动时间、源码指纹、加载项连接数（通栏，第一屏可见） |
| Agent 工具 | 23 个工具按「读取 / 写入 / 清洗 / 版式 / 组合」分组，含描述、参数（必填标为实心）、一键复制调用示例 |
| 快捷操作 | 列出工作表、读首 20 行、列画像、工作簿结构、真机探测、重载面板 —— 点一下直接看结果 |
| REST 接口 | 33 个接口的方法 / 路径 / 用途 |
| 实时操作日志 | 每 3 秒刷新 `[op]`、`[queue]`、`[bridge]`、`[client]` 行，耗时 ≥1.5s 标黄、≥5s 标红 |

页面是纯静态单文件（`admin/index.html`），由服务直接从工程目录托管，不需要构建，
也不需要另外开端口。`npm run start` 之后直接在浏览器里挂着就行。

## 性能与「为什么卡住看不到原因」

复杂公式任务最容易踩的两处，都已修掉：

| 问题 | 根因 | 现状（真机实测） |
|---|---|---|
| 批量填公式极慢 | `fill_formula` 逐格 `cell.Formula = f`，几千格就是几千次跨进程调用；且 WPS 每写一个公式就重算 | 按行分块整块赋值 + 写期间临时关闭自动重算/屏幕刷新：**5000 格 4.53s → 0.36s**，20000 格 0.55s |
| 卡住时界面毫无反馈 | 工具经 WebSocket 在加载项内执行，不走 HTTP，路由日志里根本没有它们；面板只在**工具结束后**才写一行 | 工具一开始就落一行 `⏳ 名称(参数) 1.2s`，每 200ms 刷新；>15s / >40s 给不同提示；思考阶段也显示已用时长 |

服务端现在给每个桥接操作留一行日志：

```
[op] fill_formula 88ms  address=__公式__!B1:B200 template==SUM($A$1:A{row})
[op] read 3ms  address=Sheet1!C99:C100
[queue] sort 排在 1 个请求之后        ← 加载项是单线程，这就是「整体变慢」的真相
```

> 排查「卡住」的第一原则：先看 `agent-server.log` 里 `[op]` 行。
> 没有 `[op]` 行 = 请求根本没到加载项（多为面板未连接）；
> 有 `[SLOW]` / 超时 = 范围太大或 WPS 弹了对话框挡住线程。

## 稳定性：三层保障 + 双向互活

| 层 | 机制 | 解决什么 |
|---|---|---|
| 进程 | `server/watchdog.js` | 以「端口是否真的在应答」为准：连续 3 次探活失败（约 9 秒）视为卡死，杀掉重启；服务已由别处启动时只监控、不重复拉起 |
| 进程（反向） | `server.js` 的 `ensureGuardian` | 看门狗自己被杀时，server 每 20 秒检查一次，没了就把它重新拉起 —— 两者互为保险 |
| 系统 | `setup-task.bat` → 自启动（多策略） | 登录即启，进程死了也能回来；计划任务失败时自动降级，不会装不上 |
| 代码 | 全局 `uncaughtException` / `unhandledRejection` 兜底 | 单个请求的异常不再带走整个服务（默认行为是直接杀进程，日志里连一行都没有） |

### 为什么「装不上计划任务」

真机上 `schtasks /Create /XML` 直接返回「拒绝访问」。原因有两层：

1. 任务 XML 的 `<Principal>` 里没写 `<UserId>` 时，部分 Windows 版本会按「系统级任务」
   校验权限，标准用户必被拒；
2. 即使用户是管理员，未提权时写任务库根目录也会被拒。

所以 `server/install-task.js` 按顺序降级，**最后一定有能成功的方案**：

| 顺序 | 方式 | 权限 | 自愈能力 |
|---|---|---|---|
| 1 | 计划任务（XML + `<UserId>`） | 管理员 | 最强：进程退出后每分钟重试，最多 999 次 |
| 2 | 计划任务（XML 无 Principal） | 管理员 | 同上 |
| 3 | 计划任务（`/SC ONLOGON` 简单式） | 管理员 | 同上 |
| 4 | 启动文件夹 `wps-sheet-agent.vbs`（隐藏启动） | **无需权限** | 登录自启 + 互活自愈 |

**只保留一条路径。** 早期这里是「双保险」：计划任务之外再写启动文件夹 + 用户 Run 注册表项。
结果登录时三路同时拉起 watchdog —— 端口只有一个，抢不到的就反复重启；
更糟的是 VBS 里写了 `Exit Script`（VBScript 没有这个语句），开机直接弹
「Windows Script Host：无效的 'exit' 语句」。现在：

- 有计划任务（哪怕是旧版留下的 `WpsSheetAgent`）就**不装**启动项，并清掉遗留的 VBS / Run 项；
- 没有任务时才装 VBS，且**只装启动文件夹这一条**，不再挂 Run 键；
- 生成器里的顶层退出统一用 `WScript.Quit 0`（这是 VBScript 唯一合法的写法）。

想要 1~3 的「连看门狗被杀也自愈」，用**管理员身份**再跑一次 `setup-task.bat` 即可升级；
升级成功后旧任务 `WpsSheetAgent` 会被自动删除，避免两个任务各拉一个 watchdog。

### 启动与停止

1. **`setup-task.bat`（推荐）** —— 装开机自启并立刻启动，失败会逐条打印原因；
2. `start.bat` —— 手动启动；内部先 `stop` 再 `start`，并用 `server/wait.js` 确认端口真的在应答；
3. `node server/daemon.js start|stop|status` —— 命令行方式。

`daemon stop` 会先写一个 `agent-stopped.flag` 闸门再杀进程 —— 否则看门狗 3 秒后就把服务
复活了，用户点了「停止」却停不下来。`start` / `launch` / 安装器会清掉这个闸门。

体检：`npm run doctor` 一次检查 9 项 —— Node 版本、构建产物、服务存活、加载项连接、
桥接可读、删表能否静默、WPS 注册、自启方式、看门狗在岗、日志内部异常，逐项给出下一步。
日志异常只看**本次启动之后**的行，历史上的已修问题不会让人误判。

> 进程被外部强杀时日志不会有任何堆栈 —— 这是排查「服务无声消失」最容易被误导的地方。
> 看门狗会把「退出码 / 存活时长 / 第几次重启 / 拉起的 pid 及其退出码」写进同一份日志，
> 子进程的 stderr 另存 `agent-spawn.err.log`。

## 测试

```bash
npm test              # 全部离线测试：自检 + 端到端 + 结构校验（571 项）
npm run test:unit     # 仅核心逻辑（358 项）
npm run test:e2e      # 仅端到端链路（110 项）
npm run test:verify   # 仅工程结构（103 项）
npm run test:real     # 真机验收：直接打当前打开的 WPS 表格（51 项）
npm run battery       # 真机跑批：5 条像用户会说的话，看能不能真做成
npm run doctor        # 一键体检 8 项
```

- **自检**：用模拟的 WPS 对象模型验证公式读写语义、区域边界、一维数组方向、
  排序/插删/复制/冻结、批量执行、上下文预算、技能命中、工具裁剪，
  以及**提示词与工具的一致性**（提示词点名的工具必须真的可用）。
- **端到端**：真实起 HTTP+WS 服务，验证 `HTTP API → 桥接 → 表格操作` 完整链路、
  结构操作接口、配置持久化、LLM 代理、思考过程解析、筛选可见性 / 分页 / 事务回滚 / 长度截断续写。
- **结构校验**：校验 dist 产物资源可达、manifest 字段、ribbon 回调绑定、
  模块导入路径、publish.xml 注册、面板 DOM 契约。

> 假 WPS 对象模型只有一份（`server/fakewps.js`），自检与端到端共用。
> 早前两份各自维护时漂移过：e2e 的 `Sheets.Item()` 不按名字取表，
> 于是「工作表不存在」这条错误路径永远测不到，真实 bug 就这样逃过了测试。

- **真机验收**（`npm run test:real`）：不经假对象，直接经
  `本地服务 → WebSocket → 加载项 → JSAPI` 打当前打开的表格，跑建表/读写/公式/
  排序/合并/冻结/跨表复制/错误路径，并断言整列读取 500ms 内返回。
  真机上的问题（整列读 4.2 秒、删表弹框卡死、冻结冻错表、表头被写成 JSON 文本）
  只有这一套测得到。

> 结构校验依赖已构建的 `dist/`，请先执行 `npm run build`。

---

## 兼容性说明

- 基于 WPS 加载项 JSAPI（`window.Application`），非浏览器扩展。
- 表格相关调用在加载项内**同步执行**；Agent 的 LLM 调用走 `fetch`。
- WPS 版本需支持加载项自定义功能区（12.1.0.16910 及以上可用 `wpsjs debug` 调试）。
- 颜色用 6 位十六进制 RGB（如 `FF0000`），内部按 WPS 的 BGR 顺序转换。
- 数字格式字符串遵循 WPS/Excel 规范：`0.00%`、`#,##0.00`、`yyyy-mm-dd`。

---

## 常见问题

**功能区没有「表格 Agent」页签**

这是最常见的问题，按顺序排查：

**① 服务没在跑（最常见）**

加载项页面是由本地服务提供的。服务不在，WPS 就拉不到 `ribbon.xml`，页签自然不出现。

```bash
npm run daemon:status      # 看是否"服务响应：正常"
curl http://127.0.0.1:8787/health
```

启动：`npm run daemon`（后台常驻，脱离终端窗口）。

**② WPS 没完全退出**

WPS 只在启动时扫描一次加载项目录。托盘里残留的 `wps.exe` / `ksolaunch.exe` 会让你以为没生效。
任务栏右键托盘图标 → 退出，然后重新打开。

**③ 注册信息没写对**

```bash
npm run register
type "%APPDATA%\kingsoft\wps\jsaddons\publish.xml"
```

应包含 `<jspluginonline name="WpsSheetAgent" type="et" url="http://127.0.0.1:8787/" .../>`。

**④ 看服务端日志确认 WPS 到底请求了什么**

```bash
type "%APPDATA%\kingsoft\wps\jsaddons\agent-server.log"
```

- 有 `GET /ribbon.xml -> 200` → WPS 拉到了资源，问题在 ribbon 渲染或被 WPS 禁用
- 完全没有 WPS 的请求 → WPS 没加载这个插件，回到 ②③

**⑤ WPS 信任中心**

WPS → 文件 → 选项 → 信任中心 → 确认已勾选「启用所有加载项」。

**⑥ 加载项被禁用**

WPS → 开发工具 / 选项里检查「已禁用的项目」列表中是否有 `WpsSheetAgent`。

**面板显示「服务未连接」**

本地服务没启动，或端口对不上。面板顶栏会实时显示桥接状态。
服务启动后再点一次 ⚙ 保存，会触发重连。

**API 返回「没有已连接的 WPS 加载项」**

Agent 面板需要处于打开状态才能建立桥接连接。打开「表格 Agent → 打开 Agent 面板」，
顶栏出现「服务已连接」后再重试 API。

**读不到表格内容 / 读出来是空的**

已在本次更新修复。根因是 WPS JSAPI 的 `Range` **没有 `RowEnd` / `ColumnEnd`** 成员
（官方 `lib.et.d.ts` 只声明 `Row` / `Column` / `Rows` / `Columns` / `Count`），
旧代码取到 `undefined` 做减法得 `NaN`，循环一次都不执行。

现在改用 `Rows.Count` / `Columns.Count` 求边界，单元格按绝对坐标 `Range("B5")` 取，
并对整块区域优先一次读 `Range.Value2`。

如果你的旧版本读不出数据，确认服务端提供的是最新构建：

```bash
curl http://127.0.0.1:8787/src/core/sheet.js | findstr rangeBounds
```

有输出即为新版。

**每次打开面板都要重填 API Key**

已在本次更新修复：配置现在落盘到
`%APPDATA%\kingsoft\wps\jsaddons\agent-config.json`，
面板启动时自动载入，字段改动即时保存。

**模型反复往不存在的表写数据（如 Sheet3）**

已在本次更新修复，三个原因叠加：

1. 模型不知道有哪些工作表 → 现在每次对话都把真实表名与数据区注入系统提示
2. `manage_sheet` 只在你说「工作表/新建表」时才给模型 → 现在 `list_sheets` /
   `manage_sheet` 常驻工具集
3. 报错只说「工作表不存在」→ 现在报错会列出可用表名并给出建表写法；
   同时给 `write_range` 加了 `createSheet` 参数

另外加了重复调用保护：同一工具 + 同一参数第 3 次自动中止并说明原因，
不再把 8 轮额度耗尽。

**模型返回了错误**

先在设置里确认 Base URL 与模型名匹配（点「测试连接」最快）。
若用第三方服务，确认它兼容 OpenAI 的 `/chat/completions` 且支持 function calling。

代理返回 4xx 时不会再回落到直连 —— 直连只会被 CORS 拦成更难懂的错误。
所以看到的报错就是真实原因（多为 Key 错误或模型名不存在）。

**公式写进去变成文字**

确保公式以 `=` 开头，或在 API 调用里传 `formula: true`。

**上下文占用一直很高**

面板右上角显示占用。点「清空」重置历史；系统提示与工具定义是常驻部分，
不会随历史清空而减少。

---

## 验收题库

没有真实场景也能验收。`tests/` 下有一套自带雷点的种子工作簿：

```bash
python tests/make-seed.py          # 生成 tests/种子表-2026春季学分绩点.xlsx
```

8 张表，埋了 11 处真问题（表头不在第一行、重复学号、文本型绩点、合并区、
日期列、百分比列、写死的比例、固死的 SUM 区间、孤立备注……）。

- `tests/题库-验收.html` —— 25 题，每题给「照这说」的原话 + 它该做什么 + 判 PASS 的一句话；
  末尾有记录表和归因口径。可打印、可直接贴进 OneNote。
- `tests/题库-原话25条.txt` —— 只有 25 条原话，一条一次粘贴用。

跑法：用 WPS 打开种子表，另存副本，把原话原样粘给 Agent。
只看两件事 —— 结论对不对、动手前有没有把风险说出来。

设计意图：题目不考"知识"，考的是「先看清再动手」是否真的发生。
所以 A 组的正确率低，说明它还在盲读；F 组的正确率低，说明它太爱动手。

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
