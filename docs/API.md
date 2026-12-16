# API 详细文档

基地址：`http://127.0.0.1:8787`（默认）

---

## 通用约定

### 鉴权

服务端配置了 token 时（`--token` / `WPS_AGENT_TOKEN` / `server/config.json`），
所有接口需带下列任一请求头：

```
Authorization: Bearer <token>
X-Agent-Token: <token>
```

未配置 token 时不校验（此时应确保只监听本机地址）。

### 响应格式

成功：

```json
{ "ok": true, "result": { ... } }
```

失败（HTTP 400）：

```json
{ "ok": false, "error": "错误描述" }
```

`/health` 与 `/status` 例外，直接返回顶层字段。

### 地址语法

| 写法 | 含义 |
|---|---|
| `A1` | 单个单元格 |
| `A1:B10` | 矩形区域 |
| `Sheet2!A1` | 指定工作表 |
| `'销售 明细'!A1` | 表名含空格时用单引号 |
| `A:A` | 整列 |
| `1:1` | 整行 |
| 留空 / `auto` | 整张已用区域（不需要知道数据范围） |

### 前置条件

接口操作的是**当前 WPS 打开的文档**。需满足：

1. WPS 表格已打开一个文档；
2. Agent 面板已打开（面板负责建立 WebSocket 桥接）。

否则返回：`没有已连接的 WPS 加载项。请在 WPS 表格中打开「表格 Agent」面板以建立连接。`

---

## 元信息接口

### GET /health

```json
{
  "ok": true,
  "service": "wps-sheet-agent",
  "clients": 1,
  "clientStates": [
    {
      "id": "e76bedb2",
      "connectedAt": 1796473552052,
      "busy": false,
      "document": "销售明细.xlsx",
      "sheets": ["Sheet1", "汇总"]
    }
  ],
  "version": "1.0.0"
}
```

### GET /status

同 `/health`，仅返回连接信息。

### GET /api/sheets

```json
{
  "ok": true,
  "result": {
    "open": true,
    "name": "销售明细.xlsx",
    "fullName": "C:\\Users\\...\\销售明细.xlsx",
    "sheetCount": 2,
    "sheets": ["Sheet1", "汇总"],
    "activeSheet": "Sheet1"
  }
}
```

---

## 表格操作接口

### POST /api/read

读取区域内容。

```json
{
  "address": "B2:D5",
  "formula": false,
  "maxRows": 200
}
```

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 是 | 区域地址 |
| `formula` | boolean | 否 | `true` 返回公式文本，默认返回计算值 |
| `maxRows` | number | 否 | 最大返回行数，默认 200 |

响应：

```json
{
  "ok": true,
  "result": {
    "sheet": "Sheet1",
    "address": "B2:D5",
    "rows": 4,
    "cols": 3,
    "truncated": false,
    "values": [[100, 200, "=B2+C2"], [110, 210, "=B3+C3"]]
  }
}
```

### POST /api/write

写入值或公式。

```json
{ "address": "A1", "value": "=SUM(B1:B10)" }
```

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 是 | 区域地址，可带表名如 `汇总!A1` |
| `value` | any | 是 | 值、公式字符串或二维数组 |
| `formula` | boolean | 否 | `true` 强制按公式写入 |
| `createSheet` | boolean | 否 | 目标工作表不存在时自动新建 |

**写入规则**：

- 字符串以 `=` 开头 → 按公式写入（`cell.Formula = v`）
- 其它 → 按字面值写入（`cell.Value2 = v`）
- 传 `formula: true` → 一律按公式写入
- 传二维数组 → 按行列对应填充
- 传 `null` → 清空该单元格内容

响应：`{ "sheet", "address", "affected" }`

### POST /api/formula

设置单元格公式。

```json
{ "address": "D2", "formula": "=SUM(B2:C2)" }
```

### POST /api/fill-formula

批量填充公式。

```json
{ "address": "D2:D100", "template": "=B{row}*C{row}" }
```

| 占位 | 含义 |
|---|---|
| `{row}` | 当前行号 |
| `{col}` | 当前列号 |
| `{rowAbs}` | 绝对行引用（`$3`） |
| `{colAbs}` | 绝对列引用（`$C`） |

响应：`{ "sheet", "address", "filled" }`

### POST /api/clear

```json
{ "address": "A1:Z100", "formats": false }
```

`formats: true` 清格式，缺省清内容。

### POST /api/format

```json
{
  "address": "A1:F1",
  "format": {
    "numberFormat": "0.00%",
    "bold": true,
    "size": 12,
    "color": "1F2329",
    "bgColor": "EAF1FE",
    "align": "center",
    "wrapText": true,
    "columnWidth": 15,
    "rowHeight": 24
  }
}
```

| 字段 | 说明 |
|---|---|
| `numberFormat` | 数字格式，如 `0.00%`、`#,##0.00`、`yyyy-mm-dd` |
| `bold` / `italic` | 字体样式 |
| `size` | 字号 |
| `fontName` | 字体名 |
| `color` / `bgColor` | 6 位十六进制 RGB，内部转 BGR |
| `align` | `left` / `center` / `right` |
| `wrapText` | 自动换行 |
| `columnWidth` / `rowHeight` | 列宽 / 行高 |

### POST /api/merge

```json
{ "address": "A1:F1", "on": true }
```

### POST /api/recalculate

```json
{ "full": false }
```

`full: true` 为完全重算。

### POST /api/inspect

区域内容概览，与 `/api/read` 类似但默认行数上限更高（500）。

```json
{ "address": "A1:D50", "maxRows": 500 }
```

### POST /api/find

```json
{ "address": "A:A", "what": "已签收", "max": 50 }
```

响应：

```json
{
  "ok": true,
  "result": {
    "sheet": "Sheet1",
    "found": true,
    "matches": [{ "address": "$A$12", "row": 12, "column": 1 }]
  }
}
```

### POST /api/selection

当前用户选中的区域。只问地址时不读值（一次调用只有 3~4 次 JSAPI 交互）。

```json
{ "preview": true, "maxRows": 3 }
```

响应（`preview:true`）：

```json
{
  "ok": true,
  "result": {
    "sheet": "明细",
    "address": "A1:C4",
    "rows": 4, "cols": 3, "cells": 12, "areas": 1,
    "preview": [["姓名", "学院", "GPA"], ["甲", "计算机", 3.8]],
    "hasMoreRows": true
  }
}
```

- 多区域（`A1:B2,D1:E2`）与超过 2 万格的大区域**不预读**内容，
  返回 `previewSkipped: "multiArea" | "tooLarge"`，地址本身照常给；
- 选区属于「活动表」，所以 `sheet` 是当前活动工作表的名字。

### POST /api/extent

```json
{ "address": "A1" }
```

响应：`{ "lastRow": 128, "lastColumn": 9 }`

### POST /api/sheet

```json
{ "action": "add", "name": "新表" }
{ "action": "rename", "name": "Sheet1", "newName": "原始数据" }
{ "action": "delete", "name": "临时表" }
```

| `action` | 必填参数 | 说明 |
|---|---|---|
| `add` | `name`（可选） | 新增工作表 |
| `rename` | `name`, `newName` | 重命名 |
| `delete` | `name` | 删除（至少保留一个工作表） |

---

### POST /api/sort

按列排序。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 是 | 整个数据区，如 `A1:F100` |
| `column` | string | 二选一 | 排序依据：列字母 `C` 或区域内相对序号 `3` |
| `order` | string | 否 | `asc`（默认）/ `desc` |
| `keys` | array | 二选一 | 多键，最多 3 个：`[{column:"A",order:"asc"}]` |
| `header` | boolean | 否 | 首行是否表头，默认 `true`（表头不参与排序） |

```json
// 请求
{ "address": "A1:F100", "keys": [{ "column": "A", "order": "asc" }, { "column": "D", "order": "desc" }] }

// 返回
{
  "ok": true,
  "result": {
    "sheet": "Sheet1",
    "address": "A1:F100",
    "keys": [{ "col": 1, "order": 1 }, { "col": 4, "order": 2 }],
    "header": true,
    "sorted": 2
  }
}
```

> 排序是**就地重排**，会改变行的物理顺序。公式里的相对引用会跟着单元格走，
> 所以排序前最好确认目标区域没有依赖行位置的计算（如 `ROW()`）。
> 仅排序、不删不改 —— 但确实不可撤销，重要表格建议先另存一份。

---

### POST /api/insert-delete

插入或删除整行 / 整列。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 是 | 定位基准单元格，如 `A5`（在第 5 行处操作） |
| `action` | string | 是 | `insert` / `delete` |
| `axis` | string | 否 | `row`（默认）/ `col` |
| `count` | number | 否 | 数量，默认 `1` |

```json
{ "address": "A5", "action": "insert", "axis": "row", "count": 2 }
```

返回：

```json
{ "ok": true, "result": { "sheet": "Sheet1", "address": "A5", "action": "insert", "axis": "row", "count": 2 } }
```

> 插入是「在指定行**之前**插入」，原有内容整体下移；删除是移除该行、下方内容上移。
> 删除行会使指向被删区域的公式变成 `#REF!`，删除前列一下引用范围比较稳妥。

---

### POST /api/copy

复制区域到另一处，可跨表。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `from` | string | 是 | 源区域，如 `Sheet1!A1:F20` |
| `to` | string | 是 | 目标左上角，如 `汇总!A1` |
| `onlyValues` | boolean | 否 | `true` 只搬值不带格式 |
| `createSheet` | boolean | 否 | 目标表不存在时自动新建 |

```json
{ "from": "Sheet1!A1:F20", "to": "汇总!A1", "onlyValues": true }
```

返回：

```json
{ "ok": true, "result": { "from": "Sheet1!A1:F20", "to": "汇总!A1", "onlyValues": true } }
```

> 默认连格式一起复制（含字体、填充色、边框）。只想搬数据时务必传 `onlyValues:true`，
> 否则源表的配色会把目标表也染一遍。
> 合并多个结构相同的表时，`copy_range` + `onlyValues` 汇到一张明细表再统一统计，
> 比写跨表 `SUMPRODUCT` 稳得多。

---

### POST /api/autofit

自适应列宽或行高。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 是 | 要自适应区域，如 `A1:F20` |
| `axis` | string | 否 | `col`（默认）/ `row` / `both` |

```json
{ "address": "A1:F20", "axis": "col" }
```

> 只对区域内涉及的列生效。全表自适应在超大数据上会明显变慢，建议按关键列处理。

---

### POST /api/replace

查找替换。**只改值，不动公式**（改公式文本会把表改坏），返回精确命中处数。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 是 | 替换范围，如 `Sheet1!A2:F5000` |
| `what` | string | 是 | 要找的文本（字面，不是正则） |
| `to` | string | 否 | 替换成什么；留空=删除匹配文本 |
| `matchCase` | boolean | 否 | 区分大小写，默认 false |
| `wholeCell` | boolean | 否 | 整格完全匹配，默认 false（包含即算） |

```json
{ "address": "Sheet1!C2:C4987", "what": "已签约", "to": "签约" }
```

返回：`{ "replaced": 4, "sheet": "Sheet1", "address": "C2:C4987" }`；
若范围内含公式格，额外给 `skippedFormula` 与说明。

---

### POST /api/dedupe

按指定列去重，保留第一次出现的行，尾部多余行清空。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 是 | 整个数据区（含表头），如 `A1:F5000` |
| `columns` | array | 否 | 判重列，`["A","B"]` 或 `[1,3]`；默认全部列 |
| `header` | boolean | 否 | 首行是否表头，默认 true |

返回：`{ "removed": 12, "kept": 4986, "columns": ["A","B"] }`

---

### POST /api/filter

自动筛选开关（首行下拉按钮）。

```json
{ "address": "A1:F5000", "on": true }
```

返回：`{ "filter": true, "range": "A1:F5000" }`

---

### POST /api/profile

列画像。统计类需求（每个X有多少、去重几个、平均/最大）用它能一次拿到结论，
不必逐行读取 —— 逐行读还会被结果长度上限截断，越读越乱。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `address` | string | 否 | 区域；留空=整张已用区域；可写 `Sheet1!C:C` |
| `topN` | number | 否 | 频次榜长度，默认 20 |

```json
{ "address": "Sheet1!C:C" }
```

返回（节选）：

```json
{
  "ok": true,
  "result": {
    "sheet": "Sheet1", "address": "C1:C1048576",
    "rows": 4987, "cols": 1, "totalRows": 4987, "truncated": false,
    "columns": [{
      "col": "C", "first": "学院", "filled": 4987, "blanks": 0, "distinct": 7,
      "top": [["工学院", 1936], ["石油学院", 1888], ["工商管理学院／马克思主义学院", 472]]
    }]
  }
}
```

> 去重值很多时不会倾泻上千行频次：只列「出现次数 > 1」的前 15 个；
> 全不重复的列（如序号）只给 3 个 sample 值。数值列额外给 `numeric` 的 min/max/avg。

---

### GET /api/features

功能目录：Agent 工具（名称 / 描述 / 参数 schema）+ REST 接口清单。控制台左侧列表的数据源。

### GET /api/ops

最近的操作日志（`[op]` 操作耗时、`[queue]` 排队、`[bridge]` 连接、`[client]` 面板上报）。
参数 `lines`（默认 60，最大 300）。

```bash
curl "http://127.0.0.1:8787/api/ops?lines=30"
```

### GET /admin

控制台页面（纯静态，无需构建）。服务运行后直接用浏览器打开。

---

### POST /api/context

返回工作簿结构文本（表名、每张表的数据区、当前选区），与面板 Agent 系统提示里
注入的「当前工作簿」段落完全一致。外部 Agent 想复用同一套口径时用它。

---

### POST /api/freeze

冻结窗格 / 取消冻结。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `target` | string | 是 | `row` 冻结首行、`col` 首列、`both` 两者、`none` 取消，或单元格地址如 `B2` |
| `sheet` | string | 否 | 作用在哪张表；不填=当前活动表。冻结作用于「窗口当前显示的表」，所以会先切换过去 |

```json
{ "target": "row", "sheet": "Sheet1" }
```

> 早期版本只按活动表判断，`manage_sheet add` 会把活动表换成新建的空表，
> 于是冻结落到了空表上。现在新建表不改变活动表，且冻结会校验激活结果，
> 切不过去时直接报错而不是冻错地方。

返回：

```json
{ "ok": true, "result": { "frozen": true, "sheet": "Sheet1", "splitRow": 1, "splitColumn": 0, "address": "A2" } }
```

> `B2` 的含义是「冻结第 1 行与第 1 列」—— 即冻结线**右下方的第一个单元格**，与 Excel 一致。
> 冻结状态属于窗口而非文档，切换工作表后可能需要重新设置。

---

### POST /api/batch

一次调用执行多步操作。

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `operations` | array | 是 | 每步 `{method, path, body}`，`method` 默认 `POST` |
| `stopOnError` | boolean | 否 | 默认 `true`，某步失败即停止 |

```json
{
  "operations": [
    { "method": "POST", "path": "/api/write", "body": { "address": "汇总!A1", "value": ["姓名", "分数"] } },
    { "method": "POST", "path": "/api/format", "body": { "address": "汇总!A1:B1", "format": { "bold": true } } },
    { "method": "POST", "path": "/api/autofit", "body": { "address": "汇总!A1:B1" } }
  ]
}
```

返回：

```json
{
  "ok": true,
  "result": {
    "executed": 3,
    "total": 3,
    "stopped": false,
    "results": [
      { "step": 1, "path": "POST /api/write", "ok": true, "result": { "affected": 2 } },
      { "step": 2, "path": "POST /api/format", "ok": true, "result": { "address": "汇总!A1:B1" } },
      { "step": 3, "path": "POST /api/autofit", "ok": true, "result": { "axis": "col" } }
    ]
  }
}
```

某步失败时：

```json
{
  "executed": 2, "total": 3, "stopped": true,
  "results": [
    { "step": 1, "path": "POST /api/read", "ok": true, "result": { } },
    { "step": 2, "path": "POST /api/sheet", "ok": false, "error": "工作表不存在：没有这张表" }
  ]
}
```

> 每步之间没有事务语义：前面成功的步骤**已经生效**，不会回滚。
> 需要「全成功或全不做」时，先批量读一遍确认前置条件，再执行写入。

---

## 配置与模型代理

### GET /config

读取持久化配置（就是面板设置里的内容）。免鉴权 —— 配置里存着 token，要求鉴权会死锁。

```json
{
  "ok": true,
  "result": {
    "llm": {
      "baseUrl": "https://api.deepseek.com/v1",
      "apiKey": "sk-...",
      "model": "deepseek-chat"
    },
    "api": { "url": "", "token": "" },
    "contextLimit": 100000
  }
}
```

配置为空时 `result` 为 `{}`。

**存放位置**：`%APPDATA%\kingsoft\wps\jsaddons\agent-config.json`
（可用环境变量 `WPS_AGENT_DATA_DIR` 改目录）。

### POST /config

保存配置。请求体即完整配置对象，覆写落盘。

```json
{
  "llm": { "baseUrl": "https://api.deepseek.com/v1", "apiKey": "sk-...", "model": "deepseek-chat" },
  "api": { "url": "", "token": "" },
  "contextLimit": 100000
}
```

响应：`{ "ok": true, "result": { "saved": true, "file": "...agent-config.json" } }`

面板里改任意字段都会自动调用它 —— 所以重开 WPS、换文档都不用重填。

### POST /llm/chat

LLM 代理。把请求转发到任意 OpenAI 兼容端点，专为解决浏览器直连被 CORS 拦截的问题。

```json
{
  "baseUrl": "https://api.deepseek.com/v1",
  "apiKey": "sk-...",
  "model": "deepseek-chat",
  "messages": [{ "role": "user", "content": "hi" }],
  "tools": [],
  "temperature": 0.2,
  "maxTokens": 4096,
  "stream": false
}
```

| 参数 | 必填 | 说明 |
|---|---|---|
| `baseUrl` | 是 | 兼容端点根地址，内部拼 `/chat/completions` |
| `apiKey` | 是 | 服务商密钥，由服务端放进 `Authorization` |
| `messages` | 是 | OpenAI 格式消息数组 |
| `tools` | 否 | function calling 工具定义 |
| `stream` | 否 | `true` 时以 SSE 透传上游 |

- `stream: false` → 原样返回上游 JSON
- `stream: true` → `text/event-stream` 逐块透传
- 上游非 2xx → 本接口返回 400，`error` 内含上游状态与响应片段

推理模型（`deepseek-reasoner` 等）的 `reasoning_content` 增量会原样透传，
面板据此渲染「思考过程」块。字段名兼容 `reasoning_content` / `reasoning` / `thinking`。

---

## 错误信息对照

| 错误 | 原因 |
|---|---|
| `没有已连接的 WPS 加载项。…` | Agent 面板未打开 |
| `当前没有打开的表格文档` | WPS 里没有打开文档 |
| `非法单元格地址：…` | address 格式错误 |
| `工作表不存在：X` | 表名拼错；错误信息里会列出可用表名与建表方法 |
| `缺少参数 address` | 请求体缺字段 |
| `公式模板必须是非空字符串` | template 非法 |
| `等待加载项响应超时（15000ms）` | 加载项卡死或文档被占用 |
| `至少需要保留一个工作表` | 删除最后一个表 |
| `排序需要指定列表头：…` | 排序未传 `column` 或 `keys` |
| `无法识别的排序列：X` | 传了既不是数字也不是列字母的值 |
| `缺少参数 operations（非空数组）` | batch 请求体为空 |
| `未知接口：POST /api/xxx` | batch 里的步骤路径写错 |
| `batch 内不能再嵌套 batch` | 步骤里又调了 batch，应平铺 |
| `未知工具：X。可用工具：…` | Agent 侧调了不存在的工具 |
| `缺少参数 baseUrl` / `apiKey` / `messages` | LLM 代理参数不全 |
| `LLM 请求失败（4xx）：…` | 上游拒绝，多为 Key 或模型名不对 |

---

## 安全建议

- 服务默认只监听 `127.0.0.1`，不对外暴露。
- 需要跨机访问时，用 `--host 0.0.0.0` 并**务必设置 token**，同时用防火墙限制来源。
- token 会随 WebSocket 握手参数传递，勿在公网环境复用弱 token。
