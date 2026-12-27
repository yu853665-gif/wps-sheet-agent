# API 详细文档

基地址：`http://127.0.0.1:8787`（默认）

> **文档覆盖范围说明**：正文详述高频核心接口的完整请求/响应示例；文末[完整端点索引（全部 103 个路由）](#完整端点索引全部-103-个路由)与 `server/server.js` `ROUTES` 一一对应（共 **103** 个路由），实时列表也可通过 `GET /api/features` 或 `/admin` 控制台查看。

---

## 通用约定

### 鉴权

本地服务首次启动会自动生成随机 32 字节 hex Bearer Token，保存在：
`%APPDATA%\kingsoft\wps\jsaddons\agent-token`（权限 `0600`），也可通过 `--token` / `WPS_AGENT_TOKEN` / `server/config.json` 覆盖（优先级：**CLI > env > file > 自动生成**）。

同源任务窗格面板与 `/admin` 控制台会由服务端自动注入内存令牌，双击打开免手填。外部程序调用除免鉴权接口外，均需带下列任一请求头：

```
Authorization: Bearer <token>
X-Agent-Token: <token>
```

免鉴权路由包含：`GET /health`（未鉴权仅返回 `{ ok, service, clients, version }` 最小存活信息）、`GET /api/version`、`GET /config`（密钥已脱敏）、`GET /admin`（仅静态控制台 HTML 壳；非回环访问不注入内存令牌，数据接口仍需鉴权）。其余接口（含 `POST /config`、`POST /log`、`sessions`、`checkpoints`、表格/Word 操作与 `/llm/chat`）均受 Bearer Token 保护。

> **安全边界说明**：本 REST API 面向已持 Token 的本机可信调用方，**不附带** Agent 对话路径上的 Chat 只读模式或高危二次确认弹窗护栏。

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

未鉴权请求仅返回最小存活信息：

```json
{
  "ok": true,
  "service": "wps-sheet-agent",
  "clients": 1,
  "version": "1.0.2"
}
```

携带合法 Bearer Token 时额外返回 `clientStates`、`pid`、`uptime`、`watchdogPid`、`watchdogAlive`、`checkpoints` 等诊断字段：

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
  "version": "1.0.2"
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
| `operations` | array | 是 | 每步 `{method, path, body}`，`method` 默认 `POST`；单次最多 **50** 步，执行前预检禁止嵌套 `POST /api/batch` 或 `POST /api/batch-tx` |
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

读取持久化配置（API Key 与 Bridge Token **已脱敏**）。免鉴权仅用于让 `ribbon.js` 启动时读取 `autoOpenPane` 等非敏感选项，绝不返回明文密钥。

```json
{
  "ok": true,
  "result": {
    "llm": {
      "baseUrl": "https://api.deepseek.com/v1",
      "apiKey": "",
      "hasApiKey": true,
      "apiKeyMasked": "sk-t****-key",
      "model": "deepseek-chat"
    },
    "api": {
      "url": "",
      "token": "",
      "hasToken": false,
      "tokenMasked": ""
    },
    "contextLimit": 100000
  }
}
```

配置为空时 `result` 为 `{}`。

**存放位置**：`%APPDATA%\kingsoft\wps\jsaddons\agent-config.json`
（可用环境变量 `WPS_AGENT_DATA_DIR` 改目录）。

### POST /config

保存配置。**服务端启用 `--token` 时受鉴权保护**（需带 `Authorization: Bearer <token>` 或 `X-Agent-Token`）。

密钥合并规则：
- `llm.apiKey` / `api.token` 留空或等于脱敏占位串时，**保留磁盘上已有的旧密钥**；
- 传入新值时覆盖保存；
- 显式传 `llm.clearApiKey: true` 或 `api.clearToken: true` 可清空已保存密钥。

```json
{
  "llm": { "baseUrl": "https://api.deepseek.com/v1", "apiKey": "sk-...", "model": "deepseek-chat" },
  "api": { "url": "", "token": "" },
  "contextLimit": 100000
}
```

响应：
```json
{
  "ok": true,
  "result": {
    "saved": true,
    "file": "...agent-config.json",
    "hasApiKey": true,
    "apiKeyMasked": "sk-t****-key",
    "hasToken": false,
    "tokenMasked": ""
  }
}
```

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
| `apiKey` | 与 `useSavedKey` 二选一 | 服务商密钥，由服务端放进 `Authorization` |
| `useSavedKey` | 否 | 设为 `true` 时使用服务端已保存的 `llm.apiKey`；**强制校验 `baseUrl` 与已保存 `baseUrl` 严格同源**，跨源直接拒绝（400） |
| `messages` | 是 | OpenAI 格式消息数组 |
| `tools` | 否 | function calling 工具定义 |
| `stream` | 否 | `true` 时以 SSE 透传上游 |

- `stream: false` → 原样返回上游 JSON
- `stream: true` → `text/event-stream` 逐块透传
- 上游非 2xx → 透传上游 HTTP 状态码，并附带 `X-LLM-Proxy-Upstream: 1` 响应头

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

---

## 完整端点索引（全部 103 个路由）

以下索引与 `server/server.js` `ROUTES` 严格对齐（共 103 个路由）。

### 元信息与服务管理（10）

| 方法 | 路径 | 鉴权 | 说明 |
|---|---|---|---|
| `GET` | `/health` | 免鉴权（最小集）/ 带 Token（全量） | 健康检查：进程、连接数、运行时长 |
| `GET` | `/status` | 需 Token | 服务与配置摘要 |
| `GET` | `/admin` | 免鉴权（HTML 壳，非回环不注入 Token） | 双宿主控制台页面 |
| `GET` | `/api/features` | 需 Token | 双宿主工具与 REST 接口目录 |
| `GET` | `/api/ops` | 需 Token | 最近的操作日志 |
| `GET` | `/api/version` | 免鉴权 | 加载项源码指纹（热重载用） |
| `POST` | `/api/probe` | 需 Token | 加载项能力与耗时探测 |
| `POST` | `/api/reload` | 需 Token | 让面板重新载入 |
| `POST` | `/api/service/stop` | 需 Token | 停止本地服务（立停止闸门，不自动复活） |
| `POST` | `/api/service/restart` | 需 Token | 重启本地服务（单实例安全） |

### 表格 ET 操作（43）

| 方法 | 路径 | 说明 |
|---|---|---|
| `GET` | `/api/sheets` | 列出工作表与当前活动表 |
| `POST` | `/api/read` | 读取区域（`offset` 分页、`visibleOnly` 可见行、`verify` 校验公式） |
| `POST` | `/api/write` | 写入值或公式（二维数组；`sheets` 广播 / `verify` 自校验） |
| `POST` | `/api/formula` | 写单个公式 |
| `POST` | `/api/fill-formula` | 按模板批量填充公式（自动相对引用平移） |
| `POST` | `/api/fill-series` | 填数字序列（名次/编号列） |
| `POST` | `/api/paste-values` | 公式固化为静态值 |
| `POST` | `/api/replace` | 查找替换（跳过公式格） |
| `POST` | `/api/dedupe` | 按列去重（默认先备份原区域） |
| `POST` | `/api/filter-to-sheet` | 按条件筛选并导出到新表（不改源表） |
| `POST` | `/api/filter` | 自动筛选开关（`field`+`criteria` 可按条件筛选） |
| `POST` | `/api/clear` | 清空内容或格式 |
| `POST` | `/api/format` | 设置字体/颜色/边框/条件格式 |
| `POST` | `/api/read-format` | 读取区域格式信息（字号、字体、颜色、合并区等） |
| `POST` | `/api/merge` | 合并或取消合并 |
| `POST` | `/api/selection` | 当前选区（`preview:true` 带前几行内容） |
| `POST` | `/api/context` | 工作簿结构文本（与面板 Agent 同口径） |
| `POST` | `/api/sheet` | 新增/删除/重命名工作表 |
| `POST` | `/api/workbook` | 新建/列出/安全关闭工作簿 |
| `POST` | `/api/batch-tx` | 带 `cells`/`full` 事务回滚的批量工具调用 |
| `POST` | `/api/batch` | REST 串行批量调用（上限 50 步，禁嵌套） |
| `POST` | `/api/recalculate` | 重算公式 |
| `POST` | `/api/profile` | 列画像：去重值/频次/数值区间（`exclude` 排除旁注区） |
| `POST` | `/api/audit` | 脏数据体检：重复行/文本型数字/首尾空格/同值异型 |
| `POST` | `/api/analyze` | 多表一站式分析（分组聚合+落块+回读） |
| `POST` | `/api/blocks` | 已写块清单（表/区域/时间） |
| `POST` | `/api/blocks/record` | 块登记落盘 |
| `POST` | `/api/blocks/persisted` | 读回落盘的块登记 |
| `POST` | `/api/group-summary` | 分组聚合：`groupBy` + `aggs` |
| `POST` | `/api/coerce-numbers` | 文本型数字转真数值（格式设 General） |
| `POST` | `/api/cleanup-backups` | 列出/清理 `_备份_*` 表（默认只预览） |
| `POST` | `/api/inspect` | 区域概览 |
| `POST` | `/api/find` | 查找单元格 |
| `POST` | `/api/extent` | 探测已用区域 |
| `POST` | `/api/sort` | 排序 |
| `POST` | `/api/insert-delete` | 插入/删除行列 |
| `POST` | `/api/copy` | 复制区域（可跨表、可只复制值） |
| `POST` | `/api/autofit` | 自适应列宽/行高 |
| `POST` | `/api/freeze` | 冻结窗格 |
| `POST` | `/api/chart` | 图表管理（创建/列出/修改/删除/导出图片） |
| `POST` | `/api/image` | 表格图片管理（插入/列出/调整/删除/区域导出图片） |
| `POST` | `/api/pivot` | 创建数据透视表（`auto`/`native`/`matrix`） |
| `POST` | `/api/link-formulas` | 按列名语义生成零错位跨表联动公式 |

### 文字 WPS 操作（42）

| 方法 | 路径 | 说明 |
|---|---|---|
| `GET` | `/api/word/info` | 文档基本信息（段数/字数/表格数） |
| `GET` | `/api/word/context` | 文档上下文快照 |
| `GET` | `/api/word/selection` | 当前选区快照 |
| `GET` | `/api/word/thesis-analyze` | 论文结构与 GB/T 合规分析 |
| `GET` | `/api/word/sections` | 分节、页面设置与页眉页脚大纲 |
| `GET` | `/api/word/undo` | 内存撤销快照栈列表 |
| `POST` | `/api/word/undo` | 撤销最近 N 步修改 |
| `POST` | `/api/word/read` | 分页读取段落 |
| `POST` | `/api/word/read-range` | 按字符区间读取正文 |
| `POST` | `/api/word/search` | 搜索文档文本 |
| `POST` | `/api/word/find` | 查找段落/锚点位置 |
| `POST` | `/api/word/doc` | 文档级管理（统计/保存/打开/新建/关闭） |
| `POST` | `/api/word/insert` | 插入正文段落 |
| `POST` | `/api/word/replace-para` | 替换指定段落文本 |
| `POST` | `/api/word/replace-range` | 按字符区间替换正文 |
| `POST` | `/api/word/replace` | 文档查找替换 |
| `POST` | `/api/word/delete-para` | 删除指定段落 |
| `POST` | `/api/word/heading` | 插入标题段落 |
| `POST` | `/api/word/smart-fill` | 模板占位字段智能填槽 |
| `POST` | `/api/word/lists` | 列表编号查看/应用/移除 |
| `POST` | `/api/word/table` | 插入原生表格（支持三线表） |
| `POST` | `/api/word/table-read` | 读取指定表格内容 |
| `POST` | `/api/word/table-manage` | 表格编辑（读写单元格/合并/列宽/样式/排序/删除） |
| `POST` | `/api/word/bookmarks` | 书签管理 |
| `POST` | `/api/word/image` | 插入图片 |
| `POST` | `/api/word/hyperlinks` | 超链接管理 |
| `POST` | `/api/word/notes` | 脚注/尾注管理 |
| `POST` | `/api/word/captions` | 题注管理 |
| `POST` | `/api/word/format` | 批量段落排版 |
| `POST` | `/api/word/format-text` | 行内字符格式设置 |
| `POST` | `/api/word/copy-format` | 格式刷复制格式 |
| `POST` | `/api/word/preset` | 套用文档排版预设 |
| `POST` | `/api/word/thesis` | 学术论文专项排版 |
| `POST` | `/api/word/page-setup` | 页面设置（纸张/边距/分栏） |
| `POST` | `/api/word/header-footer` | 页眉/页脚设置 |
| `POST` | `/api/word/break` | 插入分页/分栏/分节符 |
| `POST` | `/api/word/toc` | 目录域插入/刷新/检视 |
| `POST` | `/api/word/update-fields` | 刷新全文域 |
| `POST` | `/api/word/proofread` | 本地中文校对与自动修复 |
| `POST` | `/api/word/track-changes` | 修订模式开关与接受/拒绝 |
| `POST` | `/api/word/comments` | 批注增删查 |
| `POST` | `/api/word/audit` | 文档全面体检 |

### 配置、日志、会话、存档与模型代理（8）

| 方法 | 路径 | 鉴权 | 说明 |
|---|---|---|---|
| `GET` | `/config` | 免鉴权（脱敏） | 读取面板配置（API Key 与 Token 已脱敏） |
| `POST` | `/config` | 需 Token | 保存面板配置（支持字段校验与密钥保留） |
| `POST` | `/log` | 需 Token | 面板上报错误与工具耗时日志 |
| `GET` | `/api/sessions` | 需 Token | 会话列表（`?id=xxx` 取单个会话全文） |
| `POST` | `/api/sessions` | 需 Token | 会话保存/归档/改名/删除/切换 |
| `GET` | `/api/checkpoints` | 需 Token | 存档中心列表（支持 `?doc=&kind=sheet\|word` 或 `?id=xxx`） |
| `POST` | `/api/checkpoints` | 需 Token | 存档中心写入（`save`/`update`/`delete`/`clear`） |
| `POST` | `/llm/chat` | 需 Token | LLM 代理（支持 SSE 流式、SSRF 防护与 `useSavedKey` 同源校验） |
