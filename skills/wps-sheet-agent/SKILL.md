---
name: wps-sheet-agent
description: Operate WPS Spreadsheets safely and accurately via WpsSheetAgent (42 spreadsheet tools and local REST API), covering range read/write, formula filling, dirty-data auditing, multi-sheet reconciliation, charts, pivot tables, checkpoints, and read-only Chat guardrails.
---

# WPS Sheet Agent 操作规范（SKILL）

本技能沉淀了在真实 WPS 表格场景中反复验证过的**高准确率操作链路与防错红线**，适用于内置 Agent 及通过本地 REST API 调用 WPS 表格的外部智能体。

---

## 1. 核心工作原则（先看清，再动手）

1. **禁止盲读全表**：先依据工作簿元信息（表名、行列数、表头预览）确认结构；需要统计、分组、查重时优先用 `profile_range`（带 `groupBy`）或 `audit_range`，只读真正用到的行列。
2. **多表批处理合并**：同构多表统计优先使用 `analyze_sheet({ sheets, groupBy, aggs, out })` 或一次 `batch` 完成，不要逐表循环几十轮；多步写值需原子保障时传 `batch({ operations, transaction: true })`。
3. **写完必看回执**：
   - 写值关注 `requested` / `written` / `truncated`，截断时按 `nextAddress` 续写；
   - 写公式关注 `settled.errorCount` 与 `settled.storedAsText`（目标格若为文本格式 `@`，公式不会计算，不能算成功）。

---

## 2. 九类静默防错红线

| 场景 | 常见误区（禁止） | 正确做法 |
|---|---|---|
| **人数 / 实体计数** | 直接数数据行数，或用 `COUNTA()` 统计含重复学号的表 | 先看 `keyRows` vs `keyDistinct`，相等用行数，不等必须按主键去重报 `keyDistinct` 并说明重复行数 |
| **合并大标题表** | 默认 `header: true` 把第 1 行标题当表头 | 使用 `header: 3` 或 `header: "merge+2"` 跳过大标题行 |
| **自动筛选表** | 没留意筛选状态，把隐藏行也算进汇总 | 关注 `hiddenRows`；要全量核对显式传 `visibleOnly: false` |
| **文本型数字** | 对 `"4.27"` 直接做 `>=` 或 `SUM` 导致漏算/按文本排序 | 先调 `coerce_numbers` 转为真实数值再参与计算 |
| **排序与排名** | 直接对含动态公式或 `LARGE+MATCH` 的区域排序 | **三步走**：`paste_values` 固化公式 → `sort_range` 稳定排序 → `fill_series` 写名次 |
| **按列填公式** | 对 60 行 × 10 列逐格调 `set_formula`（600 次调用） | 首行确定结构后按列调 `fill_formula`，注意 `{colLetter}` 不含行号（同列格写 `{colLetter}{row}`） |
| **结构破坏边界** | 把 `sort_range` / `insert_delete` / `remove_duplicates` 放进 `transaction: true` | 结构类操作无单元格快照，**不能放进事务**；改结构前先 `trace_formula({ mode: "dependents" })` 查引用血缘 |
| **多表口径对齐** | 每张表临场手写表头和公式，列顺序差一字就错位 | 先 `spec({ action: "define" })` 钉死口径，再用 `reconcile` 逐项核对分表与总表差额 |
| **高危与只读护栏** | 在只读分析时误触发写入，或未备份直接删表/清空 | 纯问答分析切换 Chat 只读模式（拦截一切写入）；破坏性操作先经存档中心留好检查点 |

---

## 3. 图表与数据透视表规范（`manage_chart` / `create_pivot`）

### 图表创建 (`manage_chart`)
- **先汇总后画图**：不要把上千行原始明细直接塞进图表；先用 `profile_range` / `analyze_sheet` / `create_pivot` 生成紧凑汇总区，再对汇总区创建图表。
- **按意图选型**：
  - 分类对比 → `column`（簇状柱形图）/ `column_stacked`（堆积柱形图）/ `bar`（横向条形图，类别名较长时优先）
  - 时间/连续趋势 → `line`（折线图）/ `line_markers`（带数据标记折线图）/ `area`（面积图）
  - 构成占比（<= 7 类）→ `pie`（饼图）/ `doughnut`（圆环图）
  - 两变量相关性 → `scatter`（散点图）；多维对比 → `radar`（雷达图）
- **版式安全**：留空位置参数时会自动避开已有数据区与现有图表（右侧顺排，不遮挡源数据）；可用 `action: "list"` 查看工作表内已有图表，或 `action: "delete"` 删除指定图表。

### 数据透视表 (`create_pivot`)
- 必填参数：`address`（源明细区域）、`rows`（行维度列名）或 `columns`（列维度列名）、`values`（聚合字段列表，如 `[{ column: "销售额", fn: "sum" }]`）。
- **双模式 (`mode`)**：
  - `auto`（默认）：优先尝试 WPS 原生 `PivotCaches.Create + CreatePivotTable` 创建可交互原生透视表；若宿主环境不支持或受限，**自动降级为 `matrix` 静态交叉汇总表**并写回明确统计与合计。
  - `matrix`：直接生成结构化、带表头样式、行列合计与 `总计` 的可编辑二维汇总表（最适合后续继续写公式或画图）。

---

## 4. 本地 REST API 速查（默认 `http://127.0.0.1:8787`）

- `GET /health`：检查服务与 WPS 桥接状态
- `POST /api/read` / `POST /api/write` / `POST /api/formula` / `POST /api/fill-formula`
- `POST /api/profile` / `POST /api/audit` / `POST /api/analyze` / `POST /api/reconcile`
- `POST /api/chart`：创建 / 列出 / 删除图表（`action: "create" | "list" | "delete"`）
- `POST /api/pivot`：创建原生或矩阵数据透视表（`address, rows, columns, values, target, mode`）
- `POST /api/batch`：多步原子或批量执行
