# WPS 表格 & 文档双宿主 Agent（WpsSheetAgent + WpsWordAgent）

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![WPS Office](https://img.shields.io/badge/WPS%20Office-Sheet%20%2B%20Word%20Add--in-2563EB)](#快速开始)
[![Node.js](https://img.shields.io/badge/Node.js-18%2B-16A34A)](#快速开始)
[![Tests](https://img.shields.io/badge/Tests-1542%20Core%20%2B%20252%20Word-0F7B57)](#测试与验证)

一个**直接运行在 WPS 表格与 WPS 文字（Word）任务窗格内**的开源双宿主 AI Agent 加载项：用自然语言直驱公式联动、图表透视、文档排版与跨应用数据直连，同时通过同一个 `127.0.0.1:8787` 本地服务对外提供 REST API。

![WPS 表格 & 文字双宿主 AI Agent](docs/images/01-hero-dual-host.jpg)

---

## 核心能力一览

### 1. WPS 表格引擎（43 个原生工具）

![WPS 表格核心引擎](docs/images/02-sheet-engine.jpg)

- **动态公式联动与精准核验**：支持 `{row}` / `{colLetter}` 批量填充、跨表 `FILTER` / `group_metrics` 分组联动与 `keyDrift` 键漂移检测；写后自动拦截旧式 CSE 数组公式并做独立 JS 回算验真。
- **一键图表、图片与透视表**：`manage_chart` / `manage_image` / `create_pivot` 支持智能配色、防遮挡排版与数据随动更新。
- **脏数据体检、对账与大表稳健处理**：`audit_range` / `profile_range` / `reconcile` / `trace_formula` 精准定位重复键、空值、文本型数字与跨表差异；支持多工作簿读写、`batch` 事务回滚与千行大表分组聚合。

### 2. WPS 文字引擎 & 跨应用联动（38 个工具）

![WPS 文字引擎与跨应用联动](docs/images/03-word-cross-app.jpg)

- **跨应用直连拉取**：`pull_sheet_data` 直接从当前打开的 WPS 表格读取汇总结果，写入 Word 报告与原生表格。
- **论文合规排版与三线表**：`format_thesis` 覆盖摘要、关键词、目录、参考文献与 GB/T 合规检查，原生三线表与题注支持属性回读验真。
- **中文校对与 50 步撤销**：本地零 API 校对、修订模式全追踪、批注/脚注孤儿锚点预警及跨文档隔离撤销栈。

### 3. 三层安全护栏 & 本地优先架构

![三层安全护栏与本地优先架构](docs/images/04-safety-architecture.jpg)

- **三层安全护栏**：`Chat` 只读模式工具层硬拦截（`EREADONLY`）、存档中心改前自动存档与差异回退、删表/清空/排序等高危操作二次确认。
- **四层 KV-Cache 友好上下文压缩**：参考 `dsh-sieve` / `microCompact`，配合 BPE 校准估算与 HTTP 400/413 超窗自动重压自救，云端大模型与本地小模型都能稳跑长任务。
- **本地桥接与 REST API**：统一经 `127.0.0.1:8787` 托管面板、会话/存档存储、LLM 代理与对外 REST 接口，并提供 `/admin` 可视化控制台。

---

## 快速开始

### 环境要求

- **Windows 10/11** + **WPS Office**
- **Node.js 18+**

### 一键启动（推荐）

```bash
npm install
npm start
```

或直接双击 `start.bat`（单例幂等启动：启动本地服务 → 注册加载项 → 打开 WPS）。在 WPS 顶部点击 **「表格 Agent」→「打开 Agent 面板」** 即可使用。

> 完整停止用 `stop.bat`，干净重启最新服务端代码用 `restart.bat`，查看状态用 `status.bat`，配置开机自启双击 `setup-task.bat`。

### 无 WPS 离线预览 UI

```bash
npm run dev
# 表格模式：http://localhost:3889/src/ui/taskpane.html
# 文字模式：http://localhost:3889/src/ui/taskpane.html?mock=word
```

### 配置模型

点击面板右上角 `⚙` 选择预设并填写 API Key（也支持在顶栏点击模型名快速切换），自动持久化在 `%APPDATA%\kingsoft\wps\jsaddons\agent-config.json`（不入库）：

| 项 | 示例 |
|---|---|
| 服务商预设 | OpenCode / DeepSeek / OpenAI / 智谱 / 通义 / Moonshot / SiliconFlow / 自定义 |
| API Base URL | `https://api.deepseek.com/v1` |
| 模型 | `deepseek-chat` / `deepseek-v4.1-flash` / 本地 OpenAI 兼容模型 |
| 上下文上限 | 默认 `100000`（达 80% 触发滞回压缩回 58%） |

---

## 架构与核心目录

```text
WPS 任务窗格 (Sheet / Word / 浏览器 Mock)
        ▲  WebSocket 桥接          ▲  HTTP 托管 + LLM 代理
        └──────────┬───────────────┘
                   ▼
     本地服务 (Node, 127.0.0.1:8787)
     ├─ REST API (/api/*, /api/word/*)
     ├─ 面板静态托管 + /admin 控制台
     └─ 会话持久化 & 存档中心
```

<details>
<summary>展开查看精简后的仓库目录</summary>

```text
wps-sheet-agent/
├─ src/
│  ├─ core/
│  │  ├─ agent.js / agent-guards.js / agent-compaction.js / budget.js / fact-ledger.js
│  │  ├─ tools.js / tool-schemas.js / batch-tx.js / tool-normalize.js / word-tools.js
│  │  ├─ sheet.js + sheet/    # 11 个表格无环核心模块
│  │  ├─ word.js  + word/     # 7 个 Word 无环核心模块
│  │  └─ bridge.js / llm.js / session.js / checkpoints.js / wps-mock.js
│  └─ ui/                     # taskpane、时间线、存档中心、会话/设置弹窗
├─ server/                    # HTTP/WS 服务、代理、会话/存档、daemon/watchdog、selftest/verify
├─ admin/                     # /admin 可视化控制台（单文件）
├─ skills/wps-sheet-agent/    # Agent Skills 规范指南（SKILL.md）
├─ tests/                     # unit/（5 组核心单测）、e2e.mjs、smoke-real.mjs、real.mjs 与种子脚本
├─ bench/                     # 合并后的回归基准与 eval/ 实机小模型测评套件
├─ scripts/                   # lint.mjs、typecheck.mjs、doctor.js
├─ docs/                      # GUIDE.md、API.md、CHANGELOG.md、images/
├─ start.bat / restart.bat / stop.bat / status.bat / install.bat / setup-task.bat
└─ pack-release.py            # 打包精简交付包 / 完整开发包（--full）
```

</details>

---

## 测试与验证

```bash
npm run lint           # 静态语法、相对导入、安全基线、双 Mock 契约 + TS checkJs 门禁
npm test               # 核心全套（selftest + tests/e2e.mjs + verify + ui-timeline）
npm run test:word      # Word 真实场景与 Harness 回归（252 项）
npm run test:smoke:mock # 离线双宿主端到端冒烟（38 项）
npm run test:bench     # 全量离线基准（含合并后的 multi-book / deep-read）
npm run doctor         # 9 项运行环境体检
npm run build          # Vite 生产构建（chrome80 -> dist/）
npm run pack:release   # 生成精简用户交付包 -> release/
```

按需生成压测种子表或跑实机大模型测评：

```bash
python tests/make-seed.py                 # 8 张验收雷点表
python tests/make-cnpc-seed.py            # 2,420 人 × 4 表薪酬总账（已忽略入库）
node bench/eval/small-model-eval.mjs      # 小模型端到端实验表测评
node bench/eval/word-small-model-eval.mjs # Word 场景小模型测评
```

---

## 文档导航

- **[docs/GUIDE.md](./docs/GUIDE.md)**：完整使用手册（全部工具清单、九类防错红线、事务语义、上下文控制明细、多工作簿硬约定、Windows 编码陷阱与常见问题排查）
- **[docs/API.md](./docs/API.md)**：REST API 接口与请求示例
- **[docs/CHANGELOG.md](./docs/CHANGELOG.md)**：历轮真机踩坑与演进日志
- **[skills/wps-sheet-agent/SKILL.md](./skills/wps-sheet-agent/SKILL.md)**：Agent Skills 规范指南

---

## License

[MIT](./LICENSE)
