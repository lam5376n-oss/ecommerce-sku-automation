# 电商商品上下架自动化工具（公开版）

面向鞋服电商的批量上下架辅助工具，包含**网页单文件生成器**与 **Playwright 自动化流程**两部分，用于把人工整理母表、当日表、锁零名单这类重复劳动自动化。

## 一、背景与问题

电商运营每天都要处理商品批量上下架：

- 人工整理母表、当日尺码/库存明细、锁零名单，步骤多、容易出错；
- 数据量通常是数万行 × 数十列，手工比对非常耗时；
- 多份导出表需要合并、去重、再按母表筛选，人工极易漏行或重复。

## 二、方案

用两个互补组件覆盖「生成」和「批量导出」两条链路：

| 组件 | 目录 | 作用 |
| --- | --- | --- |
| 网页生成器 | `web/` | 本地浏览器运行，选母表 + 当日表 +（可选）锁零名单 → 生成 解禁上架 / 禁售下架 / 总表 / 数透 结果 |
| 自动化流程 | `auto/` | Node + Playwright 驱动 Edge 自动登录某鞋服电商平台后台、按批次导出尺码明细、自动落盘、合并去重、调用 `filter_vip.py` 按母表筛表 |

`web/` 生成器的产物可流入 `auto/` 的合并筛表环节，两条链路共享同一套母表规则。

## 三、架构

```mermaid
flowchart LR
  subgraph WEB["链路一 · web 网页生成器"]
    direction TB
    W1[母表 xlsx] --> W
    W2[当日表 xlsx] --> W
    W3[锁零名单 xlsx] --> W
    W[单文件生成器<br/>HTML / JavaScript] --> W4[解禁上架 / 禁售下架 / 总表 / 数透]
  end

  subgraph AUTO["链路二 · auto 自动化流程"]
    direction TB
    A1[母表 xlsx] --> A2[probe_flow.js<br/>Playwright 驱动 Edge]
    A2 --> A3[按批次导出尺码明细]
    A3 --> A4[合并去重]
    A4 --> A5[filter_vip.py<br/>按母表筛表]
    A5 --> A6[上下架结果 xlsx]
  end

  W4 -.生成器产物流入.-> A4
```

## 四、技术栈

- 网页生成器：HTML / JavaScript（SheetJS 解析 xlsx）
- 自动化：Node.js + Playwright
- 数据筛选：Python + pandas / openpyxl

## 五、目录结构

```
.
├── web/                网页生成器
│   └── index.html      网页版入口
├── auto/               全自动流程
│   ├── probe_flow.js   Playwright 自动导出主脚本
│   ├── filter_vip.py   按母表筛表脚本
│   └── 一键运行.bat     一键启动批处理
├── .gitignore
└── README.md
```

## 六、快速开始

### 1. 网页生成器（无需安装）

直接用 Chrome / Edge 打开 `web/index.html`；也可使用 `web/` 目录下的**单文件生成器**（单个 HTML 文件，双击即用）。

单文件版需在 `web/` 下运行 `node build-single.js` 生成，不随仓库提交。

### 2. 全自动流程

依赖：Node.js 18+、Microsoft Edge、Python 3.10+（`pandas`、`openpyxl`）。

```bat
:: 安装依赖
cd web && npm install
cd ..\auto && npm install

:: 安装 Python 依赖
pip install pandas openpyxl

:: （可选）本地起一个静态服务预览网页生成器
cd web
python -m http.server 8000
:: 浏览器打开 http://localhost:8000
```

运行：

```bat
node auto/probe_flow.js
```

或直接双击 `auto/一键运行.bat`。

> `auto/probe_flow.js` 顶部需要按本机环境配置平台地址、登录态目录、下载目录与结果目录；首次运行会弹出浏览器要求登录一次某鞋服电商平台后台（登录态仅保存在本地，不会上传）。

### 3. 数据准备

- 母表：按 `auto/` 内说明放到对应目录（脚本自动取最新的 `*上下架表.xlsx`）；
- 锁零名单（可选）：按 `auto/` 内说明放到对应名单目录；没有则本次运行不使用。

## 七、效果指标

> 以下为模拟数据示例，实际数值以运行结果为准。

| 指标 | 数据 |
| --- | --- |
| 单次处理 SKU 数 | 12,000（模拟数据） |
| 人工整理 vs 自动耗时对比 | 约 3 小时 → 约 3 分钟（模拟数据） |
| 异常拦截数 | 5（模拟数据） |

## 八、不要上传到 GitHub 的东西

以下内容已写进 `.gitignore`，提交前注意：

- `edge-profile/`（浏览器登录态 / cookie）
- `*.xlsx` / `*.xls`（母表、导出表、结果表等业务数据）
- `node_modules/`
- `*.log`、截图等

## 九、边界声明

- 本工具仅用于个人学习与效率提升；
- 开发与演示请使用模拟数据；
- 不提供任何绕过平台风控、验证码、限流的功能；
- 不会上传登录态、cookie 和业务数据，所有数据均在本地处理。
