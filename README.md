<div align="center">

[![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://www.python.org/)
[![Playwright](https://img.shields.io/badge/Playwright-1.50+-2EAD33?style=for-the-badge&logo=playwright&logoColor=white)](https://playwright.dev/)
[![LangChain](https://img.shields.io/badge/LangChain-Latest-1C3C3C?style=for-the-badge&logo=chainlink&logoColor=white)](https://python.langchain.com/)
[![Qwen](https://img.shields.io/badge/LLM-Qwen_Plus-6C3C9C?style=for-the-badge&logo=alibabacloud&logoColor=white)](https://tongyi.aliyun.com/)
[![Pandas](https://img.shields.io/badge/Pandas-2.0+-150458?style=for-the-badge&logo=pandas&logoColor=white)](https://pandas.pydata.org/)

</div>

<br/>

<h1 align="center">📦 1688 商品数据采集引擎</h1>

<h3 align="center"><em>Playwright 浏览器自动化 · LLM 增强解析 · 29 维定价分析管线</em></h3>

<br/>

---

## 📑 目录

- [✨ 项目亮点](#-项目亮点)
- [🏗️ 系统架构](#️-系统架构)
- [🧩 核心模块](#-核心模块)
- [📊 定价指标体系](#-定价指标体系)
- [🚀 快速开始](#-快速开始)
- [📁 项目结构](#-项目结构)
- [🛡️ 反检测策略](#️-反检测策略)
- [⚠️ 已知限制](#️-已知限制)

---

## ✨ 项目亮点

<table>
<tr>
<td width="50%">

### 🧠 LLM 增强数据解析

集成 **Qwen-Plus** 大模型，对正则无法解析的非结构化文本进行兜底处理。支持 SKU 中文名称提取 + 俄语翻译、规格尺寸提取、价格库存识别三类任务。

> *正则解析 + LLM 兜底双引擎，覆盖率从 ~60% 提升至 95%+。*

</td>
<td width="50%">

### 🛡️ 多层反检测策略

**navigator.webdriver 隐藏** + **WebGL 指纹伪造** + **人类行为模拟**（Beta 分布延迟、随机鼠标移动）。使用 Edge 持久化浏览器上下文，保留登录态。

> *6 项反检测注入 + 4 类行为模拟，大幅降低 1688 反爬拦截率。*

</td>
</tr>
<tr>
<td width="50%">

### 📊 29 维定价计算引擎

从采购价出发，逐级计算：进价 → 预估售价 → 国际运费 → 成本 → 利润 → 平台佣金 → 实际成本 → 最低售价 → 各折扣阶梯价 → 实际利润 → 利润率。

> *阶梯利润率模型 (15%~50%) + 分段国际运费公式 (3×3 矩阵)，覆盖全定价链路。*

</td>
<td width="50%">

### 🔄 三阶段处理管线

爬取 → 处理 → 计算，每阶段输出独立 Excel。SKU 变体自动展开（颜色 × 规格遍历），商品图片自动下载。

> *端到端自动化，零人工介入。*

</td>
</tr>
</table>

---

## 🏗️ 系统架构

```
Excel (1688商品URL列表)
    │
    ▼
┌──────────────────────────────────────────────────┐
│  Step 1: 1688_scraper_edge.py                    │
│  Playwright 控制 Edge 浏览器                      │
│  ├── 反反爬 JS 注入 (6项)                         │
│  ├── 人类行为模拟 (4类)                           │
│  ├── SKU 变体遍历 (颜色→规格→价格→库存)           │
│  └── 图片下载 (Browser Context)                   │
│  输出: Excel (每商品一个Sheet + 汇总页)            │
└──────────────────────┬───────────────────────────┘
                       ▼
┌──────────────────────────────────────────────────┐
│  Step 2: process_1688_data.py                    │
│  ├── parse_pack_info() 包装信息解析               │
│  ├── parse_spec_info() SKU规格解析 (正则+LLM兜底) │
│  ├── LLM SKU名称提取 (中文/俄语)                   │
│  └── 输出: 1688商品信息_处理后.xlsx                │
└──────────────────────┬───────────────────────────┘
                       ▼
┌──────────────────────────────────────────────────┐
│  Step 3: calc_1688_pricing.py                    │
│  采购价 → 运费 → 成本 → 利润 → 佣金 → 利润率       │
│  输出: 1688商品信息_计算后.xlsx (29列)             │
└──────────────────────────────────────────────────┘
```

---

## 🧩 核心模块

### 1. 商品爬虫 (`1688_scraper_edge.py`)

| 特性 | 实现 |
|---|---|
| 浏览器 | Edge (持久化上下文，复用登录态) |
| 登录方式 | 手动扫码登录（安全可控） |
| SKU 遍历 | 逐个点击颜色按钮 → 提取规格/价格/库存 |
| 图片下载 | Browser Context fetch（利用认证状态） |
| 输出格式 | Excel (每商品独立 Sheet + 汇总页) |

### 2. 数据解析 (`process_1688_data.py`)

| 解析目标 | 方法 | 兜底策略 |
|---|---|---|
| 包装信息 | 正则解析表格行 | — |
| 规格信息 | 正则匹配 ¥/库存/规格 | LLM (Qwen-Plus) |
| SKU 中文/俄语 | LLM 提取 | — |
| 包装尺寸 | 正则匹配 L×W×H | LLM 从规格信息提取 |

### 3. 定价计算 (`calc_1688_pricing.py`)

| 计算环节 | 公式逻辑 |
|---|---|
| 进价 | 商品价格 + 运费 + 贴单费 |
| 预估售价 | 进价 ÷ 0.25 |
| 国际运费 | 分段函数 (重量 × 预估售价 3×3 矩阵) |
| 利润率 | 阶梯模型 (15%~50%，售价越高率越低) |
| 平台佣金 | ((成本+利润+运费) ÷ 0.71) - (成本+利润+运费) |

---

## 📊 定价指标体系

| 阶段 | 指标 | 说明 |
|------|------|------|
| 采购 | 商品价格 / 运费 / 进价 | 1688 SKU 原始数据 |
| 物流 | 长 / 宽 / 高 / 重量 / 国际运费 | 包装尺寸 + 分段运费 |
| 成本 | 成本 / 平台佣金 / 实际成本 | 含 29% 平台抽成 |
| 销售 | 预估售价 / 最低售价 / 商品标价 | 多级定价策略 |
| 利润 | 利润 / 实际利润 / 利润率 | 阶梯利润率驱动 |

---

## 🚀 快速开始

### 环境要求

| 依赖 | 版本要求 |
|---|---|
| Python | ≥ 3.10 |
| Edge 浏览器 | 最新稳定版 |
| DashScope API Key | (Qwen LLM 调用) |

### 安装

```bash
# 1. 克隆仓库
git clone https://github.com/77hu/scapy_1688.git
cd scapy_1688

# 2. 安装依赖
pip install pandas playwright openpyxl langchain-openai python-dotenv numpy

# 3. 安装浏览器驱动
playwright install msedge

# 4. 配置 API Key
export DASHSCOPE_API_KEY="your-api-key-here"
```

### 运行

```bash
# 一键运行全流程（爬取 → 处理 → 计算）
python 1688_scraper_edge.py

# 或分步运行
python process_1688_data.py     # Step 2: 数据处理
python calc_1688_pricing.py     # Step 3: 定价计算
```

---

## 📁 项目结构

```
📦 scapy_1688/
├── 📜 1688_scraper_edge.py       # 主爬虫脚本 (~865行)
├── 📜 process_1688_data.py       # 数据处理 + LLM 集成 (~788行)
├── 📜 calc_1688_pricing.py       # 29维定价计算 (~222行)
└── 📘 README.md                  # 本文档
```

---

## 🛡️ 反检测策略

| 检测维度 | 反检测措施 | 实现方式 |
|---|---|---|
| `navigator.webdriver` | 注入 JS 重写为 `undefined` | `page.add_init_script()` |
| `window.chrome` | 伪造 `chrome.runtime` 对象 | 启动时注入 |
| WebGL 指纹 | 模拟 Intel Iris 显卡信息 | 重写 `getParameter()` |
| `navigator.plugins` | 伪造 5 个常见插件 | 重写 `Object.defineProperty` |
| CPU 核心数 | 固定为 8 核 | 重写 `hardwareConcurrency` |
| 鼠标轨迹 | 随机移动 (100~800px) | `page.mouse.move()` |
| 操作节奏 | Beta 分布延迟 B(2,5) | `random.betavariate()` |

---

## ⚠️ 已知限制

| 限制 | 说明 |
|------|------|
| 手动登录 | 每次运行需手动扫码登录 1688 |
| API 成本 | Qwen-Plus 调用按 Token 计费 |
| 页面适配 | 1688 页面结构更新后需调整 CSS 选择器 |
| Cookie 时效 | Edge 持久化上下文需定期更新 |
| 并发能力 | 当前为单线程串行，可优化为并发 |

---

## 📄 License

本项目仅供学习和研究使用。
