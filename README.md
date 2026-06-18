# 差旅报销表智能体（Copilot Studio 用提示词生成 Excel）

> 用 Copilot Studio 的「提示词 + 代码解释器」，让员工把收据 PDF 上传到聊天窗口，自动识别、汇总，并生成一份可下载的 Excel 报销表。

本项目是对 Matthew Devaney 教程 [Secret Way To Create Excel File Using Copilot Studio Prompts](https://www.matthewdevaney.com/secret-way-to-create-excel-file-using-copilot-studio-prompts/) 的**中文重制版**，把整套技术原理、搭建步骤、提示词与表达式完整地用中文整理出来，便于学习、复现与演示讲解。

---

## 一、这个项目解决什么问题

报销是每家公司都有的高频、繁琐流程。传统做法是员工对着一堆收据，手动把日期、商家、金额、费用科目一条条敲进 Excel，既慢又容易出错。

本项目把这个流程做成一个对话式智能体：

1. 员工在聊天窗口上传一份收据 PDF（**一页一张收据**）；
2. 智能体自动**读取并识别**每张收据的关键信息；
3. 自动**匹配公司费用科目**（如「餐饮」「机票」「住宿」）；
4. 生成一份格式规范的 **Excel 报销表**；
5. 把文件存到 OneDrive，并在聊天里返回一个**下载链接**。

整个过程大约 30 秒，员工零手工录入。

---

## 二、核心思路（为什么说是「秘密武器」）

Copilot Studio 的提示词（Prompt）新增了 **代码解释器（Code Interpreter）** 能力——它能在后台运行 Python（pandas / openpyxl），真正地**生成文件**，而不只是返回文字。这是能产出 Excel 的关键。

但有一个坑：**代码解释器单独用，无法稳定地从 PDF 收据里提取数据**。所以本方案的精髓是把任务**拆成两个提示词**：

| 步骤 | 提示词 | 职责 | 用到的能力 |
|------|--------|------|-----------|
| 第一步 | 提取收据数据 | 读 PDF 收据 → 输出结构化 **JSON** | 大模型的多模态/文档理解 |
| 第二步 | 写入 Excel | 拿 JSON → 用 pandas 生成 **.xlsx** | 代码解释器 |

「**先理解、再生成**」——把模型擅长的「读图理解」和「写代码生成文件」两件事解耦，分别交给两个专门的提示词，稳定性大幅提升。这就是整篇教程的核心技巧。

---

## 三、整体架构

```
员工聊天窗口
   │  上传收据 PDF（varReceiptsFile）
   ▼
Copilot Studio 主题（Topic，"由智能体决定"触发）
   │  把文件传给 Agent Flow
   ▼
Agent Flow（Power Automate）"Create An Excel File"
   ├── 提示词①  提取收据数据  ──►  JSON 数组
   ├── 提示词②  写入 Excel（开代码解释器）──►  base64 编码的 .xlsx
   ├── OneDrive：创建文件  ──►  把 Excel 存到「Microsoft Teams Chat Files」
   ├── Office 365 用户：发送 HTTP 请求  ──►  调 Graph API 拿 OneDrive 盘信息
   ├── 筛选数组 + 撰写  ──►  拼出文件的完整 Web 下载地址
   └── 回应智能体（Respond to Agent）──►  varFilePath
   ▼
主题里用消息节点返回 HTML 超链接 → 员工点击下载
```

数据流一句话概括：

```
PDF → (提示词①) → JSON → (提示词②) → base64 xlsx → (OneDrive) → 文件路径 → (Graph API) → Web 链接 → 返回用户
```

---

## 四、目录结构

```
copilot-studio-excel-expense-agent/
├── README.md                      # 本文件：项目总览
├── prompts/                       # 两个核心提示词（中文版，可直接粘贴使用）
│   ├── 01-提取收据数据.md
│   └── 02-写入Excel文件.md
├── docs/                          # 详细文档
│   ├── 01-搭建步骤详解.md          # 从零搭建的完整步骤
│   ├── 02-Power-Automate表达式.md  # 所有公式/表达式集中说明
│   └── 03-面试讲解要点.md          # 面试演讲大纲与问答预案
├── data/
│   └── expense-codes.json         # 示例费用科目（测试用）
└── samples/                       # 示例文件（来自原作者，用于实测）
    ├── sample-travel-receipts.pdf  # 12 页收据，一页一张
    └── travel-expense-policy.pdf   # 差旅与餐饮政策文档（FAQ 知识库可选用）
```

---

## 五、关键技术点

### 1. 提示词分工
- **提取提示词**：输入是 PDF，输出严格约束为 JSON 数组，每条包含 `日期 / 商家 / 费用科目代码 / 费用科目名称 / 金额`。
- **写入提示词**：输入是上一步的 JSON 文本，开启代码解释器，用 pandas 生成 Excel，列顺序固定、单元格自适应宽度。

### 2. 代码解释器（Code Interpreter）
- 在提示词的「设置」里开启开关；
- 若开关是灰的，需到 **Power Platform 管理中心 → Copilot → 设置 → "Copilot Studio 中的代码生成与执行"**，选择环境、打开、保存。
- 提示词里要求使用「现代 pandas 写法」（不要用已废弃的 `writer.save()`），避免不同版本下报错。

### 3. 文件回传难点
Copilot Studio **无法直接把内存里的文件**展示给用户，所以：
1. 用 **OneDrive – 创建文件** 把 base64 的 Excel 落盘；
2. 由于创建文件的返回里**没有完整可分享 URL**，再调 **Microsoft Graph**（`/me/drives`）拿到 OneDrive 盘的 `webUrl`；
3. 把 `webUrl` + 文件相对路径拼成完整链接，作为超链接返回用户。

### 4. 费用科目匹配（示例）
| 代码 | 科目名称 |
|------|----------|
| 5001 | 餐饮与招待（Meals & Entertainment）|
| 5002 | 机票（Airfare）|
| 5003 | 地面交通（Ground Transportation）|
| 5004 | 住宿（Hotel & Lodging）|

完整数据见 [`data/expense-codes.json`](data/expense-codes.json)。

---

## 六、快速开始

> 本项目本质是一份「在 Copilot Studio 里搭建智能体」的方案，没有可直接 `npm install` 的代码；下面是复现这套智能体的前置条件与入口。

**前置条件**
- 一个可用的 **Microsoft Copilot Studio** 环境（含 Power Automate）；
- 环境内已开启 **代码解释器**（见上文 5.2）；
- 一个 **OneDrive for Business**（用于落盘 Excel）。

**搭建步骤**
1. 按 [`docs/01-搭建步骤详解.md`](docs/01-搭建步骤详解.md) 一步步创建智能体、主题、Agent Flow；
2. 两个提示词直接复制 [`prompts/`](prompts/) 下的中文内容；
3. 所有公式/表达式见 [`docs/02-Power-Automate表达式.md`](docs/02-Power-Automate表达式.md)；
4. 用 [`samples/sample-travel-receipts.pdf`](samples/sample-travel-receipts.pdf) 实测，确认能返回下载链接。

**面试/演讲**
- 直接看 [`docs/03-面试讲解要点.md`](docs/03-面试讲解要点.md)，里面有讲解主线、技术亮点和常见追问的答法。

---

## 七、技术栈

- **Microsoft Copilot Studio**（智能体、主题、提示词、代码解释器）
- **Power Automate**（Agent Flow 编排）
- **Microsoft Graph API**（获取 OneDrive 盘信息）
- **OneDrive for Business**（文件存储）
- 提示词背后由代码解释器自动生成 **Python / pandas** 代码产出 Excel

---

## 八、致谢与说明

- 原始教程与示例文件作者：**Matthew Devaney** — [博客原文](https://www.matthewdevaney.com/secret-way-to-create-excel-file-using-copilot-studio-prompts/)、[视频](https://youtu.be/JMlUcxqnU30)、[原始仓库](https://github.com/matthewdevaney/Copilot-Studio-Tutorials)。
- 本仓库为**个人学习用中文重制版**，`samples/` 下两个 PDF 来自原作者仓库，版权归原作者所有，仅用于学习与演示。
