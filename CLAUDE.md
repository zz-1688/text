# 污泥报表生成工具 (Sludge Report Generation Tool)

## 项目概述

这是一个帮助非编程用户从 Excel 源数据文件中提取、汇总、生成污泥处理情况报表的工具。

**业务场景**：污水处理厂的污泥运输记录（文件A）包含大量明细数据，需要按模板格式（文件B）汇总成日报表、月报表、年报表。

## 项目结构

```
text/
├── app.js              # Node.js/Express 后端（Web 版工具）
├── generate_doc.js     # Word 文档生成模块
├── 数据汇总宏.js        # WPS/Excel 宏版本（参数化交叉表汇总）
├── test_macro.js        # 宏测试文件
├── test_macro_final.js  # 宏最终测试文件
├── test_macro_fix.js    # 宏修复测试文件
├── package.json         # Node.js 依赖配置
├── public/              # Web 前端界面文件
├── uploads/             # 用户上传文件暂存目录（Git 忽略）
├── outputs/             # 生成的报表输出目录（Git 忽略）
├── node_modules/        # npm 依赖（Git 忽略）
├── 启动工具.bat          # Windows 一键启动脚本
├── 安装依赖.bat          # 首次运行前安装 npm 依赖
├── README.txt           # 用户使用说明
├── 文件A.xls            # 源数据文件示例（Git 忽略）
└── 文件B.xlsm           # 模板文件示例（Git 忽略）
```

## 两个工具版本

### 1. Web 版工具 (app.js)

- **技术栈**：Node.js + Express 5 + Multer（文件上传）
- **端口**：3456
- **核心依赖**：
  - `xlsx` (^0.18.5) — 读取 .xls 源文件
  - `exceljs` (^4.4.0) — 读取/写入 .xlsx 模板（保留格式）
  - `docx` (^9.7.1) — Word 文档生成
  - `express` (^5.2.1) — Web 服务器
  - `multer` (^2.1.1) — 文件上传处理
- **启动方式**：双击 `启动工具.bat` 或 `node app.js`
- **使用流程**：
  1. 上传文件A（源数据 .xls）和文件B（模板 .xlsx）
  2. 选择文件B中的 Sheet 作为输出模板
  3. 选择报表类型（年/月/日）和日期
  4. 点击生成，输出填好数据的 Excel 文件

### 2. WPS 宏版本 (数据汇总宏.js)

- **运行环境**：WPS Office 或 Microsoft Excel 的 JS 宏环境
- **核心特点**：参数化设计，换场景只需修改 `GetConfig()` 返回的配置对象
- **使用前提**：
  - 宏写在目标表文件（文件B）中
  - 运行前数据源文件（文件A）必须已打开
- **配置区说明**：
  - `srcSheetName` — 文件A中的Sheet名
  - `srcDataStartRow` — 数据起始行
  - `srcColRowKey` — 产生单位所在列（默认 E=5）
  - `srcColColKey` — 接收单位所在列（默认 N=14）
  - `srcColDate` — 启运时间所在列（默认 G=7）
  - `srcColValue` — 处置点净重所在列（默认 S=19）
  - `dstSheets` — 目标Sheet名数组，如 `["当月", "累计"]`
  - `cumulativeStartMonth` — 累计起始月份（默认 1 月）
- **智能匹配**：支持精确匹配→子串匹配→LCS模糊匹配三级策略，自动处理公司后缀差异

## 核心业务逻辑

### 数据流
1. 从文件A读取启运时间(G)、产生单位(E)、接收单位(N)、处置点净重(S)
2. 根据用户选择的时间范围（年/月/日）过滤数据
3. 按(产生单位, 接收单位)组合对处置点净重求和
4. 填入文件B模板对应的交叉表位置（行=产生单位，列=接收单位）
5. 计算行合计、列合计、总计

### 关键函数 (app.js)
- `parseDateTime(raw)` — 解析多种日期格式（标准日期时间、日期、Excel数字日期）
- `normalizeName(name)` — 标准化单位名称（去空格、去括号备注）
- `findBestMatch(target, candidates)` — 三级模糊匹配（精确→子串→LCS）
- `stripCompanySuffixes(name)` — 去掉公司后缀（有限责任公司等）
- `longestCommonSubstring(a, b)` — 动态规划求最长公共子串

### 关键函数 (数据汇总宏.js)
- `GetConfig()` — 参数配置，换场景的唯一修改点
- `AggregateWeights()` — 主入口，弹窗交互
- `_LoadSourceData()` — 读取文件A构建汇总字典
- `_FillSheet()` — 填充单个目标Sheet
- `_BuildCrosswalk()` / `_ReverseLookup()` — A/B表单位名称匹配映射
- `_FuzzyMatch()` — LCS模糊匹配

## Git 仓库信息

- 初始化日期：2026-06-03
- 不追踪文件：`node_modules/`, `uploads/`, `outputs/`, `*.xls`, `*.xlsx`, `*.xlsm`

## 用户偏好与约定

- 用户是非编程人员（"小白"），工具界面需要简单直观
- 优先使用桌面窗口/网页形式，避免命令行操作
- 输出需要保留 Excel 模板的格式（用 exceljs 而非 xlsx）
- 单位名称匹配需要容忍括号备注、公司后缀、空格等差异
- 跨表匹配是关键难点：文件A的来源名称与文件B模板的名称可能不完全一致

## 会话历史迁移

此项目最初在 `C:\Users\，\Desktop\text` 创建（会话ID: d12e9d3b, 6f3a65c7, 2884fac9），
后移动到 `d:\CC\text`。旧会话转录已合并到新项目目录 `.claude/projects/d--CC-text/`。
