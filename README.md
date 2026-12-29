# 资料转 Excel 离线工具（精简版）

把客户提供的银行流水明细，按公司自己的回单模板批量填好、逐条核对、导出可打印的 Excel 与 PDF；也支持把多条明细整批套进一份多页明细表模板（如医保、生育、养老、工伤缴费明细）导出。

**Windows 便携版，日常运行完全离线，客户资料不出本机。**

> **本仓库是精简版**：不打包 OCR 运行时与模型，体积 **约 137 MB**（完整版含 OCR 运行时，体积约 800 MB）。
> 图片与扫描件提取请用[完整版](https://github.com/palmer67/excel-receipt-filler)。**带文字层的 PDF 两者都支持。**

<p align="center">
  <img src="docs/images/main-window.png" alt="主界面" width="860">
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3.12-3776AB?logo=python&logoColor=white">
  <img alt="Platform" src="https://img.shields.io/badge/Platform-Windows%2010%2F11-0078D6?logo=windows&logoColor=white">
  <img alt="Tests" src="https://img.shields.io/badge/tests-144%20passed-brightgreen">
  <img alt="License" src="https://img.shields.io/badge/license-MIT-blue">
</p>

---

## 它解决什么问题

IPO 咨询项目里，一个批次常要出几十到上百份银行回单。手工做法是复制粘贴、调格式、核金额，一份两三分钟，还容易错位。

这个工具把「套版」变成一次配置、批量执行：模板画一次，字段对应配一次，之后每批数据点几下就出齐全套文件。

**边界很清楚——它不猜业务口径，也不替你决定版式：**

- 数据列由项目人员人工筛选，工具不做字段推断
- 模板由人工绘制成真实可编辑的 Excel，不用图片铺底
- 不处理印章、电子签名、验签
- 不生成银行官方电子回单

## 功能

| 能力 | 说明 |
| --- | --- |
| 批量套版 | 一条 Excel 明细 → 每条一个回单文件，命名规则可配 |
| 明细表整批导出 | 多条数据整批套进一份多页明细表模板（医保/生育 12 列、养老/工伤 14 列《社会保险缴费明细表》），自动分页、重算合计、尾页合计与签名 |
| 明细批量导出 | 一个源 Excel 导出一份缴费明细表（xlsx + PDF）：选文件夹自动按文件名/文件夹名匹配养老、工伤、医保、生育模板（可手动指定），从源表读取文件检验码、经办日期、单位信息、打印日期、缴费期间、险种类型；导出前逐文件校验行数、序号、必填、合计、险种类型、费款所属期与元信息，全部通过才导出；导出时在保存位置下按险种新建 `{单位简称}_{险种}_{起YYYYMM}-{止YYYYMM}_明细表` 文件夹（内文件 `{险种简称}_{YYYYMM}`，不写核对表 CSV，冲突自动追加时间避免覆盖）并生成同名 ZIP，单位简称自动提取且导出前可改 |
| 字段对应 | 模板字段绑定到「数据列 / 本批公共值 / 固定值」，每批配一次 |
| 方向推导 | 按转入、转出金额自动判断汇入汇出，付款人与收款人整组互换 |
| 逐条核对 | 点开一条记录，来源单元格与原值在该行下方展开；改的是输出，不动源文件 |
| 字号自适应 | 长公司名按格宽连续缩放，不会因为多一个字就整档变小 |
| PDF 导出 | 优先调用本机 WPS 表格（未安装时回退 Microsoft Excel），保留模板分页设置，失败可单独重试 |
| PDF 盖章加图 | 给所选文件夹内每份 PDF 或单个 PDF 文件叠加固定透明图片（坐标/尺寸按毫米配置；每张图可单独设放置页：留空每页都放、填页码只放该页，可混用；每张图可选「文字下」放在文字下层或取消勾选盖在文字上，章不遮字），右侧实时放置预览（按同一层级合成，预览页可翻页，不影响导出），输出到新目录不改源文件 |
| 单据提取 | 仅支持带文字层的 PDF（直接读文本层）；图片与扫描件需完整版 |
| 模板校正 | 内置编辑器改字体、对齐、合并、行列尺寸、打印布局 |

## 精简版与完整版

两个版本**同一份源码**，差别只在打包时是否带 OCR 运行时。构建开关是 `build.ps1 -Lite`。

| 项目 | 精简版（本仓库） | [完整版](https://github.com/palmer67/excel-receipt-filler) |
| --- | --- | --- |
| 打包体积 | **约 137 MB** | 约 800 MB |
| EXE | 9.2 MB | 53 MB |
| Excel 填充主流程 | 支持 | 支持 |
| 带文字层 PDF 提取 | 支持 | 支持 |
| 图片 / 扫描件识别 | 不支持 | 支持 |
| 运行依赖 | 无 Paddle | PaddleOCR 运行时 + 2 个模型（21 MB） |

## 快速开始

### 直接运行发行版

仓库不含打包产物——精简版每个包约 **137 MB**（含 PyMuPDF 37 MB 与内置字体 15 MB；完整版约 800 MB，差别主要是 PaddleOCR 运行时）。可自行构建（见 [docs/build.md](docs/build.md)），或使用团队内部发布的压缩包。

运行要求：Windows 10/11 64 位；导出 PDF 需预装并注册 WPS 表格或 Microsoft Excel（优先 WPS）。

### 从源码运行

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python run_app.py
```

依赖版本固定在 `requirements-lock.txt`。精简版不需要 OCR 模型；只有构建完整版时才需先运行 `setup.ps1` 准备两个模型（合计约 21 MB）。

## 使用流程

```
客户宽表
  ↓ 人工筛列，另存标准副本
标准数据 Excel
  ↓ 导入客户 Excel        确认表头行与数据范围
  ↓ 字段对应              把模板字段绑到数据列，确认保存
  ↓ 本方信息              户名/账号/开户行/开户行号，整批一次
  ↓ 核对记录              只看异常项，人工修正
  ↓ 批量导出              每条一个 XLSX，可选转 PDF
批次清单（成功/失败/跳过、失败原因、来源行号、金额合计）
```

正式数据按险种 / 月份拆成多个源文件时（如 `养老保险/`、`工伤保险/` 等 4 个文件夹各 7 个月，共 28 个 xlsx），用顶栏「缴费明细批量」页签：选源文件夹 → 自动扫描并在表格列出每个文件匹配的模板、费款所属期、人数、合计金额、页数与校验结果 → 全部通过后点「开始批量导出」。一个源文件生成一份 `<模板名>_<YYYYMM>.xlsx / .pdf`（如 `工伤缴费明细_202605.pdf`），并在输出目录写《批量导出核对表.csv》；建议按单个险种文件夹分批处理（各模板单位信息字段数不同：养老/工伤 6 项、医保/生育 3 项）；列表直接显示单位名称与社保编码/单位编号，双击行可查看并修改自动提取的单位信息（弹窗带原值对照、支持一键同步到同单位全部文件），空字段与缺信息行标红，导出前若有缺信息文件会弹窗汇总并整批拦截。

详细操作与界面说明见 [docs/使用手册.md](docs/使用手册.md)。

## 模板体系

模板 = **一份真实可编辑的 xlsx** + **一份 JSON 配置**。JSON 里两组配置最容易搞混：

| 配置 | 含义 | 例子 |
| --- | --- | --- |
| `fields` | 模板字段 → **写到哪个格** | `"付款人户名": "D4:E4"` |
| `mappings` | 模板字段 → **值从哪来** | `"付款人户名": "对方户名"` |

方向不是字段，是推导出来的：

```
转入金额 > 0（汇入）：本方 = 收款人，对方 = 付款人
转出金额 > 0（汇出）：本方 = 付款人，对方 = 收款人
```

所以 `mappings` 里写的是 `对方户名`、`公共:本方户名` 这类**中间字段**，不要直接写 `付款人户名`，否则会被推导逻辑覆盖成空。

完整字段表、`prefixes`、`transforms`、`autofit` 的用法见 [docs/templates.md](docs/templates.md)。

## 示例模板

`examples/demo/` 下是一套**纯虚构**的示例（示例银行、示例甲公司…），可直接跑通全流程：

```
examples/demo/
├─ 示例回单_空白模板.xlsx    自绘版式，7 列 12 行，含合并与打印设置
├─ 示例回单.json             14 个字段的完整配置
└─ 测试数据_示例5条.xlsx     含长短两种公司名，可验证字号自适应
```

真实的客户模板请自行放入 `portable_templates\<编号>_<名称>\`，不要提交到仓库。

## 构建

```powershell
cd <项目目录>
.\.venv\Scripts\python.exe -m pytest -q

# build.ps1 是无 BOM 的 UTF-8，Windows PowerShell 5.1 会按 GBK 解析中文而报语法错误
# 必须用 PowerShell 7（pwsh）执行，并绕过执行策略
# -Lite 出精简版；不加该开关即完整版（需要先准备 OCR 模型）
pwsh -NoProfile -ExecutionPolicy Bypass -File .\build.ps1 -Lite -DistributionRoot 'dist\票单助手X.Y'
```

精简版构建约 1–2 分钟（完整版 5–6 分钟）。**构建期间不要改源码**——PyInstaller 在分析阶段读文件，中途改动会打出新旧混杂的包。

细节见 [docs/build.md](docs/build.md)。

## 项目结构

```
excel_entry/          主程序
  app.py              界面与流程编排
  domain.py           记录模型、方向推导、金额转换
  workbooks.py        模板加载、填值、字号自适应、导出
  excel_input.py      源工作簿读取与数据范围推断
  template_import.py  导入 xlsx 模板（占位符解析）
  recognition.py      图片/PDF 识别入口（精简版不打包 OCR 运行时）
  pdf_export.py       WPS / Excel COM 转 PDF
  pdf_stamp.py        批量给 PDF 叠透明图片（新建模/叠指定页）
  detail_workbook.py  明细表整批分页套版引擎
  detail_batch.py     缴费明细按文件批量校验与导出（明细批量导出页签）
  batch_manifest.py   批次清单
  editors.py          模板校正窗口
  theme.py            配色、圆角与尺寸 token（浅色）
  ui_kit.py           自绘控件：按钮、菜单、下拉框
  record_table.py     自绘明细表与行内核对区
  runtime.py          离线运行、路径解析、OCR 能力判断
tests/                144 项自动化测试
tools/                模板生成脚本（医保/生育、养老/工伤）与开发辅助脚本
templates/            内置汇入/汇出模板与医保/生育/养老/工伤四套明细模板
examples/demo/        虚构公司的示例模板与数据
docs/                 架构、模板、构建、使用手册
```

## 开发

```powershell
.\.venv\Scripts\python.exe -m pytest -q
```

测试不依赖 OCR 模型与 WPS，可在任意装好依赖的机器上跑。覆盖金额 `Decimal` 与大写边界、账号前导零、方向冲突、缺字段报错、尾注裁剪、模板校验、字段对应、批次清单、字号计算等。

## 已知限制

- 尾注按内容特征判定（≤3 个非空单元格且含 ≥80 字长文本），只从数据区末端向前裁剪。短尾注可能被当成一条记录，导入后条数会多 1
- 导入含文本框、形状的模板会被拒绝——openpyxl 无法保留 DrawingML 对象，工具选择明确报错而不是静默丢弃
- 模板删除是移到回收目录，不是彻底删除
- 本版不含 OCR：导入图片或扫描件会提示「当前为精简版」，请改用完整版
- OCR 对中文路径敏感，会先把模型复制到纯英文路径（仅完整版）
- 字号一致性依赖配置：同一行左右两栏的 `autofit.usable` 需人工填成同一值，代码不校验

## 文档

| 文件 | 内容 |
| --- | --- |
| [docs/使用手册.md](docs/使用手册.md) | 面向使用者：完整操作流程、界面说明 |
| [docs/architecture.md](docs/architecture.md) | 架构、一次导出的数据流、关键设计决策 |
| [docs/templates.md](docs/templates.md) | 怎么做一个新模板，字段与配置详解 |
| [docs/build.md](docs/build.md) | 打包、分发与构建注意事项 |

## 许可

[MIT](LICENSE)
