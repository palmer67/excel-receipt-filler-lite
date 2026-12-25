# 构建与分发

## 环境要求

- Windows 10/11 64 位
- Python 3.12 64 位
- 约 2 GB 可用空间（虚拟环境约 1.1 GB + 模型 21 MB + 打包中间产物与产物约 1 GB）
- 打包和首次准备需要联网；**运行打包产物不需要**

## 第一次准备

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
.\setup.ps1
```

`setup.ps1` 会安装 `requirements-lock.txt` 里的固定版本依赖，并下载推理所需的**两个**模型到 `models\`：文本检测 `PP-OCRv5_mobile_det`（4.5 MB）与文本识别 `PP-OCRv5_mobile_rec`（16.0 MB），合计约 **21 MB**，不入库。

`tools/prepare_models.py` 只准备这两个模型。如果 `models\` 里出现 `PP-DocLayout_*`、`RT-DETR-*`、`SLANeXt_*` 等目录，那是早期版本或 PaddleOCR 自动下载留下的版面/表格模型——本项目的代码路径用不到（`runtime.model_options()` 会校验 manifest 必须恰好是 `text_detection` + `text_recognition`），打包也不会带上，可以直接删除。

模型来源固定为 Paddle 官方分发地址，不静默回退境外源。

## 打包

```powershell
cd <项目目录>
.\.venv\Scripts\python.exe -m pytest -q      # 先跑测试

pwsh -NoProfile -ExecutionPolicy Bypass -File .\build.ps1 -Lite -DistributionRoot 'dist\资料转Excel精简版X.Y'
```

`-Lite` 出精简版（本仓库默认用法）；去掉该开关即完整版，会额外打包 PaddleOCR 运行时与模型，且要求 `models\manifest.json` 已准备好。

### 为什么必须用 pwsh

`build.ps1` 是**无 BOM 的 UTF-8** 文件，里面含中文路径。Windows PowerShell 5.1 会按 GBK 解析，中文变乱码后引号括号错配，报 `UnexpectedToken` 语法错误——看起来像脚本坏了，其实只是编码问题。

另外直接 `& .\build.ps1` 会被执行策略拦住（`UnauthorizedAccess`），需要 `-ExecutionPolicy Bypass`。

用 PowerShell 7（`pwsh`）执行没这两个问题。如果机器上没有 pwsh，也可以给文件加 UTF-8 BOM 再用 5.1 跑。

### 构建期间不要改源码

单次构建：**精简版约 1–2 分钟，完整版约 5–6 分钟**。PyInstaller 在 Analysis 阶段读取源码，中途改文件会打出新旧混杂的包，而且不容易察觉。

顺序固定：**改代码 → 跑测试 → 构建**。构建开始后就不要再动仓库里的文件。

## 产物结构

```
dist\资料转Excel精简版X.Y\资料转Excel离线版\
├─ 资料转Excel离线版.exe      约 9.2 MB，启动器
├─ _internal\                 运行库、Python、build-info.json
│  ├─ templates\              内置汇入/汇出模板
│  └─ assets\fonts\           内置官方原版字体 AdobeSongStd-Light.otf
├─ templates\                 业务模板（来自 portable_templates\，仓库不含；缺失时只有内置两套）
├─ licenses\                  第三方许可证
└─ README.md
```

整包约 **137 MB**，构成如下（实测）：

| 部分 | 体积 | 说明 |
| --- | --- | --- |
| `资料转Excel离线版.exe` | 9.2 MB | 启动器 |
| `pymupdf` | 37.3 MB | PDF 线宽归一、裁纸、叠图预览与 PDF 页数校验 |
| `numpy` + `numpy.libs` | 26 MB | 数值计算，识别入口仍在用 |
| `assets` | 14.9 MB | 内置官方原版字体（AdobeSongStd-Light.otf） |
| `PIL` | 13.6 MB | 图片读取，模板校正与 PDF 渲染用 |
| `pypdfium2_raw` | 7.5 MB | PDF 渲染 |
| 其余 | 约 29 MB | Tcl/Tk、pywin32、openpyxl、python312.dll 等 |

完整版多出 PaddleOCR 运行时（`paddle` 353 MB、`cv2` 111 MB、`scipy` 70 MB 等）与两个模型（21 MB）。这部分只在图片与扫描件识别时用到，`-Lite` 直接不打包，同时减少单版本占用。

## 打包后核验

按顺序查，任何一项不符就不要发出去：

1. 构建日志末尾出现 `Build complete!`
2. EXE 的字节数与修改时间
3. `templates\` 下模板数量对不对，每套 `xlsx + json` 成对
4. `_internal\build-info.json` 的时间戳是本次构建
5. 双击 EXE，窗口标题应为 `资料转 Excel · 离线工作台 X.Y 正式版`
6. 随便导出一条，按 Ctrl+P 确认 1/1 页

第 5 步能同时验证版本号和 `build-info.json`——标题显示「开发版」说明元数据没打进去。

## 分发

**整个目录一起交付，不能只拷 EXE。** 目标机器需要：

- Windows 10/11 64 位
- 导出 PDF 功能需预装并注册 WPS 表格（ProgID `ket.Application`）；不装 WPS 仍可用 XLSX 导出，只是没有 PDF

程序不写注册表、不装服务，删除目录即卸载。用户数据在 `%LOCALAPPDATA%\ExcelEntryOffline\`（模板副本、设置、工作进度）。

## 容易出问题的地方

| 现象 | 原因 | 处理 |
| --- | --- | --- |
| 报目录已存在 | `build.ps1` 拒绝覆盖 | 先删或改名对应 `dist\` 目录 |
| 包内多套一层目录 | 复制模板时用了 `Copy-Item <folder> -Destination <out>\templates` | 先建目录，再复制里面的内容 |
| 打出的包行为不一致 | 构建期间改了源码 | 重建，构建时别动文件 |
| 首次 OCR 报错 | 模型没准备好，或路径含中文 | 跑 `setup.ps1`；程序会自动把模型复制到纯英文路径 |
