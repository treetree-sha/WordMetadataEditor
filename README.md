# Office 文档属性高级编辑器 (Office Metadata Editor)

<p align="center">
  <a href="README.md"><img src="https://img.shields.io/badge/Language-简体中文-blue?style=for-the-badge&logo=china" alt="简体中文"></a>
  <a href="README_EN.md"><img src="https://img.shields.io/badge/Language-English-grey?style=for-the-badge&logo=github" alt="English"></a>
</p>

<p align="center">
  <img src="assets/app_icon.png" width="128" height="128" alt="Office Metadata Editor Icon">
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Release-v1.3.0-blue?style=flat-square&logo=github" alt="Release">
  <img src="https://img.shields.io/badge/License-MIT-green?style=flat-square" alt="License">
  <img src="https://img.shields.io/badge/Platform-Windows%20x64-0078D4?style=flat-square&logo=windows11" alt="Platform">
  <img src="https://img.shields.io/badge/Style-Win11%20Fluent%20Design-0078D4?style=flat-square&logo=windows11" alt="Style">
  <img src="https://img.shields.io/badge/Python-3.9%2B-blue?style=flat-square&logo=python" alt="Python">
  <img src="https://img.shields.io/badge/GUI-PySide6%20%2B%20FluentWidgets-purple?style=flat-square" alt="GUI">
</p>

一套基于 **PySide6** 与 **Windows 11 Fluent Design** 打造的 Office 文件元数据及文件系统属性编辑软件，支持 Microsoft Word、Excel 和 PowerPoint（涵盖现代 OOXML、二进制 `.xlsb` 及旧版 Office 97–2003 OLE 格式）。

---

## 📥 绿色版快速下载 (Release Download)

无需安装 Python 或 Microsoft Office，直接下载 Windows x64 独立单文件版：

👉 **[查看 v1.3.0 发行版](https://github.com/treetree-sha/WordMetadataEditor/releases/tag/v1.3.0)**

- [下载 EXE 单文件版 (`OfficeMetadataEditor_v1.3.0_x64.exe`)](https://github.com/treetree-sha/WordMetadataEditor/releases/download/v1.3.0/OfficeMetadataEditor_v1.3.0_x64.exe)
- [下载 ZIP（含使用说明与 MIT 许可证）](https://github.com/treetree-sha/WordMetadataEditor/releases/download/v1.3.0/OfficeMetadataEditor_v1.3.0_x64.zip)
- [下载 SHA-256 校验文件](https://github.com/treetree-sha/WordMetadataEditor/releases/download/v1.3.0/OfficeMetadataEditor_v1.3.0_x64.SHA256.txt)

---

## 📁 支持的文件格式

目前共支持 **10 种** Office 文件格式：

| 文件类型 | 支持格式 |
| --- | --- |
| Word 文档 | `.docx`、`.docm`、常见未加密 `.doc`（Word 97–2003） |
| Excel 工作簿 | `.xlsx`、`.xlsm`、`.xlsb`、未加密 BIFF8 `.xls`（Excel 97–2003） |
| PowerPoint 演示文稿 | `.pptx`、`.pptm`、常见未加密 `.ppt`（PowerPoint 97–2003） |

---

## 🌟 核心功能特性

1. **📄 单文件属性精修 (Single File Editor)**
   - **浏览与拖拽导入**：支持点击浏览或将任意受支持的 Word、Excel、PowerPoint 文件直接拖拽至窗口加载。
   - **核心属性查看与修改**：
     - **作者 (`Creator`)** 与 **最后修改者 (`Last Modified By`)**
     - **公司 / 单位 (`Company`)** 与 **文档标题 (`Title`)**
     - **备注 / 摘要说明 (`Comments / Description`)**
     - **创建时间 (`Created Time`)** 与 **修改时间 (`Modified Time`)**：界面以本地时间（`YYYY-MM-DD HH:MM:SS`）显示，写入时自动转为 UTC；若未改动显示文本，将保留原始亚秒精度；提供“设为当前”快捷按钮。
     - **总编辑时间 (`Total Editing Time`)**（单位：分钟）与 **修订版本号 (`Revision Number`)**
   - **一键脱敏 / 抹去隐私**：清空作者、最后修改者、公司名称与备注说明，并将总编辑时间重置为 `0`、修订版本号重置为 `1`。
   - **重置 / 恢复原始值**：一键从磁盘重新加载当前文件的原始属性。

2. **📂 多格式混合批量处理与脱敏 (Mixed-Format Batch Processing)**
   - **混合导入与递归扫描**：支持在同一任务中混合添加 Word、Excel、PowerPoint 文件，或递归扫描整个文件夹并自动去重、跳过 `~$` Office 临时锁定文件。
   - **后台多线程与状态保留**：采用 `QThread` 后台线程执行批量任务，界面不卡顿；执行期间锁定导入、清空及规则配置控件防止列表错位，实时显示进度条，并在任务完成后保留每个文件的“成功 / 失败”状态及错误悬停提示。
   - **灵活的批量规则配置**：支持统一设置作者、修改人、备注，固定或按指定区间随机生成总编辑时间，固定或按指定区间随机生成创建时间，以及批量一键隐私脱敏。

3. **🛡️ 无损双引擎与安全保存机制 (Lossless Dual-Engine & Atomic Save Protection)**
   - **OOXML 与 XLSB 包引擎 (`metadata_engine.py`)**：仅更新 `docProps/core.xml` 与 `docProps/app.xml`（属性部件缺失时自动补建并在 `[Content_Types].xml` 与 `_rels/.rels` 中注册；兼容通过 `Default` 或 `Override` 声明主部件内容类型的 `.xlsb` 文件），文档正文、工作表、公式、图表、幻灯片、图片及 `vbaProject.bin` 宏流均按原始字节无损保留。
   - **Windows 原生 OLE 引擎 (`ole_metadata.py`)**：通过 Windows `ole32` COM 接口（`IPropertySetStorage` / `IPropertyStorage`）读写 `.doc` / `.xls` / `.ppt` 的 `SummaryInformation` 与 `DocumentSummaryInformation`，仅依赖 Python 标准库 `ctypes`，无需安装 Office 或 `pywin32` 运行时；保留未知属性、自定义属性集及非属性/VBA 流。
   - **前置校验与原子替换**：写入前识别并拒绝设密码加密的文件、扩展名不匹配文件以及损坏或不支持的容器；写入过程先操作同目录临时副本，旧版格式执行属性回读校验，最后通过原子替换（`os.replace` 并针对 Windows 短暂文件占用重试）落盘，避免写入异常破坏原文件。

4. **⏰ Windows NTFS 文件系统时间同步 (Windows NTFS Timestamp Sync)**
   - 开启同步开关后，保存元数据的同时通过 64 位安全的 Win32 `CreateFileW` / `SetFileTime` API 同步修改 Windows NTFS 文件系统的 **创建时间 (`ctime`)** 与 **修改时间 (`mtime`)**。

5. **🎨 Windows 11 Fluent Design 界面**
   - 支持 **暗黑模式 (Dark Mode)** 与 **浅色模式 (Light Mode)** 切换。
   - 支持 **简体中文 / English** 界面语言实时无缝切换（`ui/i18n.py`）。
   - 内置“设置与关于”页面，提供主题、语言配置与开源仓库入口。

---

## ⚠️ 适用范围与已知说明

- 本工具仅修改文件级元数据属性，不编辑文档正文、工作表单元格、幻灯片内容、修订记录、文档内批注讨论、自定义属性集或云端版本历史。
- 带有打开密码的加密文件，以及 97–2003 之前的不支持旧格式会被安全拒绝，原文件保持字节不变。
- 不同 Office 应用对统计类属性的显示与保留策略存在差异：例如 Excel 界面通常不展示总编辑时间，Microsoft 的 [Excel 内置文档属性说明](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.builtindocumentproperties) 也指出并非每个内置属性都具有已定义值；Word 打开旧版 `.doc` 时可能优先展示 `WordDocument` 内部统计值而非摘要属性中的总编辑时长，单文件编辑界面已对此给出明确提示。

---

## 📂 项目结构

```text
WordMetadataEditor/
├── main.py                      # 主程序入口 (FluentWindow 导航框架)
├── metadata_engine.py           # 统一元数据引擎 (OOXML/XLSB/OLE 调度与 Win32 时间同步)
├── ole_metadata.py              # Windows 原生 OLE 结构化存储读写与旧格式校验
├── metadata_errors.py           # 元数据与加密异常定义
├── create_test_docx.py          # 本地测试样本生成辅助脚本
├── assets/                      # 应用图标资源 (app_icon.png, app_icon.ico)
├── ui/                          # 图形界面模块
│   ├── __init__.py
│   ├── i18n.py                  # 简体中文 / English 国际化管理器
│   ├── file_filters.py          # 统一 Office 文件选择过滤器
│   ├── single_file_interface.py # 单文件属性精修页面
│   ├── batch_interface.py       # 混合批量处理与脱敏页面
│   └── settings_interface.py    # 设置与关于页面
├── tests/                       # 自动化回归测试套件
│   ├── README.md                # 测试说明与可选真实 Office 验证指南
│   ├── test_office_metadata.py  # OOXML 与 XLSB 读写、保留及原子替换测试
│   ├── test_legacy_metadata.py  # OLE 旧格式、加密拒绝与完整性测试
│   └── test_office_ui.py        # Qt 界面表单、拖拽、语言切换与后台批处理测试
├── tools/
│   └── native_office_check.py   # 可选：调用本机 Office 复核真实样本的工具
├── README.md                    # 简体中文说明文档
├── README_EN.md                 # English Documentation
├── RELEASE_NOTES_v1.2.0.md      # v1.2.0 版本说明
├── RELEASE_NOTES_v1.3.0.md      # v1.3.0 版本说明
└── LICENSE                      # MIT 开源许可证
```

---

## 🚀 快速开始、测试与打包

### 1. 从源码运行

需要 Python 3.9 及以上版本（Windows 平台可完整启用 NTFS 时间同步与旧版 OLE 属性支持）：

```bash
pip install PySide6 PySide6-Fluent-Widgets
python main.py
```

### 2. 运行自动化测试

安装测试依赖后运行测试套件：

```powershell
pip install pytest python-docx openpyxl python-pptx pywin32
python -m pytest tests -q
```

- 测试涵盖 10 种格式的元数据读写、非属性部件/VBA 流保留、缺失属性补建、写入失败原子保护、加密文件拒绝、Windows NTFS 时间同步、Qt 界面操作及多线程混合批量处理。
- 正式软件的旧版 OLE 后端仅使用标准库 `ctypes`；`pywin32` 仅用于测试中独立生成和读取复合文档样本。宏流测试使用合成二进制载荷，不执行 VBA。
- 如需在本地使用真实 Microsoft Office 进行端到端只读复核，请参阅 [测试说明](tests/README.md)。

### 3. 打包为 Windows 单文件 EXE

使用 PyInstaller 进行独立打包：

```bash
pyinstaller --noconsole --onefile --icon="assets/app_icon.ico" --add-data "assets;assets" --name "OfficeMetadataEditor_v1.3.0_x64" --exclude-module PyQt5 --clean main.py
```

---

## 📋 版本更新日志 (Changelog)

- **v1.3.0**：新增 `.xlsb` 及常见未加密旧版 `.doc` / `.xls` / `.ppt`（97–2003）支持，基于 Windows 原生 `ctypes` OLE 接口读写属性并保留未知/自定义属性及非属性流，支持格式扩展至 10 种；补充加密拒绝与旧版 `.doc` 统计提示。详见 [v1.3.0 发布说明](RELEASE_NOTES_v1.3.0.md)。
- **v1.2.0**：新增 Excel（`.xlsx` / `.xlsm`）与 PowerPoint（`.pptx` / `.pptm`）支持，统一为 Office 文档属性编辑器；新增多格式混合批量处理、缺失属性补建、原子保存与占位重试，并修复批量创建时间、本地时间/UTC 转换及 64 位 Windows 文件时间同步。详见 [v1.2.0 发布说明](RELEASE_NOTES_v1.2.0.md)。
- **v1.1.0**：新增备注 / 摘要说明（`dc:description`）单文件与批量编辑及一键清空；批量模式新增总编辑时间与创建时间的随机区间生成；引入 Win11 3D Fluent Design 应用图标并优化 PyInstaller 打包体积与启动速度。

---

## 📄 开源许可证

本项目基于 **[MIT License](LICENSE)** 开源。

Developed with ❤️ by **[treetree-sha](https://github.com/treetree-sha)**.
