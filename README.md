# CorelDRAW MCP for Windows

[English](README.en.md) · [更新记录](CHANGELOG.md)

通过 MCP 控制 Windows 桌面版 CorelDRAW。用自然语言读取和编辑开放的 CDR，创建原生矢量对象和可编辑文字，自动套模板，生成预览，完成印前检查与导出。社区集成，连接使用本机 stdio，依赖已安装的 CorelDRAW。

## 能做什么

- **设计与排版**：画基础图形和贝塞尔曲线，移动节点，批量定位、缩放、对齐、分布、组合和布尔运算。
- **文档与文字**：管理页面和图层，编辑中文美术字和段落文字，查找替换，按对象名套用模板。
- **生产与交付**：操作 RGB / CMYK、描边和渐变，做转曲、轮廓偏移、PowerClip、PowerTRACE 和印前检查，导出文件或查看渲染预览。

在 Windows 打开 CorelDRAW，然后在已加载 `coreldraw` 的桌面 Codex 会话里描述任务：

- “读一下当前打开的 CDR，列出页面尺寸、图层、有哪些文字框是溢出的。”
- “新建 A3 横版。用毫米定位画出展板的标题、图片框和信息区，给我 PNG 预览。”
- “把文档中的‘展区一’改为‘醋坊历史’，另存为新的 CDR，再导出整份 PDF。”

工具先从 `list_documents` 获取目标 `document_id`。页码和图层序号从 1 开始。物件用 `shape_id` 引用。文档关闭或服务重开后重新取文档 ID；涉及合并、删除、转曲等操作后重新列出物件。坐标以每页左上角为起点，X 向右、Y 向下，距离用毫米，字号用 pt。

## 38 个工具

| 能力 | 工具 |
| --- | --- |
| 连接和文档 | `corel_status`、`list_documents`、`document_file`、`save_document`、`history` |
| 页面和图层 | `list_pages`、`edit_page`、`list_layers`、`edit_layer`、`add_guides`、`zoom_view` |
| 矢量和节点 | `list_shapes`、`inspect_shapes`、`select_shapes`、`draw_shapes`、`inspect_curve`、`move_curve_node`、`shape_operation`、`contour_shapes`、`draw_dimension` |
| 排版和颜色 | `transform_shapes`、`arrange_shapes`、`copy_to_page`、`style_shapes`、`gradient_fill`、`convert_colors` |
| 文字和模板 | `draw_text`、`edit_text`、`replace_text`、`list_fonts`、`fit_text_to_path`、`fill_template` |
| 位图和文件 | `trace_bitmap`、`rasterize_shapes`、`import_file`、`export_document`、`preview_page`、`preflight` |

文档编辑按调用成组，可在 CorelDRAW 撤销。调用发生错误时先查选区或物件列表，CorelDRAW 可能已执行该组的前半部分。另存和导出默认保护现有目标文件。切换要编辑的文档或页面会同步切换 CorelDRAW 界面。

支持可编辑的 CDR 另存，文件输出包括 PDF、SVG、PNG、JPEG、TIFF、BMP、AI、EPS、DXF、DWG。PDF 可导出全文档。其余格式按当前页或选区导出。PDF、JPEG 和 TIFF 支持明确指定 CMYK。复杂文件会受 CorelDRAW 2020 的导入滤镜、字体和现有 PDF 预设影响。印前检查覆盖越界、段落溢出、RGB 纯色填充、渐变色标和描边。渐变可传入中间色标，`convert_colors` 使用 CorelDRAW 色彩管理转换色值。

## 版本兼容性

| Windows 版本 | VGCore 版本或 COM 注册 | 验证范围 |
| --- | --- | --- |
| CorelDRAW 2020 | `CorelDRAW.Application.22` | 已在 22.0.0.412 实测 |
| CorelDRAW 2021、2022、2023 | VGCore 23、24、24.x | 需要在目标版本验证 |
| CorelDRAW 2024 | `CorelDRAW.Application.25` | 需要在目标版本验证 |
| CorelDRAW 2025 | `CorelDRAW.Application.26` | 需要在目标版本验证 |
| CorelDRAW 2026 | `CorelDRAW.Application.27` | 需要在目标版本验证 |

默认连接 Windows 当前注册的 `CorelDRAW.Application`。多版本并装时，可以用 `CORELDRAW_PROG_ID` 选中已经注册的版本。具体注册取决于本机安装。先打开目标版本再调用 `corel_status`，确认版本后用一个空白文档走一遍绘图、文字、保存和导出。较新版另存默认采用宿主当前的 CDR 格式，另存到旧格式时显式设置 `version`。

## 安装

需要 Windows 64 位、CorelDRAW 桌面版、64 位 Python 3.12，以及支持本地 stdio MCP 的客户端。解压到长期保留的目录，在该目录的 PowerShell 中执行：

```powershell
.\install.ps1 -RegisterCodex
codex mcp get coreldraw
```

指定版本的例子（要求已安装且已注册对应版本）：

```powershell
.\install.ps1 -RegisterCodex -ServerName coreldraw-2025 -CorelProgId CorelDRAW.Application.26
```

其他本地客户端可执行 `.\install.ps1` 创建运行环境，再把脚本输出的命令、参数和环境变量填入客户端的 MCP 设置。新开 Codex 会话可加载当前配置。若 CorelDRAW 弹出对话框，先在桌面处理该窗口。

CDR 源文件和 CorelDRAW 程序由用户自行提供。PDF 和位图在写完后提交到目标路径；某些 CorelDRAW 矢量导出滤镜可能同时生成配套资源文件。

接口参考见 [Corel 的外部进程自动化说明](https://community.coreldraw.com/sdk/w/articles/217/controlling-coreldraw-or-corel-designer-applications-from-other-processes)、[CorelDRAW 2025 SDK](https://community.coreldraw.com/sdk/api/draw/26/i/ivgdocument?lang=vb) 和 [CorelDRAW 2026 SDK](https://community.coreldraw.com/sdk/api/draw/27/i/ivgdocument?lang=vb)。
