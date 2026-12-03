# CorelDRAW MCP for Windows

[简体中文](README.md) · [Changelog](CHANGELOG.md)

A local stdio MCP server for Windows desktop CorelDRAW. It connects an MCP client to CorelDRAW's native VGCore COM object model and works with editable CDR documents.

## What it does

- Create, inspect, open and save CDR files. Manage pages, layers, guides and selection.
- Draw native vector geometry and Bézier paths. Move nodes, align, distribute, group, combine, trim, weld and edit PowerClips.
- Create and replace Unicode text, fit text to a path and fill named template fields.
- Apply RGB and CMYK paint, outlines and gradients. Convert swatches through CorelDRAW's color management. Run preflight, create page previews and export PDF, SVG, raster and CAD formats.

The 38 tools are listed in the [Chinese tool reference](README.md#38-个工具). Page and layer indices are one-based. Coordinates are in millimetres from the page's top-left corner, with Y increasing down. Call `list_documents` for the target `document_id` before editing.

## Install on Windows

Use 64-bit Python 3.12 and a licensed desktop CorelDRAW installation. In a permanent checkout or extracted folder, run:

```powershell
.\install.ps1 -RegisterCodex
codex mcp get coreldraw
```

Start CorelDRAW, open a new Codex chat and call `corel_status`. To use a different local stdio MCP client, run `.\install.ps1` and use the printed command and arguments to register the server in that client.

The tested host is **CorelDRAW 2020, build 22.0.0.412**. Newer releases expose a related VGCore automation interface. Validate the workflows you intend to use on the installed build. Windows defaults to its registered `CorelDRAW.Application`; with multiple installations, select a registered major version explicitly:

```powershell
.\install.ps1 -RegisterCodex -ServerName coreldraw-2025 -CorelProgId CorelDRAW.Application.26
```

By default, Save As uses the connected application's current native file format. Save to an older format by passing `version`. Each editing call can normally be undone in CorelDRAW. Some vector export filters may write sidecar files. [CorelDRAW COM automation reference](https://community.coreldraw.com/sdk/w/articles/217/controlling-coreldraw-or-corel-designer-applications-from-other-processes)
