# Changelog

## 0.2.0

- Use CorelDRAW's native query engine to look up objects by StaticID, with a COM enumeration fallback when the query interface is unavailable.
- Select a Windows CorelDRAW registration with `CORELDRAW_PROG_ID`. The status tool reports which application was connected. Normal calls attach to an already running instance of the selected installation.
- Save new CDR files in the connected application's native format by default. Older native formats can be requested explicitly.
- Stage single-file PDF and raster exports before publishing them to their final paths. Explicit CMYK file export is supported for PDF, JPEG and TIFF.
- Add a portable Windows installer and Chinese and English documentation.

## 0.1.0

- Initial Windows stdio bridge to the CorelDRAW VGCore COM object model.
- 38 tools for documents, pages, layers, drawing, text, layout, color, imports, exports, previews and preflight.
