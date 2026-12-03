"""Live CorelDRAW COM connection and document operations. Python 3.12 / Windows."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
import os
import re
from uuid import uuid4

import pythoncom
import pywintypes
import win32com.client
import win32gui
import winreg


PROG_ID = "CorelDRAW.Application"
PROG_ID_PATTERN = re.compile(r"CorelDRAW\.Application(?:\.[1-9]\d{0,2})?", flags=re.IGNORECASE)
MM = 3
FORMAT_CODES = {
    ".ai": 1305, ".bmp": 769, ".cdr": 1795, ".dxf": 1296, ".dwg": 1328,
    ".eps": 1289, ".jpeg": 774, ".jpg": 774, ".pdf": 1333, ".png": 802,
    ".svg": 1345, ".tif": 772, ".tiff": 772,
}
RASTER = {".bmp", ".jpeg", ".jpg", ".png", ".tif", ".tiff"}
RANGES = {"document": 0, "page": 1, "selection": 2}
SHAPE_TYPES = {1: "rectangle", 2: "ellipse", 3: "curve", 4: "polygon", 5: "bitmap", 6: "text", 7: "group", 8: "selection"}


def items(collection, start: int = 1, stop: int | None = None) -> Iterator:
    count = int(collection.Count)
    if stop is not None:
        count = min(count, stop)
    for index in range(start, count + 1):
        yield collection.Item(index)


def absolute_file(value: str, suffixes, *, output: bool = False, overwrite: bool = False) -> Path:
    path = Path(value)
    if not path.is_absolute():
        raise ValueError("Use an absolute Windows file path.")
    path = path.resolve()
    if path.suffix.lower() not in suffixes:
        raise ValueError(f"Unsupported extension {path.suffix!r}. Allowed: {', '.join(sorted(suffixes))}.")
    if output:
        if not path.parent.is_dir():
            raise ValueError("The output folder does not exist.")
        if path.exists() and (not path.is_file() or not overwrite):
            raise ValueError("The output path is already in use. Choose a new path or set overwrite=true.")
    elif not path.is_file():
        raise ValueError("The source file does not exist.")
    return path


class CorelUnavailable(ValueError):
    """The requested CorelDRAW installation cannot currently be connected."""


def registered_executable(prog_id: str) -> str:
    try:
        class_id = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, rf"{prog_id}\CLSID")
        command = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{class_id}\LocalServer32")
    except FileNotFoundError as exc:
        raise CorelUnavailable(f"Windows has no CorelDRAW COM registration for {prog_id}.") from exc
    match = re.match(r'^\s*(?:"([^"\r\n]+)"|(.+?\.exe)(?=\s|$))', command, flags=re.IGNORECASE)
    if match is None:
        raise CorelUnavailable(f"Windows could not resolve the CorelDRAW executable for {prog_id}.")
    path = Path(winreg.ExpandEnvironmentStrings(match[1] or match[2]))
    if not path.is_file():
        raise CorelUnavailable(f"The executable registered for {prog_id} is missing.")
    return os.path.normcase(str(path.resolve()))


def installed_fonts() -> list[str]:
    names: dict[str, str] = {}

    def remember(name):
        name = str(name).strip()
        if name and not name.startswith("@"):
            names.setdefault(name.casefold(), name)

    dc = win32gui.GetDC(0)
    try:
        def visit(font, *_):
            remember(font.lfFaceName)
            return 1
        win32gui.EnumFontFamilies(dc, None, visit)
    finally:
        win32gui.ReleaseDC(0, dc)

    # Registry aliases expose English and localized spellings for the same installed family.
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                for index in range(winreg.QueryInfoKey(key)[1]):
                    label, _, _ = winreg.EnumValue(key, index)
                    label = re.sub(r"\s+\((?:TrueType|OpenType|Type 1|Raster)\)$", "", label, flags=re.IGNORECASE)
                    for name in label.split(" & "):
                        remember(name)
        except FileNotFoundError:
            continue
    return sorted(names.values(), key=str.casefold)


class Connection:
    """All calls and COM references belong to the server's one STA worker."""

    def __init__(self) -> None:
        self.prog_id = os.environ.get("CORELDRAW_PROG_ID", "").strip() or PROG_ID
        if PROG_ID_PATTERN.fullmatch(self.prog_id) is None:
            raise ValueError("CORELDRAW_PROG_ID must be CorelDRAW.Application or a versioned CorelDRAW.Application.<major>.")
        self.application = None
        self.documents: dict[str, object] = {}

    def app(self, launch: bool = False):
        if self.application is not None:
            try:
                _ = self.application.Version
                if launch:
                    self.application.Visible = True
                return self.application
            except pywintypes.com_error as exc:
                if exc.hresult not in {-2147417848, -2147023174, -2147023169, -2147220995}:
                    raise
                self.application = None
                self.documents.clear()
        executable = registered_executable(self.prog_id)
        if not launch:
            wmi = win32com.client.GetObject(r"winmgmts:root\cimv2")
            processes = wmi.ExecQuery("SELECT ExecutablePath FROM Win32_Process WHERE Name='CorelDRW.exe'")
            if not any(proc.ExecutablePath and os.path.normcase(os.path.realpath(proc.ExecutablePath)) == executable
                       for proc in processes):
                raise CorelUnavailable(f"Start the CorelDRAW registered as {self.prog_id}, or call corel_status with launch=true.")
        application = win32com.client.gencache.EnsureDispatch(self.prog_id)
        requested = self.prog_id.rsplit(".", 1)[-1]
        if requested.isdecimal() and int(application.VersionMajor) != int(requested):
            raise CorelUnavailable(f"{self.prog_id} resolved to CorelDRAW VGCore {application.VersionMajor}. Check the Windows COM registration.")
        self.application = application
        if launch:
            self.application.Visible = True
        return self.application

    def remember(self, document) -> str:
        for document_id, obj in self.documents.items():
            if document._oleobj_ == obj._oleobj_:
                return document_id
        document_id = uuid4().hex
        self.documents[document_id] = document
        return document_id

    def list_documents(self) -> list[dict]:
        app = self.app()
        documents = list(items(app.Documents))
        live = [document._oleobj_ for document in documents]
        self.documents = {key: obj for key, obj in self.documents.items() if obj._oleobj_ in live}
        active = app.ActiveDocument if documents else None
        return [self.describe_document(document, active) for document in documents]

    def describe_document(self, document, active=None) -> dict:
        if active is None and self.app().Documents.Count:
            active = self.app().ActiveDocument
        filename = str(document.FileName or "")
        full_path = str(document.FullFileName or "")
        path = full_path if filename and Path(full_path).is_absolute() else None
        return {
            "document_id": self.remember(document), "name": str(document.Name), "path": path,
            "active": active is not None and document._oleobj_ == active._oleobj_,
            "dirty": bool(document.Dirty), "pages": int(document.Pages.Count),
        }

    def document(self, document_id: str):
        app = self.app()
        obj = self.documents.get(document_id)
        if obj is not None:
            for live in items(app.Documents):
                if live._oleobj_ == obj._oleobj_:
                    return live
            self.documents.pop(document_id, None)
        raise ValueError("Document session expired or closed. Call list_documents again for a current document_id.")


class Sheet:
    """Maps the selected page's top-left millimetres to CorelDRAW's document coordinates."""

    def __init__(self, app, doc, index: int | None = None, *, activate: bool = False) -> None:
        if index is not None and not 1 <= index <= doc.Pages.Count:
            raise ValueError("Page index is out of range. Page indices start at 1.")
        self.doc = doc
        self.page = doc.Pages.Item(index) if index is not None else doc.ActivePage
        if activate:
            active = app.ActiveDocument
            if active is None or active._oleobj_ != doc._oleobj_:
                doc.Activate()
            if doc.ActivePage.Index != self.page.Index:
                self.page.Activate()
        self.scale = float(app.ConvertUnits(1.0, MM, doc.Unit))
        self.left = float(self.page.LeftX)
        self.top = float(self.page.TopY)

    def native(self, value: float) -> float:
        return value * self.scale

    def millimetres(self, value: float) -> float:
        return round(float(value) / self.scale, 5)

    def xy(self, x: float, y: float) -> tuple[float, float]:
        return self.left + self.native(x), self.top - self.native(y)

    def local(self, x: float, y: float) -> list[float]:
        return [self.millimetres(x - self.left), self.millimetres(self.top - y)]

    def layer(self, index: int | None = None, *, writable: bool = False):
        if index is not None and not 1 <= index <= self.page.Layers.Count:
            raise ValueError("Layer index is out of range. Use the indices returned by list_layers.")
        result = self.page.Layers.Item(index) if index is not None else self.page.ActiveLayer
        if writable and (not result.Editable or not result.Visible):
            raise ValueError("Choose a visible, unlocked layer.")
        return result

    def shape(self, shape_id: int):
        return self.shapes([shape_id])[0]

    def shapes(self, shape_ids: list[int], *, writable: bool = False) -> list:
        if not shape_ids or len(set(shape_ids)) != len(shape_ids) or any(not 1 <= value <= 2**31 - 1 for value in shape_ids):
            raise ValueError("Pass a non-empty list of unique, positive CorelDRAW StaticIDs.")
        found = self.resolve_shapes(shape_ids)
        missing = set(shape_ids) - found.keys()
        if missing:
            raise ValueError(f"Shape IDs {sorted(missing)} were not found on page {self.page.Index}. Refresh list_shapes.")
        results = [found[shape_id] for shape_id in shape_ids]
        if writable:
            for shape in results:
                if shape.Locked or not shape.Layer.Editable or not shape.Layer.Visible:
                    raise ValueError(f"Shape {shape.StaticID} is locked or its layer is hidden or locked.")
        return results

    def resolve_shapes(self, shape_ids: list[int]) -> dict:
        """Look up IDs in the page's native CQL engine, with a COM scan for unsupported hosts."""
        found = {}
        missing = set(shape_ids)
        source = self.page.Shapes
        try:
            for start in range(0, len(shape_ids), 60):
                wanted = set(shape_ids[start:start + 60])
                query = " or ".join(f"@com.StaticID = {int(value)}" for value in sorted(wanted))
                matches = source.FindShapes(Query=query)
                for shape in items(matches):
                    shape_id = int(shape.StaticID)
                    if shape_id not in wanted:
                        raise LookupError("The host did not apply the requested CQL filter.")
                    found[shape_id] = shape
        except (AttributeError, pywintypes.com_error, LookupError):
            found.clear()
        missing.difference_update(found)
        if not missing:
            return found
        # Some CorelDRAW documents expose IDs to COM before their CQL index is updated.
        for shape in walk_shapes(source, True):
            shape_id = int(shape.StaticID)
            if shape_id in missing:
                found[shape_id] = shape
                missing.remove(shape_id)
                if not missing:
                    break
        return found

    def bounds(self, shape) -> dict:
        x, y = self.local(shape.LeftX, shape.TopY)
        return {"x_mm": x, "y_mm": y, "width_mm": self.millimetres(shape.SizeWidth), "height_mm": self.millimetres(shape.SizeHeight)}


@contextmanager
def command_group(doc, name: str):
    doc.BeginCommandGroup(name)
    try:
        yield
    finally:
        doc.EndCommandGroup()


def make_range(app, shapes):
    result = app.CreateShapeRange()
    for shape in shapes:
        result.Add(shape)
    return result


def color_info(color) -> dict:
    model = int(color.Type)
    if model == 2:
        return {"model": "CMYK", "components": [int(getattr(color, "CMYK" + c)) for c in ("Cyan", "Magenta", "Yellow", "Black")]}
    if model == 5:
        return {"model": "RGB", "hex": "#" + "".join(f"{int(getattr(color, 'RGB' + c)):02X}" for c in ("Red", "Green", "Blue"))}
    return {"model_code": model}


def gradient_colors(fill):
    colors = fill.Fountain.Colors
    # CorelDRAW 2020 indexes fountain stops from zero, unlike Shapes and Layers.
    for index in range(int(colors.Count)):
        yield colors.Item(index)


def create_color(app, value: str):
    if re.fullmatch(r"#[0-9a-fA-F]{6}", value):
        return app.CreateRGBColor(*(int(value[i:i + 2], 16) for i in (1, 3, 5)))
    if re.fullmatch(r"(?i)cmyk:\s*\d{1,3}(?:\s*,\s*\d{1,3}){3}", value):
        components = [int(component) for component in value.split(":", 1)[1].split(",")]
        if all(0 <= component <= 100 for component in components):
            return app.CreateCMYKColor(*components)
    raise ValueError("Use #RRGGBB or cmyk:C,M,Y,K (four integers from 0 to 100).")


def shape_info(sheet: Sheet, shape, details: bool = False) -> dict:
    kind = int(shape.Type)
    result = {
        "shape_id": int(shape.StaticID), "name": str(shape.Name), "type": SHAPE_TYPES.get(kind, kind),
        "page": int(sheet.page.Index), "layer": str(shape.Layer.Name), "locked": bool(shape.Locked),
        **sheet.bounds(shape),
    }
    if kind == 6:
        text = shape.Text
        story = text.Story
        contents = str(story.Text)
        result.update(text=contents if details else contents[:200], text_truncated=not details and len(contents) > 200,
                      font=str(story.Font or ""), size_pt=float(story.Size), overflow=bool(text.Overflow) if int(text.Type) in (1, 3) else False)
    if details and kind not in (5, 7):
        fill_type = int(shape.Fill.Type)
        if fill_type == 1:
            result["fill"] = color_info(shape.Fill.UniformColor)
        elif fill_type == 2:
            result["fill"] = {"type": fill_type, "stops": [
                {"position": int(stop.Position), "color": color_info(stop.Color)}
                for stop in gradient_colors(shape.Fill)
            ]}
        else:
            result["fill"] = {"type": fill_type}
        if shape.Outline.Type:
            result["outline"] = {"width_mm": sheet.millimetres(shape.Outline.Width), **color_info(shape.Outline.Color)}
        if shape.Transparency.Type == 1:
            result["transparency"] = int(shape.Transparency.Uniform)
        result["rotation_deg"] = float(shape.RotationAngle)
    return result


def walk_shapes(collection, recursive: bool = False):
    try:
        shapes = iter(collection)
    except (TypeError, pywintypes.com_error):
        shapes = items(collection)
    for shape in shapes:
        yield shape
        if recursive and int(shape.Type) == 7:
            yield from walk_shapes(shape.Shapes, True)


@contextmanager
def staged_export(destination: Path, overwrite: bool):
    """Commit a single-file export only after CorelDRAW has finished writing it."""
    temporary = destination.with_name(f".{destination.stem}.{uuid4().hex}{destination.suffix}")
    try:
        yield temporary
        if not temporary.is_file() or not temporary.stat().st_size:
            raise RuntimeError("CorelDRAW did not produce the requested file.")
        (os.replace if overwrite else os.rename)(temporary, destination)
    finally:
        temporary.unlink(missing_ok=True)


def export_file(app, sheet: Sheet, path: Path, scope: str, dpi: int, transparent: bool, overwrite: bool,
                color_mode: str = "rgb", pixel_size: tuple[int, int] | None = None) -> None:
    doc = sheet.doc
    ext = path.suffix.lower()
    if scope == "selection" and not app.ActiveSelectionRange.Count:
        raise ValueError("Select at least one object before exporting a selection.")
    if ext != ".pdf" and scope == "document":
        raise ValueError("Use PDF to export the entire document, or export individual pages in this format.")
    if transparent and ext not in {".png", ".tif", ".tiff"}:
        raise ValueError("Transparent raster export is supported for PNG and TIFF.")
    if color_mode == "cmyk" and ext not in {".pdf", ".jpg", ".jpeg", ".tif", ".tiff"}:
        raise ValueError("Explicit CMYK output is available for PDF, JPEG and TIFF.")
    if ext == ".pdf":
        settings = doc.PDFSettings
        previous = int(settings.PublishRange)
        previous_mode = int(settings.ColorMode)
        try:
            settings.PublishRange = RANGES[scope]
            if color_mode == "cmyk":
                settings.ColorMode = 1
            with staged_export(path, overwrite) as temporary:
                doc.PublishToPDF(str(temporary))
        finally:
            settings.PublishRange = previous
            if color_mode == "cmyk":
                settings.ColorMode = previous_mode
    elif ext in RASTER:
        page = sheet.page
        area = app.CreateRect(page.LeftX, page.BottomY, page.SizeWidth, page.SizeHeight) if scope == "page" else None
        width, height = pixel_size if pixel_size is not None else (0, 0)
        # Use a page crop: cdrCurrentPage alone includes art outside the page in raster output.
        with staged_export(path, overwrite) as temporary:
            filter_object = doc.ExportBitmap(str(temporary), FORMAT_CODES[ext], RANGES[scope], 5 if color_mode == "cmyk" else 4,
                                             width, height, dpi, dpi, 1, False, transparent, True, False, 0, None, area)
            filter_object.Finish()
    else:
        options = app.CreateStructExportOptions()
        options.Overwrite = overwrite
        # makepy represents an optional IDispatch as integer 0, but InvokeTypes needs None.
        filter_object = doc.ExportEx(str(path), FORMAT_CODES[ext], RANGES[scope], options, None)
        filter_object.Finish()
    if not path.is_file() or path.stat().st_size == 0:
        raise RuntimeError("CorelDRAW did not produce the requested file.")


def pretty_com_error(exc: pywintypes.com_error) -> str:
    info = exc.excepinfo
    if info and info[2]:
        return f"CorelDRAW returned {info[2]} (0x{exc.hresult & 0xffffffff:08X})."
    if exc.hresult in {-2147418111, -2147417846}:
        return "CorelDRAW is busy. Close any CorelDRAW dialog or finish the current action, then retry."
    return f"CorelDRAW COM failed (0x{exc.hresult & 0xffffffff:08X}): {exc.strerror}"


def initialize_sta() -> None:
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)


def release_sta(connection: Connection) -> None:
    connection.documents.clear()
    connection.application = None
    pythoncom.CoUninitialize()
