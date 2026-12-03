"""Local MCP server for the Windows desktop editions of CorelDRAW."""

from __future__ import annotations

import asyncio
from concurrent.futures import ThreadPoolExecutor
from functools import wraps
from itertools import islice
import math
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Annotated, Any, Literal

from mcp.server.fastmcp import FastMCP, Image
from mcp.server.fastmcp.exceptions import ToolError
from pydantic import BaseModel, Field, FiniteFloat
import pywintypes

from corel_bridge import (
    Connection, CorelUnavailable, FORMAT_CODES, MM, Sheet, absolute_file, command_group,
    color_info, create_color, export_file, gradient_colors, initialize_sta, installed_fonts, items, make_range, pretty_com_error, release_sta,
    shape_info, walk_shapes,
)


mcp = FastMCP(
    "CorelDRAW MCP",
    instructions=("Use list_documents or document_file to get a document_id in this server session. "
                  "Shapes use page-scoped CorelDRAW StaticID values. Coordinates are millimetres from the page's top-left, with Y downward. "
                  "Page and layer indices are 1-based. Editing tools do not save the document; save_document explicitly when appropriate. "
                  "For each new or existing design, use preview_page to see the actual CorelDRAW result."),
)
connection = Connection()
worker = ThreadPoolExecutor(max_workers=1, thread_name_prefix="CorelDRAW-STA", initializer=initialize_sta)

Number = Annotated[FiniteFloat, Field(ge=-100000, le=100000)]
Positive = Annotated[FiniteFloat, Field(gt=0, le=100000)]
Nonnegative = Annotated[FiniteFloat, Field(ge=0, le=100000)]
Percent = Annotated[int, Field(ge=0, le=100)]
Index = Annotated[int, Field(ge=1)]
Ids = Annotated[list[Index], Field(min_length=1, max_length=500)]
Point = tuple[Number, Number]
Scope = Literal["page", "document", "selection"]
Record = dict[str, Any]


def tool(fn):
    @wraps(fn)
    async def dispatch(*args, **kwargs):
        try:
            return await asyncio.get_running_loop().run_in_executor(worker, lambda: fn(*args, **kwargs))
        except pywintypes.com_error as exc:
            raise ToolError(pretty_com_error(exc)) from exc
        except (ValueError, OSError, RuntimeError) as exc:
            raise ToolError(str(exc)) from exc
    return mcp.tool()(dispatch)


def get_sheet(document_id: str, page: int | None = None, *, activate: bool = False) -> Sheet:
    return Sheet(connection.app(), connection.document(document_id), page, activate=activate)


def alignments(value: str) -> int:
    return {"left": 1, "right": 2, "center": 3, "justify": 4}[value]


class Style(BaseModel):
    fill: str | None = Field(None, description="A #RRGGBB color, cmyk:C,M,Y,K or 'none'.")
    outline: str | None = Field(None, description="A #RRGGBB color, cmyk:C,M,Y,K or 'none'.")
    outline_mm: Nonnegative | None = None
    transparency: Percent | None = Field(None, description="0 is opaque, 100 is invisible.")


def style_colors(style: Style | None):
    if style is None:
        return None, None
    if style.outline == "none" and style.outline_mm:
        raise ValueError("An outline width cannot be combined with outline='none'.")
    app = connection.app()
    fill = create_color(app, style.fill) if style.fill is not None and style.fill != "none" else None
    outline = create_color(app, style.outline) if style.outline is not None and style.outline != "none" else None
    return fill, outline


def apply_style(sheet: Sheet, shape, style: Style | None, colors) -> None:
    if style is None:
        return
    fill, outline = colors
    if style.fill == "none":
        shape.Fill.ApplyNoFill()
    elif fill is not None:
        shape.Fill.ApplyUniformFill(fill)
    if style.outline == "none":
        shape.Outline.Type = 0
    elif outline is not None or style.outline_mm is not None:
        current = shape.Outline
        if not current.Type:
            current.Type = 1
        if outline is not None:
            current.Color.CopyAssign(outline)
        if style.outline_mm is not None:
            current.Width = sheet.native(style.outline_mm)
    if style.transparency == 0:
        shape.Transparency.ApplyNoTransparency()
    elif style.transparency is not None:
        shape.Transparency.ApplyUniformTransparency(style.transparency)


@tool
def corel_status(launch: bool = False) -> Record:
    """Check CorelDRAW's local connection, version and document count. Set launch=true to start CorelDRAW if closed."""
    try:
        app = connection.app(launch=launch)
    except CorelUnavailable as exc:
        return {"connected": False, "prog_id": connection.prog_id, "message": str(exc)}
    return {"connected": True, "version": str(app.Version), "version_major": int(app.VersionMajor),
            "prog_id": connection.prog_id, "document_count": int(app.Documents.Count), "transport": "stdio",
            "units": "mm", "origin": "page top-left, y down"}


@tool
def list_documents() -> list[dict]:
    """List open CorelDRAW documents and their session IDs. Use the exact ID of the intended document for editing."""
    return connection.list_documents()


def foreground_document(app, doc) -> dict:
    doc.Activate()
    app.Visible = True
    window = app.AppWindow
    if int(window.WindowState) == 2:
        window.WindowState = 1
    window.Activate()
    return {**connection.describe_document(doc), "application_window_active": bool(window.Active)}


@tool
def document_file(
    action: Literal["new", "open", "open_copy", "activate", "close"], path: str | None = None,
    document_id: str | None = None, width_mm: Positive = 210, height_mm: Positive = 297,
    bring_forward: bool = False,
) -> dict:
    """Create a native document, open a CDR or template copy, activate a document, or close a clean document. Open actions take an absolute path. Use bring_forward to show it in the CorelDRAW window."""
    app = connection.app()
    if action == "new":
        opts = app.CreateStructCreateOptions()
        opts.Units = MM
        opts.PageWidth = width_mm
        opts.PageHeight = height_mm
        doc = app.CreateDocumentEx(opts)
    elif action in ("open", "open_copy"):
        if path is None:
            raise ValueError("Opening a document requires an absolute path.")
        source = absolute_file(path, {".cdr", ".cdt"})
        if action == "open_copy" or source.suffix.lower() == ".cdt":
            doc = app.OpenDocumentAsCopy(str(source), None)
        else:
            for existing in connection.list_documents():
                if existing["path"] and Path(existing["path"]) == source:
                    doc = connection.document(existing["document_id"])
                    if bring_forward:
                        return foreground_document(app, doc)
                    doc.Activate()
                    return connection.describe_document(doc)
            doc = app.OpenDocument(str(source))
    else:
        if document_id is None:
            raise ValueError("This action requires a document_id from list_documents.")
        doc = connection.document(document_id)
        if action == "close":
            if doc.Dirty:
                raise ValueError("The document has unsaved changes. Save it before closing.")
            doc.Close()
            connection.documents.pop(document_id, None)
            return {"closed": document_id}
        doc.Activate()
    if doc is None:
        raise RuntimeError("CorelDRAW did not return a document.")
    if bring_forward:
        return foreground_document(app, doc)
    return connection.describe_document(doc)


@tool
def save_document(document_id: str, path: str | None = None, copy: bool = False, overwrite: bool = False,
                  version: Annotated[int, Field(ge=11, le=100)] | None = None) -> dict:
    """Save a native CDR. Save As defaults to the connected application's current format; set version for an older format. copy=true preserves the open document's path. An existing Save As target requires overwrite=true."""
    app = connection.app()
    doc = connection.document(document_id)
    if path is None:
        if copy or version is not None or not connection.describe_document(doc)["path"]:
            raise ValueError("An absolute output .cdr path is required for new documents and copies.")
        doc.Save()
        return connection.describe_document(doc)
    target = absolute_file(path, {".cdr"}, output=True, overwrite=overwrite)
    options = app.CreateStructSaveAsOptions()
    options.Filter = FORMAT_CODES[".cdr"]
    if version is not None:
        max_version = int(app.VersionMajor)
        if version > max_version:
            raise ValueError(f"CorelDRAW {max_version} cannot save to the newer format version {version}.")
        options.Version = version
    options.Overwrite = overwrite
    options.EmbedICCProfile = True
    if copy:
        previous_path = str(doc.FullFileName or "")
        if previous_path and Path(previous_path) == target:
            raise ValueError("Choose a different destination when saving a copy.")
        was_dirty = bool(doc.Dirty)
        try:
            doc.SaveAsCopy(str(target), options)
        finally:
            # CorelDRAW 2020 can adopt the destination even through SaveAsCopy.
            if str(doc.FullFileName or "") != previous_path:
                doc.FullFileName = previous_path
            if bool(doc.Dirty) != was_dirty:
                doc.Dirty = was_dirty
    else:
        doc.SaveAs(str(target), options)
    if not target.is_file() or target.stat().st_size == 0:
        raise RuntimeError("CorelDRAW did not write the CDR file.")
    return {**connection.describe_document(doc), "saved_file": str(target), "bytes": target.stat().st_size}


@tool
def list_pages(document_id: str) -> list[dict]:
    """Get page indices, names, sizes and shape counts at page level."""
    app = connection.app()
    doc = connection.document(document_id)
    scale = app.ConvertUnits(1, MM, doc.Unit)
    return [{"page": int(page.Index), "name": str(page.Name), "width_mm": round(page.SizeWidth / scale, 5),
             "height_mm": round(page.SizeHeight / scale, 5), "active": page.Index == doc.ActivePage.Index,
             "shapes": int(page.Shapes.Count)} for page in items(doc.Pages)]


@tool
def edit_page(document_id: str, action: Literal["add", "activate", "rename", "resize", "delete"], page: Index | None = None,
              name: str | None = None, width_mm: Positive | None = None, height_mm: Positive | None = None) -> dict:
    """Add, activate, rename, resize or delete a page. Delete removes the page and its content as one undo group."""
    sheet = get_sheet(document_id, page, activate=True)
    if action == "activate":
        return {"page": int(sheet.page.Index)}
    if action == "resize" and (width_mm is None or height_mm is None):
        raise ValueError("Width and height are required for resize.")
    if action == "rename" and not name:
        raise ValueError("A non-empty page name is required.")
    if action == "delete" and sheet.doc.Pages.Count <= 1:
        raise ValueError("A document must have at least one page.")
    with command_group(sheet.doc, f"MCP: {action} page"):
        target = sheet.page
        if action == "add":
            sheet.doc.AddPagesEx(1, sheet.native(width_mm) if width_mm is not None else target.SizeWidth,
                                 sheet.native(height_mm) if height_mm is not None else target.SizeHeight)
            target = sheet.doc.Pages.Item(sheet.doc.Pages.Count)
            target.Activate()
            if name:
                target.Name = name
        elif action == "rename":
            target.Name = name
        elif action == "resize":
            target.SetSize(sheet.native(width_mm), sheet.native(height_mm))
        else:
            index = int(target.Index)
            target.Delete()
            return {"deleted_page": index}
    return {"page": int(target.Index), "name": str(target.Name), "width_mm": sheet.millimetres(target.SizeWidth),
            "height_mm": sheet.millimetres(target.SizeHeight)}


def layer_info(index: int, layer) -> dict:
    return {"layer": index, "name": str(layer.Name), "visible": bool(layer.Visible), "editable": bool(layer.Editable),
            "printable": bool(layer.Printable), "master": bool(layer.Master), "shape_count": int(layer.Shapes.Count)}


@tool
def list_layers(document_id: str, page: Index | None = None) -> list[dict]:
    """List local layers on a page, including their visibility, editability, printability and shape counts."""
    sheet = get_sheet(document_id, page)
    return [layer_info(index, layer) for index, layer in enumerate(items(sheet.page.Layers), 1)]


@tool
def edit_layer(document_id: str, action: Literal["add", "update", "activate", "delete_empty"], page: Index | None = None,
               layer: Index | None = None, name: str | None = None, visible: bool | None = None,
               editable: bool | None = None, printable: bool | None = None) -> dict:
    """Create, rename, activate, hide, lock, change printability or delete an empty local layer."""
    sheet = get_sheet(document_id, page, activate=True)
    if action == "add" and not name:
        raise ValueError("A non-empty name is required for a new layer.")
    if action != "add" and layer is None:
        raise ValueError("Pass an explicit layer index from list_layers.")
    target = sheet.layer(layer) if action != "add" else None
    if target is not None and target.Master:
        raise ValueError("Choose a local page layer.")
    if action == "activate":
        target.Activate()
        return layer_info(layer, target)
    if action == "delete_empty" and target.Shapes.Count:
        raise ValueError("This layer contains objects. Move or delete them first.")
    with command_group(sheet.doc, f"MCP: {action} layer"):
        if action == "delete_empty":
            target.Delete()
            return {"deleted_layer": layer}
        if action == "add":
            target = sheet.page.CreateLayer(name)
            layer = next(i for i, other in enumerate(items(sheet.page.Layers), 1) if other._oleobj_ == target._oleobj_)
        for prop, value in (("Name", name), ("Visible", visible), ("Editable", editable), ("Printable", printable)):
            if value is not None:
                setattr(target, prop, value)
    return layer_info(layer, target)


@tool
def list_shapes(document_id: str, page: Index | None = None, layer: Index | None = None, recursive: bool = False,
                offset: Annotated[int, Field(ge=0)] = 0, limit: Annotated[int, Field(ge=1, le=300)] = 80,
                query: str | None = None) -> dict:
    """List/search shapes by name or text, with stable shape IDs and millimetre bounds. recursive includes groups' children."""
    sheet = get_sheet(document_id, page)
    source = sheet.layer(layer).Shapes if layer is not None else sheet.page.Shapes
    shapes = walk_shapes(source, recursive)
    if query:
        key = query.casefold()
        shapes = (s for s in shapes if key in str(s.Name).casefold() or (s.Type == 6 and key in str(s.Text.Story.Text).casefold()))
    window = list(islice(shapes, offset, offset + limit + 1))
    return {"page": int(sheet.page.Index), "objects": [shape_info(sheet, s) for s in window[:limit]],
            "next_offset": offset + limit if len(window) > limit else None}


@tool
def inspect_shapes(document_id: str, shape_ids: Ids, page: Index | None = None) -> list[dict]:
    """Read chosen objects, including full editable text, bounds, solid fill, outline and rotation when applicable."""
    sheet = get_sheet(document_id, page)
    return [shape_info(sheet, s, details=True) for s in sheet.shapes(shape_ids)]


@tool
def select_shapes(document_id: str, action: Literal["get", "set", "clear", "all"] = "get", shape_ids: Ids | None = None,
                  page: Index | None = None) -> dict:
    """Inspect, set, clear or select all editable shapes in the CorelDRAW UI."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    if action == "set":
        if shape_ids is None:
            raise ValueError("Set requires shape_ids.")
        make_range(app, sheet.shapes(shape_ids, writable=True)).CreateSelection()
    elif action == "all":
        shapes = [s for s in items(sheet.page.Shapes) if not s.Locked and s.Layer.Editable and s.Layer.Visible]
        if shapes:
            make_range(app, shapes).CreateSelection()
        else:
            sheet.doc.ClearSelection()
    elif action == "clear":
        sheet.doc.ClearSelection()
    selection = app.ActiveSelectionRange
    return {"count": int(selection.Count), "shape_ids": [int(s.StaticID) for s in items(selection)]}


class Rectangle(BaseModel):
    kind: Literal["rectangle"]
    x: Number
    y: Number
    width: Positive
    height: Positive
    radius: Nonnegative = 0


class Ellipse(BaseModel):
    kind: Literal["ellipse"]
    x: Number
    y: Number
    width: Positive
    height: Positive


class Line(BaseModel):
    kind: Literal["line"]
    start: Point
    end: Point


class Polygon(BaseModel):
    kind: Literal["polygon", "star"]
    center: Point
    radius: Positive
    sides: Annotated[int, Field(ge=3, le=200)] = 5
    rotation_deg: Number = 0
    inner_radius: Positive | None = None


class LineTo(BaseModel):
    kind: Literal["line"]
    end: Point


class CubicTo(BaseModel):
    kind: Literal["cubic"]
    end: Point
    control1: Point
    control2: Point


Segment = Annotated[LineTo | CubicTo, Field(discriminator="kind")]


class Subpath(BaseModel):
    start: Point
    segments: Annotated[list[Segment], Field(min_length=1, max_length=2000)]
    closed: bool = False


class PathShape(BaseModel):
    kind: Literal["curve"]
    paths: Annotated[list[Subpath], Field(min_length=1, max_length=100)]


Geometry = Annotated[Rectangle | Ellipse | Line | Polygon | PathShape, Field(discriminator="kind")]


class DrawingObject(BaseModel):
    geometry: Geometry
    name: str | None = None
    style: Style | None = None


def draw_geometry(sheet: Sheet, target, geometry: Geometry):
    if isinstance(geometry, (Rectangle, Ellipse)):
        x, y = sheet.xy(geometry.x, geometry.y)
        width, height = sheet.native(geometry.width), sheet.native(geometry.height)
        if isinstance(geometry, Rectangle):
            if geometry.radius > min(geometry.width, geometry.height) / 2:
                raise ValueError("A rectangle radius cannot exceed half its shorter side.")
            radius = sheet.native(geometry.radius)
            shape = target.CreateRectangle2(x, y - height, width, height, radius, radius, radius, radius)
            shape.Move(x - shape.LeftX, y - shape.TopY)
            return shape
        return target.CreateEllipse(x, y, x + width, y - height)
    if isinstance(geometry, Line):
        if geometry.start == geometry.end:
            raise ValueError("A line needs two distinct endpoints.")
        return target.CreateLineSegment(*sheet.xy(*geometry.start), *sheet.xy(*geometry.end))
    if isinstance(geometry, Polygon):
        inner = geometry.inner_radius or geometry.radius * 0.45
        if geometry.kind == "star" and inner >= geometry.radius:
            raise ValueError("A star's inner radius must be smaller than its outer radius.")
        return target.CreatePolygon2(*sheet.xy(*geometry.center), sheet.native(geometry.radius), geometry.sides,
                                    geometry.rotation_deg, sheet.native(inner) if geometry.kind == "star" else 0, geometry.kind == "star")
    curve = sheet.doc.CreateCurve()
    for subpath in geometry.paths:
        path = curve.CreateSubPath(*sheet.xy(*subpath.start))
        for segment in subpath.segments:
            end = sheet.xy(*segment.end)
            if isinstance(segment, LineTo):
                path.AppendLineSegment(*end)
            else:
                path.AppendCurveSegment2(*end, *sheet.xy(*segment.control1), *sheet.xy(*segment.control2))
        path.Closed = subpath.closed
    return target.CreateCurve(curve)


@tool
def draw_shapes(document_id: str, objects: Annotated[list[DrawingObject], Field(min_length=1, max_length=150)],
                page: Index | None = None, layer: Index | None = None) -> list[dict]:
    """Draw native rectangles, rounded rectangles, ellipses, lines, polygons, stars and cubic Bézier paths in one undo group."""
    sheet = get_sheet(document_id, page, activate=True)
    target = sheet.layer(layer, writable=True)
    styles = [style_colors(obj.style) for obj in objects]
    created = []
    with command_group(sheet.doc, "MCP: draw objects"):
        try:
            for obj, colors in zip(objects, styles, strict=True):
                shape = draw_geometry(sheet, target, obj.geometry)
                created.append(shape)
                if obj.name is not None:
                    shape.Name = obj.name
                apply_style(sheet, shape, obj.style, colors)
        except Exception:
            for shape in reversed(created):
                shape.Delete()
            raise
    return [shape_info(sheet, s) for s in created]


@tool
def inspect_curve(document_id: str, shape_id: Index, page: Index | None = None,
                  max_segments: Annotated[int, Field(ge=1, le=2000)] = 300) -> dict:
    """Read editable or display curve geometry, including subpaths, cubic control points and path length in millimetres."""
    sheet = get_sheet(document_id, page)
    shape = sheet.shape(shape_id)
    curve = shape.Curve if shape.Type == 3 else shape.DisplayCurve
    if curve is None:
        raise ValueError("The object does not have a single display curve.")
    paths = []
    left = max_segments
    for path in items(curve.SubPaths):
        if not left:
            break
        first = path.Nodes.Item(1)
        segments = []
        for segment in items(path.Segments, stop=left):
            end = segment.EndNode
            entry = {"kind": "line" if segment.Type == 0 else "cubic", "end": sheet.local(end.PositionX, end.PositionY)}
            if segment.Type != 0:
                entry["control1"] = sheet.local(segment.StartingControlPointX, segment.StartingControlPointY)
                entry["control2"] = sheet.local(segment.EndingControlPointX, segment.EndingControlPointY)
            segments.append(entry)
        left -= len(segments)
        paths.append({"closed": bool(path.Closed), "start": sheet.local(first.PositionX, first.PositionY), "segments": segments})
    return {"shape_id": shape_id, "length_mm": sheet.millimetres(curve.Length), "paths": paths,
            "truncated": int(curve.Segments.Count) > max_segments}


@tool
def move_curve_node(document_id: str, shape_id: Index, subpath: Index, node: Index, x_mm: Number, y_mm: Number,
                    page: Index | None = None) -> dict:
    """Move an existing node in an editable curve. Subpath and node indices start at 1."""
    sheet = get_sheet(document_id, page, activate=True)
    shape = sheet.shapes([shape_id], writable=True)[0]
    if shape.Type != 3:
        raise ValueError("Convert this object to curves before editing its nodes.")
    paths = shape.Curve.SubPaths
    if subpath > paths.Count or node > paths.Item(subpath).Nodes.Count:
        raise ValueError("The requested subpath or node is out of range.")
    target = paths.Item(subpath).Nodes.Item(node)
    with command_group(sheet.doc, "MCP: move curve node"):
        target.SetPosition(*sheet.xy(x_mm, y_mm))
    return shape_info(sheet, shape)


@tool
def transform_shapes(document_id: str, shape_ids: Ids, page: Index | None = None, dx_mm: Number = 0,
                     dy_mm: Number = 0, x_mm: Number | None = None, y_mm: Number | None = None,
                     width_mm: Positive | None = None, height_mm: Positive | None = None,
                     preserve_aspect: bool = True, rotate_deg: Number = 0,
                     flip: Literal["horizontal", "vertical", "both"] | None = None,
                     duplicate: bool = False, name: str | None = None, target_layer: Index | None = None,
                     order: Literal["front", "back"] | None = None, locked: bool | None = None) -> list[dict]:
    """Move, size, rotate, mirror, duplicate, rename, lock, reorder or move objects to another local layer. Transforms apply per object."""
    sheet = get_sheet(document_id, page, activate=True)
    only_unlock = locked is False and not any((dx_mm, dy_mm, rotate_deg, flip, duplicate, target_layer, order)) and all(
        value is None for value in (x_mm, y_mm, width_mm, height_mm, name))
    shapes = sheet.shapes(shape_ids, writable=not only_unlock)
    layer = sheet.layer(target_layer, writable=True) if target_layer is not None else None
    if only_unlock and any(not s.Layer.Editable for s in shapes):
        raise ValueError("Unlock the object's layer first.")
    if width_mm is not None or height_mm is not None:
        if any(float(s.SizeWidth) <= 0 or float(s.SizeHeight) <= 0 for s in shapes):
            raise ValueError("Use node editing to change the length of an axis-aligned line.")
    results = []
    with command_group(sheet.doc, "MCP: transform objects"):
        if order == "back":
            shapes.reverse()
        for source in shapes:
            shape = source.Duplicate() if duplicate else source
            if layer is not None:
                shape.MoveToLayer(layer)
            if width_mm is not None or height_mm is not None:
                w, h = float(shape.SizeWidth), float(shape.SizeHeight)
                new_w = sheet.native(width_mm) if width_mm is not None else (w * sheet.native(height_mm) / h if preserve_aspect else w)
                new_h = sheet.native(height_mm) if height_mm is not None else (h * sheet.native(width_mm) / w if preserve_aspect else h)
                old_x, old_y = float(shape.LeftX), float(shape.TopY)
                shape.SetSize(new_w, new_h)
                shape.Move(old_x - shape.LeftX, old_y - shape.TopY)
            if flip is not None:
                shape.Flip({"horizontal": 1, "vertical": 2, "both": 3}[flip])
            if rotate_deg:
                shape.Rotate(rotate_deg)
            x = sheet.xy(x_mm, 0)[0] - shape.LeftX if x_mm is not None else 0
            y = sheet.xy(0, y_mm)[1] - shape.TopY if y_mm is not None else 0
            if x or y or dx_mm or dy_mm:
                shape.Move(x + sheet.native(dx_mm), y - sheet.native(dy_mm))
            if order == "front":
                shape.OrderToFront()
            elif order == "back":
                shape.OrderToBack()
            if name is not None:
                shape.Name = name
            if locked is not None:
                shape.Locked = locked
            results.append(shape)
    if order == "back":
        results.reverse()
    return [shape_info(sheet, s) for s in results]


@tool
def arrange_shapes(document_id: str, shape_ids: Ids,
                   action: Literal["left", "hcenter", "right", "top", "vcenter", "bottom", "distribute_x", "distribute_y"],
                   relative_to: Literal["objects", "page", "first"] = "objects", page: Index | None = None) -> list[dict]:
    """Align objects to their combined bounds, the page or the first object, or distribute centres evenly."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    shapes = sheet.shapes(shape_ids, writable=True)
    if action.startswith("distribute"):
        if relative_to != "objects" or len(shapes) < 3:
            raise ValueError("Distribution needs at least three objects and relative_to='objects'.")
        horizontal = action == "distribute_x"
        def center(shape):
            return shape.LeftX + shape.SizeWidth / 2 if horizontal else shape.TopY - shape.SizeHeight / 2
        ordered = sorted(shapes, key=center)
        start, end = center(ordered[0]), center(ordered[-1])
        with command_group(sheet.doc, "MCP: distribute objects"):
            for index, shape in enumerate(ordered[1:-1], 1):
                delta = start + (end - start) * index / (len(ordered) - 1) - center(shape)
                shape.Move(delta if horizontal else 0, 0 if horizontal else delta)
    else:
        mode = {"left": 1, "hcenter": 3, "right": 2, "top": 4, "vcenter": 12, "bottom": 8}[action]
        with command_group(sheet.doc, "MCP: align objects"):
            if relative_to == "page":
                make_range(app, shapes).AlignRangeToPage(mode)
            elif relative_to == "first":
                for shape in shapes[1:]:
                    shape.AlignToShape(mode, shapes[0])
            else:
                left = min(s.LeftX for s in shapes)
                right = max(s.LeftX + s.SizeWidth for s in shapes)
                top = max(s.TopY for s in shapes)
                bottom = min(s.TopY - s.SizeHeight for s in shapes)
                x = {"left": left, "hcenter": (left + right) / 2, "right": right}.get(action, left)
                y = {"top": top, "vcenter": (top + bottom) / 2, "bottom": bottom}.get(action, top)
                make_range(app, shapes).AlignRangeToPoint(mode, x, y)
    return [shape_info(sheet, s) for s in shapes]


@tool
def style_shapes(document_id: str, shape_ids: Ids, style: Style, page: Index | None = None) -> list[dict]:
    """Set RGB or CMYK fill and outline, outline thickness, no fill/outline, or uniform transparency."""
    sheet = get_sheet(document_id, page, activate=True)
    shapes = sheet.shapes(shape_ids, writable=True)
    colors = style_colors(style)
    with command_group(sheet.doc, "MCP: style objects"):
        for shape in shapes:
            apply_style(sheet, shape, style, colors)
    return [shape_info(sheet, s, details=True) for s in shapes]


@tool
def gradient_fill(document_id: str, shape_ids: Ids, start: str, end: str,
                  kind: Literal["linear", "radial", "conical", "square"] = "linear",
                  angle_deg: Number = 0, page: Index | None = None,
                  stops: Annotated[list[tuple[Annotated[int, Field(ge=1, le=99)], str]], Field(max_length=30)] | None = None) -> list[dict]:
    """Set a native fountain fill. Colors accept #RRGGBB and cmyk:C,M,Y,K. Optional intermediate stops are [position, color]."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    shapes = sheet.shapes(shape_ids, writable=True)
    colors = create_color(app, start), create_color(app, end)
    extra = {position: create_color(app, color) for position, color in stops or []}
    if stops and len(extra) != len(stops):
        raise ValueError("Use unique intermediate gradient positions.")
    with command_group(sheet.doc, "MCP: gradient fill"):
        for shape in shapes:
            shape.Fill.ApplyFountainFill(*colors, {"linear": 1, "radial": 2, "conical": 3, "square": 4}[kind], angle_deg)
            for position, color in sorted(extra.items()):
                shape.Fill.Fountain.Colors.Add(color, position)
    return [shape_info(sheet, s, details=True) for s in shapes]


@tool
def convert_colors(values: Annotated[list[str], Field(min_length=1, max_length=300)],
                   target: Literal["cmyk", "rgb"] = "cmyk") -> list[dict]:
    """Convert color swatches with CorelDRAW's color management. Accepts #RRGGBB and cmyk:C,M,Y,K. No document objects are created."""
    app = connection.app()
    results = []
    for value in values:
        color = create_color(app, value)
        if target == "cmyk" and color.Type != 2:
            color.ConvertToCMYK()
        elif target == "rgb" and color.Type != 5:
            color.ConvertToRGB()
        data = color_info(color)
        spec = "cmyk:" + ",".join(map(str, data["components"])) if target == "cmyk" else data["hex"]
        results.append({"source": value, "value": spec, **data})
    return results


@tool
def shape_operation(document_id: str, shape_ids: Ids,
                    action: Literal["group", "ungroup", "combine", "break_apart", "convert_to_curves", "delete",
                                    "weld", "trim", "intersect", "powerclip", "extract_powerclip"],
                    page: Index | None = None, keep_originals: bool = True, center_in_clip: bool = False) -> dict:
    """Group, ungroup, combine, break apart, convert, delete, do booleans or edit PowerClip. For booleans pass [source, target]; for PowerClip the last ID is the container."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    shapes = sheet.shapes(shape_ids, writable=True)
    if action in {"group", "combine", "powerclip"} and len(shapes) < 2:
        raise ValueError(f"{action} needs at least two objects.")
    if action in {"weld", "trim", "intersect"} and len(shapes) != 2:
        raise ValueError("Pass exactly two objects, source first and target second.")
    if action == "ungroup" and any(s.Type != 7 for s in shapes):
        raise ValueError("Ungroup accepts only groups.")
    clips = [s.PowerClip for s in shapes] if action == "extract_powerclip" else []
    if any(clip is None for clip in clips):
        raise ValueError("Every selected object must be a PowerClip container.")
    result = []
    with command_group(sheet.doc, f"MCP: {action}"):
        if action == "delete":
            make_range(app, shapes).Delete()
            return {"deleted": shape_ids}
        if action in {"weld", "trim", "intersect"}:
            source, target = shapes
            result.append(getattr(source, action.capitalize())(target, keep_originals, keep_originals))
        elif action == "group":
            result.append(make_range(app, shapes).Group())
        elif action == "combine":
            result.append(make_range(app, shapes).Combine())
        elif action == "ungroup":
            for shape in shapes:
                result.extend(items(shape.UngroupEx()))
        elif action == "break_apart":
            for shape in shapes:
                result.extend(items(shape.BreakApartEx()))
        elif action == "convert_to_curves":
            make_range(app, shapes).ConvertToCurves()
            by_id = sheet.resolve_shapes(shape_ids)
            result = [by_id[shape_id] for shape_id in shape_ids if shape_id in by_id]
        elif action == "powerclip":
            make_range(app, shapes[:-1]).AddToPowerClip(shapes[-1], -1 if center_in_clip else 0)
            result.append(shapes[-1])
        else:
            for clip in clips:
                result.extend(items(clip.ExtractShapes()))
    return {"action": action, "objects": [shape_info(sheet, shape) for shape in result if shape is not None]}


@tool
def history(document_id: str, action: Literal["undo", "redo"]) -> dict:
    """Undo or redo one CorelDRAW history step in the specified document."""
    doc = connection.document(document_id)
    doc.Activate()
    if action == "undo":
        doc.Undo(1)
    else:
        doc.Redo(1)
    return {"action": action, "dirty": bool(doc.Dirty)}


class TypeStyle(BaseModel):
    font: str | None = None
    size_pt: Annotated[FiniteFloat, Field(gt=0, le=3000)] | None = None
    bold: bool | None = None
    italic: bool | None = None
    align: Literal["left", "center", "right", "justify"] | None = None
    char_spacing: Number | None = None
    color: str | None = None


def horizontal_text(shape, contents: str, has_vertical_font: bool) -> None:
    """Counter CorelDRAW 2020's vertical East Asian defaults on a new horizontal object."""
    shape.RotationAngle = 0
    if not has_vertical_font:
        return
    story = shape.Text.Story
    start = None
    # Corel reports an @ family for vertical East Asian glyphs. Latin glyphs on
    # that same story do not have the extra rotation and keep their angle.
    for index, character in enumerate(contents + "\0", 1):
        cjk = 0x2E80 <= ord(character) <= 0xD7AF or 0xF900 <= ord(character) <= 0xFAFF or 0xFF01 <= ord(character) <= 0xFF60
        if cjk and start is None:
            start = index
        elif not cjk and start is not None:
            run = story.Characters.Item(start, index - start)
            run.CharAngle = -90
            if any(c.isascii() and c.isalnum() for c in contents):
                run.VertShift = 65
            start = None


def apply_type(story, style: TypeStyle, color) -> None:
    for prop, value in (("Font", style.font), ("Size", style.size_pt), ("Bold", style.bold),
                        ("Italic", style.italic), ("CharSpacing", style.char_spacing)):
        if value is not None:
            setattr(story, prop, value)
    if style.align is not None:
        story.Alignment = alignments(style.align)
    if color is not None:
        story.Fill.ApplyUniformFill(color)


@tool
def draw_text(document_id: str, text: Annotated[str, Field(min_length=1, max_length=50000)], x_mm: Number, y_mm: Number,
              kind: Literal["artistic", "paragraph"] = "artistic", width_mm: Positive | None = None,
              height_mm: Positive | None = None, style: TypeStyle | None = None, name: str | None = None,
              page: Index | None = None, layer: Index | None = None,
              direction: Literal["horizontal", "document"] = "horizontal") -> dict:
    """Create editable artistic or paragraph text, including Chinese Unicode. Horizontal is the default. Paragraph text requires a width and height."""
    sheet = get_sheet(document_id, page, activate=True)
    target = sheet.layer(layer, writable=True)
    if kind == "paragraph" and (width_mm is None or height_mm is None):
        raise ValueError("Paragraph text requires width_mm and height_mm.")
    color = create_color(connection.app(), style.color) if style is not None and style.color is not None else None
    x, y = sheet.xy(x_mm, y_mm)
    contents = text.replace("\r\n", "\n").replace("\n", "\r")
    with command_group(sheet.doc, "MCP: create text"):
        if kind == "paragraph":
            shape = target.CreateParagraphText(x, y, x + sheet.native(width_mm), y - sheet.native(height_mm), contents)
        else:
            shape = target.CreateArtisticText(x, y, contents)
        try:
            if style is not None:
                apply_type(shape.Text.Story, style, color)
            if direction == "horizontal" and abs(float(shape.RotationAngle)) > .01:
                horizontal_text(shape, contents, str(shape.Text.Story.Font or "").startswith("@"))
                if kind == "paragraph":
                    shape.SetSize(sheet.native(width_mm), sheet.native(height_mm))
            shape.Move(x - shape.LeftX, y - shape.TopY)
            if name is not None:
                shape.Name = name
        except Exception:
            shape.Delete()
            raise
    return shape_info(sheet, shape, details=True)


@tool
def edit_text(document_id: str, shape_ids: Ids, text: Annotated[str, Field(max_length=50000)] | None = None,
              style: TypeStyle | None = None, page: Index | None = None) -> list[dict]:
    """Replace the content of specific native text objects or update their font, size, weight, spacing, alignment and color."""
    sheet = get_sheet(document_id, page, activate=True)
    shapes = sheet.shapes(shape_ids, writable=True)
    if any(s.Type != 6 for s in shapes):
        raise ValueError("All selected objects must be editable text.")
    color = create_color(connection.app(), style.color) if style and style.color is not None else None
    with command_group(sheet.doc, "MCP: edit text"):
        for shape in shapes:
            story = shape.Text.Story
            if text is not None:
                story.Text = text.replace("\r\n", "\n").replace("\n", "\r")
            if style is not None:
                apply_type(story, style, color)
    return [shape_info(sheet, shape, details=True) for shape in shapes]


@tool
def replace_text(document_id: str, find: Annotated[str, Field(min_length=1, max_length=500)],
                 replacement: Annotated[str, Field(max_length=50000)], page: Index | None = None,
                 all_pages: bool = False, case_sensitive: bool = True) -> dict:
    """Find and replace text in editable objects, including groups. Uses CorelDRAW's native replace to preserve surrounding formatting."""
    doc = connection.document(document_id)
    app = connection.app()
    first = Sheet(app, doc, page, activate=True)
    candidates = []
    needle = find if case_sensitive else find.casefold()
    pages = items(doc.Pages) if all_pages else (first.page,)
    for candidate_page in pages:
        for shape in walk_shapes(candidate_page.Shapes, True):
            if shape.Type != 6 or shape.Locked or not shape.Layer.Editable or not shape.Layer.Visible:
                continue
            text = shape.Text
            contents = str(text.Story.Text)
            if needle in (contents if case_sensitive else contents.casefold()):
                candidates.append((int(candidate_page.Index), int(shape.StaticID), text))
    with command_group(doc, "MCP: replace text"):
        for _, _, text in candidates:
            text.Replace(find, replacement.replace("\r\n", "\n").replace("\n", "\r"), case_sensitive, 1, True)
    return {"objects": [{"page": index, "shape_id": shape_id} for index, shape_id, _ in candidates]}


@tool
def list_fonts(query: str = "", offset: Annotated[int, Field(ge=0)] = 0,
               limit: Annotated[int, Field(ge=1, le=300)] = 80) -> dict:
    """Find fonts installed in Windows, including their Chinese or English family aliases for CorelDRAW."""
    needle = query.casefold()
    matches = [name for name in installed_fonts() if needle in name.casefold()]
    if needle:
        matches.sort(key=lambda name: (name.casefold() != needle, not name.casefold().startswith(needle), name.casefold()))
    values = matches[offset:offset + limit + 1]
    return {"fonts": values[:limit], "next_offset": offset + limit if len(values) > limit else None}


@tool
def import_file(document_id: str, path: str, x_mm: Number | None = None, y_mm: Number | None = None,
                page: Index | None = None, layer: Index | None = None) -> dict:
    """Import SVG, AI, PDF, CDR, DXF/DWG, EPS or an image into the chosen CorelDRAW layer. Optional X/Y positions the imported set by its top-left bounds."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    source = absolute_file(path, FORMAT_CODES)
    target = sheet.layer(layer, writable=True)
    target.Activate()
    sheet.doc.ClearSelection()
    with command_group(sheet.doc, "MCP: import file"):
        filter_object = target.ImportEx(str(source), FORMAT_CODES[source.suffix.lower()], app.CreateStructImportOptions())
        filter_object.Finish()
        selection = app.ActiveSelectionRange
        shapes = list(items(selection))
        if shapes:
            x = sheet.xy(x_mm, 0)[0] - min(s.LeftX for s in shapes) if x_mm is not None else 0
            y = sheet.xy(0, y_mm)[1] - max(s.TopY for s in shapes) if y_mm is not None else 0
            if x or y:
                selection.Move(x, y)
        elif x_mm is not None or y_mm is not None:
            raise RuntimeError("Import finished without a selected object. Inspect the target layer; the format filter may have created pages or deselected the imported objects.")
    return {"source": str(source), "objects": [shape_info(sheet, s) for s in shapes]}


@tool
def copy_to_page(document_id: str, shape_ids: Ids, from_page: Index, to_page: Index, to_layer: Index | None = None) -> list[dict]:
    """Copy native objects to another page/layer in the same document while preserving their page-relative positions."""
    source = get_sheet(document_id, from_page, activate=True)
    target = get_sheet(document_id, to_page)
    layer = target.layer(to_layer, writable=True)
    originals = source.shapes(shape_ids)
    copies = []
    with command_group(source.doc, "MCP: copy objects to page"):
        for shape in originals:
            copy = shape.CopyToLayer(layer)
            x, y = target.xy(*source.local(shape.LeftX, shape.TopY))
            copy.Move(x - copy.LeftX, y - copy.TopY)
            copies.append(copy)
    return [shape_info(target, s) for s in copies]


@tool
def draw_dimension(document_id: str, start: Point, end: Point, label_at: Point,
                   direction: Literal["horizontal", "vertical", "slanted"] = "slanted",
                   precision: Annotated[int, Field(ge=0, le=6)] = 1, show_units: bool = True,
                   page: Index | None = None, layer: Index | None = None) -> dict:
    """Create a native linear dimension with a millimetre label, using two page points and a label position."""
    sheet = get_sheet(document_id, page, activate=True)
    target = sheet.layer(layer, writable=True)
    app = connection.app()
    if start == end:
        raise ValueError("A dimension needs distinct endpoints.")
    a = app.CreateSnapPoint(*sheet.xy(*start))
    b = app.CreateSnapPoint(*sheet.xy(*end))
    with command_group(sheet.doc, "MCP: draw dimension"):
        shape = target.CreateLinearDimension({"horizontal": 0, "vertical": 1, "slanted": 2}[direction], a, b,
                                             False, *sheet.xy(*label_at), Precision=precision, ShowUnits=show_units, Units=16,
                                             Arrows=None, OutlineColor=None, TextColor=None)
    return shape_info(sheet, shape)


@tool
def trace_bitmap(document_id: str, shape_id: Index, preset: Literal["line_art", "logo", "detailed_logo", "clipart", "photo"] = "logo",
                 remove_background: bool = True, keep_original: bool = True, page: Index | None = None) -> dict:
    """Run native PowerTRACE on a bitmap. Returns the vector result and keeps the original by default."""
    sheet = get_sheet(document_id, page, activate=True)
    shape = sheet.shapes([shape_id], writable=True)[0]
    if shape.Type != 5:
        raise ValueError("The object must be a bitmap.")
    code = {"line_art": 1, "logo": 2, "detailed_logo": 3, "clipart": 4, "photo": 6}[preset]
    with command_group(sheet.doc, "MCP: trace bitmap"):
        settings = shape.Bitmap.Trace(code, DeleteOriginalObject=not keep_original, RemoveBackground=remove_background)
        result = settings.Finish()
    return {"objects": [shape_info(sheet, shape) for shape in items(result)], "kept_original": keep_original}


@tool
def rasterize_shapes(document_id: str, shape_ids: Ids, dpi: Annotated[int, Field(ge=36, le=1200)] = 300,
                     transparent: bool = True, keep_originals: bool = True, page: Index | None = None) -> Record:
    """Rasterize selected objects together into a native RGB bitmap, retaining editable originals by default."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    shapes = sheet.shapes(shape_ids, writable=True)
    with command_group(sheet.doc, "MCP: rasterize objects"):
        source = make_range(app, [s.Duplicate() for s in shapes] if keep_originals else shapes)
        result = source.ConvertToBitmapEx(4, False, transparent, dpi)
    return shape_info(sheet, result)


@tool
def contour_shapes(document_id: str, shape_ids: Ids, offset_mm: Positive,
                   direction: Literal["inside", "outside"] = "outside",
                   steps: Annotated[int, Field(ge=1, le=80)] = 1,
                   fill: str | None = None, page: Index | None = None) -> list[dict]:
    """Add native editable offset contour effects, including outline offsets used in signage and cut-path layouts."""
    sheet = get_sheet(document_id, page, activate=True)
    shapes = sheet.shapes(shape_ids, writable=True)
    color = create_color(connection.app(), fill) if fill is not None else None
    if any(s.Type == 5 for s in shapes):
        raise ValueError("Contours need vector objects. Trace a bitmap first if needed.")
    with command_group(sheet.doc, "MCP: add contour"):
        for shape in shapes:
            shape.CreateContour(0 if direction == "inside" else 1, sheet.native(offset_mm), steps,
                                OutlineColor=None, FillColor=color, FillColor2=None)
    return [shape_info(sheet, s) for s in shapes]


@tool
def fit_text_to_path(document_id: str, text_id: Index, path_id: Index, page: Index | None = None) -> Record:
    """Fit existing, editable text to a curve or geometric outline."""
    sheet = get_sheet(document_id, page, activate=True)
    text, path = sheet.shapes([text_id, path_id], writable=True)
    if text.Type != 6 or path.Type not in (1, 2, 3, 4):
        raise ValueError("Choose a text object and then a curve, rectangle, ellipse or polygon.")
    with command_group(sheet.doc, "MCP: fit text to path"):
        text.Text.FitToPath(path)
    return {"text_shape_id": text_id, "path_shape_id": path_id, "page": int(sheet.page.Index)}


@tool
def add_guides(document_id: str, positions_mm: Annotated[list[Number], Field(min_length=1, max_length=100)],
               direction: Literal["vertical", "horizontal"], page: Index | None = None) -> Record:
    """Create horizontal or vertical page guidelines. Positions are X for vertical guides and Y for horizontal guides."""
    sheet = get_sheet(document_id, page, activate=True)
    layer = sheet.page.GuidesLayer
    ids = []
    with command_group(sheet.doc, "MCP: create guides"):
        for position in positions_mm:
            points = ((position, 0), (position, 1)) if direction == "vertical" else ((0, position), (1, position))
            guide = layer.CreateGuide(*sheet.xy(*points[0]), *sheet.xy(*points[1]))
            ids.append(int(guide.StaticID))
    return {"page": int(sheet.page.Index), "guide_ids": ids}


@tool
def export_document(document_id: str, path: str, scope: Scope = "page", page: Index | None = None,
                    dpi: Annotated[int, Field(ge=10, le=2400)] = 300, transparent: bool = False,
                    color_mode: Literal["rgb", "cmyk"] = "rgb", overwrite: bool = False) -> dict:
    """Export PDF, SVG, PNG, JPEG, TIFF, BMP, AI, EPS, DXF or DWG. Whole-document output is available for PDF; for CDR use save_document. Explicit CMYK output is available for PDF, JPEG and TIFF."""
    output = absolute_file(path, FORMAT_CODES.keys() - {".cdr"}, output=True, overwrite=overwrite)
    sheet = get_sheet(document_id, page, activate=True)
    export_file(connection.app(), sheet, output, scope, dpi, transparent, overwrite, color_mode)
    return {"path": str(output), "bytes": output.stat().st_size, "scope": scope, "page": int(sheet.page.Index)}


@tool
def preview_page(document_id: str, page: Index | None = None, selection: bool = False,
                 max_pixels: Annotated[int, Field(ge=320, le=2400)] = 1400) -> Image:
    """Render an actual CorelDRAW PNG of a page or current selection and show the image to the MCP client."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    width, height = sheet.page.SizeWidth, sheet.page.SizeHeight
    if selection:
        current = app.ActiveSelectionRange
        if not current.Count:
            raise ValueError("Select an object first.")
        width, height = current.SizeWidth, current.SizeHeight
    max_inches = max(sheet.millimetres(width), sheet.millimetres(height)) / 25.4
    dpi = max(1, min(600, math.floor(max_pixels / max(max_inches, 0.01))))
    scale = max_pixels / max(float(width), float(height), 0.00001)
    pixel_size = max(1, round(float(width) * scale)), max(1, round(float(height) * scale))
    with TemporaryDirectory(prefix="coreldraw-mcp-") as folder:
        path = Path(folder) / "preview.png"
        export_file(app, sheet, path, "selection" if selection else "page", dpi, False, False, pixel_size=pixel_size)
        return Image(data=path.read_bytes(), format="png")


@tool
def zoom_view(document_id: str, target: Literal["page", "all_objects", "selection"] = "page", page: Index | None = None) -> dict:
    """Fit the live CorelDRAW viewport to a page, all objects or the selection."""
    sheet = get_sheet(document_id, page, activate=True)
    app = connection.app()
    if target == "selection" and not app.ActiveSelectionRange.Count:
        raise ValueError("Select an object first.")
    view = app.ActiveWindow.ActiveView
    getattr(view, {"page": "ToFitPage", "all_objects": "ToFitAllObjects", "selection": "ToFitSelection"}[target])()
    return {"page": int(sheet.page.Index), "view": target}


@tool
def fill_template(document_id: str, fields: Annotated[dict[str, str], Field(min_length=1, max_length=150)],
                  page: Index | None = None, all_pages: bool = False) -> dict:
    """Fill named text objects from a field/value map. Every requested field must exist. Save a copy with save_document if needed."""
    doc = connection.document(document_id)
    app = connection.app()
    current = Sheet(app, doc, page, activate=True)
    matches = []
    for target in items(doc.Pages) if all_pages else (current.page,):
        for shape in walk_shapes(target.Shapes, True):
            key = str(shape.Name)
            if key in fields and shape.Type == 6 and not shape.Locked and shape.Layer.Editable and shape.Layer.Visible:
                matches.append((int(target.Index), key, shape))
    missing = fields.keys() - {key for _, key, _ in matches}
    if missing:
        raise ValueError("Missing editable text fields: " + ", ".join(sorted(missing)))
    with command_group(doc, "MCP: fill template"):
        for _, key, shape in matches:
            shape.Text.Story.Text = fields[key].replace("\r\n", "\n").replace("\n", "\r")
    return {"objects": [{"page": index, "field": key, "shape_id": int(shape.StaticID),
                         "overflow": bool(shape.Text.Overflow) if shape.Text.Type in (1, 3) else False}
                        for index, key, shape in matches]}


@tool
def preflight(document_id: str, page: Index | None = None, all_pages: bool = False,
              require_cmyk: bool = False, bleed_mm: Nonnegative = 0,
              max_findings: Annotated[int, Field(ge=1, le=500)] = 100) -> Record:
    """Check printable visible objects for page bounds, paragraph overflow and optional RGB solid fills/outlines. Reports exact page and shape IDs."""
    doc = connection.document(document_id)
    app = connection.app()
    current = Sheet(app, doc, page)
    pages = items(doc.Pages) if all_pages else (current.page,)
    findings = []
    checked = 0
    total = 0
    for target in pages:
        sheet = Sheet(app, doc, int(target.Index))
        width, height = sheet.millimetres(target.SizeWidth), sheet.millimetres(target.SizeHeight)
        for shape in walk_shapes(target.Shapes, True):
            if not shape.Layer.Printable or not shape.Layer.Visible:
                continue
            checked += 1
            x, y = sheet.local(shape.LeftX, shape.TopY)
            right, bottom = x + sheet.millimetres(shape.SizeWidth), y + sheet.millimetres(shape.SizeHeight)
            issues = []
            if x < -bleed_mm - 0.02 or y < -bleed_mm - 0.02 or right > width + bleed_mm + 0.02 or bottom > height + bleed_mm + 0.02:
                issues.append("outside_page_and_bleed")
            if shape.Type == 6:
                text = shape.Text
                if text.Type in (1, 3) and text.Overflow:
                    issues.append("paragraph_overflow")
            if require_cmyk and shape.Type not in (5, 7):
                if shape.Fill.Type == 1 and shape.Fill.UniformColor.Type == 5:
                    issues.append("rgb_solid_fill")
                if shape.Fill.Type == 2 and any(stop.Color.Type == 5 for stop in gradient_colors(shape.Fill)):
                    issues.append("rgb_gradient_stop")
                if shape.Outline.Type and shape.Outline.Color.Type == 5:
                    issues.append("rgb_outline")
            if issues:
                total += 1
                if len(findings) < max_findings:
                    findings.append({"page": int(target.Index), "shape_id": int(shape.StaticID), "name": str(shape.Name), "issues": issues})
    return {"checked_shapes": checked, "objects_with_findings": total, "findings": findings, "truncated": total > len(findings)}


if __name__ == "__main__":
    try:
        mcp.run(transport="stdio")
    finally:
        worker.submit(release_sta, connection).result()
        worker.shutdown()
