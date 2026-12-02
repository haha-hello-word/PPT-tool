"""Native slide duplication, object editing and rendering through PowerPoint."""

from contextlib import contextmanager
from pathlib import Path
import shutil
from PIL import Image

from ppt_agent.templates import open_template
from ppt_agent.template_profiles import profile_for


@contextmanager
def _presentation(path: Path, *, readonly: bool):
    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError:
        raise RuntimeError("模板原页编辑需要 Windows PowerPoint 和 Python 的 pywin32 依赖") from None

    pythoncom.CoInitialize()
    deck = None
    try:
        try:
            app = DispatchEx("PowerPoint.Application")
            deck = app.Presentations.Open(str(path.resolve()), int(readonly) * -1, 0, 0)
        except pythoncom.com_error:
            raise RuntimeError("PowerPoint 无法打开模板或候选，请检查桌面版 PowerPoint 是否可用") from None
        yield deck
    except pythoncom.com_error as exc:
        raise RuntimeError(f"PowerPoint 原页操作失败（COM {exc.hresult}）") from None
    finally:
        try:
            if deck is not None:
                if not readonly:
                    deck.Saved = -1
                deck.Close()
        finally:
            pythoncom.CoUninitialize()


def pin_template(raw: bytes, directory: Path) -> Path:
    path = directory / "template.pptx"
    # Normalize POTX to a regular presentation without modifying the source file.
    if b"presentationml.template.main" in _content_types(raw):
        open_template(raw).save(path)
    else:
        open_template(raw)
        path.write_bytes(raw)
    return path


def _content_types(raw):
    from io import BytesIO
    from zipfile import ZipFile

    with ZipFile(BytesIO(raw)) as package:
        return package.read("[Content_Types].xml")


def _image(slide, directory, width, height, index):
    target = directory / f"slide-{index:03}.png"
    slide.Export(str(target.resolve()), "PNG", width, height)
    if not target.is_file() or not target.stat().st_size:
        raise RuntimeError(f"PowerPoint 没有渲染第 {index} 页")
    return target


def _render_size(deck, width):
    return width, round(width * float(deck.PageSetup.SlideHeight) / float(deck.PageSetup.SlideWidth))


def _objects(shapes, prefix=""):
    for i in range(1, shapes.Count + 1):
        shape = shapes.Item(i)
        key = f"{prefix}{i}"
        yield key, shape
        if shape.Type == 6:  # msoGroup
            yield from _objects(shape.GroupItems, key + ".")


def _actual_text(shape):
    if shape.HasTextFrame and shape.TextFrame.HasText:
        return str(shape.TextFrame.TextRange.Text).strip()
    return ""


def _sample_data(shape):
    return bool(shape.HasChart or shape.HasTable or shape.HasSmartArt or shape.Type in (7, 10, 12))


def _media_flags(shape):
    kind = int(shape.Type)
    slot = kind == 14 and int(shape.PlaceholderFormat.Type) == 18
    filled = slot and int(shape.PlaceholderFormat.ContainedType) in (11, 13)
    return kind in (11, 13, 16) or filled, slot and not filled


def inspect_template(path: Path, directory: Path, *, previews_only=False):
    directory.mkdir(parents=True, exist_ok=True)
    with _presentation(path, readonly=True) as deck:
        size = (float(deck.PageSetup.SlideWidth), float(deck.PageSetup.SlideHeight))
        count = deck.Slides.Count
        pages, images = {}, {}
        width, height = _render_size(deck, 800)
        indexes = sorted({1, min(4, count), max(1, count // 2)}) if previews_only else range(1, count + 1)
        for index in indexes if count else ():
            slide = deck.Slides.Item(index)
            images[index] = _image(slide, directory, width, height, index)
            if previews_only:
                continue
            objects = []
            for key, shape in _objects(slide.Shapes):
                text = _actual_text(shape)
                protected, slot = _media_flags(shape)
                objects.append({
                    "id": key, "name": str(shape.Name), "text": text[:300],
                    "editable_text": bool(shape.HasTextFrame), "group": shape.Type == 6,
                    "sample_data": _sample_data(shape),
                    "protected_media": protected,
                    "picture_slot": slot,
                    "bounds": [round(float(getattr(shape, attr)), 1) for attr in ("Left", "Top", "Width", "Height")],
                })
            pages[index] = objects
    return size, pages, images


def _set_text(shape, operation):
    frame = shape.TextFrame
    frame.AutoSize = 0
    frame.WordWrap = -1
    text = frame.TextRange
    # Editing the native range retains its template font, fill and text alignment.
    if operation.text is not None:
        text.Text = operation.text.replace("\n", "\r")
    if operation.font_size is not None:
        text.Font.Size = operation.font_size
    if operation.color:
        text.Font.Color.RGB = _rgb(operation.color)


def _rgb(value):
    r, g, b = bytes.fromhex(value)
    return r | (g << 8) | (b << 16)


def _edit(slide, page, *, omit_shapes=(), omit_indices=()):
    shapes = dict(_objects(slide.Shapes))
    for operation in page.operations:
        if operation.action == "add":
            if operation.role == "panel":
                shape = slide.Shapes.AddShape(1, *operation.bounds)
                shape.Name = "新增 · 原生内容底板"
                shape.Fill.Solid()
                shape.Fill.ForeColor.RGB = _rgb(operation.color)
                shape.Line.Visible = 0
                continue
            shape = slide.Shapes.AddTextbox(1, *operation.bounds)
            shape.Name = "新增 · " + operation.role
            _set_text(shape, operation)
            frame = shape.TextFrame
            frame.MarginLeft = frame.MarginRight = frame.MarginTop = frame.MarginBottom = 0
            font = frame.TextRange.Font
            font.Name = "Microsoft YaHei"
            font.NameFarEast = "Microsoft YaHei"
            font.Bold = -int(operation.role in ("title", "heading"))
            if operation.center:
                frame.TextRange.ParagraphFormat.Alignment = 2
            continue
        shape = shapes[operation.target]
        if operation.action == "delete":
            continue
        if operation.text is not None or operation.font_size is not None or operation.color is not None:
            _set_text(shape, operation)
        if operation.bounds is not None:
            shape.Left, shape.Top, shape.Width, shape.Height = operation.bounds
    deleted = set()
    for operation in reversed(page.operations):
        if operation.action == "delete":
            shapes[operation.target].Delete()
            deleted.add(operation.target)
    for index in omit_indices:
        if str(index) not in deleted and not _media_flags(shapes[str(index)])[0]:
            shapes[str(index)].Delete()
    if omit_shapes:
        for index in range(slide.Shapes.Count, 0, -1):
            shape = slide.Shapes.Item(index)
            if shape.Name in omit_shapes and not _media_flags(shape)[0]:
                shape.Delete()
    for _, shape in _objects(slide.NotesPage.Shapes):
        if _actual_text(shape) and shape.Type == 14 and shape.PlaceholderFormat.Type == 2:
            shape.TextFrame.TextRange.Text = ""


def _add_picture(slide, attachment):
    path, bounds, label, credit, url, license_url = attachment
    x, y, w, h = bounds
    with Image.open(path) as bitmap:
        scale = min(w / bitmap.width, h / bitmap.height)
        width, height = bitmap.width * scale, bitmap.height * scale
    shape = slide.Shapes.AddPicture(str(path.resolve()), 0, -1,
                                   x + (w - width) / 2, y + (h - height) / 2, width, height)
    shape.Name = "页面配图"
    shape.AlternativeText = "\n".join(filter(None, (label, credit, url, license_url)))


def build_native(source: Path, target: Path, pages, *, pictures=None):
    working = target.with_suffix(".working.pptx")
    shutil.copyfile(source, working)
    profile = profile_for(source)
    try:
        with _presentation(working, readonly=False) as deck:
            original = [int(deck.Slides.Item(i).SlideID) for i in range(1, deck.Slides.Count + 1)]
            for index, page in enumerate(pages, 1):
                duplicate = deck.Slides.FindBySlideID(original[page.source_page - 1]).Duplicate().Item(1)
                duplicate.MoveTo(deck.Slides.Count)
                duplicate.SlideShowTransition.Hidden = 0
                region = profile.pages.get(page.source_page) if profile else None
                _edit(duplicate, page, omit_shapes=region.omit_shapes if region else (),
                      omit_indices=region.omit_indices if region else ())
                if pictures and index in pictures:
                    _add_picture(duplicate, pictures[index])
            for slide_id in reversed(original):
                deck.Slides.FindBySlideID(slide_id).Delete()
            deck.Save()
        working.replace(target)
    finally:
        working.unlink(missing_ok=True)


def render_candidate(path: Path, directory: Path):
    directory.mkdir(parents=True, exist_ok=True)
    with _presentation(path, readonly=True) as deck:
        width, height = _render_size(deck, 1440)
        return {i: _image(deck.Slides.Item(i), directory, width, height, i)
                for i in range(1, deck.Slides.Count + 1)}
