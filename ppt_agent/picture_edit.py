"""Insert an editable picture while preserving unrelated PPTX package parts."""

from copy import copy
from hashlib import sha256
from io import BytesIO
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation

from ppt_agent.media import Illustration
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.schemas import CheckReport, ObjectRef, PictureInsertion
from ppt_agent.versions import VersionStore


PLACEMENTS = ("右下角", "右上角", "左下角", "左上角", "居中")


def _picture_position(image: Illustration, width: int, height: int, position: str):
    if position not in PLACEMENTS:
        raise ValueError("请选择有效的图片位置。")
    with Image.open(BytesIO(image.png)) as bitmap:
        if bitmap.format != "PNG":
            raise ValueError("图片素材必须是已处理的 PNG。")
        scale = min(width * .37 / bitmap.width, height * .42 / bitmap.height)
        w, h = max(1, round(bitmap.width * scale)), max(1, round(bitmap.height * scale))
    if position == "居中":
        return (width - w) // 2, (height - h) // 2, w, h
    margin_x, margin_y = round(width * .045), round(height * .055)
    x = margin_x if position.startswith("左") else width - w - margin_x
    y = margin_y if "上" in position else height - h - margin_y
    return x, y, w, h


def _overlaps(first, second):
    x, y, width, height = first
    left, top, w, h = second
    intersection = max(0, min(x + width, left + w) - max(x, left)) * max(0, min(y + height, top + h) - max(y, top))
    return intersection > .14 * min(width * height, w * h)


def _write_picture(raw, slide, image_part, output):
    slide_path = PurePosixPath(str(slide.part.partname).lstrip("/"))
    rels_name = (slide_path.parent / "_rels" / (slide_path.name + ".rels")).as_posix()
    image_name = str(image_part.partname).lstrip("/")
    types_name = "[Content_Types].xml"
    replacements = {slide_path.as_posix(): slide.part.blob, rels_name: slide.part.rels.xml}
    with ZipFile(BytesIO(raw)) as original:
        names = set(original.namelist())
        if len(names) != len(original.infolist()) or any(name.startswith("_xmlsignatures/") for name in names):
            raise ValueError("签名文稿或包含重复 ZIP 条目的文稿暂不支持插图。")
        if slide_path.as_posix() not in names:
            raise ValueError("找不到原始幻灯片部件。")
        if image_name in names:
            if original.read(image_name) != image_part.blob:
                raise ValueError("图片文件名与原文稿内已有资源冲突。")
        else:
            replacements[image_name] = image_part.blob
            types = etree.fromstring(original.read(types_name))
            namespace = etree.QName(types).namespace
            default = any(node.get("Extension", "").casefold() == "png" and node.get("ContentType") == "image/png"
                          for node in types)
            if not default:
                etree.SubElement(types, f"{{{namespace}}}Override", PartName=f"/{image_name}", ContentType="image/png")
                replacements[types_name] = etree.tostring(types, encoding="UTF-8", xml_declaration=True)
        changed = sorted(name for name, data in replacements.items() if name not in names or original.read(name) != data)
        with ZipFile(output, "w", compression=ZIP_DEFLATED) as candidate:
            for info in original.infolist():
                data = replacements.get(info.filename)
                candidate.writestr(copy(info), original.read(info.filename) if data is None else data)
            for name in replacements.keys() - names:
                candidate.writestr(name, replacements[name])
    return changed


def stage_picture_insertion(store: VersionStore, slide_id: int, image: Illustration, position: str) -> str:
    version, _ = store.active()
    raw = version.path.read_bytes()
    if sha256(raw).hexdigest() != version.sha256:
        raise ValueError("原文稿已被修改，请重新打开项目。")
    before = inspect_deck(BytesIO(raw))
    deck = Presentation(BytesIO(raw))
    slide_ids = deck.element.sldIdLst
    item = next((item for item in (() if slide_ids is None else slide_ids) if item.id == slide_id), None)
    if item is None:
        raise ValueError("找不到要插图的页面。")
    slide = deck.part.related_slide(item.rId)
    bounds = _picture_position(image, deck.slide_width, deck.slide_height, position)
    shape = slide.shapes.add_picture(BytesIO(image.png), *bounds)
    shape.name = (image.label.strip() or "图片")[:160]
    description = "\n".join(filter(None, (image.label, image.credit, image.source_url, image.license_url)))
    shape.element.nvPicPr.cNvPr.set("descr", description)
    if image.source_url:
        shape.click_action.hyperlink.address = image.source_url
    image_part = slide.part.related_part(shape.element.blip_rId)
    target = ObjectRef(slide_id=slide_id, shape_id=shape.shape_id)
    with TemporaryDirectory(dir=store.root) as temporary:
        path = Path(temporary) / "picture.pptx"
        changed = _write_picture(raw, slide, image_part, path)
        after = inspect_deck(path)
        edited = next(page for page in after.slides if page.slide_id == slide_id)
        if not edited.shapes or edited.shapes[-1].shape_id != target.shape_id:
            raise ValueError("候选读取时未找到新插入的图片。")
        added = edited.shapes.pop()
        if (after.model_dump() != before.model_dump() or added.image_sha256 != sha256(image.png).hexdigest()
                or added.bounds_emu != bounds):
            raise ValueError("候选中的图片或原有页面内容与插图计划不一致。")
        warnings = []
        if any(obj.kind in ("picture", "text", "chart") and _overlaps(obj.bounds_emu, bounds) for obj in edited.shapes):
            warnings.append("新图片可能覆盖当前页对象。可拖动候选中的图片，检查后再确认。")
        patch = PictureInsertion(base_version_id=version.version_id, base_sha256=version.sha256, target=target,
                                 picture_name=shape.name)
        report = CheckReport(changes=[], changed_parts=changed, summary=f"已插入图片「{shape.name}」。",
                             unverified=warnings)
        return store.stage(patch, path, report)
