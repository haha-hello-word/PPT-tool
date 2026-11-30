"""Parse explicit slide-edit requests and turn them into scoped native patches."""

from dataclasses import dataclass
import re
from typing import Literal
import unicodedata

from ppt_agent.planner import PlanningError
from ppt_agent.schemas import GEOMETRY_FIELDS, MoveResize, ReplaceText, SetFontSizes
from ppt_agent.template_design import ART_PREFIX

SCALE = re.compile(r"(放大|缩小)(到|至)?([0-9]+(?:\.[0-9]+)?%)?")
OBJECT = r"(?:图片|配图|照片|图表|柱状图|条形图)"
TEXT = r"(?:文字字号|文本字号|字号|文字|文本|字体)"
REPLACE = re.compile(r'(?:把|将)?(?:所选(?:对象|文字)|文字)?[“"]([^”"]+)[”"](?:替换为|改为|改成|换成)[“"]([^”"]*)[”"]')


@dataclass(frozen=True)
class ObjectScale:
    factor: float
    kind: Literal["picture", "chart"]

    @property
    def label(self):
        return "图表" if self.kind == "chart" else "图片"


@dataclass(frozen=True)
class TextScale:
    factor: float


@dataclass(frozen=True)
class TextReplacement:
    old: str
    new: str


def explicit_edit(request):
    text = request.strip().rstrip("。！!").strip()
    replacement = REPLACE.fullmatch(text)
    if replacement:
        return TextReplacement(*replacement.groups())
    text = re.sub(r"[\s，,]+", "", unicodedata.normalize("NFKC", text))
    text = re.sub(r"^(?:把|将)", "", text)
    noun = re.search(OBJECT + "|" + TEXT, text)
    kind = "chart" if noun and noun.group() in ("图表", "柱状图", "条形图") else "picture"
    is_text = noun is not None and re.fullmatch(TEXT, noun.group()) is not None
    subject = r"(?:所选(?:的)?|这张|这幅|这个)?" + "(?:" + OBJECT + "|" + TEXT + ")"
    text = re.sub(r"^" + subject, "", text)
    text = re.sub(r"(?<=放大|缩小)" + subject, "", text)
    if match := SCALE.fullmatch(text):
        verb, absolute, percent = match.groups()
        amount = float(percent[:-1]) / 100 if percent else 0.2
        factor = amount if absolute else (1 + amount if verb == "放大" else 1 - amount)
        if not 0 < factor <= 10 or ((verb == "放大") != (factor > 1)) or factor == 1:
            raise PlanningError("缩放比例无效。可以输入「将文字放大 20%」或「将图表缩小到 50%」。")
        return TextScale(factor) if is_text else ObjectScale(factor, kind)
    return None


def build_local_operations(command, scopes, objects, snapshot):
    if isinstance(command, TextScale):
        operations = []
        for scope in scopes:
            shape = objects.get(scope.target.key)
            if not shape or not shape.text or not shape.run_font_sizes or "run_font_sizes" not in scope.fields:
                raise PlanningError("请选择含文字的对象，并允许修改其字号。可以同时选择多个文字对象。")
            sizes = [round(size * command.factor) for size in shape.run_font_sizes]
            if any(size < 100 or size > 400000 for size in sizes):
                raise PlanningError(f"对象 {shape.shape_id} 的字号超出 PowerPoint 支持的 1–4000 pt，请调整比例。")
            if sizes != shape.run_font_sizes:
                operations.append(SetFontSizes(op="set_font_sizes", target=scope.target,
                                               expected_sizes=shape.run_font_sizes, sizes=sizes))
        if not operations:
            raise PlanningError("字号在取整后没有变化，请调整比例。")
        return operations

    if isinstance(command, ObjectScale):
        choices = [(scope, objects.get(scope.target.key)) for scope in scopes]
        if len(choices) != 1 or choices[0][1] is None or choices[0][1].kind != command.kind:
            raise PlanningError(f"请只选中一个标有「{command.label}」的对象后再缩放。")
        scope, shape = choices[0]
        if not set(GEOMETRY_FIELDS) <= scope.fields:
            raise PlanningError(f"已选中{command.label}。请勾选「允许所选对象移动或缩放」。")
        left, top, width, height = shape.bounds_emu
        if width <= 0 or height <= 0:
            raise PlanningError(f"所选{command.label}的原始尺寸无效。")
        # Full-height template photos can grow past the page edge and render as clipped artwork.
        allowance = 1.5 if edge_template_photo(shape, snapshot) else 1.0
        factor = min(command.factor, allowance * snapshot.width_emu / width, allowance * snapshot.height_emu / height)
        new_width, new_height = max(1, round(width * factor)), max(1, round(height * factor))
        if command.factor > 1 and (new_width, new_height) == (width, height):
            raise PlanningError(f"所选{command.label}已达到页面可容纳的尺寸。可以先缩小或换一个对象。")
        def place(start, old, new, limit):
            if new > limit:
                return (limit - new) // 2
            return min(max(0, round(start + (old - new) / 2)), limit - new)

        new_left = place(left, width, new_width, snapshot.width_emu)
        new_top = place(top, height, new_height, snapshot.height_emu)
        changed = {key: new for key, old, new in zip(
            GEOMETRY_FIELDS, shape.bounds_emu, (new_left, new_top, new_width, new_height),
        ) if old != new}
        if not changed:
            raise PlanningError("缩放后尺寸没有变化，请换一个比例。")
        return [MoveResize(op="move_resize", target=scope.target, expected_bounds=shape.bounds_emu, **changed)]

    matches = [
        scope for scope in scopes if "text" in scope.fields and scope.target.key in objects
        and (objects[scope.target.key].text or "").count(command.old) == 1
    ]
    if len(matches) != 1:
        raise PlanningError("请选择一个确切包含旧文字的文本对象，旧文字在该对象中须唯一出现。")
    return [ReplaceText(op="replace_text", target=matches[0].target, old_text=command.old, new_text=command.new)]


def edge_template_photo(shape, deck):
    left, top, width, height = shape.bounds_emu
    return shape.kind == "picture" and shape.name.startswith(ART_PREFIX) and (
        (top <= 0 and top + height >= deck.height_emu) or (left <= 0 and left + width >= deck.width_emu)
    )


def permitted_template_bleed(original, resized, deck):
    if not edge_template_photo(original, deck):
        return False
    x, y, width, height = resized.bounds_emu
    w, h = deck.width_emu, deck.height_emu
    original_width, original_height = original.bounds_emu[2:]
    return (
        -w / 4 <= x < w and 0 < x + width <= 5 * w / 4
        and -h / 4 <= y < h and 0 < y + height <= 5 * h / 4
        and abs(width * original_height - height * original_width) <= max(original_width, original_height)
    )
