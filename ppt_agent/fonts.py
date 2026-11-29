"""Locate a local Simplified Chinese font for previews and native slides."""

import os
from pathlib import Path

from PIL import ImageFont


def font_options(path: Path) -> list[tuple[str, int]]:
    if not path.is_file():
        return []
    options = []
    for index in range(24 if path.suffix.lower() in {".ttc", ".otc"} else 1):
        try:
            with path.open("rb") as source:
                font = ImageFont.truetype(source, 20, index=index)
            name, style = font.getname()
        except (OSError, ValueError):
            break
        options.append((name, index))
    return options


def select_index(path: Path) -> int:
    options = font_options(path)
    if not options:
        raise ValueError(f"无法读取字体：{path.name}")
    for hint in ("cjk sc", "simplified", "sans sc", "yahei", "pingfang sc", "simsun", "simhei"):
        for name, index in options:
            if hint in name.lower():
                return index
    return options[0][1]


def discover_font() -> tuple[Path, int] | None:
    configured = os.getenv("PPT_AGENT_FONT")
    if configured:
        path = Path(configured)
        try:
            index = int(os.environ["PPT_AGENT_FONT_INDEX"]) if "PPT_AGENT_FONT_INDEX" in os.environ else select_index(path)
            if any(candidate == index for _, candidate in font_options(path)):
                return path, index
        except ValueError:
            pass

    windows_fonts = Path(os.getenv("WINDIR", "C:/Windows")) / "Fonts"
    user_fonts = Path(os.getenv("LOCALAPPDATA", ".")) / "Microsoft" / "Windows" / "Fonts"
    candidates = [
        *(windows_fonts / name for name in ("msyh.ttc", "Deng.ttf", "simhei.ttf", "simsun.ttc")),
        user_fonts / "NotoSansCJKsc-Regular.otf",
        Path("/System/Library/Fonts/PingFang.ttc"),
        Path("/System/Library/Fonts/Supplemental/Songti.ttc"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
    ]
    for path in candidates:
        if path.is_file():
            try:
                return path, select_index(path)
            except ValueError:
                continue
    return None


def family_name(path: Path, index: int) -> str:
    # Pillow on Windows may be unable to open a non-ASCII filename directly.
    with path.open("rb") as source:
        return ImageFont.truetype(source, 20, index=index).getname()[0]
