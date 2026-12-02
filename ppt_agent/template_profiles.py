"""Checked content regions for the three native pilot templates.

Coordinates are fractions of the source canvas, measured against PowerPoint
renders. Each region leaves the source's primary artwork outside the panel.
"""

from dataclasses import dataclass
from functools import lru_cache
from hashlib import sha256


@dataclass(frozen=True)
class Region:
    label: str
    bounds: tuple[float, float, float, float]
    centered: bool = False
    omit_shapes: tuple[str, ...] = ()
    tight_panel: bool = False
    omit_indices: tuple[int, ...] = ()


@dataclass(frozen=True)
class Profile:
    accent: str
    ink: str
    paper: str
    pages: dict[int, Region]


PROFILES = {
    "2f8d5f8743bfdc91c5d20029cb0b02e8462948401788e45e2068978e788cab18": Profile(
        "315284", "172940", "FFFFFF", {
            1: Region("封面或收尾，保留樱花与蓝色窗景", (.29, .13, .42, .62), True, ("Group 18",)),
            4: Region("并列信息，保留蓝粉插画边框", (.105, .10, .79, .78),
                      omit_shapes=("Group 19", "Group 29", "Group 39", "Group 49")),
            5: Region("两项内容，保留右侧图片和蓝粉插画边框", (.095, .14, .48, .74),
                      omit_shapes=("Group 21", "Group 27", "Group 32")),
            15: Region("收尾，保留樱花与蓝色窗景", (.29, .12, .42, .65), True, ("Group 18",)),
        }),
    "d99ede0602a189e38aa286c2b3bd3db1228b7ba5fb70ed648b4cf1c01c50cfcd": Profile(
        "8C4C20", "342619", "FFFBF2", {
            4: Region("封面或左栏内容，保留右侧小熊", (.05, .18, .54, .65), tight_panel=True),
            7: Region("收尾或右栏内容，保留左侧小熊", (.45, .16, .49, .68), tight_panel=True),
            10: Region("左栏内容，保留右侧小熊和爪印", (.055, .13, .52, .71), tight_panel=True),
        }),
    "be4d850c1507c286641f9e21179b42eff64b8c399adcb8bc9a35dd08578db2b3": Profile(
        "A42520", "28221F", "FFFCF6", {
            1: Region("封面，保留红伞主图与竖向装饰", (.669, .12, .306, .76)),
            7: Region("左栏内容，保留右侧红色建筑照片，移除照片上的原示例竖幅",
                      (.04, .13, .45, .75), omit_indices=(2, 8, 9)),
            9: Region("右栏内容，保留左侧灯笼照片", (.47, .13, .395, .74), omit_indices=(10, 12)),
            14: Region("右栏内容，保留左侧红色建筑照片", (.31, .14, .53, .72)),
            19: Region("左栏或收尾，保留右侧水墨楼阁", (.065, .13, .49, .72), omit_indices=(1, 3, 6)),
        }),
}


@lru_cache(maxsize=64)
def profile_for(source):
    if source is None or not source.is_file():
        return None
    return PROFILES.get(sha256(source.read_bytes()).hexdigest())
