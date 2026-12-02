"""Build the offline career example by replacing text in six actual template pages."""

from pptx import Presentation
from pptx.util import Pt

from ppt_agent.pptx_io import inspect_deck
from ppt_agent.product_demo import ASSETS
from ppt_agent.template_catalog import PILOT_LIBRARY


TITLE = "校园项目经历与岗位匹配"
OUTLINE = {
    1: ("从一个校园项目说明岗位匹配度。", {
        3: (TITLE, 35), 4: ("活动运营岗位 · 项目复盘", 18),
        6: ("案例：校园招新", 12), 8: ("预制演示示例", 12),
    }),
    4: ("说明在招新项目中的角色与交付。", {
        0: ("我的项目角色", 23), 1: ("项目背景与负责范围", 12),
        11: ("统筹报名流程", 23),
        12: ("负责整理报名入口、值班安排和现场答疑，协助组员及时处理异常报名。", 16),
        14: ("交付物包括报名说明、执行清单与复盘记录。", 15),
    }),
    8: ("用三项动作展示具体执行方法。", {
        0: ("项目怎么推进", 23), 1: ("从筹备到现场执行", 12),
        6: ("统一入口\n梳理报名字段和常见问题。", 15),
        9: ("明确交接\n按时段分配人员并记录异常。", 15),
        7: ("及时复盘\n对照执行清单补齐遗漏。", 15),
    }),
    7: ("通过交付物说明团队如何检查完成情况。", {
        0: ("用交付物验证", 23), 1: ("复盘关注可复用结果", 12),
        12: ("检查重点", 25), 13: ("看报名状态、异常交接和资料完整度。", 16),
        6: ("报名台账", 13), 5: ("统一状态记录，减少重复确认。", 15),
        8: ("分工清单", 13), 7: ("标清负责人员与交接时间。", 15),
        10: ("复盘记录", 13), 9: ("归纳问题和下一次动作。", 15),
    }),
    20: ("把可以举证的动作对应到目标岗位能力。", {
        0: ("经历对应岗位", 23), 1: ("活动运营能力举证", 12),
        8: ("活动\n运营", 18),
        9: ("需求澄清\n明确报名规则。", 14), 10: ("现场协同\n确认轮值和交接。", 14),
        11: ("问题跟踪\n记录异常进展。", 14), 12: ("信息整理\n维护报名台账。", 14),
        13: ("过程复盘\n归纳现场问题。", 14), 14: ("知识沉淀\n更新执行模板。", 14),
    }),
    28: ("用可迁移的方法总结，进入交流。", {
        3: ("谢谢，欢迎交流", 37), 4: ("把一次活动的经验变成下一次的流程", 17),
        6: ("先理清需求", 12), 8: ("再跟踪交付", 12),
    }),
}


def _replace(shape, value, size):
    frame = shape.text_frame
    for index, line in enumerate(value.splitlines()):
        paragraph = frame.paragraphs[index] if index < len(frame.paragraphs) else frame.add_paragraph()
        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.name = "Microsoft YaHei"
        for extra in paragraph.runs[1:]:
            extra.text = ""
        paragraph.space_before = paragraph.space_after = Pt(0)
    for paragraph in frame.paragraphs[len(value.splitlines()):]:
        paragraph.clear()


def main():
    template = PILOT_LIBRARY / "小庆资源库16.pptx"
    deck = Presentation(template)
    pages = {index: deck.slides[index - 1] for index in OUTLINE}
    slide_ids = deck.slides._sldIdLst
    retained = {index: slide_ids[index - 1] for index in OUTLINE}
    for item in list(slide_ids):
        slide_ids.remove(item)
        if item not in retained.values():
            deck.part.drop_rel(item.rId)
    for item in retained.values():
        slide_ids.append(item)
    for node in deck.element.xpath("./p:custShowLst | ./p:extLst/p:ext/*[local-name()='sectionLst']"):
        node.getparent().remove(node)
    for index, (summary, copy) in OUTLINE.items():
        slide = pages[index]
        for shape_index, shape in enumerate(slide.shapes):
            if shape_index in copy:
                _replace(shape, *copy[shape_index])
            elif shape.has_text_frame and shape.text.strip():
                shape.text_frame.clear()
        slide.notes_slide.notes_text_frame.text = f"{summary}\n\n模板实际来源页 · 小庆资源库16 第 {index} 页"
    deck.core_properties.title = TITLE
    deck.core_properties.subject = "PPT Agent 预制生成示例"
    product = ASSETS / "career-example.pptx"
    deck.save(product)
    snapshot = inspect_deck(product)
    if len(snapshot.slides) != len(OUTLINE) or not any(s.text == TITLE for s in snapshot.slides[0].shapes):
        raise ValueError("预制示例未通过读取校验")


if __name__ == "__main__":
    main()
