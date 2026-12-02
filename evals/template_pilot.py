"""Run the three agreed template pilot cases with DeepSeek or a local replay."""

import argparse
from datetime import datetime
from hashlib import sha256
import json

from ppt_agent.planner import ApiPlanner
from ppt_agent.template_agents import (
    Issue, Operation, OutlinePage, PageEdit, StoryReview, TemplateBrief, TemplateOutline, VisualReview,
    generate_with_template, plan_outline, prepare_job, require_deepseek,
)
from ppt_agent.template_catalog import PILOT_LIBRARY, PILOT_OUTPUT


CASES = (
    ("career", "#002", "从校园活动走向用户研究", "职业规划课教师和学生", [
        ("起点", "从组织迎新活动中发现自己擅长整理反馈。"),
        ("能力差距", "能整理访谈纪要，仍需练习制定样本和验证结果。"),
        ("三个月行动", "每月完成一轮访谈练习，把问题、分析和改动写入作品集。"),
    ]),
    ("election", "#024", "班长竞选：让班务更透明", "同班同学", [
        ("竞选动机", "汇总通知和截止时间，减少漏看班级消息。"),
        ("准备怎么做", "每周发布班务摘要，月末收集同学反馈。"),
        ("给大家的承诺", "每项班务公开责任人和进展，遇到分歧先征求意见。"),
    ]),
    ("culture", "【朱红】", "木版水印：从刻版到印制", "传统文化社团成员", [
        ("看一张印作", "多色印作通过分版逐次印出。"),
        ("理解三道工序", "先刻版，再着墨，最后在纸上套印。"),
        ("动手观察", "比较纸张、用墨与压力，记录边缘清晰度的变化。"),
    ]),
)


class Replay:
    """Deterministic output used to exercise the real native editor."""

    def __init__(self, points):
        self.points = points
        self.reviews = 0

    def ask(self, step, instructions, context, schema):
        if step == "template_outline":
            return TemplateOutline(slides=[
                OutlinePage(title=title, purpose=title, points=[point], seconds=35, source_page=source)
                for (title, point), source in zip(self.points, (4, 2, 4))
            ])
        assert step == "template_story_review"
        return StoryReview(issues=[])

    def ask_with_images(self, step, instructions, context, pictures, schema):
        if step == "template_visual_review":
            assert len(pictures) == 2 * len(context["pages"])
            self.reviews += 1
            issues = [Issue(page=1, region="正文", severity="required",
                            problem="本地模拟：正文需要更醒目", acceptance="将正文从 16pt 提升为 24pt")
                      ] if self.reviews == 1 else []
            return VisualReview(reviewed_pages=[page["page"] for page in context["pages"]], issues=issues)
        assert step == "template_page_edit"
        source = context["content"]["source_page"]
        objects = context["template_objects"][source]
        width, height = context["canvas_points"]
        size = 24 if context["issues"] else 16
        operations = [Operation(action="delete", target=item["id"])
                      for item in objects if item["text"] or item["sample_data"]]
        operations.extend([
            Operation(action="add", role="title", text=context["content"]["title"],
                      bounds=(width * .19, height * .25, width * .6, 42), font_size=29, color="222222"),
            Operation(action="add", role="heading", text="讲述要点",
                      bounds=(width * .19, height * .42, width * .56, 30), font_size=21, color="222222"),
            Operation(action="add", role="body", text=context["content"]["points"][0],
                      bounds=(width * .19, height * .55, width * .62, height * .25), font_size=size, color="222222"),
        ])
        return PageEdit(source_page=source, operations=operations)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--local-replay", action="store_true", help="不用密钥，本地模拟生成和审核输出")
    parser.add_argument("--case", action="append", choices=[case[0] for case in CASES],
                        help="只重跑指定案例，可重复传入")
    args = parser.parse_args()
    online = None if args.local_replay else require_deepseek(ApiPlanner.from_environment())
    mode = "local" if args.local_replay else "deepseek"
    directory = PILOT_OUTPUT / f"{mode}-{datetime.now():%Y%m%d-%H%M%S-%f}"
    summaries = []
    for name, prefix, topic, audience, points in CASES:
        if args.case and name not in args.case:
            continue
        print(f"{name}：开始检查模板", flush=True)
        path, = (path for path in PILOT_LIBRARY.glob("*.pptx") if path.name.startswith(prefix))
        raw = path.read_bytes()
        job = directory / name
        try:
            template = prepare_job(raw, job)
            planner = Replay(points) if args.local_replay else online
            brief = TemplateBrief(topic=topic, audience=audience, minutes=3)
            materials = [{"source_id": "pilot-demo", "title": "试跑示例资料", "content": points}]
            print(f"{name}：规划大纲", flush=True)
            outline = plan_outline(planner, brief, materials, template)
            result = generate_with_template(
                planner, brief, materials, outline, template, job,
                on_status=lambda message: print(f"{name}：{message}", flush=True),
            )
        except (ValueError, RuntimeError, OSError) as exc:
            summaries.append({"case": name, "status": "setup_failed", "error": str(exc)})
            print(f"{name}：{exc}", flush=True)
            continue
        assert sha256(path.read_bytes()).digest() == sha256(raw).digest(), "模板原件被修改"
        summaries.append({"case": name, "status": result.status, "repairs": result.repairs,
                          "pages": len(outline.slides), "report": str(result.report.relative_to(directory)),
                          "error": result.error})
    (directory / "summary.json").write_text(json.dumps(summaries, ensure_ascii=False, indent=2), encoding="utf-8")
    print(directory)
    for item in summaries:
        print(item)
    if any(item["status"] != "passed" for item in summaries):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
