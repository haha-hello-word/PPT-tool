import gc
from pathlib import Path
from time import monotonic, sleep
import tkinter as tk

import pytest

from ppt_agent.app import FIXTURES, Workbench
from ppt_agent.pptx_io import inspect_deck


@pytest.fixture(autouse=True)
def collect_closed_tk_windows():
    yield
    # Tcl objects belong to the thread that created the window.
    gc.collect()


def _wait(app):
    deadline = monotonic() + 10
    while app.busy and monotonic() < deadline:
        app.root.update()
        sleep(0.015)
    assert not app.busy


def test_clipboard_image_reopens_from_library_and_inserts_into_version(monkeypatch, tmp_path):
    from tkinter import ttk
    from zipfile import ZipFile

    from PIL import Image
    from pptx import Presentation

    from ppt_agent.workflow import initialize

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    monkeypatch.setenv("PPT_AGENT_IMAGE_DIR", str(tmp_path / "library"))
    monkeypatch.setattr("ppt_agent.media.ImageGrab.grabclipboard", lambda: Image.new("RGB", (320, 200), "#235983"))
    app = Workbench(root)

    def dialog():
        return next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))

    def find(container, kind, **options):
        for widget in container.winfo_children():
            if isinstance(widget, kind) and all(widget[key] == value for key, value in options.items()):
                return widget
            if result := find(widget, kind, **options):
                return result
        return None

    try:
        app.open_images()
        window = dialog()
        find(window, ttk.Button, text="粘贴图片／截图").invoke()
        find(window, ttk.Button, text="存入素材库").invoke()
        assert len(app.image_library.entries()) == 1
        window.destroy()

        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[5])
        slide.shapes.title.text = "外部文稿的标题"
        source = tmp_path / "external.pptx"
        presentation.save(source)
        with ZipFile(source, "a") as package:
            package.writestr("unreferenced/demo.txt", b"preserve this original part")
        store = initialize(tmp_path / "project", source, generated=False)
        original, _ = store.active()
        app._opened(store)
        app.insert_picture_button.invoke()
        window = dialog()
        selector = next(widget for row in window.winfo_children()[0].winfo_children()
                        for widget in row.winfo_children() if isinstance(widget, ttk.Combobox)
                        and "剪贴板截图" in widget["values"])
        selector.current(0)
        selector.event_generate("<<ComboboxSelected>>")
        find(window, ttk.Button, text="生成插图候选").invoke()
        _wait(app)
        assert store.active()[0] == original
        path, _ = store.pending_file(app.run_id)
        with ZipFile(path) as package:
            assert package.read("unreferenced/demo.txt") == b"preserve this original part"
        assert [shape.kind for shape in app.after.slides[0].shapes] == ["text", "picture"]
        app.confirm()
        _wait(app)
        confirmed, _ = store.active()
        assert confirmed != original
        assert "插入图片" in app.history.get()
        app.checkout(undo=True)
        _wait(app)
        assert store.active()[0] == original
    finally:
        app.close()


def test_product_demo_plays_prebuilt_steps_and_exports_without_submitting_work(monkeypatch, tmp_path):
    from tkinter import ttk

    from ppt_agent.product_demo import STEPS

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    app = Workbench(root)
    output = tmp_path / "演示成品.pptx"

    def unexpected_work(*args, **kwargs):
        pytest.fail("预制演示提交了后台任务")

    monkeypatch.setattr(app, "_submit", unexpected_work)
    monkeypatch.setattr("ppt_agent.product_demo.filedialog.asksaveasfilename", lambda **_: str(output))
    try:
        app.open_product_demo()
        demo = app.product_demo
        for index in range(len(STEPS)):
            root.update()
            assert demo.step == index and not app.busy
            if index < len(STEPS) - 1:
                demo.next_button.invoke()
        export = next(child for child in demo.content.winfo_children() if isinstance(child, ttk.Button))
        export.invoke()
        deck = inspect_deck(output)
        assert len(deck.slides) == 6
        chart = next(shape.chart_series for shape in deck.slides[3].shapes if shape.kind == "chart")
        assert dict(zip(chart.categories, chart.values, strict=True)) == demo.data["chart_after"]
        assert app.draft is None and app.outline is None
    finally:
        app.close()


def test_editable_outline_drives_generated_titles_content_and_order(monkeypatch):
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    from ppt_agent.local_planner import LocalPlanner
    from ppt_agent.media import local_illustration
    from ppt_agent.planner import ApiPlanner
    from ppt_agent.schemas import OutlinePageAdvice
    from ppt_agent.retrieval import rank_passages
    from ppt_agent.themes import recommend_theme

    def local_tools(calls):
        theme, evidence = [arguments for _, arguments in calls]
        return [{"theme": recommend_theme(**theme)}, {"matches": rank_passages(**evidence)}]

    monkeypatch.setattr("ppt_agent.app.call_tools", local_tools)
    monkeypatch.setattr(ApiPlanner, "ask", lambda self, *args: LocalPlanner().ask(*args))
    app = Workbench(root)
    monkeypatch.setattr(app, "_error", lambda exc: pytest.fail(str(exc)))
    try:
        app.load_demo()
        app.set_online_model(ApiPlanner("https://api.deepseek.com", "deepseek-flash", "fake-test-key"))
        app.plan()
        _wait(app)
        editor = app.outline_editor
        assert editor.window.winfo_exists()
        assert editor.tabs.tab(editor.tabs.select(), "text") == "总览"
        assert len(editor.overview.get_children()) == 6
        artwork = local_illustration(Path("ppt_agent/demo_assets/slide-4.png"))
        app.set_illustration(1, artwork)
        monkeypatch.setattr("ppt_agent.outline_editor.workflow.optimize_outline_page",
                            lambda *args: OutlinePageAdvice(title="模型优化标题", message="新的主旨",
                                                            points=["第一条"], image_query="国内示例"))
        reply = iter((False, True))
        monkeypatch.setattr("ppt_agent.outline_editor.messagebox.askyesno", lambda *args, **kwargs: next(reply))
        editor._optimize()
        _wait(app)
        assert editor._read("title") == app.outline[0].slides[0].title
        editor._optimize()
        _wait(app)
        assert editor._read("title") == "模型优化标题"
        editor._move(1)
        editor._write("title", "已修改的大纲标题")
        editor._write("points", "此处使用修改后的正文。")
        app.generate()
        _wait(app)
        assert app.outline[0].slides[1].title == "已修改的大纲标题"
        assert app.illustrations == {2: artwork} and app.picture_queries == {2: "国内示例"}
        assert app.outline[0].slides[0].title != "模型优化标题"
        deck = inspect_deck(app.draft)
        assert any(shape.text == "此处使用修改后的正文。" or shape.text.endswith("此处使用修改后的正文。")
                   for shape in deck.slides[1].shapes)
    finally:
        app.close()


def test_material_count_prompt_can_keep_or_change_target(monkeypatch):
    from tkinter import ttk

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    app = Workbench(root)
    counts = [("a.pptx", 3), ("b.pptx", 5)]

    def press(label):
        window = next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))
        group = window.winfo_children()[0].winfo_children()[-1]
        next(item for item in group.winfo_children() if isinstance(item, ttk.Button) and item["text"] == label).invoke()

    try:
        assert tuple(app.mode_picker["values"]) == ("离线回放", "在线模型")
        app.brief_vars["slide_count"].set("自动")
        assert app._confirm_page_count(counts, False) == "8"
        app.brief_vars["slide_count"].set("6")
        for label, chosen in (("采用材料页数", "8"), ("确认保留目标", "6"), ("取消", None)):
            root.after(1, press, label)
            assert app._confirm_page_count(counts, False) == chosen
        monkeypatch.setattr("ppt_agent.app.simpledialog.askinteger", lambda *args, **kwargs: 7)
        root.after(1, press, "修改目标页数")
        assert app._confirm_page_count(counts, False) == "7"
    finally:
        app.close()


def test_tk_workbench_offline_generate_edit_export_and_undo(monkeypatch, tmp_path):
    font = Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")
    if not font.is_file():
        pytest.skip("Linux 测试字体不可用")
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")

    monkeypatch.setenv("PPT_AGENT_FONT", str(font))
    monkeypatch.setenv("PPT_AGENT_FONT_INDEX", "2")
    project = tmp_path / "project"
    project.mkdir()
    export = tmp_path / "edited.pptx"
    monkeypatch.setattr("ppt_agent.app.filedialog.askdirectory", lambda **kwargs: str(project))
    monkeypatch.setattr("ppt_agent.app.filedialog.asksaveasfilename", lambda **kwargs: str(export))

    def fail(exc):
        pytest.fail(str(exc))

    app = Workbench(root)
    monkeypatch.setattr(app, "_error", fail)
    completed = []
    monkeypatch.setattr(root, "bell", lambda: completed.append(app.status.get()))
    try:
        root.update()
        app.load_demo()
        app.plan()
        _wait(app)
        assert "大纲待确认" in app.status.get()
        app.generate()
        _wait(app)
        assert app.after and len(app.after.slides) == 6 and app.images
        assert len(completed) == 1 and "已生成" in completed[0]
        app.save_draft()
        _wait(app)
        original, _ = app.store.active()
        app.pages.current(3)
        app.refresh_view()
        app.objects.selection_set(0)
        app.objects.selection_set(2)
        app.edit_text.insert("1.0", "只更新第 4 页的标题和图表")
        app._set_materials([FIXTURES / "survey_v2.csv"])
        app.edit()
        _wait(app)
        candidate_id = app.run_id
        assert candidate_id and len(app.images) == 2
        assert "chart_series" in app.report.get("1.0", "end")
        app.open_project()
        _wait(app)
        app.pending.set(candidate_id)
        app.restore_candidate()
        assert app.run_id == candidate_id
        app.confirm()
        _wait(app)
        app.export()
        _wait(app)
        assert inspect_deck(export).slides[3].shapes[-1].chart_series.values == [14, 9, 7]
        app.checkout(undo=True)
        _wait(app)
        assert app.store.active()[0] == original
        app.objects.selection_clear(0, "end")
        selected = tuple(i for i, shape in enumerate(app.before.slides[3].shapes) if shape.run_font_sizes)
        assert len(selected) >= 2
        for row in selected:
            app.objects.selection_set(row)
        app.objects.event_generate("<<ListboxSelect>>")
        root.update()
        app.edit_text.delete("1.0", "end")
        app.edit_text.insert("1.0", "将文字放大500%")
        assert not app.geometry_allowed.get()
        app.edit_button.invoke()
        _wait(app)
        assert app.run_id and app.objects.curselection() == selected
        assert "字号（pt）" in app.report.get("1.0", "end")
        for row in selected:
            before = app.before.slides[3].shapes[row]
            after = app.after.slides[3].shapes[row]
            assert after.run_font_sizes == [size * 6 for size in before.run_font_sizes]
            assert after.bounds_emu == before.bounds_emu
    finally:
        app.close()


def test_candidate_picture_drag_updates_version_and_history(monkeypatch, tmp_path):
    from ppt_agent import workflow
    from test_issue9_fixes import make_picture_deck

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    source = tmp_path / "source.pptx"
    make_picture_deck(source)
    store = workflow.initialize(tmp_path / "project", source, generated=False)
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    monkeypatch.setattr("ppt_agent.app.filedialog.askdirectory", lambda **_: str(store.root))
    app = Workbench(root)
    errors, rings = [], []
    monkeypatch.setattr(app, "_error", errors.append)
    monkeypatch.setattr(root, "bell", lambda: rings.append(app.status.get()))
    try:
        app.open_project()
        _wait(app)
        root.update()
        assert app.history.get() == "v01 · 导入原稿"
        app.objects.selection_set(1)
        app.objects.event_generate("<<ListboxSelect>>")
        root.update()
        app.geometry_check.invoke()
        app.edit_text.insert("1.0", "将图片移至右上角")
        app.edit_button.invoke()
        _wait(app)
        root.update()
        initial_run = app.run_id
        assert initial_run and len(rings) == 1 and not errors
        before = app.after.slides[0].shapes[1]
        left, top, width, height = before.bounds_emu
        label, raster = app.preview_labels[1], app.preview_rasters[1]
        x = round((label.winfo_width() - raster.width) / 2 + (left + width / 2) * raster.width / app.after.width_emu)
        y = round((label.winfo_height() - raster.height) / 2 + (top + height / 2) * raster.height / app.after.height_emu)
        label.event_generate("<ButtonPress-1>", x=x, y=y)
        root.update()
        assert app.picture_drag is not None
        label.event_generate("<B1-Motion>", x=x-40, y=y+45)
        label.event_generate("<ButtonRelease-1>", x=x-40, y=y+45)
        _wait(app)
        assert not errors and len(rings) == 2 and app.run_id != initial_run
        shifted = app.after.slides[0].shapes[1]
        assert shifted.bounds_emu[0] < left and shifted.bounds_emu[1] > top
        assert shifted.bounds_emu[2:] == (width, height)
        app.confirm_button.invoke()
        _wait(app)
        assert app.history.get() == "v02 · 第 1 页 移动图片"
        app.history.current(1)
        app.switch_button.invoke()
        _wait(app)
        assert app.history.get() == "v01 · 导入原稿" and not errors
    finally:
        app.close()


def test_page_navigation_without_local_font(monkeypatch):
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    app = Workbench(root)

    def fail(exc):
        pytest.fail(str(exc))

    monkeypatch.setattr(app, "_error", fail)
    try:
        root.update()
        app.load_demo()
        app.plan()
        _wait(app)
        app.generate()
        _wait(app)
        assert app.after.slides[0].background == (247, 249, 253)
        assert app.page_label.get() == "1 / 6"
        assert "课程数据整理工具调研" in app.preview_labels[1]["text"]
        for i in range(2, 7):
            app.next_page.invoke()
            assert app.page_label.get() == f"{i} / 6"
        assert app.next_page.instate(["disabled"])
        app.back_page.invoke()
        assert app.page_label.get() == "5 / 6"
        app.show_overview()
        window = next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))
        choices = window.winfo_children()[0].winfo_children()
        assert len(choices) == 6
        choices[3].invoke()
        assert app.page_label.get() == "4 / 6"
    finally:
        app.close()


def test_workbench_template_font_and_save_into_existing_directory(tmp_path, monkeypatch):
    from tkinter import ttk
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from ppt_agent import workflow

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")

    seed = tmp_path / "环保组模板.pptx"
    template = Presentation()
    master = template.slide_masters[0]
    master.background.fill.solid()
    master.background.fill.fore_color.rgb = RGBColor(21, 99, 81)
    template.save(seed)
    directory = tmp_path / "项目成果"
    original = workflow.initialize(directory, seed, generated=True)
    old_db = original.database.read_bytes()
    export = directory / "本次提交.pptx"
    monkeypatch.setenv("PPT_AGENT_TEMPLATE_DIR", str(tmp_path / "template-workspace"))
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    monkeypatch.setattr("ppt_agent.app.filedialog.askdirectory", lambda **kwargs: str(directory))
    monkeypatch.setattr("ppt_agent.app.filedialog.asksaveasfilename", lambda **kwargs: str(export))
    monkeypatch.setattr("ppt_agent.dialogs.filedialog.askopenfilenames", lambda **kwargs: (str(seed),))
    monkeypatch.setattr("ppt_agent.fonts.locate_family", lambda _: None)
    app = Workbench(root)
    monkeypatch.setattr(app, "_error", lambda exc: pytest.fail(str(exc)))

    def descendants(widget):
        for child in widget.winfo_children():
            yield child
            yield from descendants(child)

    try:
        app.load_demo()
        app.plan()
        _wait(app)
        app.open_templates()
        _wait(app)
        window = next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))
        widgets = list(descendants(window))
        next(button for button in widgets if isinstance(button, ttk.Button) and button["text"] == "导入 PPT 模板…").invoke()
        _wait(app)
        next(widget for widget in widgets if isinstance(widget, tk.Listbox)).selection_set(0)
        next(button for button in widgets if isinstance(button, ttk.Button) and button["text"] == "采用所选模板").invoke()
        app.generate()
        _wait(app)
        assert app.after.slides[0].background == (21, 99, 81)
        app.choose_font()
        window = next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))
        widgets = list(descendants(window))
        next(widget for widget in widgets if isinstance(widget, ttk.Combobox)).set("Microsoft YaHei")
        next(button for button in widgets if isinstance(button, ttk.Button) and button["text"] == "应用字体").invoke()
        _wait(app)
        app.export_draft()
        _wait(app)
        assert inspect_deck(export).slides[0].shapes[0].font_families == ["Microsoft YaHei"]

        app.save_draft()
        _wait(app)
        assert app.store.root.parent == directory and app.store.root != directory
        assert original.database.read_bytes() == old_db
        assert str(app.store.root) in app.status.get()
    finally:
        app.close()


def test_modes_scan_template_folder_and_clear_api_configuration(tmp_path, monkeypatch):
    from tkinter import ttk
    from pptx import Presentation
    from ppt_agent.app import OFFLINE, ONLINE
    from ppt_agent.planner import ApiPlanner, ReplayPlanner
    from ppt_agent.schemas import Outline, OutlineItem

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    folder = tmp_path / "模板工作区"
    folder.mkdir()
    template = folder / "第一PPT模板 (1).PPTX"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[0])
    slide.shapes.title.text = "PowerPoint 材料正文"
    deck.save(template)
    monkeypatch.setenv("PPT_AGENT_TEMPLATE_DIR", str(tmp_path / "default"))
    monkeypatch.setenv("PPT_AGENT_PROVIDER", "deepseek")
    monkeypatch.setenv("DEEPSEEK_API_KEY", "not-automatically-restored")
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    monkeypatch.setattr("ppt_agent.dialogs.filedialog.askdirectory", lambda **kwargs: str(folder))
    app = Workbench(root)
    monkeypatch.setattr(app, "_error", lambda exc: pytest.fail(str(exc)))

    def descend(widget):
        for child in widget.winfo_children():
            yield child
            yield from descend(child)

    def dialog():
        return next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))

    def button(window, title):
        return next(child for child in descend(window) if isinstance(child, ttk.Button) and child["text"] == title)

    try:
        assert app.mode.get() == OFFLINE and app.demo_button.winfo_manager()
        assert not app.vision_button.winfo_manager() and app.generate_button.instate(["disabled"])
        app.demo_button.invoke()
        app.plan_button.invoke()
        _wait(app)
        app.open_templates()
        _wait(app)
        window = dialog()
        assert not any(isinstance(child, ttk.Checkbutton) for child in descend(window))
        button(window, "选择模板工作区…").invoke()
        _wait(app)
        matches = next(child for child in descend(window) if isinstance(child, tk.Listbox))
        from ppt_agent.dialogs import TemplateDialog, UNCATEGORIZED
        category = next(child for child in descend(window) if isinstance(child, ttk.Combobox))
        assert category.get() == TemplateDialog.PICK_CATEGORY and not matches.size()
        category.current(list(category["values"]).index(UNCATEGORIZED))
        category.event_generate("<<ComboboxSelected>>")
        _wait(app)
        assert "第一PPT模板 (1)" in matches.get(0)
        matches.selection_set(0)
        button(window, "采用所选模板").invoke()
        assert app.selected_template[0] == folder
        assert app.outline is None and app.generate_button.instate(["disabled"])

        # Adopting a native template starts a new DeepSeek plan. The built-in
        # flow still lets users run the original offline demo.
        app.set_template(None, None)
        app.plan_button.invoke()
        _wait(app)
        app.generate_button.invoke()
        _wait(app)
        assert len(inspect_deck(app.draft).slides) == 6
        app.open_images()
        window = dialog()
        assert not button(window, "搜索境内图片").master.winfo_manager()
        window.destroy()

        app.model_settings.invoke()
        window = dialog()
        button(window, "从环境变量载入").invoke()
        assert app.mode.get() == ONLINE and isinstance(app._planner(), ApiPlanner)
        assert app.api_banner.winfo_manager() and "API 配置已应用" in app.api_notice.get()
        assert "not-automatically-restored" not in app.api_notice.get()
        assert app.vision_button.winfo_manager() and not app.demo_button.winfo_manager()
        assert app.outline is None and app.generate_button.instate(["disabled"])

        def outline_only(self, step, instructions, context, schema):
            assert step == "outline" and schema is Outline
            assert any(row["text"] == "PowerPoint 材料正文" for row in context["sources"][0]["lines"])
            return Outline(slides=[OutlineItem(title=f"小节 {i}", message="概要") for i in range(6)])

        monkeypatch.setattr(ApiPlanner, "ask", outline_only)
        app._set_materials([template])
        monkeypatch.setattr(app, "_confirm_page_count", lambda counts, native: "6")
        app.plan_button.invoke()
        _wait(app)
        assert not app.generate_button.instate(["disabled"])
        app.open_images()
        window = dialog()
        assert button(window, "搜索境内图片").master.winfo_manager()
        assert button(window, "按大纲推荐并搜索").winfo_manager()
        window.destroy()
        app.open_templates()
        _wait(app)
        window = dialog()
        assert any(isinstance(child, ttk.Checkbutton) for child in descend(window))
        window.destroy()

        app.model_settings.invoke()
        window = dialog()
        key_entry = next(child for child in descend(window) if isinstance(child, ttk.Entry) and child["show"] == "*")
        assert key_entry.get() == ""
        button(window, "清除 API 配置").invoke()
        assert app.mode.get() == OFFLINE and app.online_planner is None and app.outline is None
        assert not app.api_banner.winfo_manager()
        assert isinstance(app._planner(), ReplayPlanner)
        app.mode.set(ONLINE)
        assert app.plan_button.instate(["disabled"])
        with pytest.raises(ValueError, match="应用在线 API 配置"):
            app._planner()
    finally:
        app.close()


def test_one_click_example_generates_offline_candidate_with_export_guidance(monkeypatch):
    from ppt_agent.mcp_tools import ToolError

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)

    def no_tools(_):
        raise ToolError("使用本地后备路径")

    monkeypatch.setattr("ppt_agent.app.call_tools", no_tools)
    app = Workbench(root)
    monkeypatch.setattr(app, "_error", lambda exc: pytest.fail(str(exc)))
    try:
        app.example_button.invoke()
        _wait(app)
        assert app.status.get() == "预制示例已打开"
        assert len(app.after.slides) == 6 and app.images
        assert "小庆资源库16" in app.report.get("1.0", "end")
        assert any(shape.text == "校园项目经历与岗位匹配" for shape in app.after.slides[0].shapes)
    finally:
        app.close()


def test_workbench_uses_docx_and_replay_in_separate_modes(monkeypatch, tmp_path):
    import json
    from docx import Document
    from ppt_agent.app import OFFLINE, ONLINE
    from ppt_agent.local_planner import LocalPlanner
    from ppt_agent.planner import ApiPlanner
    from ppt_agent.mcp_tools import ToolError

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    document = tmp_path / "校园调研.docx"
    doc = Document()
    doc.add_paragraph("实验组完成 27 项调查。")
    doc.save(document)
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    monkeypatch.setattr("ppt_agent.app.filedialog.askopenfilenames", lambda **kwargs: (str(document),))

    def no_tools(_):
        raise ToolError("测试本地模式")

    monkeypatch.setattr("ppt_agent.app.call_tools", no_tools)
    app = Workbench(root)
    errors = []
    monkeypatch.setattr(app, "_error", errors.append)
    try:
        app.load_demo()
        app.choose_materials()
        _wait(app)
        assert app.mode.get() == OFFLINE and app.brief_vars["topic"].get() == "校园调研"
        app.plan()
        assert "在线模型" in str(errors.pop())
        monkeypatch.setattr(ApiPlanner, "ask", lambda self, *args: LocalPlanner().ask(*args))
        app.set_online_model(ApiPlanner("https://api.deepseek.com", "deepseek-flash", "fake-test-key"))
        app.plan()
        _wait(app)
        app.generate()
        _wait(app)
        assert not errors and len(app.after.slides) == 6
        assert "27 项调查" in app.after.slides[1].shapes[1].text
        old_replay = app.replay_file.get()
        monkeypatch.setattr("ppt_agent.app.filedialog.askopenfilename", lambda **kwargs: str(document))
        app.choose_replay()
        assert "选择材料" in str(errors.pop()) and app.replay_file.get() == old_replay and app.mode.get() == ONLINE

        custom = tmp_path / "我的回放.json"
        deck = {"slides": [{"layout": "cover" if i == 0 else "bullets", "title": f"回放 {i}", "body": ["已录制"]}
                           for i in range(4)]}
        outline = {"slides": [{"title": slide["title"], "message": "已录制"} for slide in deck["slides"]]}
        custom.write_text(json.dumps({"outline": [outline], "deck": [deck]}, ensure_ascii=False), encoding="utf-8-sig")
        monkeypatch.setattr("ppt_agent.app.filedialog.askopenfilename", lambda **kwargs: str(custom))
        app.choose_replay()
        assert app.mode.get() == OFFLINE and app.brief_vars["slide_count"].get() == "4"
        app.choose_materials()
        _wait(app)
        assert app.mode.get() == OFFLINE and app.replay_file.get() == str(custom)
        app.plan()
        _wait(app)
        app.generate()
        _wait(app)
        assert not errors and len(app.after.slides) == 4
        assert app.after.slides[0].shapes[0].text == "回放 0"
    finally:
        app.close()


def test_workbench_picture_edit_reports_selection_and_permission_then_stages(monkeypatch, tmp_path):
    from io import BytesIO
    from PIL import Image
    from pptx import Presentation
    from pptx.util import Inches
    from ppt_agent import workflow
    from ppt_agent.template_design import ART_PREFIX

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    original = tmp_path / "原件.pptx"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = "封面"
    stream = BytesIO()
    Image.new("RGB", (20, 30), (12, 32, 90)).save(stream, "PNG")
    stream.seek(0)
    photo = slide.shapes.add_picture(stream, Inches(7), 0, width=Inches(3), height=deck.slide_height)
    photo.name = ART_PREFIX + "图片 6"
    deck.save(original)
    store = workflow.initialize(tmp_path / "project", original, generated=True)
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    monkeypatch.setattr("ppt_agent.app.filedialog.askdirectory", lambda **kwargs: str(store.root))
    app = Workbench(root)
    errors = []
    monkeypatch.setattr(app, "_error", errors.append)
    try:
        app.open_project()
        _wait(app)
        app.edit_text.insert("1.0", "将图片放大")
        app.objects.selection_set(0)
        app.edit_button.invoke()
        assert "标有「图片」" in str(errors.pop())
        app.objects.selection_clear(0)
        app.objects.selection_set(1)
        app.edit_button.invoke()
        assert "勾选" in str(errors.pop())
        app.geometry_allowed.set(True)
        app.edit_button.invoke()
        _wait(app)
        assert not errors and app.run_id
        assert app.after.slides[0].shapes[1].bounds_emu[2] == round(photo.width * 1.2)
        assert store.active()[0].path.read_bytes() == original.read_bytes()
        app.confirm()
        _wait(app)
        assert inspect_deck(store.active()[0].path).slides[0].shapes[1].bounds_emu[2] > photo.width
        app.checkout(undo=True)
        _wait(app)
        assert store.active()[0].path.read_bytes() == original.read_bytes()
    finally:
        app.close()


def test_unsaved_draft_lists_images_and_saves_edit_history(monkeypatch, tmp_path):
    from io import BytesIO
    from PIL import Image
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from ppt_agent.media import Illustration
    from ppt_agent.mcp_tools import ToolError
    from ppt_agent.templates import TemplateLibrary

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    monkeypatch.setattr("ppt_agent.app.filedialog.askdirectory", lambda **kwargs: str(tmp_path))

    def local_tools(_):
        raise ToolError("使用本地检索")

    monkeypatch.setattr("ppt_agent.app.call_tools", local_tools)
    app = Workbench(root)
    errors = []
    monkeypatch.setattr(app, "_error", errors.append)
    try:
        app.load_demo()
        app.plan()
        _wait(app)
        sample = BytesIO()
        Image.new("RGB", (200, 100), (30, 90, 145)).save(sample, "PNG")
        app.set_illustration(1, Illustration(sample.getvalue(), "封面图片"))
        app.generate()
        _wait(app)
        assert not errors and app.store is None and app.draft.is_file()
        app.tabs.select(app.project_tab)
        app.turn_page(3)
        assert "没有独立图片" in app.object_hint.get()
        assert any("图表" in label for label in app.objects.get(0, "end"))
        app.turn_page(-3)
        position = next(i for i, label in enumerate(app.objects.get(0, "end")) if " · 图片 · " in label)
        original_width = app.after.slides[0].shapes[position].bounds_emu[2]
        app.objects.selection_set(position)
        app.geometry_allowed.set(True)
        app.edit_text.insert("1.0", "将图片缩小到 80%")
        app.edit_button.invoke()
        _wait(app)
        assert not errors and app.session_project and app.run_id
        assert app.after.slides[0].shapes[position].bounds_emu[2] == round(original_width * .8)
        app.confirm()
        _wait(app)
        assert len(app.store.status()["versions"]) == 2
        app.save_draft()
        _wait(app)
        assert not errors and not app.session_project and len(app.store.status()["versions"]) == 2
        assert app.store.root.parent == tmp_path
        app.checkout(undo=True)
        _wait(app)
        assert app.before.slides[0].shapes[position].bounds_emu[2] == original_width
        style = tmp_path / "浅色课堂.pptx"
        template = Presentation()
        sample_slide = template.slides.add_slide(template.slide_layouts[6])
        sample_slide.background.fill.solid()
        sample_slide.background.fill.fore_color.rgb = RGBColor(231, 241, 249)
        template.save(style)
        library = TemplateLibrary(tmp_path / "template-library")
        entry = library.import_file(style)
        app._stage_document_template(library.root, entry)
        _wait(app)
        assert not errors and app.run_id and "浅色课堂" in app.report.get("1.0", "end")
        assert app.after.slides[0].background == (231, 241, 249)
    finally:
        app.close()


def test_external_chart_can_be_selected_highlighted_resized_and_updated(monkeypatch, tmp_path):
    from PIL import ImageTk
    from tkinter import ttk
    from ppt_agent import workflow
    from ppt_agent.pptx_io import build_deck
    from ppt_agent.schemas import DeckSpec
    from ppt_agent.sources import load_sources

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"无可用 Tk 显示：{exc}")
    sources = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    original = build_deck(DeckSpec.model_validate_json((FIXTURES / "deck.json").read_bytes()), sources, tmp_path / "draft.pptx")
    store = workflow.initialize(tmp_path / "external", original, generated=False)
    monkeypatch.setattr("ppt_agent.app.discover_font", lambda: None)
    monkeypatch.setattr("ppt_agent.app.filedialog.askdirectory", lambda **_: str(store.root))
    monkeypatch.setattr("ppt_agent.app.filedialog.askopenfilename", lambda **_: str(FIXTURES / "survey_v2.csv"))
    app = Workbench(root)
    errors = []
    monkeypatch.setattr(app, "_error", errors.append)
    blue = (8, 115, 223)

    def marked(image):
        raster = ImageTk.getimage(image).convert("RGB")
        return any(color == blue for _, color in raster.getcolors(raster.width * raster.height))

    try:
        app.open_project()
        _wait(app)
        app.turn_page(3)
        assert not marked(app.images[0])
        row = next(i for i, label in enumerate(app.objects.get(0, "end")) if " · 图表 · " in label)
        assert app.objects.get(row).startswith("▥")
        app.objects.selection_set(row)
        app.objects.event_generate("<<ListboxSelect>>")
        root.update()
        assert marked(app.images[0]) and not app.chart_data_button.instate(["disabled"])
        layout = ttk.Style(root).layout("Agent.TCheckbutton")
        assert len(layout) == 1
        assert [name for name, _ in layout[0][1]["children"]] == ["Checkbutton.label"]
        images = tuple(str(value) for value in app.geometry_check.cget("image"))
        empty, checked, disabled_empty, disabled_checked = map(str, app.geometry_check.marks)
        assert images == (empty, "disabled selected", disabled_checked, "disabled", disabled_empty, "selected", checked)
        app.geometry_check.invoke()
        assert app.geometry_allowed.get() and app.geometry_check.instate(["selected"])
        bounds = app.before.slides[3].shapes[row].bounds_emu
        app.edit_text.insert("1.0", "将图表缩小50%")
        app.edit_button.invoke()
        _wait(app)
        assert not errors and all(marked(image) for image in app.images)
        assert app.after.slides[3].shapes[row].bounds_emu[2:] == tuple(round(value * .5) for value in bounds[2:])
        app.confirm_button.invoke()
        _wait(app)
        assert app.pages.current() == 3 and app.objects.curselection() == (row,)
        app.chart_data_button.invoke()
        _wait(app)
        dialog = next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))
        frame = dialog.winfo_children()[0]
        button = next(child for child in frame.winfo_children() if isinstance(child, ttk.Button))
        button.invoke()
        _wait(app)
        assert not errors and app.after.slides[3].shapes[row].chart_series.values == [14, 9, 7]
        app.discard_button.invoke()
        _wait(app)
        app.turn_page(-1)
        assert not app.objects.curselection() and not marked(app.images[0])
        assert app.chart_data_button.instate(["disabled"])
    finally:
        app.close()
