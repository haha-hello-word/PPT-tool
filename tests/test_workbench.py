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
    try:
        root.update()
        app.load_demo()
        app.plan()
        _wait(app)
        assert "大纲待确认" in app.status.get()
        app.generate()
        _wait(app)
        assert app.after and len(app.after.slides) == 6 and app.images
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
        app.set_theme("自动匹配", "节能减排")
        app.generate()
        _wait(app)
        assert app.after.slides[0].background == (25, 91, 60)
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
