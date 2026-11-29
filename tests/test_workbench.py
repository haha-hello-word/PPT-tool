from pathlib import Path
from time import monotonic, sleep
import tkinter as tk

import pytest

from ppt_agent.app import FIXTURES, Workbench
from ppt_agent.pptx_io import inspect_deck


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
