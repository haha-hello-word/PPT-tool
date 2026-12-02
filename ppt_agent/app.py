"""Tkinter workbench for planning, editing, and versioned PPTX export."""

from argparse import ArgumentParser
from concurrent.futures import ThreadPoolExecutor
import os
from pathlib import Path
from queue import Empty, SimpleQueue
from tempfile import TemporaryDirectory
from time import monotonic
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk
from uuid import uuid4

from PIL import Image, ImageDraw, ImageTk

from ppt_agent import template_agents, workflow
from ppt_agent.dialogs import (
    ChoiceCheckbutton, ImageDialog, TemplateDialog, open_chart_data_dialog, open_font_dialog, open_model_dialog, open_theme_dialog,
)
from ppt_agent.fonts import discover_font, family_name, select_index
from ppt_agent.local_edits import ObjectScale, TextScale, explicit_edit, picture_move
from ppt_agent.local_planner import LocalPlanner
from ppt_agent.mcp_tools import ToolError, call_tools
from ppt_agent.retrieval import rank_passages
from ppt_agent.planner import ApiPlanner, ReplayPlanner
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.qa import highlight_selection, make_preview
from ppt_agent.schemas import Brief, ChartBinding, CheckReport, EditScope, GEOMETRY_FIELDS, ObjectRef, Outline
from ppt_agent.sources import SOURCE_FILETYPES, csv_columns, load_sources, planning_context
from ppt_agent.templates import TemplateLibrary
from ppt_agent.template_catalog import PILOT_LIBRARY, PILOT_OUTPUT
from ppt_agent.themes import THEMES, recommend_theme
from ppt_agent.versions import VersionStore
from ppt_agent.web_research import research_topic


FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"
DEMO_REPLAY = FIXTURES / "agent_replay.json"
DEMO_SOURCES = (FIXTURES / "notes.md", FIXTURES / "survey_v1.csv")
DEMO_TOPIC = "课程数据整理工具调研"
GENERATED = "本工具文稿"
EXTERNAL = "外部文稿"
OFFLINE = "离线回放"
LOCAL = "本地生成"
ONLINE = "在线模型"
OBJECT_LABELS = {"text": ("▤", "文字"), "picture": ("▣", "图片"), "chart": ("▥", "图表"), "other": ("◇", "图形")}


class Workbench:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title("PPT Agent 3.0")
        root.geometry("1350x800")
        root.minsize(980, 680)
        root.protocol("WM_DELETE_WINDOW", self.close)
        self._configure_style()
        self.executor = ThreadPoolExecutor(max_workers=1)
        self.temp = TemporaryDirectory(prefix="ppt-agent-")
        self.busy = False
        self.paths: list[Path] = []
        self.store: VersionStore | None = None
        self.draft: Path | None = None
        self.outline = None
        self.template_job = None
        self.presentation_examples = ()
        self.run_id: str | None = None
        self.can_undo = False
        self.document_generated = True
        self.before = self.after = None
        self.images = []
        self.preview_rasters = [None, None]
        self.rendered_pages = ({}, {})
        self.picture_drag = None
        self.drag_image = None
        self.history_ids = {}

        self.mode = tk.StringVar(value=OFFLINE)
        self._active_mode = OFFLINE
        self.mode_note = tk.StringVar()
        self.api_notice = tk.StringVar()
        self.replay_file = tk.StringVar(value=str(DEMO_REPLAY))
        selected_font = discover_font()
        self.font_path = tk.StringVar(value=str(selected_font[0]) if selected_font else "")
        self.font_index = tk.StringVar(value=str(selected_font[1]) if selected_font else "0")
        self.online_planner = None
        self.font_override = None
        self.font_label = tk.StringVar(value="文稿字体…")
        self.template_directory = Path(os.environ.get(
            "PPT_AGENT_TEMPLATE_DIR", str(PILOT_LIBRARY),
        ))
        self.selected_template = None
        self.template_choice_made = False
        self.template_label = tk.StringVar(value="尚未选择模板")
        self.template_hint = tk.StringVar(value="填写主题和受众后，可推荐模板分类。")
        self.read_pictures = tk.BooleanVar(value=False)
        self.use_web = tk.BooleanVar(value=False)
        self.theme_choice = tk.StringVar(value="自动匹配")
        self.theme_keyword = tk.StringVar()
        self.theme_status = tk.StringVar(value="自动匹配")
        self.effective_theme = None
        self.illustrations = {}
        self.page_label = tk.StringVar(value="0 / 0")
        self.status = tk.StringVar(value="可加载问卷样例，或选择材料和模型")
        self.elapsed = tk.StringVar()
        self.preview_mode = tk.StringVar(value="还没有预览")
        self.materials = tk.StringVar(value="尚未选择材料")
        self.project_label = tk.StringVar(value="尚未打开项目")
        self.geometry_allowed = tk.BooleanVar(value=False)
        self._build()
        self.mode.trace_add("write", self._mode_changed)
        for field_name in ("topic", "audience"):
            self.brief_vars[field_name].trace_add("write", self._brief_fields_changed)
        self._sync_controls()

    def _configure_style(self):
        families = set(tkfont.families(self.root))
        for family in ("Noto Sans CJK SC", "Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC"):
            if family in families:
                for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont", "TkCaptionFont"):
                    tkfont.nametofont(name, root=self.root).configure(family=family, size=10)
                break
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("Primary.TButton", foreground="white", background="#225786", padding=(8, 5))
        style.map("Primary.TButton", background=[("disabled", "#e4e9ef"), ("active", "#174674")],
                  foreground=[("disabled", "#657182"), ("!disabled", "white")])
        self.template_action_font = tkfont.nametofont("TkDefaultFont", root=self.root).copy()
        self.template_action_font.configure(size=11, weight="bold")
        for name in ("Template.TButton", "Template.Primary.TButton"):
            style.configure(name, font=self.template_action_font, padding=(10, 9))
        style.configure("TButton", padding=(6, 4))
        style.configure("ApiNotice.TLabel", background="#e3f5ea", foreground="#155838", padding=(10, 6))
        style.layout("Agent.TCheckbutton", [("Checkbutton.padding", {"sticky": "nswe", "children": [
            ("Checkbutton.label", {"sticky": "w"}),
        ]})])
        style.configure("Agent.TCheckbutton", padding=(2, 3))
        style.map("Agent.TCheckbutton", foreground=[("disabled", "#868686"), ("focus", "#0b5394")])

    def _build(self):
        toolbar = ttk.Frame(self.root, padding=10)
        toolbar.pack(fill="x")
        ttk.Label(toolbar, text="模式").pack(side="left")
        self.mode_picker = ttk.Combobox(toolbar, textvariable=self.mode, values=(OFFLINE, LOCAL, ONLINE),
                                        state="readonly", width=9)
        self.mode_picker.pack(side="left", padx=5)
        self.model_settings = ttk.Button(toolbar, text="模型设置…", command=lambda: open_model_dialog(self))
        self.model_settings.pack(side="left")
        self.mode_actions = ttk.Frame(toolbar)
        self.mode_actions.pack(side="left")
        self.replay_button = ttk.Button(self.mode_actions, text="回放文件…", command=self.choose_replay)
        self.clear_model_button = ttk.Button(self.mode_actions, text="清除 API", command=self.clear_online_model)
        ttk.Button(toolbar, text="Agent 能力", command=self.show_capabilities).pack(side="left", padx=4)
        self.example_button = ttk.Button(toolbar, text="一键示例", command=self.run_example)
        self.example_button.pack(side="left")
        ttk.Button(toolbar, textvariable=self.font_label, command=self.choose_font).pack(side="left", padx=6)
        self.material_button = ttk.Button(toolbar, text="选择材料", command=self.choose_materials)
        self.material_button.pack(side="left", padx=(12, 4))
        ttk.Label(toolbar, textvariable=self.materials, width=38).pack(side="left")

        self.api_banner = ttk.Label(self.root, textvariable=self.api_notice, style="ApiNotice.TLabel")

        panes = ttk.Panedwindow(self.root, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=10)
        self.panes = panes
        self.tabs = ttk.Notebook(panes)
        panes.add(self.tabs, weight=0)
        self.generation = ttk.Frame(self.tabs, padding=10)
        self.project_tab = ttk.Frame(self.tabs, padding=10)
        self.tabs.add(self.generation, text="生成")
        self.tabs.add(self.project_tab, text="改稿与版本")
        self._build_generation()
        self._build_project()

        view = ttk.Frame(panes, padding=8)
        panes.add(view, weight=1)
        navigation = ttk.Frame(view)
        navigation.pack(fill="x")
        ttk.Label(navigation, text="页面").pack(side="left")
        self.pages = ttk.Combobox(navigation, state="readonly", width=7)
        self.pages.pack(side="left", padx=5)
        self.pages.bind("<<ComboboxSelected>>", lambda _: self.refresh_view())
        self.back_page = ttk.Button(navigation, text="上一页", command=lambda: self.turn_page(-1))
        self.next_page = ttk.Button(navigation, text="下一页", command=lambda: self.turn_page(1))
        self.back_page.pack(side="left", padx=(4, 2))
        ttk.Label(navigation, textvariable=self.page_label, width=7, anchor="center").pack(side="left")
        self.next_page.pack(side="left", padx=2)
        self.overview = ttk.Button(navigation, text="页面总览", command=self.show_overview)
        self.overview.pack(side="left", padx=8)
        ttk.Label(navigation, textvariable=self.preview_mode).pack(side="left")
        for button in (self.back_page, self.next_page, self.overview):
            button.state(["disabled"])
        self.root.bind("<Prior>", lambda _: self.turn_page(-1))
        self.root.bind("<Next>", lambda _: self.turn_page(1))
        preview_area = ttk.Frame(view)
        preview_area.pack(fill="x", pady=10)
        self.preview_labels = []
        self.preview_holders = []
        for column, label in enumerate(("当前文稿或原版", "候选版本")):
            holder = ttk.Labelframe(preview_area, text=label, padding=4, height=265, width=160)
            holder.grid(row=0, column=column, sticky="nsew", padx=3)
            preview_area.columnconfigure(column, weight=1, uniform="preview")
            holder.pack_propagate(False)
            item = ttk.Label(holder, anchor="center")
            item.pack(fill="both", expand=True)
            item.bind("<ButtonPress-1>", lambda event, side=column: self._start_picture_drag(event, side))
            item.bind("<B1-Motion>", self._preview_picture_drag)
            item.bind("<ButtonRelease-1>", self._finish_picture_drag)
            self.preview_labels.append(item)
            self.preview_holders.append(holder)
        preview_area.bind("<Configure>", lambda _: self.draw_previews())
        ttk.Label(view, text="改动与检查结果").pack(anchor="w", pady=(10, 2))
        self.report = tk.Text(view, height=12, width=48, wrap="word", state="disabled")
        self.report.pack(fill="both", expand=True)
        footer = ttk.Frame(self.root, padding=(10, 6))
        footer.pack(side="bottom", fill="x", before=panes)
        footer.columnconfigure(0, weight=1)
        ttk.Label(footer, textvariable=self.status).grid(row=0, column=0, sticky="ew")
        self.progress_box = ttk.Frame(footer)
        self.progress_box.grid(row=0, column=1, sticky="e", padx=(10, 0))
        self.progress_box.grid_remove()
        self.progress_bar = ttk.Progressbar(self.progress_box, mode="indeterminate", length=110)
        self.progress_bar.pack(side="left", padx=(0, 8))
        ttk.Label(self.progress_box, textvariable=self.elapsed).pack(side="right")

    def _build_generation(self):
        tab = self.generation
        save_actions = ttk.Frame(tab)
        save_actions.pack(side="bottom", fill="x", pady=(6, 0))
        self.save_button = ttk.Button(save_actions, text="保存为项目…", command=self.save_draft)
        self.save_button.pack(side="left", fill="x", expand=True)
        self.export_button = ttk.Button(save_actions, text="直接导出 PPTX…", command=self.export_draft)
        self.export_button.pack(side="left", fill="x", expand=True, padx=(3, 0))
        self.generate_button = ttk.Button(tab, text="确认大纲并生成候选 PPT", command=self.generate)
        self.generate_button.pack(side="bottom", fill="x", pady=(4, 2))
        ttk.Label(tab, textvariable=self.mode_note, wraplength=290).pack(anchor="w", pady=(0, 6))
        self.brief_vars = {}
        for key, label, default in (("topic", "主题", ""), ("audience", "受众", "课程老师和同学")):
            ttk.Label(tab, text=label).pack(anchor="w")
            var = tk.StringVar(value=default)
            self.brief_vars[key] = var
            ttk.Entry(tab, textvariable=var, width=33).pack(fill="x", pady=(0, 6))
        templates = ttk.Frame(tab)
        templates.pack(fill="x", pady=(3, 8))
        self.template_button = ttk.Button(templates, text="选择或导入模板…", command=self.open_templates,
                                          style="Template.TButton")
        self.template_button.pack(fill="x")
        ttk.Label(templates, textvariable=self.template_label, wraplength=295).pack(anchor="w", pady=(4, 0))
        ttk.Label(templates, textvariable=self.template_hint, wraplength=295).pack(anchor="w")
        timing = ttk.Frame(tab)
        timing.pack(fill="x", pady=(0, 3))
        for column, (key, label, default) in enumerate(
            (("minutes", "时长（分钟）", "5"), ("slide_count", "页数（可填自动）", "6")),
        ):
            timing.columnconfigure(column, weight=1, uniform="timing")
            ttk.Label(timing, text=label).grid(row=0, column=column, sticky="w", padx=(0, 5))
            var = tk.StringVar(value=default)
            self.brief_vars[key] = var
            ttk.Entry(timing, textvariable=var, width=13).grid(row=1, column=column, sticky="ew", padx=(0, 5))
        options = ttk.Frame(tab)
        options.pack(fill="x", pady=(2, 6))
        ttk.Button(options, text="风格…", command=lambda: open_theme_dialog(self)).pack(side="left")
        ttk.Button(options, text="配图…", command=self.open_images).pack(side="left", padx=4)
        ttk.Label(options, textvariable=self.theme_status).pack(side="left", padx=4)
        mode_options = ttk.Frame(tab)
        mode_options.pack(fill="x")
        self.demo_button = ttk.Button(mode_options, text="加载问卷演示材料", command=self.load_demo)
        self.vision_button = ChoiceCheckbutton(mode_options, text="在线识别所选图片内容", variable=self.read_pictures)
        self.research_button = ChoiceCheckbutton(tab, text="联网补充资料与演示参考", variable=self.use_web)
        self.plan_button = ttk.Button(tab, text="生成大纲", command=self.plan)
        self.plan_button.pack(fill="x", pady=2)
        outline_frame = ttk.Frame(tab)
        outline_frame.pack(fill="both", expand=True, pady=6)
        scroll = ttk.Scrollbar(outline_frame)
        scroll.pack(side="right", fill="y")
        self.outline_view = tk.Text(outline_frame, width=31, height=4, wrap="word", state="disabled",
                                    yscrollcommand=scroll.set)
        self.outline_view.pack(side="left", fill="both", expand=True)
        scroll.configure(command=self.outline_view.yview)
        self.outline_view.bind("<Double-1>", self.jump_from_outline)

    def _build_project(self):
        tab = self.project_tab
        ttk.Label(tab, textvariable=self.project_label, width=33).pack(fill="x")
        actions = ttk.Frame(tab)
        actions.pack(fill="x", pady=5)
        ttk.Button(actions, text="打开项目", command=self.open_project).pack(side="left")
        ttk.Button(actions, text="导入外部 PPTX", command=self.import_pptx).pack(side="left", padx=4)
        self.apply_template_button = ttk.Button(actions, text="套用模板…", command=self.apply_template_to_document)
        self.apply_template_button.pack(side="left")
        self.object_hint = tk.StringVar(value="生成草稿或打开项目后可选择当前页对象。")
        ttk.Label(tab, textvariable=self.object_hint, wraplength=305).pack(anchor="w", pady=(0, 4))
        ttk.Label(tab, text="允许修改的当前页对象（可多选）").pack(anchor="w")
        self.objects = tk.Listbox(tab, height=5, width=32, selectmode="extended", exportselection=False)
        self.objects.pack(fill="x", pady=3)
        self.objects.bind("<<ListboxSelect>>", lambda _: self._selection_changed())
        edit_options = ttk.Frame(tab)
        edit_options.pack(fill="x", pady=(0, 4))
        self.geometry_check = ChoiceCheckbutton(edit_options, text="允许所选对象移动或缩放", variable=self.geometry_allowed)
        self.geometry_check.pack(side="left")
        self.chart_data_button = ttk.Button(edit_options, text="更新图表数据…", command=self.choose_chart_data)
        self.chart_data_button.pack(side="right")
        ttk.Label(tab, text="改稿指令").pack(anchor="w")
        self.edit_text = tk.Text(tab, width=30, height=3, wrap="word")
        self.edit_text.pack(fill="x", pady=(2, 5))
        ttk.Label(tab, text="例如：将图片移至右上角，或将字号设为 32 pt",
                  wraplength=300).pack(anchor="w", pady=(0, 5))
        self.edit_button = ttk.Button(tab, text="生成改稿候选", command=self.edit, style="Primary.TButton")
        self.edit_button.pack(fill="x")
        pending_row = ttk.Frame(tab)
        pending_row.pack(fill="x", pady=(8, 2))
        ttk.Label(pending_row, text="待确认候选").pack(side="left", padx=(0, 6))
        self.pending = ttk.Combobox(pending_row, state="readonly", width=20)
        self.pending.pack(side="left", fill="x", expand=True)
        self.pending.bind("<<ComboboxSelected>>", lambda _: self.restore_candidate())
        choices = ttk.Frame(tab)
        choices.pack(fill="x")
        self.confirm_button = ttk.Button(choices, text="确认候选", command=self.confirm)
        self.confirm_button.pack(side="left")
        self.discard_button = ttk.Button(choices, text="放弃候选", command=self.discard)
        self.discard_button.pack(side="left", padx=4)
        ttk.Separator(tab).pack(fill="x", pady=7)
        history_row = ttk.Frame(tab)
        history_row.pack(fill="x", pady=3)
        ttk.Label(history_row, text="历史版本").pack(side="left", padx=(0, 6))
        self.history = ttk.Combobox(history_row, state="readonly", width=20)
        self.history.pack(side="left", fill="x", expand=True)
        version_actions = ttk.Frame(tab)
        version_actions.pack(fill="x")
        self.switch_button = ttk.Button(version_actions, text="切换版本", command=self.checkout)
        self.switch_button.pack(side="left")
        self.undo_button = ttk.Button(version_actions, text="撤销", command=lambda: self.checkout(undo=True))
        self.undo_button.pack(side="left", padx=4)
        self.project_export_button = ttk.Button(tab, text="导出当前 PPTX", command=self.export)
        self.project_export_button.pack(fill="x", pady=6)

    def _text(self, widget, text):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.insert("1.0", text)
        widget.configure(state="disabled")

    def _error(self, exc):
        self.status.set("操作暂停，请查看原因")
        detail = str(exc)
        if self.online_planner and self.online_planner.contains_key(detail):
            detail = "操作未完成。为保护当前 API 密钥，详细错误已隐藏。"
        messagebox.showerror("PPT Agent", detail, parent=self.root)

    def _submit(self, label, work, done, *, progress=None):
        if self.busy:
            return
        self.busy = True
        self.status.set(label)
        self.elapsed.set("已用 0 秒")
        self.progress_box.grid()
        self.progress_bar.start(70)
        self._sync_controls()
        future = self.executor.submit(work)
        self.root.after(65, self._poll, future, done, monotonic(), progress)

    def _poll(self, future, done, started, progress):
        if progress is not None:
            try:
                while True:
                    self.status.set(progress.get_nowait())
            except Empty:
                pass
        seconds = int(monotonic() - started)
        self.elapsed.set(f"已用 {seconds // 60} 分 {seconds % 60:02d} 秒" if seconds >= 60 else f"已用 {seconds} 秒")
        if not future.done():
            self.root.after(100, self._poll, future, done, started, progress)
            return
        self.busy = False
        self.progress_bar.stop()
        self.progress_box.grid_remove()
        try:
            done(future.result())
        except Exception as exc:
            self._error(exc)
        finally:
            self._sync_controls()

    @property
    def is_online(self):
        return self.mode.get() == ONLINE

    @property
    def online_ready(self):
        return self.is_online and self.online_planner is not None

    @property
    def uses_demo_replay(self):
        return self.mode.get() == OFFLINE and Path(self.replay_file.get()).resolve() == DEMO_REPLAY.resolve()

    def guard_credentials(self, *values):
        if self.online_planner and self.online_planner.contains_key(values):
            raise ValueError("内容包含当前 API 密钥。请移除后重试。")

    @property
    def session_project(self):
        return self.store is not None and self.store.root.is_relative_to(Path(self.temp.name).resolve())

    def _invalidate_outline(self):
        self.outline = None
        self.template_job = None
        self.presentation_examples = ()
        self.illustrations.clear()
        self._text(self.outline_view, "")

    def _mode_changed(self, *_):
        if self.mode.get() != self._active_mode:
            self._active_mode = self.mode.get()
            self.read_pictures.set(False)
            self._invalidate_outline()
            self.status.set("已切换模式，可重新生成大纲")
        self._sync_controls()

    def _brief_fields_changed(self, *_):
        self._sync_controls()

    def _sync_controls(self):
        if self.is_online:
            self.replay_button.pack_forget()
            self.demo_button.pack_forget()
            self.clear_model_button.pack(side="left")
            self.vision_button.pack(anchor="w", pady=2)
            self.mode_note.set("在线模式可使用自己的材料。" if self.online_ready
                               else "请在「模型设置…」配置 API，再用自己的材料生成。")
        else:
            self.clear_model_button.pack_forget()
            self.vision_button.pack_forget()
            self.replay_button.pack(side="left")
            self.demo_button.pack(fill="x", pady=2)
            if self.mode.get() == LOCAL:
                self.mode_note.set("本地生成从所选材料提取内容，无需 API。")
            else:
                self.mode_note.set(f"离线回放：{Path(self.replay_file.get()).name}")
        if self.online_ready:
            self.api_banner.pack(fill="x", padx=10, pady=(0, 8), before=self.panes)
        else:
            self.api_banner.pack_forget()
        ready = not self.busy and (not self.is_online or self.online_ready)
        can_save = not self.busy and self.draft is not None
        can_export = not self.busy and (self.draft is not None or self.store is not None)
        brief_ready = all(self.brief_vars[name].get().strip() for name in ("topic", "audience"))
        if not brief_ready:
            self.template_hint.set("填写主题和受众后，可推荐模板分类。")
        elif not self.template_choice_made:
            self.template_hint.set("下一步请选择模板，或导入自己的 PPT 模板。")
        elif not self.paths:
            self.template_hint.set("模板已确认，接下来请选择材料。")
        else:
            self.template_hint.set("")
        next_buttons = set()
        if can_export:
            next_buttons.update((self.save_button, self.export_button, self.project_export_button))
        elif not self.busy and brief_ready and not self.template_choice_made:
            next_buttons.add(self.template_button)
        elif not self.busy and brief_ready and self.template_choice_made and not self.paths:
            next_buttons.add(self.material_button)
        elif ready and self.outline is not None:
            next_buttons.add(self.generate_button)
        elif ready and self.paths:
            next_buttons.add(self.plan_button)
        elif not self.busy:
            next_buttons.add(self.model_settings if self.is_online and not self.online_ready else self.material_button)
        self.template_button.configure(
            style="Template.Primary.TButton" if self.template_button in next_buttons else "Template.TButton")
        for button in (self.save_button, self.export_button, self.project_export_button, self.generate_button,
                       self.plan_button, self.material_button, self.model_settings):
            button.configure(style="Primary.TButton" if button in next_buttons else "TButton")
        if self.mode.get() == LOCAL or self.is_online:
            self.research_button.pack(anchor="w", pady=2, before=self.plan_button)
        else:
            self.research_button.pack_forget()
        selected = self._selected_shapes()
        can_edit = not self.busy and self.run_id is None and (self.store is not None or self.draft is not None)
        for widget, enabled in (
            (self.mode_picker, not self.busy), (self.model_settings, not self.busy),
            (self.clear_model_button, not self.busy and self.online_ready),
            (self.demo_button, not self.busy), (self.replay_button, not self.busy),
            (self.example_button, not self.busy),
            (self.material_button, not self.busy), (self.template_button, not self.busy),
            (self.save_button, can_save), (self.export_button, can_export),
            (self.project_export_button, can_export),
            (self.vision_button, not self.busy and self.online_ready), (self.plan_button, ready),
            (self.research_button, ready),
            (self.generate_button, ready and self.outline is not None),
            (self.edit_button, can_edit), (self.apply_template_button, can_edit),
            (self.chart_data_button, can_edit and len(selected) == 1 and selected[0].chart_series is not None),
            (self.geometry_check, can_edit and any(shape.kind in {"picture", "chart"} or
                                                   (self.document_generated and shape.text) for shape in selected)),
            (self.pending, not self.busy and bool(self.pending["values"])),
            (self.history, not self.busy and bool(self.history["values"])),
            (self.confirm_button, not self.busy and self.run_id is not None),
            (self.discard_button, not self.busy and self.run_id is not None),
            (self.switch_button, not self.busy and self.run_id is None and len(self.history["values"]) > 1),
            (self.undo_button, not self.busy and self.run_id is None and self.can_undo),
        ):
            widget.state(["!disabled" if enabled else "disabled"])

    def set_online_model(self, planner: ApiPlanner):
        self.online_planner = planner
        self.api_notice.set(f"API 配置已应用 · {planner.model} · 首次生成时连接服务")
        self._invalidate_outline()
        self.read_pictures.set(False)
        self.mode.set(ONLINE)
        self.status.set(f"已应用模型 {planner.model}，生成大纲时发起请求")

    def clear_online_model(self):
        if self.busy:
            return
        self.online_planner = None
        self.api_notice.set("")
        self.read_pictures.set(False)
        self._invalidate_outline()
        self.mode.set(OFFLINE)
        self.status.set("已清除会话 API 配置并切回离线回放")

    def choose_replay(self):
        if self.busy:
            return
        file = filedialog.askopenfilename(parent=self.root, title="选择回放 JSON",
                                          initialdir=str(FIXTURES), filetypes=[("回放 JSON", "*.json"), ("所有文件", "*")])
        if not file:
            return
        path = Path(file)
        builtin = path.resolve() == DEMO_REPLAY.resolve()
        try:
            planner = ReplayPlanner.load(path, builtin_demo=builtin)
        except ValueError as exc:
            self._error(exc)
            return
        if builtin:
            self.load_demo()
            self.status.set("已加载问卷回放和配套材料，可生成大纲。")
            return
        self.replay_file.set(str(path))
        self.mode.set(OFFLINE)
        self._invalidate_outline()
        if planner.has_response("outline"):
            outline = Outline.model_validate(planner.responses["outline"][0])
            self.brief_vars["slide_count"].set(str(len(outline.slides)))
            if self.brief_vars["topic"].get() in ("", DEMO_TOPIC):
                self.brief_vars["topic"].set(outline.slides[0].title)
        self._sync_controls()
        self.status.set(f"已加载回放 {path.name}。如回放引用材料，请一并选择对应文件。")

    def choose_font(self):
        open_font_dialog(self)

    def _remember_font(self, family, choice, *, future):
        if future:
            self.font_override = family
        self.font_label.set(f"字体：{family[:15]}" + ("…" if len(family) > 15 else ""))
        choice = choice or discover_font()
        if choice:
            path, index = choice
            self.font_path.set(str(path))
            self.font_index.set(str(index))
        else:
            self.font_path.set("")
            self.font_index.set("0")

    def apply_font(self, family, choice, scope):
        if self.busy:
            return
        if scope == "仅用于新生成" or (self.draft is None and self.store is None):
            self._remember_font(family, choice, future=True)
            self.status.set(f"新生成的 PPT 将使用 {family}")
            return
        if self.run_id:
            self.status.set("请先确认或放弃当前改稿候选，再修改字体")
            return
        snapshot = self.before or self.after
        page = max(self.pages.current(), 0)
        slide_id = snapshot.slides[page].slide_id if snapshot and scope == "当前页面" else None
        font = {"font_path": choice[0], "font_index": choice[1]} if choice else {}
        if self.draft and self.store is None:
            original = self.draft
            updated = Path(self.temp.name) / f"{uuid4().hex}.pptx"

            def work():
                workflow.change_draft_font(original, updated, family, slide_id=slide_id, **font)
                return inspect_deck(updated)

            def done(result):
                self._remember_font(family, choice, future=scope == "整份文稿")
                self.draft = updated
                self._display(None, result, page)
                self._text(self.report, f"已将 {family} 写入候选 PPTX。请查看换行后导出或保存为项目。")
                self.status.set("字体已应用到候选 PPTX")
                self.root.bell()
        else:
            store = self.store

            def work():
                return workflow.stage_project_font(store, family, slide_id=slide_id, **font)

            def done(result):
                self._remember_font(family, choice, future=False)
                self.refresh_project()
                self.pending.set(result[0])
                if self.restore_candidate():
                    self.status.set(f"字体已写入候选：{family}，确认后保存为版本")
                    self.root.bell()

        self._submit("正在应用文稿字体…", work, done)

    def open_templates(self):
        if not self.busy:
            TemplateDialog(self)

    def apply_template_to_document(self):
        if not self.busy and not self.run_id and (self.store is not None or self.draft is not None):
            TemplateDialog(self, on_adopt=self._stage_document_template)

    def _stage_document_template(self, directory, entry):
        try:
            self.guard_credentials(entry.name)
        except ValueError as exc:
            self._error(exc)
            return
        store, draft, page = self.store, self.draft, self.pages.current()

        def work():
            template = TemplateLibrary(directory).read(entry)
            editable = store or workflow.initialize(Path(self.temp.name) / uuid4().hex, draft, generated=True)
            run = workflow.stage_template(editable, template, entry.name)
            return editable, run

        self._submit("正在套用模板并检查内容…", work, lambda result: self._show_edit_candidate(result, page))

    def set_template(self, directory, entry):
        had_native = self._uses_native_template
        self.template_choice_made = True
        self.selected_template = (directory, entry) if entry is not None else None
        if had_native or self._uses_native_template:
            self._invalidate_outline()
        self.template_label.set(entry.display_name if entry else "已选内置风格")
        if self._uses_native_template and not had_native and self.brief_vars["slide_count"].get() == "6":
            self.brief_vars["slide_count"].set("自动")
        if not self._uses_native_template and self.brief_vars["slide_count"].get() == "自动":
            self.brief_vars["slide_count"].set("6")
        if self._uses_native_template:
            self.status.set(f"已选用 {entry.display_name}，使用 DeepSeek 规划原页改造与视觉审核")
        elif entry:
            self.status.set(f"已选用 {entry.display_name} 的母版与版式")
        else:
            self.status.set("已切换到内置风格")
        self._sync_controls()

    @property
    def _uses_native_template(self):
        return self.selected_template is not None and self.selected_template[1].slide_count > 0

    def choose_materials(self):
        if self.busy:
            return
        files = filedialog.askopenfilenames(parent=self.root, title="选择课程材料", filetypes=SOURCE_FILETYPES)
        if not files:
            return
        paths = [Path(file) for file in files]
        generation = self.tabs.select() == str(self.generation)

        def done(_):
            switch_to_local = generation and self.uses_demo_replay and {p.resolve() for p in paths} != set(DEMO_SOURCES)
            self._set_materials(paths)
            if switch_to_local:
                self.mode.set(LOCAL)
            if generation and (not self.brief_vars["topic"].get().strip()
                               or (switch_to_local and self.brief_vars["topic"].get() == DEMO_TOPIC)):
                self.brief_vars["topic"].set(paths[0].stem)
            note = "已切换到本地生成。" if switch_to_local else ""
            self.status.set(f"已读取 {len(paths)} 份材料。{note}")

        self._submit("正在读取所选材料…", lambda: load_sources(paths), done)

    def _set_materials(self, paths):
        if paths != self.paths:
            self._invalidate_outline()
        self.paths = paths
        self.materials.set("、".join(path.name for path in paths))
        self._sync_controls()

    def load_demo(self):
        if self.busy:
            return
        self.mode.set(OFFLINE)
        self.read_pictures.set(False)
        self.replay_file.set(str(DEMO_REPLAY))
        self.set_template(None, None)
        self.brief_vars["topic"].set(DEMO_TOPIC)
        self.brief_vars["slide_count"].set("6")
        self._set_materials(list(DEMO_SOURCES))

    def run_example(self):
        if self.busy:
            return
        # An independent workbench keeps existing materials, drafts, and project history available.
        example = Workbench(tk.Toplevel(self.root)) if self.paths or self.store or self.draft else self
        example.load_demo()
        example.set_theme("蓝色科技", "")
        example.plan(on_ready=lambda: example.generate(example=True))

    def _planner(self):
        if self.mode.get() == LOCAL:
            return LocalPlanner()
        if not self.is_online:
            return ReplayPlanner.load(Path(self.replay_file.get()), builtin_demo=self.uses_demo_replay)
        if not self.online_ready:
            raise ValueError("请在「模型设置…」应用在线 API 配置")
        return self.online_planner

    def _font(self):
        path = self.font_path.get()
        if not path:
            return {"font_path": None, "font_index": 0}
        font = Path(path)
        if not font.is_file():
            return {"font_path": None, "font_index": 0}
        try:
            index = int(self.font_index.get())
            family_name(font, index)
        except (OSError, ValueError):
            index = select_index(font)
        return {"font_path": font, "font_index": index}

    def set_theme(self, label, keyword):
        self.theme_choice.set(label)
        self.theme_keyword.set(keyword)
        self.effective_theme = None
        theme = self._theme(self.brief_vars["topic"].get())
        self.theme_status.set(THEMES[theme].label)
        if self.draft:
            self.status.set("已调整风格，重新生成候选后预览效果")
            self.draft = None

    def _theme(self, topic):
        explicit = next((name for name, item in THEMES.items() if item.label == self.theme_choice.get()), None)
        return explicit or self.effective_theme or recommend_theme(topic, self.theme_keyword.get())

    def open_images(self):
        if self.busy:
            return
        if self._uses_native_template:
            self.status.set("原页编辑模式使用所选模板的原生配图")
            return
        if self.outline is None:
            self.status.set("先生成大纲，再为具体页面配图")
            return
        ImageDialog(self)

    def set_illustration(self, page, artwork):
        if artwork is None:
            self.illustrations.pop(page, None)
        else:
            self.illustrations[page] = artwork
        self.draft = None
        self.status.set(f"第 {page} 页配图已调整，可生成候选")

    def show_capabilities(self):
        messagebox.showinfo("Agent 能力", (
            "知识库：本地材料索引，按关键词检索段落及行号；SQLite 保存项目、补丁和版本。\n\n"
            "内置 MCP（stdio）：主题建议和材料证据检索。在线模式可搜索 Wikimedia 图片。\n\n"
            "本地工具：PPTX 原生导出、样式与排版检查、差异验证、候选确认和撤销。\n\n"
            "模型：DeepSeek 或兼容 API。选择在线模型才会向该服务发送文本摘录。"
        ), parent=self.root)

    def plan(self, *, on_ready=None):
        if self.busy:
            return
        if self._uses_native_template:
            self._plan_template(on_ready=on_ready)
            return
        try:
            params = {name: var.get() for name, var in self.brief_vars.items()}
            self.guard_credentials(params, self.theme_keyword.get())
            paths = self.paths.copy()
            if self.uses_demo_replay and paths and (
                params["topic"] != DEMO_TOPIC or params["slide_count"] != "6"
                or {p.resolve() for p in paths} != set(DEMO_SOURCES)
            ):
                self.mode.set(LOCAL)
            if self.mode.get() == LOCAL and paths and not params["topic"].strip():
                params["topic"] = paths[0].stem
                self.brief_vars["topic"].set(params["topic"])
            brief = Brief.model_validate(params)
            if not paths and (self.mode.get() != OFFLINE or self.uses_demo_replay):
                raise ValueError("请先选择材料")
            planner = self._planner()
        except Exception as exc:
            self._error(exc)
            return

        keyword = self.theme_keyword.get()
        use_vision = self.online_ready and self.read_pictures.get()
        use_web = self.mode.get() != OFFLINE and self.use_web.get()
        self._invalidate_outline()

        def work():
            sources = load_sources(paths)
            self.guard_credentials(planning_context(sources))
            evidence_sources = workflow.describe_material_images(planner, sources) if use_vision else sources
            research = research_topic(brief.topic) if use_web else None
            if research:
                for key, source in research.sources.items():
                    while key in evidence_sources:
                        key += "-网络"
                    evidence_sources[key] = source
            materials = planning_context(evidence_sources)
            self.guard_credentials(materials, [(item.title, item.url, item.guidance) for item in research.examples]
                                   if research else ())
            try:
                selected, evidence = call_tools([
                    ("recommend_ppt_theme", {"topic": brief.topic, "keyword": keyword}),
                    ("find_ppt_evidence", {"query": brief.topic, "materials": materials}),
                ])
                theme = selected["theme"]
                matches = evidence["matches"]
            except ToolError:
                theme = recommend_theme(brief.topic, keyword)
                matches = rank_passages(brief.topic, materials)
            outline = workflow.plan_outline(planner, brief, evidence_sources, evidence=matches,
                                            presentation_examples=research.examples if research else ())
            self.guard_credentials(outline.model_dump())
            return outline, theme, evidence_sources, research

        def done(result):
            outline, self.effective_theme, evidence_sources, research = result
            self.outline = (outline, evidence_sources)
            self.presentation_examples = research.examples if research else ()
            self.illustrations.clear()
            self.theme_status.set(THEMES[self._theme(brief.topic)].label)
            self.draft = None
            lines = [f"{i}. {p.title}\n" + ("\n".join(f"• {point}" for point in p.points) if p.points else p.message)
                     for i, p in enumerate(outline.slides, 1)]
            if outline.missing:
                lines.append("材料待补\n" + "\n".join(outline.missing))
            if research:
                urls = [source.source_url for source in research.sources.values()]
                lines.append("联网资料与演示参考\n" + "\n".join([*urls, *[example.url for example in research.examples]]))
                if research.missing:
                    lines.append("；".join(research.missing) + "。大纲已依据可用材料生成。")
            self._text(self.outline_view, "\n\n".join(lines))
            self.status.set("大纲待确认")
            if on_ready is not None:
                on_ready()

        self._submit("正在检索材料并规划大纲…", work, done)

    def generate(self, *, example=False):
        if self.busy:
            return
        if self._uses_native_template:
            self._generate_template()
            return
        if self.outline is None:
            self.status.set("请先生成大纲，再确认并生成候选 PPT")
            return
        try:
            font = self._font()
            planner = self._planner()
            self.guard_credentials(self.brief_vars["topic"].get())
        except Exception as exc:
            self._error(exc)
            return
        outline, sources = self.outline
        examples = self.presentation_examples
        theme = self._theme(self.brief_vars["topic"].get())
        artwork = dict(self.illustrations)
        selected_template = self.selected_template
        font_override = self.font_override
        output = Path(self.temp.name) / f"{uuid4().hex}.pptx"

        def done(snapshot):
            self.store, self.run_id = None, None
            self.can_undo = False
            self.document_generated = True
            self.pending["values"] = ()
            self.history["values"] = ()
            self.pending.set("")
            self.history.set("")
            self.draft = output
            self.project_label.set("未保存草稿 · 可直接改稿")
            self._display(None, snapshot)
            verdict = ("已通过当前字体下的排版检查。" if font["font_path"] else
                       "已完成结构检查。当前预览显示图片和背景，可选择本地字体查看完整文字排版。")
            if selected_template:
                verdict = f"已应用本地模板 {selected_template[1].name} 的版式与可复用装饰。 " + verdict
            if example:
                verdict = "示例已生成。第 4 页是用随包 CSV 生成的柱状图。可用「页面总览」浏览，再点击「直接导出 PPTX…」。\n\n" + verdict
            self._text(self.report, verdict + f" 共 {len(snapshot.slides)} 页。用「上一页」「下一页」或「页面总览」浏览。")
            self.status.set("一键示例已生成" if example else "草稿已生成，可直接改稿或保存项目")
            self.root.bell()

        def work():
            template = TemplateLibrary(selected_template[0]).read(selected_template[1]) if selected_template else None
            workflow.generate_from_outline(
                planner, outline, sources, output, theme=theme, images=artwork,
                template=template, font_override=font_override, presentation_examples=examples, **font,
            )
            return inspect_deck(output)

        self._submit("正在生成并检查 PPT…", work, done)

    def _template_brief(self):
        fields = {name: var.get() for name, var in self.brief_vars.items()}
        self.guard_credentials(fields)
        return template_agents.TemplateBrief.from_fields(fields)

    def _plan_template(self, *, on_ready=None):
        try:
            planner = template_agents.require_deepseek(self.online_planner if self.online_ready else None)
            brief = self._template_brief()
            paths = tuple(self.paths)
            if not paths:
                raise ValueError("请先选择材料")
        except ValueError as exc:
            self._error(exc)
            return
        directory, entry = self.selected_template
        job = PILOT_OUTPUT / uuid4().hex
        use_vision = self.read_pictures.get()
        self._invalidate_outline()

        progress = SimpleQueue()

        def work():
            raw = TemplateLibrary(directory).read(entry)
            sources = load_sources(paths)
            if use_vision:
                sources = workflow.describe_material_images(planner, sources)
            materials = planning_context(sources)
            progress.put("正在读取并渲染模板原页…")
            template = template_agents.prepare_job(raw, job)
            progress.put("正在用 DeepSeek 撰写逐页大纲…")
            outline = template_agents.plan_outline(planner, brief, materials, template)
            return outline, sources, materials, template

        def done(result):
            outline, sources, materials, template = result
            self.outline = (outline, sources)
            self.template_job = (brief, materials, template, job)
            lines = []
            for i, page in enumerate(outline.slides, 1):
                detail = [f"{i}. {page.title} · {page.seconds} 秒 · 模板第 {page.source_page} 页",
                          f"本页目标：{page.purpose}", *(f"• {point}" for point in page.points)]
                if page.talk_track:
                    detail.append(f"讲述提示：{page.talk_track}")
                lines.append("\n".join(detail))
            if outline.missing:
                lines.append("材料待补\n" + "\n".join(outline.missing))
            self._text(self.outline_view, "\n\n".join(lines))
            self.status.set("大纲待确认。生成和审核会向 DeepSeek 发送必要的模板页面与成品截图。")
            if on_ready is not None:
                on_ready()

        self._submit("正在读取材料…", work, done, progress=progress)

    def _generate_template(self):
        if self.template_job is None or self.outline is None:
            self.status.set("请先为所选模板生成大纲")
            return
        brief, materials, template, plan_job = self.template_job
        try:
            planner = template_agents.require_deepseek(self.online_planner if self.online_ready else None)
            if self._template_brief() != brief:
                raise ValueError("讲述要求已改变，请重新生成大纲")
        except ValueError as exc:
            self._error(exc)
            return
        outline, _ = self.outline
        job = plan_job / uuid4().hex
        progress = SimpleQueue()

        def work():
            job.mkdir()
            result = template_agents.generate_with_template(
                planner, brief, materials, outline, template, job, on_status=progress.put,
            )
            return result, inspect_deck(result.candidate) if result.candidate else None

        def done(result_and_snapshot):
            result, snapshot = result_and_snapshot
            status = {"passed": "已通过", "needs_attention": "待处理", "review_incomplete": "审核未完成"}[result.status]
            if snapshot is not None:
                self.store, self.run_id = None, None
                self.can_undo = False
                self.document_generated = True
                for widget in (self.pending, self.history):
                    widget["values"] = ()
                    widget.set("")
                self.draft = result.candidate
                self.project_label.set(f"模板候选 · {status}")
                self._display(None, snapshot, rendered=({}, result.rendered_pages))
            detail = [f"{status} · 已完成审核 {result.review_rounds} 轮 · 返修 {result.repairs} 次",
                      f"报告：{result.report}"]
            if result.error:
                detail.append(result.error)
            detail.extend(f"第 {issue.page} 页 · {issue.region}：{issue.problem}\n验收：{issue.acceptance}"
                          for issue in result.issues)
            self._text(self.report, "\n\n".join(detail))
            saved = " · 可以保存项目或导出 PPTX" if snapshot is not None else ""
            self.status.set(f"{status} · 已审核 {result.review_rounds} 轮{saved}")
            self.root.bell()

        self.draft = None
        self._submit("正在生成模板候选…", work, done, progress=progress)

    def save_draft(self):
        if self.busy or self.draft is None:
            return
        directory = filedialog.askdirectory(parent=self.root, title="选择项目存放目录", mustexist=True)
        if directory:
            draft, session = self.draft, self.store if self.session_project else None
            rendered = self.rendered_pages[0] if self.before is not None else self.rendered_pages[1]
            def done(store):
                self._opened(store, rendered=rendered)
                self.status.set(f"新项目已保存到 {store.root}")
            self._submit("正在保存项目…",
                         lambda: workflow.save_session_project(Path(directory), session) if session else
                         workflow.save_new_project(Path(directory), draft, generated=True), done)

    def open_project(self):
        if self.busy:
            return
        path = filedialog.askdirectory(title="打开包含 project.sqlite3 的目录")
        if path:
            self._submit("正在读取项目…", lambda: VersionStore(Path(path)), self._opened)

    def import_pptx(self):
        if self.busy:
            return
        file = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.pptx")])
        if file and (path := filedialog.askdirectory(title="选择新项目存放目录")):
            self._submit("正在复制并检查文稿…",
                         lambda: workflow.save_new_project(Path(path), Path(file), generated=False), self._opened)

    def _opened(self, store, *, rendered=None):
        self.store = store
        self.draft = None
        self.tabs.select(self.project_tab)
        self.refresh_project(rendered=rendered)

    def refresh_project(self, page=None, selected_ids=(), *, rendered=None):
        version, generated = self.store.active()
        self.can_undo = version.parent_id is not None
        self.document_generated = generated
        if self.session_project:
            self.draft = version.path
            self.project_label.set("未保存草稿 · 版本保存在本次会话")
        else:
            self.project_label.set(f"{self.store.root.name} · {GENERATED if generated else EXTERNAL}")
        state = self.store.status()
        self.candidates = {c["id"]: c for c in state["candidates"] if c["state"] == "pending"}
        self.pending["values"] = list(self.candidates)
        self.pending.set("")
        snapshot = inspect_deck(version.path)
        self._show_history(state, snapshot)
        self.run_id = None
        self._display(snapshot, None, max(0, page) if page is not None else 0, selected_ids,
                      rendered=(rendered or {}, {}))
        self._text(self.report, "")
        self.status.set("项目已打开，可选择页面和对象")

    def _show_history(self, state, snapshot):
        reports = {item["id"]: item for item in state["candidates"] if item["state"] == "confirmed"}
        pages = {slide.slide_id: i for i, slide in enumerate(snapshot.slides, 1)}
        kinds = {(slide.slide_id, shape.shape_id): shape.kind for slide in snapshot.slides for shape in slide.shapes}
        self.history_ids = {}
        for number, version in enumerate(state["versions"], 1):
            record = reports.get(version["id"])
            if record:
                report, patch = record["report"], record["patch"]
                original = patch.get("original", patch)
                fields = {change["field"] for change in report["changes"]}
                actions = [label for key, label in (("text", "修改文字"), ("font_families", "更换字体"),
                           ("run_font_sizes", "调整字号"), ("chart_series", "更新图表")) if key in fields]
                if fields & set(GEOMETRY_FIELDS):
                    geometry = [item for item in report["changes"] if item["field"] in GEOMETRY_FIELDS]
                    only_moved_pictures = all(item["field"] in {"left", "top"} and
                                              kinds.get((item["target"]["slide_id"], item["target"]["shape_id"])) == "picture"
                                              for item in geometry)
                    actions.append("移动图片" if patch.get("movements") or only_moved_pictures else "调整位置或尺寸")
                if original.get("template_name"):
                    actions.insert(0, f"套用模板 {original['template_name'][:12]}")
                affected = {pages.get(change["target"]["slide_id"]) for change in report["changes"]}
                prefix = f"第 {next(iter(affected))} 页 " if len(affected) == 1 and None not in affected else ""
                title = prefix + ("、".join(actions) or "调整文稿")
            else:
                title = "初始草稿" if state["generated"] else "导入原稿"
            name = f"v{number:02d} · {title}"
            self.history_ids[name] = version["id"]
            if version["id"] == state["active_id"]:
                self.history.set(name)
        self.history["values"] = list(reversed(self.history_ids))

    def _display(self, before, after, page=0, selected_ids=(), *, rendered=None):
        self.before, self.after = before, after
        self.rendered_pages = rendered or ({}, {})
        original, candidate = self.preview_holders
        if before is None:
            original.grid_remove()
            candidate.configure(text="当前草稿")
            candidate.grid_configure(column=0, columnspan=2)
        else:
            original.grid()
            candidate.configure(text="候选版本")
            candidate.grid_configure(column=1, columnspan=1)
        size = len((before or after).slides)
        self.pages["values"] = list(range(1, size + 1))
        self.pages.current(min(max(0, page), size - 1))
        self.refresh_view(selected_ids)

    def _page_shapes(self):
        index = self.pages.current()
        editable = self.after if self.run_id else self.before or (self.after if self.draft else None)
        return editable.slides[index].shapes if editable and 0 <= index < len(editable.slides) else []

    def _selected_shapes(self):
        shapes = self._page_shapes()
        return [shapes[index] for index in self.objects.curselection() if index < len(shapes)]

    def _selection_changed(self):
        self._sync_controls()
        self.draw_previews()

    def refresh_view(self, selected_ids=()):
        self.picture_drag = None
        index = self.pages.current()
        if index < 0:
            return
        total = len(self.pages["values"])
        self.page_label.set(f"{index + 1} / {total}")
        self.back_page.state(["!disabled" if index > 0 else "disabled"])
        self.next_page.state(["!disabled" if index < total - 1 else "disabled"])
        self.overview.state(["!disabled"])
        self.objects.delete(0, "end")
        if not selected_ids:
            self.geometry_allowed.set(False)
        shapes = self._page_shapes()
        for position, shape in enumerate(shapes):
            name = (shape.text or shape.name).split("\n")[0]
            icon, label = OBJECT_LABELS["other" if shape.kind == "text" and not shape.text else shape.kind]
            self.objects.insert("end", f"{icon} {shape.shape_id} · {label} · {name}")
            if shape.shape_id in selected_ids:
                self.objects.selection_set(position)
        photos = sum(shape.kind == "picture" for shape in shapes)
        charts = sum(shape.kind == "chart" for shape in shapes)
        self.object_hint.set(f"当前页有 {photos} 张图片、{charts} 个图表。" if photos else
                             f"当前页没有独立图片，有 {charts} 个图表。")
        self._selection_changed()

    def draw_previews(self):
        index = self.pages.current()
        if index < 0:
            return
        self.images = []
        self.preview_rasters = [None, None]
        selected_ids = {item.shape_id for item in self._selected_shapes()}
        try:
            settings = self._font()
        except (OSError, ValueError):
            settings = {"font_path": None, "font_index": 0}
        modes = []
        for column, (label, snapshot) in enumerate(zip(self.preview_labels, (self.before, self.after), strict=True)):
            if snapshot is None:
                label.configure(image="", text="—")
                continue
            try:
                page = snapshot.slides[index]
                preview, exact = self._page_preview(snapshot, index, column, settings)
                modes.append(exact)
                width = label.winfo_width()
                height = label.winfo_height()
                preview.thumbnail((max(1, width - 8) if width > 1 else 360,
                                   max(1, height - 8) if height > 1 else 236))
                highlight_selection(preview, snapshot, page.slide_id, selected_ids)
                self.preview_rasters[column] = preview
                image = ImageTk.PhotoImage(preview, master=self.root)
                self.images.append(image)
                lines = [s.text for s in page.shapes if s.text] if not exact and settings["font_path"] is None else []
                color = "#ffffff" if sum(preview.getpixel((preview.width // 2, preview.height // 2))) < 350 else "#172840"
                label.configure(image=image, compound="center", foreground=color, text="\n".join(lines)[:340],
                                wraplength=max(160, label.winfo_width() - 12))
            except (OSError, ValueError) as exc:
                modes.append(False)
                label.configure(image="", text=f"预览不可用\n{exc}")
        if modes and all(modes):
            self.preview_mode.set("PowerPoint 实际预览")
        elif any(modes):
            self.preview_mode.set("实际预览与近似预览")
        else:
            self.preview_mode.set("近似预览 · 可拖动图片" if modes else "还没有预览")

    def _page_preview(self, snapshot, index, column, settings):
        path = self.rendered_pages[column].get(index + 1)
        if path is not None:
            try:
                with Image.open(path) as page:
                    return page.convert("RGB"), True
            except OSError:
                pass
        return make_preview(snapshot, snapshot.slides[index].slide_id, **settings)[0], False

    def _start_picture_drag(self, event, column):
        if self.busy or (column == 0 and self.run_id) or (column == 1 and not self.run_id and not self.draft):
            return
        raster = self.preview_rasters[column]
        snapshot = (self.before, self.after)[column]
        page = self.pages.current()
        if raster is None or snapshot is None or page < 0:
            return
        label = self.preview_labels[column]
        x = event.x - (label.winfo_width() - raster.width) / 2
        y = event.y - (label.winfo_height() - raster.height) / 2
        if not (0 <= x < raster.width and 0 <= y < raster.height):
            return
        sx, sy = raster.width / snapshot.width_emu, raster.height / snapshot.height_emu
        slide = snapshot.slides[page]
        for shape in reversed(slide.shapes):
            left, top, width, height = shape.bounds_emu
            if shape.kind != "picture" or not (left <= x / sx < left + width and top <= y / sy < top + height):
                continue
            self.objects.selection_clear(0, "end")
            for index, listed in enumerate(self._page_shapes()):
                if listed.shape_id == shape.shape_id:
                    self.objects.selection_set(index)
                    self.objects.see(index)
                    break
            target = ObjectRef(slide_id=slide.slide_id, shape_id=shape.shape_id)
            self.picture_drag = (column, page, snapshot, target, shape, event.x, event.y, sx, sy)
            self._selection_changed()
            break

    def _drag_operation(self, event):
        _, _, snapshot, target, shape, start_x, start_y, sx, sy = self.picture_drag
        left, top = shape.bounds_emu[:2]
        return picture_move(target, shape, snapshot, left + round((event.x - start_x) / sx),
                            top + round((event.y - start_y) / sy))

    def _preview_picture_drag(self, event):
        if not self.picture_drag or self.busy:
            return
        column, _, _, _, shape, start_x, start_y, sx, sy = self.picture_drag
        if max(abs(event.x - start_x), abs(event.y - start_y)) < 3:
            return
        if self.preview_rasters[column] is None:
            return
        raster = self.preview_rasters[column].copy()
        left, top, width, height = shape.bounds_emu
        if operation := self._drag_operation(event):
            left = operation.left if operation.left is not None else left
            top = operation.top if operation.top is not None else top
        ImageDraw.Draw(raster).rectangle((round(left * sx), round(top * sy), round((left + width) * sx),
                                         round((top + height) * sy)), outline="#d57620", width=3)
        self.drag_image = ImageTk.PhotoImage(raster, master=self.root)
        self.preview_labels[column].configure(image=self.drag_image)

    def _finish_picture_drag(self, event):
        if not self.picture_drag:
            return
        _, page, _, _, _, start_x, start_y, _, _ = self.picture_drag
        moved = max(abs(event.x - start_x), abs(event.y - start_y)) >= 3
        operation = self._drag_operation(event) if moved else None
        self.picture_drag = None
        self.draw_previews()
        self.drag_image = None
        if self.busy or not moved:
            return
        if operation is None:
            self.status.set("图片无法向该方向继续移动")
            return
        store, draft, pending = self.store, self.draft, self.run_id

        def work():
            editable = store or workflow.initialize(Path(self.temp.name) / uuid4().hex, draft, generated=True)
            return editable, workflow.stage_picture_move(editable, operation, pending=pending)

        self._submit("正在检查图片移动候选…", work,
                     lambda result: self._show_edit_candidate(result, page, {operation.target.shape_id}))

    def turn_page(self, offset):
        index = self.pages.current() + offset
        if 0 <= index < len(self.pages["values"]):
            self.pages.current(index)
            self.refresh_view()

    def jump_from_outline(self, event):
        if not self.pages["values"]:
            return
        line = int(self.outline_view.index(f"@{event.x},{event.y}").split(".")[0])
        lines = self.outline_view.get("1.0", f"{line}.end").splitlines()
        for item in reversed(lines):
            number, separator, _ = item.partition(". ")
            if separator and number.isdecimal() and 1 <= int(number) <= len(self.pages["values"]):
                self.pages.current(int(number) - 1)
                self.refresh_view()
                return

    def show_overview(self):
        snapshot = self.after or self.before
        if snapshot is None:
            return
        window = tk.Toplevel(self.root)
        window.title(f"页面总览 · {len(snapshot.slides)} 页")
        window.transient(self.root)
        container = ttk.Frame(window, padding=10)
        container.pack()
        photos = []
        try:
            settings = self._font()
        except (OSError, ValueError):
            settings = {"font_path": None}

        def jump(page):
            self.pages.current(page)
            self.refresh_view()
            window.destroy()

        column = 1 if self.after is not None else 0
        for page, slide in enumerate(snapshot.slides):
            title = next((shape.text for shape in slide.shapes
                          if shape.name in ("title", "新增 · title") and shape.text), "幻灯片")
            image = None
            try:
                raster, _ = self._page_preview(snapshot, page, column, settings)
                raster.thumbnail((210, 120))
                image = ImageTk.PhotoImage(raster)
                photos.append(image)
            except (OSError, ValueError):
                pass
            ttk.Button(container, text=f"{page + 1}. {title[:21]}", image=image, compound="top",
                       command=lambda i=page: jump(i)).grid(row=page // 3, column=page % 3, padx=4, pady=4, sticky="nsew")
        window.preview_images = photos

    def choose_chart_data(self):
        if self.busy or self.run_id:
            return
        selected = self._selected_shapes()
        if len(selected) != 1 or selected[0].chart_series is None:
            self.status.set("请选择一个可更新数据的原生单系列柱状图。")
            return
        name = filedialog.askopenfilename(parent=self.root, title="选择图表数据 CSV", filetypes=[("CSV 数据", "*.csv")])
        if not name:
            return
        path = Path(name)
        page = self.pages.current()
        slide = (self.before or self.after).slides[page]
        target = ObjectRef(slide_id=slide.slide_id, shape_id=selected[0].shape_id)
        expected = selected[0].chart_series
        store, draft = self.store, self.draft

        def load():
            if path.suffix.lower() != ".csv":
                raise ValueError("请选择 .csv 格式的数据文件。")
            sources = load_sources([path])
            source = sources[path.stem]
            self.guard_credentials(path.name, source.text)
            columns = csv_columns(source)
            if len(columns) < 2:
                raise ValueError("CSV 至少需要一列类别和一列数值。")
            return sources, columns

        def choose(result):
            sources, columns = result

            def apply(category, value):
                binding = ChartBinding(material_id=path.stem, category_column=category, value_column=value, unit=expected.unit)

                def work():
                    editable = store or workflow.initialize(Path(self.temp.name) / uuid4().hex, draft, generated=True)
                    return editable, workflow.stage_chart_data(editable, target, expected, binding, sources)

                self._submit("正在生成图表数据更新候选…", work, lambda item: self._show_edit_candidate(item, page))

            open_chart_data_dialog(self, path.name, columns, apply)

        self._submit("正在读取 CSV 数据…", load, choose)

    def edit(self):
        if self.busy or (self.store is None and self.draft is None):
            return
        try:
            snapshot = self.before or self.after
            if snapshot is None:
                raise ValueError("请先在项目中选择页面")
            request = self.edit_text.get("1.0", "end").strip()
            self.guard_credentials(request)
            if not request:
                raise ValueError("请填写改稿指令，例如「将图片放大 20%」。")
            store, draft = self.store, self.draft
            generated = store.active()[1] if store else True
            page_index = self.pages.current()
            page = snapshot.slides[page_index]
            if self.run_id:
                raise ValueError("请先确认或放弃正在查看的候选")
            command = explicit_edit(request)
            if isinstance(command, ObjectScale) and not any(shape.kind == command.kind for shape in page.shapes):
                raise ValueError(f"当前页没有可选的独立{command.label}。请切换到包含该对象的页面。")
            selected = self._selected_shapes()
            if not selected:
                raise ValueError("先在列表中选择允许改动的对象，再生成改稿候选。")
            if isinstance(command, ObjectScale):
                if len(selected) != 1 or selected[0].kind != command.kind:
                    raise ValueError(f"请只选中一个标有「{command.label}」的对象后再缩放。")
                if not self.geometry_allowed.get():
                    raise ValueError(f"已选中{command.label}。请勾选「允许所选对象移动或缩放」。")
            if isinstance(command, TextScale) and any(not shape.text or not shape.run_font_sizes for shape in selected):
                raise ValueError("字号调整支持多选。请只选含文字的对象。")
            scopes = []
            for shape in selected:
                fields = set()
                if shape.kind == "text" and shape.text:
                    fields.add("text")
                    if shape.run_font_sizes:
                        fields.add("run_font_sizes")
                if shape.chart_series:
                    fields.add("chart_series")
                if self.geometry_allowed.get() and (shape.kind in {"picture", "chart"} or (generated and shape.text)):
                    fields.update(GEOMETRY_FIELDS)
                if fields:
                    scopes.append(EditScope(
                        target=ObjectRef(slide_id=page.slide_id, shape_id=shape.shape_id), fields=fields,
                    ))
            if not scopes:
                raise ValueError("所选对象没有可改字段。请选中文字或图表，或勾选图片或图表的缩放权限。")
            planner, paths = (LocalPlanner() if command else self._planner()), self.paths.copy()
            font = self._font() if generated or isinstance(command, TextScale) else {}
        except Exception as exc:
            self._error(exc)
            return

        def work():
            sources = {} if command else load_sources(paths)
            self.guard_credentials(planning_context(sources))
            editable = store or workflow.initialize(Path(self.temp.name) / uuid4().hex, draft, generated=True)
            run, _ = workflow.propose_edit(editable, planner, request, scopes, sources, **font)
            return editable, run

        self._submit("正在规划并检查改稿…", work, lambda result: self._show_edit_candidate(result, page_index))

    def _show_edit_candidate(self, result, page, selected_ids=()):
        self.store, run_id = result
        self.refresh_project(page)
        self.pending.set(run_id)
        if self.restore_candidate(page=page if selected_ids else None, selected_ids=selected_ids):
            self.root.bell()

    def restore_candidate(self, *, page=None, selected_ids=()):
        run_id = self.pending.get()
        if self.busy or self.store is None or run_id not in self.candidates:
            return
        try:
            item = self.candidates[run_id]
            versions = self.store.root / "versions"
            before = inspect_deck(versions / f"{item['base_id']}.pptx")
            candidate = self.store.root / "candidates" / f"{run_id}.pptx"
            after = inspect_deck(candidate if candidate.exists() else versions / f"{run_id}.pptx")
            report = CheckReport.model_validate(item["report"])
            requested_page = page
            page = max(0, self.pages.current()) if page is None else page
            if report.changes and requested_page is None:
                first = report.changes[0].target.slide_id
                page = next(i for i, slide in enumerate(before.slides) if slide.slide_id == first)
            self.run_id = run_id
            ids = selected_ids or {change.target.shape_id for change in report.changes if change.target.slide_id == before.slides[page].slide_id}
            self._display(before, after, page, ids)
            changes = []
            for change in report.changes:
                field, old, new = change.field, change.before, change.after
                if field == "run_font_sizes":
                    field = "字号（pt）"
                    old = "、".join(f"{size / 100:g}" for size in dict.fromkeys(old))
                    new = "、".join(f"{size / 100:g}" for size in dict.fromkeys(new))
                elif field in {"left", "top"}:
                    field = "横向位置（cm）" if field == "left" else "纵向位置（cm）"
                    old, new = f"{old / 360_000:.2f}", f"{new / 360_000:.2f}"
                changes.append(f"{change.target.slide_id}/{change.target.shape_id} {field}\n{old}\n→ {new}")
            if report.summary:
                changes.insert(0, report.summary)
            changes.append("受影响文件部件\n" + "\n".join(report.changed_parts))
            if report.unverified:
                changes.append("待人工检查\n" + "\n".join(report.unverified))
            self._text(self.report, "\n\n".join(changes))
            self.status.set("改稿候选等待确认")
            return True
        except Exception as exc:
            self._error(exc)

    def confirm(self):
        if not self.busy and self.store is not None and self.run_id:
            store, run_id = self.store, self.run_id
            page, ids = self.pages.current(), {shape.shape_id for shape in self._selected_shapes()}
            self._submit("正在提交版本…", lambda: store.confirm(run_id), lambda _: self.refresh_project(page, ids))

    def discard(self):
        if not self.busy and self.store is not None and self.run_id:
            store, run_id = self.store, self.run_id
            page = self.pages.current()
            self._submit("正在放弃候选…", lambda: store.discard(run_id), lambda _: self.refresh_project(page))

    def checkout(self, undo=False):
        if not self.busy and self.store is not None:
            store, version = self.store, None if undo else self.history_ids[self.history.get()]
            page = self.pages.current()
            self._submit("正在切换版本…", lambda: store.checkout(version), lambda _: self.refresh_project(page))

    def export_draft(self):
        if self.busy:
            return
        if self.draft is not None:
            self._export(self.draft)
        elif self.store is not None:
            self.export()

    def export(self):
        if not self.busy and self.store is not None:
            version, _ = self.store.active()
            self._export(version.path)
        elif not self.busy and self.draft is not None:
            self._export(self.draft)

    def _export(self, source):
        topic = self.brief_vars["topic"].get().strip()
        safe_title = "".join("_" if character in '<>:"/\\|?*' or ord(character) < 32 else character
                             for character in topic).strip(". ")[:80]
        name = filedialog.asksaveasfilename(parent=self.root, title="导出 PowerPoint",
                                            initialfile=f"{safe_title or '演示文稿'}.pptx",
                                            defaultextension=".pptx", filetypes=[("PowerPoint", "*.pptx")])
        if name:
            store = self.store
            self._submit("正在导出…", lambda: workflow.export_pptx(source, Path(name), store=store),
                         lambda path: self.status.set(f"已导出 {path}"))

    def close(self):
        if self.busy:
            self.status.set("当前操作完成后即可关闭")
            return
        self.executor.shutdown(wait=False)
        self.temp.cleanup()
        self.root.destroy()


def main():
    parser = ArgumentParser(description="PPT Agent 桌面工作台")
    parser.add_argument("--load-api-config", action="store_true", help="启动时载入已经配置的在线模型")
    options = parser.parse_args()
    root = tk.Tk()
    app = Workbench(root)
    if options.load_api_config:
        try:
            planner = ApiPlanner.from_environment(user_environment=True)
        except ValueError:
            app.status.set("尚未加载在线模型。可在模型设置中配置 API，或手动选择模板分类。")
        else:
            app.set_online_model(planner)
    root.mainloop()


if __name__ == "__main__":
    main()
