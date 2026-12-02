"""Edit structured outline pages before handing them to either generator."""

import tkinter as tk
from tkinter import messagebox, ttk

from ppt_agent import workflow
from ppt_agent.dialogs import ImageDialog, center_window, open_research_dialog
from ppt_agent.template_agents import TemplateOutline


class OutlineEditor:
    def __init__(self, app):
        self.app = app
        self.original = app.outline[0]
        self.pages = [page.model_dump() for page in self.original.slides]
        self.order = list(range(len(self.pages)))
        self.pictures = dict(app.illustrations)
        self.picture_queries = dict(app.picture_queries)
        self.skipped_pictures = set(app.skipped_pictures)
        self.index = 0
        self.native = isinstance(self.original, TemplateOutline)
        self.window = window = tk.Toplevel(app.generation)
        window.title("编辑演示大纲")
        window.transient(app.root)
        center_window(window, app.root, 930, 650)
        frame = ttk.Frame(window, padding=16)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(0, weight=1)

        navigation = ttk.Frame(frame)
        navigation.grid(row=0, column=0, sticky="ns", padx=(0, 14))
        self.listing = tk.Listbox(navigation, width=25, exportselection=False)
        self.listing.pack(fill="both", expand=True)
        self.listing.bind("<<ListboxSelect>>", self._select)
        ttk.Button(navigation, text="上移", command=lambda: self._move(-1)).pack(side="left")
        ttk.Button(navigation, text="下移", command=lambda: self._move(1)).pack(side="left", padx=4)

        self.tabs = ttk.Notebook(frame)
        self.tabs.grid(row=0, column=1, sticky="nsew")
        overview = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(overview, text="总览")
        self.overview = ttk.Treeview(overview, columns=("page", "title", "message", "image", "template"),
                                     show="headings", selectmode="browse")
        for column, label, width in (("page", "页", 36), ("title", "标题", 165), ("message", "主旨", 210),
                                     ("image", "配图", 85), ("template", "模板页", 50)):
            self.overview.heading(column, text=label)
            self.overview.column(column, width=width, stretch=column in ("title", "message"))
        scroll = ttk.Scrollbar(overview, orient="vertical", command=self.overview.yview)
        self.overview.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.overview.pack(fill="both", expand=True)
        self.overview.bind("<ButtonRelease-1>", self._open_row)
        self.overview.bind("<Return>", self._open_row)
        form = ttk.Frame(self.tabs, padding=8)
        self.form = form
        self.tabs.add(form, text="单页编辑")
        self.tabs.bind("<<NotebookTabChanged>>", self._tab_changed)
        self.fields = {}
        self._field(form, "title", "页面标题")
        self._field(form, "purpose" if self.native else "message", "本页目标" if self.native else "本页主旨")
        self._field(form, "points", "正文要点（每行一条）", lines=4)
        if self.native:
            timing = ttk.Frame(form)
            timing.pack(fill="x")
            for name, label in (("seconds", "讲述秒数"), ("source_page", "模板来源页")):
                column = ttk.Frame(timing)
                column.pack(side="left", fill="x", expand=True, padx=(0, 6))
                self._field(column, name, label)
            self._field(form, "talk_track", "讲述提示", lines=2)
        self._field(form, "missing", "整份大纲待补资料（每行一条）", lines=2)
        self._write("missing", "\n".join(self.original.missing))
        pictures = ttk.Frame(form)
        pictures.pack(fill="x", pady=(3, 0))
        ttk.Button(pictures, text="添加／更换配图", command=self._choose_picture).pack(side="left")
        ttk.Button(pictures, text="移除配图", command=self._remove_picture).pack(side="left", padx=4)
        self.picture_label = tk.StringVar(master=window)
        ttk.Label(form, textvariable=self.picture_label, wraplength=570).pack(anchor="w", pady=(4, 0))
        self.ai_button = ttk.Button(pictures, text="AI 优化本页", command=self._optimize)
        self.ai_button.pack(side="right")
        self.ai_button.state(["!disabled" if app.online_ready else "disabled"])

        footer = ttk.Frame(frame)
        footer.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        self.notice = tk.StringVar(master=window)
        ttk.Label(frame, textvariable=self.notice, foreground="#9d2525", wraplength=740).grid(
            row=2, column=0, columnspan=2, sticky="w")
        if app.research_result:
            ttk.Button(footer, text="查看联网来源", command=lambda: open_research_dialog(app)).pack(side="left")
        ttk.Button(footer, text="保存大纲", style="Primary.TButton", command=self.save).pack(side="right")
        ttk.Button(footer, text="放弃修改", command=window.destroy).pack(side="right", padx=(0, 8))
        self._show_page()

    @property
    def picture_key(self):
        return self.order[self.index] + 1

    def _refresh_overview(self):
        self.overview.delete(*self.overview.get_children())
        for index, page in enumerate(self.pages):
            key = self.order[index] + 1
            included = ("已添加" if key in self.pictures else "留空" if key in self.skipped_pictures
                        else "建议补图" if key in self.picture_queries else "未添加")
            self.overview.insert("", "end", iid=str(index),
                                 values=(index + 1, page["title"], page.get("purpose", page.get("message")),
                                         included, page.get("source_page", "—")))

    def _open_row(self, event):
        if self.app.busy:
            return
        row = self.overview.identify_row(event.y) if event.type == tk.EventType.ButtonRelease else self.overview.focus()
        if not row:
            return
        self._capture_page()
        self.index = int(row)
        self._show_page()
        self.tabs.select(self.form)

    def _tab_changed(self, _):
        if self.tabs.select() != str(self.form):
            self._capture_page()
            self._refresh_overview()

    def _show_picture(self):
        key = self.picture_key
        image = self.pictures.get(key)
        suggestion = self.picture_queries.get(key)
        self.picture_label.set(image.label if image else (
            "本页配图已移除" if key in self.skipped_pictures else
            f"配图建议 · {suggestion}" if suggestion else "本页未添加配图"))
        self._refresh_overview()

    def _choose_picture(self):
        if self.app.busy:
            return
        key = self.picture_key

        def apply(image):
            self.pictures[key] = image
            self.skipped_pictures.discard(key)
            self._show_picture()

        ImageDialog(self.app, editor_page=self.index + 1, on_illustration=apply,
                    keyword=self.picture_queries.get(key, self._read("title")))

    def _remove_picture(self):
        if self.app.busy:
            return
        self.pictures.pop(self.picture_key, None)
        self.picture_queries.pop(self.picture_key, None)
        self.skipped_pictures.add(self.picture_key)
        self._show_picture()

    def _optimize(self):
        if self.app.busy or not self.app.online_ready:
            return
        self._capture_page()
        index = self.index
        page = self.pages[index].copy()
        planner = self.app.online_planner
        audience = self.app.brief_vars["audience"].get()
        sources = self.app.outline[1]
        try:
            self.app.guard_credentials(page, audience)
        except ValueError as exc:
            self.notice.set(str(exc))
            return
        self.notice.set("正在优化当前页…")

        def done(advice):
            if not self.window.winfo_exists():
                return
            self.notice.set("")
            self.app.guard_credentials(advice.model_dump())
            message_field = "purpose" if self.native else "message"
            proposal = {"title": advice.title, message_field: advice.message, "points": advice.points}
            if self.pages[index] != page or self.index == index and any(
                (self._lines(name) if name == "points" else self._read(name)) != page[name] for name in proposal
            ):
                self.notice.set("此页已改动，请重新请求优化。")
                return
            old = "\n".join([page["title"], page[message_field], *page["points"]])
            new = "\n".join([advice.title, advice.message, *advice.points])
            if messagebox.askyesno("应用本页优化？",
                                   f"当前\n{old}\n\n建议\n{new}\n\n配图建议 · {advice.image_query or '无'}",
                                   parent=self.window):
                self.pages[index].update(proposal)
                if advice.image_query:
                    key = self.order[index] + 1
                    self.picture_queries[key] = advice.image_query
                    self.skipped_pictures.discard(key)
                self._show_page()

        self.app._submit("正在用 DeepSeek 优化大纲单页…",
                         lambda: workflow.optimize_outline_page(planner, page, audience, sources), done)

    def _field(self, parent, name, label, *, lines=0):
        ttk.Label(parent, text=label).pack(anchor="w")
        if lines:
            widget = tk.Text(parent, height=lines, width=48, wrap="word", undo=True)
        else:
            widget = ttk.Entry(parent, width=18 if name in ("seconds", "source_page") else 48)
        widget.pack(fill="x", pady=(0, 4))
        self.fields[name] = widget

    def _read(self, name):
        widget = self.fields[name]
        return (widget.get("1.0", "end-1c") if isinstance(widget, tk.Text) else widget.get()).strip()

    def _write(self, name, value):
        widget = self.fields[name]
        if isinstance(widget, tk.Text):
            widget.delete("1.0", "end")
            widget.insert("1.0", value)
            widget.edit_reset()
        else:
            widget.delete(0, "end")
            widget.insert(0, value)

    def _lines(self, name):
        return [line.strip() for line in self._read(name).splitlines() if line.strip()]

    def _capture_page(self):
        page = self.pages[self.index]
        for name in page:
            page[name] = self._lines(name) if name == "points" else self._read(name)
        self._label_page(self.index)

    def _label_page(self, index):
        self.listing.delete(index)
        self.listing.insert(index, f"{index + 1:02d}  {self.pages[index]['title'] or '未填写标题'}")

    def _show_page(self):
        for index in range(len(self.pages)):
            self._label_page(index)
        self.listing.selection_clear(0, "end")
        self.listing.selection_set(self.index)
        self.listing.see(self.index)
        for name, value in self.pages[self.index].items():
            self._write(name, "\n".join(value) if name == "points" else str(value))
        self._show_picture()

    def _select(self, _):
        if self.app.busy:
            return
        selection = self.listing.curselection()
        if selection and selection[0] != self.index:
            self._capture_page()
            self.index = selection[0]
            self._show_page()
        if selection:
            self.tabs.select(self.form)

    def _move(self, offset):
        if self.app.busy:
            return
        old, new = self.index, self.index + offset
        if 0 <= new < len(self.pages):
            self._capture_page()
            self.pages[old], self.pages[new] = self.pages[new], self.pages[old]
            self.order[old], self.order[new] = self.order[new], self.order[old]
            self.index = new
            self._show_page()

    def save(self):
        self._capture_page()
        try:
            updated = type(self.original).model_validate({"slides": self.pages, "missing": self._lines("missing")})
            self.app.save_outline(self.original, updated, self.order, self.pictures,
                                  self.picture_queries, self.skipped_pictures)
        except ValueError as exc:
            self.notice.set(str(exc).split("\nhttps:", 1)[0])
            self.listing.selection_set(self.index)
            return False
        self.window.destroy()
        return True
