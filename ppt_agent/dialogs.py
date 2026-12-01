"""Small Workbench dialogs for configuring the model and choosing slide images."""

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from io import BytesIO
import webbrowser

from PIL import Image, ImageDraw, ImageTk

from ppt_agent import workflow
from ppt_agent.media import IMAGE_EXTENSIONS, Illustration, SearchImage, fetch_illustration, normalize_image, search_china_images
from ppt_agent.mcp_tools import call_tools
from ppt_agent.planner import ApiPlanner, DEEPSEEK_BASE_URL, DEEPSEEK_MODEL
from ppt_agent.pptx_io import inspect_template_cover
from ppt_agent.qa import make_preview
from ppt_agent.template_profile import describe_template
from ppt_agent.templates import STYLE_KEYWORDS, STYLE_MARK, TemplateLibrary
from ppt_agent.themes import THEMES


class ChoiceCheckbutton(ttk.Checkbutton):
    """A single label carries the check mark, so state changes repaint one element."""

    def __init__(self, parent, *, text, variable):
        self.marks = []
        for checked, disabled in ((False, False), (True, False), (False, True), (True, True)):
            image = Image.new("RGBA", (18, 18))
            drawing = ImageDraw.Draw(image)
            color = "#8191a3" if disabled else "#1467b3"
            drawing.rounded_rectangle((2, 2, 15, 15), radius=2, fill=color if checked else "white", outline=color)
            if checked:
                drawing.line([(5, 8), (8, 11), (13, 5)], fill="white", width=2)
            self.marks.append(ImageTk.PhotoImage(image, master=parent))
        empty, checked, disabled_empty, disabled_checked = self.marks
        super().__init__(parent, style="Agent.TCheckbutton", variable=variable, text=f" {text}", compound="left",
                         image=(empty, "disabled selected", disabled_checked, "disabled", disabled_empty, "selected", checked))


def open_model_dialog(app):
    if app.busy:
        return
    window = tk.Toplevel(app.root)
    window.title("在线模型设置")
    window.transient(app.root)
    frame = ttk.Frame(window, padding=16)
    frame.pack(fill="both", expand=True)
    active = app.online_planner
    preset = tk.StringVar(value="DeepSeek" if not active or active.base_url == DEEPSEEK_BASE_URL else "兼容 API")
    base = tk.StringVar(value=active.base_url if active else DEEPSEEK_BASE_URL)
    model = tk.StringVar(value=active.model if active else DEEPSEEK_MODEL)
    secret = tk.StringVar()
    choice = ttk.Combobox(frame, textvariable=preset, values=("DeepSeek", "兼容 API"), state="readonly", width=32)
    choice.pack(anchor="w", pady=(0, 10))

    def switch(_):
        if preset.get() == "DeepSeek":
            base.set(DEEPSEEK_BASE_URL)
            model.set(DEEPSEEK_MODEL)
        else:
            base.set("")
            model.set("")
        secret.set("")

    choice.bind("<<ComboboxSelected>>", switch)
    for name, var in (("API 地址", base), ("模型名称", model), ("API 密钥（仅当前会话）", secret)):
        ttk.Label(frame, text=name).pack(anchor="w")
        entry = ttk.Entry(frame, textvariable=var, width=54, show="*" if var is secret else "",
                          exportselection=var is not secret)
        entry.pack(fill="x", pady=(0, 7))
        if var is secret:
            entry.bind("<<Copy>>", lambda _: "break")
            entry.bind("<<Cut>>", lambda _: "break")

    if active:
        ttk.Label(frame, text="已配置会话密钥。重新应用配置需输入密钥。").pack(anchor="w", pady=(0, 6))

    def close():
        secret.set("")
        window.destroy()

    def apply(from_environment=False):
        try:
            planner = ApiPlanner.from_environment() if from_environment else ApiPlanner.configure(
                base.get(), model.get(), secret.get(),
            )
        except ValueError as exc:
            messagebox.showerror("模型设置", str(exc), parent=window)
            return
        app.set_online_model(planner)
        close()

    def clear():
        app.clear_online_model()
        close()

    actions = ttk.Frame(frame)
    actions.pack(fill="x")
    ttk.Button(actions, text="清除 API 配置", command=clear).pack(side="left")
    ttk.Button(actions, text="从环境变量载入", command=lambda: apply(True)).pack(side="left", padx=5)
    ttk.Button(actions, text="应用配置", style="Primary.TButton", command=apply).pack(side="right")
    window.protocol("WM_DELETE_WINDOW", close)
    window.grab_set()


def open_theme_dialog(app):
    window = tk.Toplevel(app.root)
    window.title("PPT 风格")
    window.transient(app.root)
    frame = ttk.Frame(window, padding=16)
    frame.pack()
    names = ["自动匹配", *(item.label for item in THEMES.values())]
    choice = tk.StringVar(value=app.theme_choice.get())
    hints = tk.StringVar(value=app.theme_keyword.get())
    ttk.Label(frame, text="风格").pack(anchor="w")
    ttk.Combobox(frame, values=names, textvariable=choice, state="readonly", width=31).pack(fill="x", pady=(3, 12))
    ttk.Label(frame, text="关键词（例如节能减排、论文答辩、蓝色科技）").pack(anchor="w")
    ttk.Entry(frame, textvariable=hints, width=37).pack(fill="x", pady=(4, 9))

    def save():
        app.set_theme(choice.get(), hints.get())
        window.destroy()

    ttk.Button(frame, text="应用风格", style="Primary.TButton", command=save).pack(anchor="e")


def open_chart_data_dialog(app, filename, columns, apply):
    window = tk.Toplevel(app.root)
    window.title("选择图表数据列")
    window.transient(app.root)
    frame = ttk.Frame(window, padding=16)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text=filename, wraplength=330).pack(anchor="w", pady=(0, 8))
    category = tk.StringVar(value=columns[0])
    value = tk.StringVar(value=columns[1])
    for label, variable in (("类别列", category), ("数值列", value)):
        ttk.Label(frame, text=label).pack(anchor="w")
        ttk.Combobox(frame, values=columns, textvariable=variable, state="readonly", width=32).pack(fill="x", pady=(0, 8))
    ttk.Label(frame, text="生成候选后，可查看数据差异并确认。", wraplength=330).pack(anchor="w")

    def submit():
        if category.get() == value.get():
            messagebox.showerror("图表数据", "类别列和数值列需要选择不同的列。", parent=window)
            return
        category_column, value_column = category.get(), value.get()
        window.destroy()
        apply(category_column, value_column)

    ttk.Button(frame, text="生成数据更新候选", style="Primary.TButton", command=submit).pack(anchor="e", pady=(8, 0))
    window.grab_set()


class ImageDialog:
    def __init__(self, app):
        self.app = app
        self.outline, self.sources = app.outline
        self.results = []
        self.illustration = None
        self.display_image = None
        self.window = window = tk.Toplevel(app.root)
        window.title("为页面配图")
        window.transient(app.root)
        frame = ttk.Frame(window, padding=14)
        frame.pack(fill="both", expand=True)
        inputs = ttk.Frame(frame)
        inputs.pack(fill="x")
        self.pages = ttk.Combobox(inputs, state="readonly", values=[
            f"{i} · {p.title}" for i, p in enumerate(self.outline.slides, 1)
        ], width=42)
        self.pages.pack(side="left", padx=(0, 8))
        self.pages.current(min(max(app.pages.current(), 0), len(self.outline.slides) - 1))
        self.pages.bind("<<ComboboxSelected>>", lambda _: self.change_page())
        ttk.Button(inputs, text="移除此页配图", command=self.remove).pack(side="left")
        self.keyword = tk.StringVar()
        self.can_search = app.mode.get() != "离线回放"
        search = ttk.Frame(frame)
        if self.can_search:
            search.pack(fill="x", pady=8)
        ttk.Entry(search, width=24, textvariable=self.keyword).pack(side="left", padx=(0, 5))
        ttk.Button(search, text="搜索中国图片", command=self.search).pack(side="left", padx=2)
        ttk.Button(search, text="搜索 Commons", command=lambda: self.search(chinese=False)).pack(side="left", padx=2)
        if app.online_ready:
            ttk.Button(search, text="按大纲推荐并搜索", command=self.suggest).pack(side="left", padx=2)
        self.matches = tk.Listbox(frame, width=67, height=5, exportselection=False)
        if self.can_search:
            self.matches.pack(fill="x")
        self.matches.bind("<Double-1>", lambda _: self.preview_result())
        options = ttk.Frame(frame)
        options.pack(fill="x", pady=6)
        if self.can_search:
            ttk.Button(options, text="预览搜索结果", command=self.preview_result).pack(side="left", padx=(0, 5))
            ttk.Button(options, text="打开图片来源", command=self.open_result).pack(side="left", padx=(0, 5))
        ttk.Button(options, text="选择本地图片", command=self.local_file).pack(side="left")
        local = [item.illustration for item in self.sources.values() if item.illustration]
        self.material_pictures = local
        self.local_list = ttk.Combobox(options, values=[i.label for i in local], state="readonly", width=18)
        if local:
            self.local_list.pack(side="left", padx=5)
            self.local_list.bind("<<ComboboxSelected>>", lambda _: self.show(local[self.local_list.current()]))
        self.preview = ttk.Label(frame, anchor="center")
        self.preview.pack(fill="x", pady=6)
        self.caption = tk.StringVar()
        ttk.Label(frame, textvariable=self.caption, wraplength=580).pack(fill="x")
        ttk.Button(frame, text="采用到所选页面", style="Primary.TButton", command=self.adopt).pack(anchor="e", pady=(8, 0))
        self.change_page()
        window.grab_set()

    @property
    def page(self):
        return self.pages.current() + 1

    def change_page(self):
        self.keyword.set(self.outline.slides[self.page - 1].title)
        self.results = []
        self.matches.delete(0, "end")
        self.show(self.app.illustrations.get(self.page))

    def show(self, illustration):
        if not self.window.winfo_exists():
            return
        self.illustration = illustration
        if illustration is None:
            self.preview.configure(image="", text="选择一张图片预览")
            self.caption.set("")
            return
        with Image.open(BytesIO(illustration.png)) as image:
            image.thumbnail((480, 250))
            self.display_image = ImageTk.PhotoImage(image)
        self.preview.configure(image=self.display_image, text="")
        self.caption.set(" · ".join(part for part in (illustration.label, illustration.credit) if part))

    def _search(self, query, planner=None, *, chinese=True):
        if self.app.busy or not self.can_search:
            return
        page, topic, outline = self.page, self.app.brief_vars["topic"].get(), self.outline
        try:
            self.app.guard_credentials(query, topic)
        except ValueError as exc:
            self.app._error(exc)
            return

        def work():
            chosen = workflow.suggest_visual_query(planner, outline, page, topic) if planner else query
            self.app.guard_credentials(chosen)
            if chinese:
                return chosen, search_china_images(chosen)
            payload, = call_tools([("search_slide_images", {"query": chosen})])
            return chosen, [SearchImage.model_validate(image) for image in payload["images"]]

        def done(result):
            if not self.window.winfo_exists() or self.page != page:
                return
            chosen, self.results = result
            self.keyword.set(chosen)
            self.matches.delete(0, "end")
            for image in self.results:
                self.matches.insert("end", f"{image.title}  ·  {image.license}")
            self.caption.set(f"找到 {len(self.results)} 张图片，选择后预览" if self.results else "没有找到合适结果，可换成更具体的主题、地点或机构")
            self.app.status.set("图片搜索完成")

        self.app._submit("正在检索中国网站图片…" if chinese else "正在查询 Wikimedia Commons…", work, done)

    def search(self, *, chinese=True):
        self._search(self.keyword.get().strip(), chinese=chinese)

    def suggest(self):
        if self.app.busy or not self.app.online_ready:
            return
        try:
            planner = self.app._planner()
        except ValueError as exc:
            self.app._error(exc)
            return
        self._search(self.keyword.get().strip(), planner)

    def preview_result(self):
        selection = self.matches.curselection()
        if self.app.busy or not self.can_search or not selection:
            return
        item = self.results[selection[0]]
        page = self.page

        def done(artwork):
            if self.window.winfo_exists() and self.page == page:
                self.show(artwork)
                self.app.status.set("图片预览已就绪")

        self.app._submit("正在下载获选图片预览…", lambda: fetch_illustration(item), done)

    def open_result(self):
        selection = self.matches.curselection()
        if selection:
            webbrowser.open(str(self.results[selection[0]].source_url))

    def local_file(self):
        if self.app.busy:
            return
        name = filedialog.askopenfilename(
            parent=self.window, filetypes=[("图片", " ".join("*" + ext for ext in sorted(IMAGE_EXTENSIONS)))],
        )
        if name:
            try:
                path = Path(name)
                png, _ = normalize_image(path.read_bytes())
                self.show(Illustration(png, path.name))
            except (OSError, ValueError) as exc:
                self.app._error(exc)

    def adopt(self):
        if self.illustration:
            self.app.set_illustration(self.page, self.illustration)
            self.window.destroy()

    def remove(self):
        self.app.set_illustration(self.page, None)
        self.show(None)


def open_research_dialog(app):
    if not app.outline:
        return
    items = [source for source in app.outline[1].values() if source.source_url]
    if not items:
        return
    window = tk.Toplevel(app.root)
    window.title("联网文字与数据资料")
    window.transient(app.root)
    frame = ttk.Frame(window, padding=14)
    frame.pack(fill="both", expand=True)
    matches = tk.Listbox(frame, width=76, height=7, exportselection=False)
    matches.pack(fill="x")
    detail = tk.Text(frame, width=76, height=9, wrap="word", state="disabled")
    detail.pack(fill="both", expand=True, pady=6)
    buttons = ttk.Frame(frame)
    buttons.pack(fill="x")

    def selected():
        index = matches.curselection()
        return items[index[0]] if index else items[0]

    def display(_=None):
        source = selected()
        app._text(detail, source.text + "\n\n" + source.source_url)
        save.state(["!disabled" if source.path.suffix == ".csv" else "disabled"])

    def save_csv():
        source = selected()
        if source.path.suffix != ".csv":
            return
        name = filedialog.asksaveasfilename(parent=window, defaultextension=".csv", initialfile=source.path.name,
                                            filetypes=[("CSV 数据", "*.csv")])
        if name:
            try:
                Path(name).write_text(source.text, encoding="utf-8-sig")
            except OSError as exc:
                app._error(exc)

    ttk.Button(buttons, text="打开来源网页", command=lambda: webbrowser.open(selected().source_url)).pack(side="left")
    save = ttk.Button(buttons, text="保存数据 CSV…", command=save_csv)
    save.pack(side="left", padx=6)
    for item in items:
        category = "数据" if item.path.suffix == ".csv" else "文字"
        matches.insert("end", f"{category} · {item.source_publisher or '网页'} · {item.source_title or item.path.stem}")
    matches.selection_set(0)
    matches.bind("<<ListboxSelect>>", display)
    display()


def open_font_dialog(app):
    from tkinter import font as tkfont
    from ppt_agent.fonts import family_name, locate_family, select_index

    if app.busy:
        return
    window = tk.Toplevel(app.root)
    window.title("选择文稿字体")
    window.transient(app.root)
    frame = ttk.Frame(window, padding=16)
    frame.pack(fill="both", expand=True)
    installed = sorted(set(tkfont.families(app.root)), key=str.casefold)
    if app.font_override and app.font_override not in installed:
        installed.insert(0, app.font_override)
    displayed = app.font_override or ""
    try:
        detected = app._font()
        if detected["font_path"] and not displayed:
            displayed = family_name(detected["font_path"], detected["font_index"])
    except (OSError, ValueError):
        pass
    selected = tk.StringVar(value=displayed)
    local = {}
    ttk.Label(frame, text="从本机字体列表选择，也可以输入字体名称").pack(anchor="w")
    combo = ttk.Combobox(frame, textvariable=selected, values=installed, width=42)
    combo.pack(fill="x", pady=(5, 10))
    ttk.Label(frame, text="示例：标题正文  中文字体  PPT Agent 123").pack(anchor="w", pady=3)
    sample = ttk.Label(frame, text="标题正文  中文字体  PPT Agent 123")
    sample.pack(fill="x", pady=6)
    combo.bind("<<ComboboxSelected>>", lambda _: sample.configure(font=(selected.get(), 15)))
    mode = tk.StringVar(value="整份文稿")

    def browse():
        path = filedialog.askopenfilename(parent=window, filetypes=[("字体文件", "*.ttf *.otf *.ttc *.otc")])
        if path:
            try:
                font_path = Path(path)
                index = select_index(font_path)
                name = family_name(font_path, index)
            except (OSError, ValueError) as exc:
                messagebox.showerror("字体文件", str(exc), parent=window)
                return
            local[name] = (font_path, index)
            selected.set(name)
            sample.configure(font=(name, 15))

    choices = ttk.Frame(frame)
    choices.pack(fill="x", pady=6)
    ttk.Button(choices, text="从字体文件选择…", command=browse).pack(side="left")
    if app.draft or app.store:
        ttk.Combobox(choices, textvariable=mode, values=("整份文稿", "当前页面", "仅用于新生成"),
                     state="readonly", width=13).pack(side="right")

    def apply():
        family = selected.get().strip()
        if not family:
            messagebox.showinfo("字体", "请先选择字体", parent=window)
            return
        try:
            font_file = local.get(family) or locate_family(family)
        except (OSError, ValueError):
            font_file = None
        window.destroy()
        app.apply_font(family, font_file, mode.get())

    ttk.Button(frame, text="应用字体", style="Primary.TButton", command=apply).pack(anchor="e", pady=(6, 0))


class TemplateDialog:
    def __init__(self, app, *, on_adopt=None):
        self.app = app
        self.on_adopt = on_adopt or app.set_template
        self.entries = []
        self.thumbnails = []
        self.window = window = tk.Toplevel(app.root)
        window.title("为当前文稿套用模板" if on_adopt else "选择风格和 PPT 模板")
        window.transient(app.root)
        frame = ttk.Frame(window, padding=14)
        frame.pack(fill="both", expand=True)
        self.location = tk.StringVar(value=str(app.template_directory))
        ttk.Label(frame, textvariable=self.location, wraplength=570).pack(anchor="w")
        actions = ttk.Frame(frame)
        actions.pack(fill="x", pady=7)
        ttk.Button(actions, text="选择模板工作区…", command=self.change_directory).pack(side="left")
        ttk.Button(actions, text="扫描工作区", command=lambda: self.refresh(scan=True)).pack(side="left", padx=(4, 0))
        ttk.Button(actions, text="导入 PPT 模板…", command=self.import_files).pack(side="left", padx=4)
        ttk.Button(actions, text="导入模板 ZIP…", command=lambda: self.import_files(archive=True)).pack(side="left", padx=4)
        row = ttk.Frame(frame)
        row.pack(fill="x", pady=5)
        ttk.Label(row, text="风格").pack(side="left")
        self.style = tk.StringVar(value="全部模板")
        picker = ttk.Combobox(row, textvariable=self.style, state="readonly", width=13,
                              values=("全部模板", *STYLE_KEYWORDS, "未分类"))
        picker.pack(side="left", padx=5)
        picker.bind("<<ComboboxSelected>>", lambda _: self.refresh())
        self.query = tk.StringVar()
        ttk.Entry(row, textvariable=self.query, width=25).pack(side="left")
        self.online = tk.BooleanVar(value=False)
        if app.online_ready:
            ChoiceCheckbutton(row, text="用在线模型优化排序", variable=self.online).pack(side="left", padx=6)
            ttk.Label(frame, text="在线排序会发送关键词、大纲标题和候选模板的名称、标签与版式。",
                      wraplength=590).pack(anchor="w")
        ttk.Button(row, text="搜索", command=self.refresh).pack(side="right")
        self.cards = ttk.Frame(frame)
        self.cards.pack(fill="x", pady=(2, 8))
        self.matches = tk.Listbox(frame, height=5, width=76, exportselection=False)
        self.matches.pack(fill="both", expand=True)
        self.matches.bind("<Double-1>", lambda _: self.adopt())
        self.note = tk.StringVar()
        ttk.Label(frame, textvariable=self.note, wraplength=590).pack(anchor="w", pady=7)
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="检查模板适配", command=self.review_adaptation).pack(side="left", padx=(0, 5))
        if on_adopt is None and app.mode.get() == "离线回放":
            ttk.Button(buttons, text="使用回放配色", command=self.use_builtin).pack(side="left")
        ttk.Button(buttons, text="采用所选模板", style="Primary.TButton", command=self.adopt).pack(side="right")
        window.grab_set()
        self.refresh(scan_if_empty=True)

    def change_directory(self):
        if self.app.busy:
            return
        path = filedialog.askdirectory(parent=self.window, title="选择本地 PPT 模板工作区")
        if path:
            self.app.template_directory = Path(path)
            self.location.set(path)
            self.refresh(scan=True)

    def _show(self, results, note, previews):
        if not self.window.winfo_exists():
            return
        self.entries = results
        self.matches.delete(0, "end")
        for entry in results:
            self.matches.insert("end", f"{entry.name}  ·  {entry.style} · {len(entry.layouts)} 种版式")
        for widget in self.cards.winfo_children():
            widget.destroy()
        self.thumbnails = []
        for index, image in enumerate(previews):
            card = ttk.Frame(self.cards)
            card.grid(row=index // 3, column=index % 3, padx=4, pady=3, sticky="nw")
            preview = ImageTk.PhotoImage(image, master=self.window) if image else None
            if preview:
                self.thumbnails.append(preview)
            properties = {"image": preview, "compound": "top"} if preview else {}
            ttk.Button(card, text=results[index].name[:18], command=lambda i=index: self.select_result(i),
                       **properties).pack()
        if results:
            self.select_result(0)
        filtered = self.style.get() in STYLE_KEYWORDS
        count = f"当前风格有 {len(results)} 套，首批目标为 5 套。" if filtered else f"找到 {len(results)} 套模板。"
        default = (count + " 点击缩略图或列表选择模板。" if results else
                   "这个风格暂无匹配模板。请选择其他风格，或导入 .pptx、.potx 或 ZIP 模板包。")
        self.note.set(note or default)

    def select_result(self, index):
        self.matches.selection_clear(0, "end")
        self.matches.selection_set(index)
        self.matches.see(index)

    def _previews(self, library, entries, settings):
        previews = []
        for entry in entries[:5]:
            try:
                snapshot = inspect_template_cover(library.read(entry))
                image, _ = make_preview(snapshot, snapshot.slides[0].slide_id, **settings)
                image.thumbnail((173, 98))
            except (OSError, ValueError, KeyError):
                image = None
            previews.append(image)
        return previews

    def _font(self):
        try:
            return self.app._font()
        except (OSError, ValueError):
            return {"font_path": None, "font_index": 0}

    def import_files(self, *, archive=False):
        if self.app.busy:
            return
        if archive:
            name = filedialog.askopenfilename(parent=self.window, title="导入模板 ZIP", filetypes=[("ZIP 模板包", "*.zip")])
            names = (name,) if name else ()
        else:
            names = filedialog.askopenfilenames(parent=self.window, filetypes=[
                ("PowerPoint 模板和文稿", ("*.pptx", "*.potx")), ("所有文件", "*"),
            ])
        if not names:
            return
        root, style, settings = self.app.template_directory, self.style.get(), self._font()
        keywords = STYLE_MARK.format(style) if style in STYLE_KEYWORDS and not archive else ""

        def work():
            library = TemplateLibrary(root)
            valid, errors = 0, []
            for value in names:
                try:
                    if archive:
                        entries, rejected = library.import_archive(Path(value))
                        valid += len(entries)
                        errors.extend(rejected)
                    else:
                        library.import_file(Path(value), keywords)
                        valid += 1
                except (OSError, ValueError) as exc:
                    errors.append(f"{Path(value).name}：{exc}")
            note = f"已登记 {valid} 个文件。"
            if errors:
                note += f" {len(errors)} 个导入失败：{errors[0]}"
            entries = library.search("", style=style if style != "全部模板" and not archive else None)
            return entries, note, self._previews(library, entries, settings)

        def done(result):
            if self.window.winfo_exists():
                if archive:
                    self.style.set("全部模板")
                self._show(*result)

        self.app._submit("正在导入模板并生成缩略图…", work, done)

    def refresh(self, *, scan=False, scan_if_empty=False):
        if self.app.busy:
            return
        root, query = self.app.template_directory, self.query.get().strip()
        style, settings = self.style.get(), self._font()
        filter_style = None if style == "全部模板" else style
        planner = None
        if self.online.get() and self.app.online_ready and not (scan or scan_if_empty):
            planner = self.app._planner()
        outline = self.app.outline[0] if self.app.outline else None
        context = "、".join(slide.title for slide in outline.slides) if outline else ""

        def work():
            library = TemplateLibrary(root)
            if scan or (scan_if_empty and not library.search("")):
                count, errors = library.scan()
                note = f"扫描识别 {count} 个文件。" if count else "当前文件夹没有可用的 .pptx 或 .potx 模板。"
                if errors:
                    note += f" {len(errors)} 个文件或目录无法读取。{errors[0]}"
                entries = library.search(query, style=filter_style)
                return entries, note, self._previews(library, entries, settings)
            errors = []
            entries = library.search(query, planner=planner, context=context, online_failure=errors.append, style=filter_style)
            return entries, ("在线排序暂时不可用，已显示本地排序。" if errors else ""), self._previews(library, entries, settings)

        status = "正在扫描模板工作区…" if scan or scan_if_empty else "正在搜索本地模板…"
        self.app._submit(status, work, lambda result: self._show(*result))

    def adopt(self):
        found = self.matches.curselection()
        if not self.app.busy and found:
            self.window.destroy()
            self.on_adopt(self.app.template_directory, self.entries[found[0]])

    def review_adaptation(self):
        found = self.matches.curselection()
        if self.app.busy or not found:
            return
        entry, directory = self.entries[found[0]], self.app.template_directory

        def work():
            return describe_template(TemplateLibrary(directory).read(entry), entry.name, style=entry.style)

        def done(profile):
            if self.window.winfo_exists():
                self.note.set(profile.summary())
                self.app.status.set("模板适配检查完成")

        self.app._submit("正在分析模板页、可编辑文字区和媒体…", work, done)

    def use_builtin(self):
        if not self.app.busy:
            self.app.set_template(None, None)
            self.window.destroy()
