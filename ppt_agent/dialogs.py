"""Small Workbench dialogs for configuring the model and choosing slide images."""

import os
from pathlib import Path
import sqlite3
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from io import BytesIO
import webbrowser

from PIL import Image, ImageDraw, ImageTk

from ppt_agent import workflow
from ppt_agent.media import IMAGE_EXTENSIONS, clipboard_illustration, fetch_illustration, local_illustration, search_images
from ppt_agent.picture_edit import PLACEMENTS
from ppt_agent.planner import ApiPlanner, DEEPSEEK_BASE_URL, DEEPSEEK_MODEL, PlanningError
from ppt_agent.templates import TemplateLibrary
from ppt_agent.template_catalog import PILOT_LIBRARY, PILOT_OUTPUT, UNCATEGORIZED
from ppt_agent.template_native import inspect_template, pin_template
from ppt_agent.web_research import query_for, rank_results


def center_window(window, parent, width, height):
    width = min(width, parent.winfo_screenwidth() - 70)
    height = min(height, parent.winfo_screenheight() - 110)
    x = max(0, min(parent.winfo_rootx() + (parent.winfo_width() - width) // 2,
                   parent.winfo_screenwidth() - width))
    y = max(0, min(parent.winfo_rooty() + (parent.winfo_height() - height) // 2,
                   parent.winfo_screenheight() - height - 50))
    window.geometry(f"{width}x{height}+{x}+{y}")


def open_research_dialog(app):
    window = tk.Toplevel(app.root)
    window.title("联网检索")
    window.transient(app.root)
    center_window(window, app.root, 720, 510)
    frame = ttk.Frame(window, padding=18)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text=(
        "适合补充术语、背景脉络，或寻找公开演示的组织方式。DeepSeek 整理检索词，"
        "境内检索服务查询资料，应用按域名白名单核验来源。"
    ), wraplength=650).pack(anchor="w")
    ttk.Label(frame, text=(
        "在线模型模式可以开启。资料摘要用来补充用户材料，公开演示仅参考结构。"
        "需要引用统计、时效信息或专业结论时，请打开原文核实。搜索超时或无结果时，仍可使用本地材料生成。"
    ), wraplength=650).pack(anchor="w", pady=(8, 12))
    research = app.research_result
    if research is None:
        ttk.Label(frame, text="开启「联网补充资料与演示参考」后生成大纲，即可在这里查看本次结果。"
                  ).pack(anchor="w")
        return
    results = []
    for source in research.sources.values():
        title, _, excerpt = source.text.partition("\n")
        results.append(("背景资料", title, source.source_url, excerpt))
    results.extend(("演示结构参考", item.title, item.url, item.guidance) for item in research.examples)
    listing = tk.Listbox(frame, height=7, exportselection=False)
    listing.pack(fill="x", pady=(0, 8))
    for kind, title, _, _ in results:
        listing.insert("end", f"{kind}  ·  {title}")
    detail = tk.StringVar(master=window)
    ttk.Label(frame, textvariable=detail, wraplength=650).pack(anchor="w")

    def show_detail(_=None):
        if selected := listing.curselection():
            _, _, url, excerpt = results[selected[0]]
            detail.set(f"{excerpt}\n{url}".strip())

    def open_link(_=None):
        if selected := listing.curselection():
            webbrowser.open(results[selected[0]][2])

    listing.bind("<<ListboxSelect>>", show_detail)
    listing.bind("<Double-1>", open_link)
    listing.selection_set(0)
    show_detail()
    ttk.Button(frame, text="在浏览器中打开来源", command=open_link).pack(anchor="w", pady=8)
    if research.missing:
        ttk.Label(frame, text="。".join(research.missing) + "。", wraplength=650).pack(anchor="w")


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
            planner = ApiPlanner.from_environment(user_environment=True) if from_environment else ApiPlanner.configure(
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
    def __init__(self, app, *, document_page=None, editor_page=None, on_illustration=None, keyword=""):
        self.app = app
        self.outline, self.sources = app.outline or (None, {})
        self.document_page = document_page
        self.editor_page = editor_page
        self.on_illustration = on_illustration
        self.for_outline = (document_page is None and editor_page is None
                            and self.outline is not None and not app._uses_native_template)
        self.results = []
        self.illustration = None
        self.display_image = None
        self.window = window = tk.Toplevel(app.root)
        window.title("插入图片到当前页" if document_page is not None else "图片与截图素材")
        window.transient(app.root)
        frame = ttk.Frame(window, padding=14)
        frame.pack(fill="both", expand=True)
        inputs = ttk.Frame(frame)
        inputs.pack(fill="x")
        self.pages = ttk.Combobox(inputs, state="readonly", values=[
            f"{i} · {p.title}" for i, p in enumerate(self.outline.slides, 1)
        ] if self.for_outline else (), width=42)
        self.placement = tk.StringVar(master=window, value=PLACEMENTS[0])
        if self.for_outline:
            self.pages.pack(side="left", padx=(0, 8))
            self.pages.current(min(max(app.pages.current(), 0), len(self.outline.slides) - 1))
            self.pages.bind("<<ComboboxSelected>>", lambda _: self.change_page())
            ttk.Button(inputs, text="移除此页配图", command=self.remove).pack(side="left")
        elif document_page is not None:
            ttk.Label(inputs, text=f"当前页 · 第 {document_page + 1} 页").pack(side="left", padx=(0, 10))
            ttk.Combobox(inputs, state="readonly", values=PLACEMENTS, textvariable=self.placement,
                         width=14).pack(side="left")
        elif editor_page is not None:
            ttk.Label(inputs, text=f"为大纲第 {editor_page} 页选择配图").pack(anchor="w")
        else:
            ttk.Label(inputs, text="可先收集素材，生成大纲后配图，或为已打开的文稿插图。").pack(anchor="w")
        self.keyword = tk.StringVar()
        search = ttk.Frame(frame)
        if app.is_online:
            search.pack(fill="x", pady=8)
        ttk.Entry(search, width=35, textvariable=self.keyword).pack(side="left", padx=(0, 5))
        ttk.Button(search, text="搜索境内图片", command=self.search).pack(side="left", padx=2)
        if app.online_ready and self.for_outline:
            ttk.Button(search, text="按大纲推荐并搜索", command=self.suggest).pack(side="left", padx=2)
        self.matches = tk.Listbox(frame, width=67, height=5, exportselection=False)
        if app.is_online:
            self.matches.pack(fill="x")
        self.matches.bind("<Double-1>", lambda _: self.preview_result())
        options = ttk.Frame(frame)
        options.pack(fill="x", pady=6)
        if app.is_online:
            ttk.Button(options, text="预览搜索结果", command=self.preview_result).pack(side="left", padx=(0, 5))
        ttk.Button(options, text="选择本地图片", command=self.local_file).pack(side="left")
        ttk.Button(options, text="粘贴图片／截图", command=self.paste).pack(side="left", padx=5)
        if os.name == "nt":
            ttk.Button(options, text="打开系统截图", command=self.capture).pack(side="left")
        local = [item.illustration for item in self.sources.values() if item.illustration]
        self.material_pictures = local
        self.local_list = ttk.Combobox(options, values=[i.label for i in local], state="readonly", width=18)
        if local:
            self.local_list.pack(side="left", padx=5)
            self.local_list.bind("<<ComboboxSelected>>", lambda _: self.show(local[self.local_list.current()]))
        library_row = ttk.Frame(frame)
        library_row.pack(fill="x", pady=(0, 6))
        ttk.Label(library_row, text="素材库").pack(side="left")
        self.library_list = ttk.Combobox(library_row, state="readonly", width=26)
        self.library_list.pack(side="left", padx=5)
        self.library_list.bind("<<ComboboxSelected>>", self.load_saved)
        self.asset_name = tk.StringVar(master=window)
        ttk.Entry(library_row, width=19, textvariable=self.asset_name).pack(side="left", padx=(8, 4))
        ttk.Button(library_row, text="存入素材库", command=self.save_asset).pack(side="left")
        self.preview = ttk.Label(frame, anchor="center")
        self.preview.pack(fill="x", pady=6)
        self.caption = tk.StringVar()
        ttk.Label(frame, textvariable=self.caption, wraplength=580).pack(fill="x")
        if self.for_outline or document_page is not None or on_illustration is not None:
            ttk.Button(frame, text="生成插图候选" if document_page is not None else "采用到所选页面",
                       style="Primary.TButton", command=self.adopt).pack(anchor="e", pady=(8, 0))
        self.change_page()
        if keyword:
            self.keyword.set(keyword)
        self.saved = []
        try:
            self.refresh_library()
        except (OSError, sqlite3.Error) as exc:
            self.caption.set(f"暂时无法读取素材库。{exc}")
        window.grab_set()

    @property
    def page(self):
        return self.pages.current() + 1 if self.for_outline else (self.document_page or 0) + 1

    def change_page(self):
        self.keyword.set(self.outline.slides[self.page - 1].title if self.for_outline else "")
        self.results = []
        self.matches.delete(0, "end")
        self.show(self.app.illustrations.get(self.page) if self.for_outline else None)

    def show(self, illustration):
        if not self.window.winfo_exists():
            return
        self.illustration = illustration
        self.asset_name.set(illustration.label if illustration else "")
        if illustration is None:
            self.preview.configure(image="", text="选择一张图片预览")
            self.caption.set("")
            return
        with Image.open(BytesIO(illustration.png)) as image:
            image.thumbnail((480, 250))
            self.display_image = ImageTk.PhotoImage(image)
        self.preview.configure(image=self.display_image, text="")
        self.caption.set(" · ".join(part for part in (illustration.label, illustration.credit) if part))

    def _search(self, query, *, from_outline=False):
        if self.app.busy or not self.app.is_online:
            return
        if not self.app.online_ready:
            self.caption.set("请先配置 DeepSeek 在线模型。")
            return
        if not from_outline and not query:
            self.caption.set("请输入图片关键词。")
            return
        page, topic, outline = self.page, self.app.brief_vars["topic"].get(), self.outline
        planner = self.app.online_planner
        try:
            self.app.guard_credentials(query, topic)
        except ValueError as exc:
            self.app._error(exc)
            return

        def work():
            chosen = (workflow.suggest_visual_query(planner, outline, page, topic) if from_outline
                      else query_for(planner, query, "image"))
            images = search_images(chosen)
            order = rank_results(planner, chosen, [(item.title, item.credit) for item in images], "image")
            return chosen, [images[index] for index in order]

        def done(result):
            if not self.window.winfo_exists() or self.page != page:
                return
            chosen, self.results = result
            self.keyword.set(chosen)
            self.matches.delete(0, "end")
            for image in self.results:
                self.matches.insert("end", f"{image.title}  ·  {image.license}")
            self.caption.set(f"找到 {len(self.results)} 张图片，选择后预览" if self.results else "未找到合适的可复用图片，可改用更具体的中文关键词。")
            self.app.status.set("图片搜索完成")

        self.app._submit("正在查询境内图片…", work, done)

    def search(self):
        self._search(self.keyword.get().strip())

    def suggest(self):
        self._search(self.keyword.get().strip(), from_outline=True)

    def preview_result(self):
        selection = self.matches.curselection()
        if self.app.busy or not self.app.is_online or not selection:
            return
        item = self.results[selection[0]]
        page = self.page

        def done(artwork):
            if self.window.winfo_exists() and self.page == page:
                self.show(artwork)
                self.app.status.set("图片预览已就绪")

        self.app._submit("正在下载获选图片预览…", lambda: fetch_illustration(item), done)

    def local_file(self):
        if self.app.busy:
            return
        name = filedialog.askopenfilename(
            parent=self.window, filetypes=[("图片", " ".join("*" + ext for ext in sorted(IMAGE_EXTENSIONS)))],
        )
        if name:
            try:
                self.show(local_illustration(Path(name)))
            except (OSError, ValueError) as exc:
                self.caption.set(str(exc))

    def paste(self):
        if not self.app.busy:
            try:
                self.show(clipboard_illustration())
            except (OSError, ValueError, NotImplementedError) as exc:
                self.caption.set(str(exc))

    def capture(self):
        if not self.app.busy:
            try:
                os.startfile("ms-screenclip:")
            except OSError:
                self.caption.set("可按 Win + Shift + S 截图，再点「粘贴图片／截图」。")
            else:
                self.caption.set("框选内容后返回此窗口，点击「粘贴图片／截图」。")

    def refresh_library(self, selected=None):
        self.saved = self.app.image_library.entries()
        self.library_list.configure(values=[label for _, label in self.saved])
        if selected is not None:
            self.library_list.current(next(i for i, (key, _) in enumerate(self.saved) if key == selected))
        else:
            self.library_list.set("")

    def load_saved(self, _=None):
        index = self.library_list.current()
        if not self.app.busy and 0 <= index < len(self.saved):
            try:
                self.show(self.app.image_library.read(self.saved[index][0]))
            except (OSError, ValueError, sqlite3.Error) as exc:
                self.caption.set(str(exc))

    def save_asset(self):
        if self.app.busy:
            return
        if self.illustration is None:
            self.caption.set("请先选择或粘贴一张图片。")
            return
        try:
            key = self.app.image_library.save(self.illustration, self.asset_name.get())
            self.refresh_library(key)
            self.load_saved()
        except (OSError, ValueError, sqlite3.Error) as exc:
            self.caption.set(str(exc))
        else:
            self.caption.set(f"已存入素材库 · {self.asset_name.get()}")

    def adopt(self):
        if not self.app.busy and self.illustration:
            if self.on_illustration is not None:
                self.on_illustration(self.illustration)
            elif self.document_page is not None:
                self.app.insert_picture(self.document_page, self.illustration, self.placement.get())
            else:
                self.app.set_illustration(self.page, self.illustration)
            self.window.destroy()

    def remove(self):
        if not self.app.busy:
            self.app.set_illustration(self.page, None)
            self.show(None)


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
    PICK_CATEGORY = "请选择分类"

    def __init__(self, app, *, on_adopt=None):
        self.app = app
        self.on_adopt = on_adopt or app.set_template
        self.is_generation = on_adopt is None
        self.entries = []
        self.window = window = tk.Toplevel(app.root)
        window.title("为当前文稿套用模板" if on_adopt else "本地 PPT 模板库")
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
        self.tags = tk.StringVar()
        ttk.Entry(actions, textvariable=self.tags, width=16).pack(side="left", padx=4)
        ttk.Label(actions, text="可选导入标签").pack(side="left")
        row = ttk.Frame(frame)
        row.pack(fill="x", pady=5)
        self.query = tk.StringVar()
        query_entry = ttk.Entry(row, textvariable=self.query, width=34)
        query_entry.pack(side="left")
        self.category = tk.StringVar(value=self.PICK_CATEGORY if self.is_generation else "全部")
        self.category_picker = ttk.Combobox(row, textvariable=self.category,
                                            values=(self.PICK_CATEGORY, "全部", UNCATEGORIZED),
                                            state="readonly", width=17)
        self.category_picker.pack(side="left", padx=4)
        self.category_picker.bind("<<ComboboxSelected>>", lambda _: self.refresh())
        self.online = tk.BooleanVar(value=False)
        if app.online_ready:
            ChoiceCheckbutton(row, text="用在线模型优化排序", variable=self.online).pack(side="left", padx=6)
            ttk.Label(frame, text="在线排序会发送关键词、大纲标题和候选模板的名称、标签与版式。",
                      wraplength=590).pack(anchor="w")
        ttk.Button(row, text="搜索", command=lambda: self.refresh(search_all=True)).pack(side="right")
        query_entry.bind("<Return>", lambda _: self.refresh(search_all=True))
        self.matches = tk.Listbox(frame, height=8, width=76, exportselection=False)
        self.matches.pack(fill="both", expand=True)
        self.matches.bind("<Double-1>", lambda _: self.adopt())
        self.note = tk.StringVar()
        ttk.Label(frame, textvariable=self.note, wraplength=590).pack(anchor="w", pady=7)
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x")
        if on_adopt is None:
            ttk.Button(buttons, text="改用内置风格", command=self.use_builtin).pack(side="left")
            if app.online_ready:
                ttk.Button(buttons, text="按主题和受众推荐", command=lambda: self.refresh(recommend=True)).pack(
                    side="left", padx=4)
        ttk.Button(buttons, text="预览所选模板", command=self.preview).pack(side="left", padx=4)
        ttk.Button(buttons, text="采用所选模板", style="Primary.TButton", command=self.adopt).pack(side="right")
        window.grab_set()
        self.refresh(scan_if_empty=True, recommend=self.is_generation)

    def change_directory(self):
        if self.app.busy:
            return
        path = filedialog.askdirectory(parent=self.window, title="选择本地 PPT 模板工作区")
        if path:
            self.app.template_directory = Path(path)
            self.location.set(path)
            if self.is_generation:
                self.category.set(self.PICK_CATEGORY)
            self.refresh(scan=True, recommend=self.is_generation)

    def _show(self, results, note):
        if not self.window.winfo_exists():
            return
        self.entries = results
        self.matches.delete(0, "end")
        for entry in results:
            pages = f"{entry.slide_count} 页" if entry.slide_count else "页数待扫描"
            self.matches.insert("end", f"{entry.category}  ·  {entry.display_name}  ·  {pages}")
        default = (f"找到 {len(results)} 套模板，选择一套用于候选 PPT" if results else
                   "没有找到模板。可将 .pptx 或 .potx 放入工作区后扫描，也可直接导入文件。")
        self.note.set(note or default)

    def import_files(self):
        if self.app.busy:
            return
        names = filedialog.askopenfilenames(parent=self.window, filetypes=[
            ("PowerPoint 模板和文稿", ("*.pptx", "*.potx")), ("所有文件", "*"),
        ])
        if not names:
            return
        root, keywords = self.app.template_directory, self.tags.get().strip()

        def work():
            library = TemplateLibrary(root)
            imported, errors = [], []
            for value in names:
                try:
                    imported.append(library.import_file(Path(value), keywords))
                except (OSError, ValueError) as exc:
                    errors.append(f"{Path(value).name}：{exc}")
            note = f"已登记 {len(imported)} 个文件。"
            if errors:
                note += f" {len(errors)} 个导入失败：{errors[0]}"
            if not imported:
                return None, note, [], library.categories()
            return imported[-1], note, library.search("", category=imported[-1].category), library.categories()

        def done(result):
            if not self.window.winfo_exists():
                return
            entry, note, entries, categories = result
            self._show_categories(categories)
            if entry is None:
                self.note.set(note)
                return
            self.category.set(entry.category)
            self.query.set("")
            self._show(entries, note)
            index = next(i for i, item in enumerate(entries) if item.id == entry.id)
            self.matches.selection_set(index)
            self.matches.see(index)

        self.app._submit("正在整理本地模板库…", work, done)

    def _show_categories(self, categories):
        self.category_picker.configure(values=(self.PICK_CATEGORY, "全部", *categories, UNCATEGORIZED))

    def refresh(self, *, scan=False, scan_if_empty=False, recommend=False, search_all=False):
        if self.app.busy:
            return
        root, query = self.app.template_directory, self.query.get().strip()
        selection = self.category.get()
        if search_all and selection == self.PICK_CATEGORY and query:
            selection = "全部"
            self.category.set(selection)
        category = selection if selection not in ("全部", self.PICK_CATEGORY) else None
        topic = self.app.brief_vars["topic"].get().strip()
        audience = self.app.brief_vars["audience"].get().strip()
        recommender = self.app._planner() if recommend and topic and audience and self.app.online_ready else None
        recommendation_note = ""
        if recommend and recommender is None:
            if not topic or not audience:
                recommendation_note = "请先填写主题和受众以获得推荐，也可以手动选择分类。"
            elif self.app.online_planner is None:
                recommendation_note = "未配置在线 API，可在「模型设置」加载配置，或手动选择分类。"
            else:
                recommendation_note = "当前处于离线模式，可手动选择模板分类。"
        planner = None
        if self.online.get() and self.app.online_ready and not (scan or scan_if_empty):
            planner = self.app._planner()
        outline = self.app.outline[0] if self.app.outline else None
        context = "、".join(slide.title for slide in outline.slides) if outline else ""

        def work():
            library = TemplateLibrary(root)
            note = recommendation_note
            if scan or (scan_if_empty and (root.resolve() == PILOT_LIBRARY.resolve() or not library.search(""))):
                count, errors = library.scan()
                scan_note = f"扫描识别 {count} 个文件。" if count else "当前文件夹没有可用的 .pptx 或 .potx 模板。"
                if errors:
                    scan_note += f" {len(errors)} 个文件或目录无法读取。{errors[0]}"
                note = f"{note} {scan_note}".strip()
            categories = library.categories()
            if recommender is not None:
                try:
                    recommendation = library.recommend_category(topic, audience, recommender)
                except PlanningError as exc:
                    note = f"未能推荐分类，可手动选择。{exc}"
                else:
                    chosen = recommendation.category
                    entries = library.search("", category=chosen)
                    return entries, f"推荐分类：{chosen}。{recommendation.reason}", chosen, categories
            if selection == self.PICK_CATEGORY:
                return [], note or "请选择分类，或输入关键词搜索整个模板库。", None, categories
            errors = []
            entries = library.search(query, category=category, planner=planner, context=context,
                                     online_failure=errors.append)
            return entries, ("在线排序暂时不可用，已显示本地排序。" if errors else note), None, categories

        def done(result):
            if not self.window.winfo_exists():
                return
            entries, note, chosen, categories = result
            self._show_categories(categories)
            if chosen is not None:
                self.category.set(chosen)
                self.query.set("")
            self._show(entries, note)

        status = ("正在根据主题和受众推荐模板分类…" if recommender else
                  "正在扫描模板工作区…" if scan or scan_if_empty else "正在搜索本地模板…")
        self.note.set(status)
        self.app._submit(status, work, done)

    def preview(self):
        selected = self.matches.curselection()
        if self.app.busy or not selected:
            return
        entry = self.entries[selected[0]]
        root = self.app.template_directory
        directory = PILOT_OUTPUT / "previews" / entry.id

        def work():
            raw = TemplateLibrary(root).read(entry)
            directory.mkdir(parents=True, exist_ok=True)
            cached = sorted(directory.glob("slide-*.png"))
            if (directory / "complete").is_file() and cached:
                return cached
            source = pin_template(raw, directory)
            _, _, images = inspect_template(source, directory, previews_only=True)
            (directory / "complete").touch()
            return list(images.values())

        def done(paths):
            if not self.window.winfo_exists():
                return
            window = tk.Toplevel(self.window)
            window.title(entry.display_name)
            window.transient(self.window)
            window.preview_images = []
            for path in paths:
                with Image.open(path) as raster:
                    raster.thumbnail((320, 250))
                    photo = ImageTk.PhotoImage(raster, master=window)
                window.preview_images.append(photo)
                ttk.Label(window, text=f"原模板第 {int(path.stem.split('-')[-1])} 页", image=photo,
                          compound="top").pack(side="left", padx=6, pady=8)

        self.app._submit("正在生成原模板页面预览…", work, done)

    def adopt(self):
        found = self.matches.curselection()
        if not self.app.busy and found:
            self.window.destroy()
            self.on_adopt(self.app.template_directory, self.entries[found[0]])

    def use_builtin(self):
        if not self.app.busy:
            self.app.set_template(None, None)
            self.window.destroy()
