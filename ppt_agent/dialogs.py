"""Small Workbench dialogs for configuring the model and choosing slide images."""

import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from io import BytesIO

from PIL import Image, ImageTk

from ppt_agent import workflow
from ppt_agent.media import IMAGE_EXTENSIONS, Illustration, SearchImage, fetch_illustration, normalize_image
from ppt_agent.mcp_tools import call_tools
from ppt_agent.planner import ApiPlanner, DEEPSEEK_BASE_URL, DEEPSEEK_MODEL, ReplayPlanner
from ppt_agent.themes import THEMES


def open_model_dialog(app):
    window = tk.Toplevel(app.root)
    window.title("在线模型设置")
    window.transient(app.root)
    frame = ttk.Frame(window, padding=16)
    frame.pack(fill="both", expand=True)
    active = app.online_planner
    preset = tk.StringVar(value="DeepSeek" if not active or active.base_url == DEEPSEEK_BASE_URL else "兼容 API")
    base = tk.StringVar(value=active.base_url if active else DEEPSEEK_BASE_URL)
    model = tk.StringVar(value=active.model if active else DEEPSEEK_MODEL)
    secret = tk.StringVar(value=active.api_key if active else os.getenv("DEEPSEEK_API_KEY", ""))
    choice = ttk.Combobox(frame, textvariable=preset, values=("DeepSeek", "兼容 API"), state="readonly", width=32)
    choice.pack(anchor="w", pady=(0, 10))

    def switch(_):
        if preset.get() == "DeepSeek":
            base.set(DEEPSEEK_BASE_URL)
            model.set(DEEPSEEK_MODEL)
            secret.set(os.getenv("DEEPSEEK_API_KEY", ""))
        else:
            base.set("")
            model.set("")
            secret.set("")

    choice.bind("<<ComboboxSelected>>", switch)
    for name, var in (("API 地址", base), ("模型名称", model), ("API 密钥（仅当前会话）", secret)):
        ttk.Label(frame, text=name).pack(anchor="w")
        ttk.Entry(frame, textvariable=var, width=54, show="*" if var is secret else "").pack(fill="x", pady=(0, 7))

    def save():
        try:
            app.online_planner = ApiPlanner.configure(base.get(), model.get(), secret.get())
        except ValueError as exc:
            messagebox.showerror("模型设置", str(exc), parent=window)
            return
        app.mode.set("在线模型")
        app.status.set(f"已选择 {model.get()}，生成大纲时发起请求")
        window.destroy()

    ttk.Button(frame, text="应用配置", style="Primary.TButton", command=save).pack(anchor="e")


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


class ImageDialog:
    def __init__(self, app):
        self.app = app
        self.outline, self.sources, _ = app.outline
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
        search = ttk.Frame(frame)
        search.pack(fill="x", pady=8)
        ttk.Entry(search, width=35, textvariable=self.keyword).pack(side="left", padx=(0, 5))
        ttk.Button(search, text="搜索 Commons", command=self.search).pack(side="left", padx=2)
        ttk.Button(search, text="按大纲推荐并搜索", command=self.suggest).pack(side="left", padx=2)
        self.matches = tk.Listbox(frame, width=67, height=5, exportselection=False)
        self.matches.pack(fill="x")
        self.matches.bind("<Double-1>", lambda _: self.preview_result())
        options = ttk.Frame(frame)
        options.pack(fill="x", pady=6)
        ttk.Button(options, text="预览搜索结果", command=self.preview_result).pack(side="left", padx=(0, 5))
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

    def _search(self, query, planner=None):
        if self.app.busy:
            return
        page, topic = self.page, self.app.brief_vars["topic"].get()

        def work():
            chosen = workflow.suggest_visual_query(planner, self.outline, page, topic) if planner else query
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
            self.caption.set(f"找到 {len(self.results)} 张图片，选择后预览" if self.results else "没有找到合适结果，可换成更具体的英文关键词")
            self.app.status.set("图片搜索完成")

        self.app._submit("正在查询 Wikimedia Commons…", work, done)

    def search(self):
        self._search(self.keyword.get().strip())

    def suggest(self):
        if self.app.busy:
            return
        try:
            planner = self.app._planner()
        except ValueError as exc:
            self.app._error(exc)
            return
        self._search(self.keyword.get().strip(), None if isinstance(planner, ReplayPlanner) else planner)

    def preview_result(self):
        selection = self.matches.curselection()
        if self.app.busy or not selection:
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
