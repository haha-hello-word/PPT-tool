"""A click-through walkthrough backed by packaged, pre-generated assets."""

import json
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, ttk

from PIL import Image, ImageTk

from ppt_agent.dialogs import center_window
from ppt_agent.workflow import export_pptx


ASSETS = Path(__file__).with_name("demo_assets")
STEPS = ("导入材料", "检索与选用模板", "联网参考", "确认与编辑大纲", "预览候选 PPT", "改稿与版本", "导出成品")


class ProductDemo:
    def __init__(self, parent):
        self.data = json.loads((ASSETS / "walkthrough.json").read_text(encoding="utf-8"))
        self.window = window = tk.Toplevel(parent)
        window.title("PPT Agent · 产品流程演示")
        window.transient(parent)
        center_window(window, parent, 990, 665)
        try:
            self.images = {}
            for name in ([f"slide-{i}" for i in range(1, len(self.data["outline"]["slides"]) + 1)] + ["revision"]):
                with Image.open(ASSETS / f"{name}.png") as image:
                    self.images[name] = ImageTk.PhotoImage(image, master=window)
        except OSError:
            window.destroy()
            raise

        frame = ttk.Frame(window, padding=20)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(1, weight=1)
        self.heading = tk.StringVar(master=window)
        ttk.Label(frame, textvariable=self.heading, font=("TkDefaultFont", 16, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 14))
        navigation = ttk.Frame(frame)
        navigation.grid(row=1, column=0, sticky="nw", padx=(0, 18))
        self.buttons = []
        for index, title in enumerate(STEPS):
            button = ttk.Button(navigation, text=f"{index + 1}. {title}", width=19,
                                command=lambda index=index: self.show_step(index))
            button.pack(fill="x", pady=(0, 4))
            self.buttons.append(button)
        self.content = ttk.Frame(frame)
        self.content.grid(row=1, column=1, sticky="nsew")

        footer = ttk.Frame(frame)
        footer.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        ttk.Label(footer, text="预制演示 · 使用随包数据").pack(side="left")
        self.next_button = ttk.Button(footer, style="Primary.TButton")
        self.next_button.pack(side="right")
        self.previous_button = ttk.Button(footer, text="上一步", command=lambda: self.show_step(self.step - 1))
        self.previous_button.pack(side="right", padx=8)
        self.show_step(0)

    def show_step(self, index):
        self.step = index
        for child in self.content.winfo_children():
            child.destroy()
        self.heading.set(f"{index + 1} / {len(STEPS)}  ·  {STEPS[index]}")
        for position, button in enumerate(self.buttons):
            button.configure(style="Primary.TButton" if index == position else "TButton")
        self.previous_button.configure(state="normal" if index else "disabled")
        final = index == len(STEPS) - 1
        self.next_button.configure(text="完成演示" if final else "下一步",
                                   command=self.window.destroy if final else lambda: self.show_step(index + 1))
        (self._materials, self._templates, self._research, self._outline, self._preview,
         self._revision, self._export)[index]()

    def _label(self, text, *, parent=None, **pack):
        label = ttk.Label(parent or self.content, text=text, wraplength=610, justify="left")
        label.pack(anchor="w", **pack)
        return label

    def _text(self):
        body = ttk.Frame(self.content)
        body.pack(fill="both", expand=True, pady=(8, 0))
        scroll = ttk.Scrollbar(body)
        scroll.pack(side="right", fill="y")
        result = tk.Text(body, wrap="word", yscrollcommand=scroll.set, padx=10, pady=8, height=12)
        result.pack(side="left", fill="both", expand=True)
        scroll.configure(command=result.yview)
        return result

    @staticmethod
    def _fill(widget, text):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.insert("1.0", text)
        widget.configure(state="disabled")

    def _materials(self):
        self._label("主题  ·  课程数据整理工具调研")
        self._label("受众  ·  课程老师和同学     时长  ·  5 分钟     页数  ·  6 页", pady=(4, 10))
        materials = self.data["materials"]
        selector = ttk.Combobox(self.content, values=tuple(materials), state="readonly", width=22)
        selector.pack(anchor="w")
        selector.current(0)
        output = self._text()
        self._fill(output, materials[selector.get()])
        selector.bind("<<ComboboxSelected>>", lambda _: self._fill(output, materials[selector.get()]))

    def _templates(self):
        self._label(f"目录快照  ·  {self.data['files']} 个文件，{self.data['entries']} 套去重模板，"
                    f"{len(self.data['categories'])} 个分类")
        controls = ttk.Frame(self.content)
        controls.pack(fill="x", pady=8)
        category = ttk.Combobox(controls, values=("全部", *self.data["categories"]), state="readonly",
                                width=19)
        category.set("科技风格")
        category.pack(side="left")
        keyword = ttk.Entry(controls, width=20)
        keyword.insert(0, "第一PPT素材")
        keyword.pack(side="left", padx=8)
        listing = tk.Listbox(self.content, height=10, exportselection=False)
        listing.pack(fill="both", expand=True)

        def search(_=None):
            query = keyword.get().strip().casefold()
            listing.delete(0, "end")
            for entry in self.data["templates"]:
                name, kind = entry["name"], entry["category"]
                if category.get() in ("全部", kind) and query in f"{name} {kind}".casefold():
                    listing.insert("end", f"{kind}  ·  {name}  ·  {entry['pages']} 页")

        ttk.Button(controls, text="搜索", command=search).pack(side="left")
        category.bind("<<ComboboxSelected>>", search)
        keyword.bind("<Return>", search)
        search()
        self._label(f"本次预制成品套用「科技风格 · {self.data['template']}」的兼容背景和装饰。",
                    pady=(8, 0))

    def _research(self):
        self._label("检索词  ·  问卷调查")
        self._label("背景资料  ·  境内来源示例", pady=(14, 4))
        background = self.data["background_reference"]
        self._label(f"{background['title']}\n{background['excerpt']}\n{background['url']}")
        self._label("演示结构参考", pady=(14, 4))
        reference = self.data["structure_reference"]
        self._label(f"{reference['title']}\n{reference['guidance']}\n{reference['url']}")
        self._label("以上为演示预制快照。图表数字来自导入的问卷 CSV。", pady=(14, 0))

    def _outline(self):
        self._label("第 4 页标题从概括结论改为明确说明问卷来源。")
        output = self._text()
        pages = self.data["outline"]["slides"]

        def show(edited):
            rows = []
            for index, page in enumerate(pages, 1):
                title = self.data["before_title"] if index == 4 and not edited else page["title"]
                rows.append(f"{index:02d}  {title}\n       {page['message']}")
            self._fill(output, "\n\n".join(rows))

        show(False)
        ttk.Button(self.content, text="展示保存后的大纲", command=lambda: show(True)).pack(anchor="w", pady=(8, 0))

    def _preview(self):
        pages = self.data["outline"]["slides"]
        picker = ttk.Combobox(self.content, state="readonly", width=40,
                              values=[f"{i}. {page['title']}" for i, page in enumerate(pages, 1)])
        picker.current(0)
        picker.pack(anchor="w", pady=(0, 8))
        picture = ttk.Label(self.content, image=self.images["slide-1"])
        picture.pack(anchor="w")
        picker.bind("<<ComboboxSelected>>",
                    lambda _: picture.configure(image=self.images[f"slide-{picker.current() + 1}"]))

    def _revision(self):
        self._label("将第 4 页图表绑定更新为 survey_v2.csv。确认候选后保存为新版本，可切回原版查看差异。")
        row = ttk.Frame(self.content)
        row.pack(fill="x", pady=6)
        counts = ttk.Label(row)
        counts.pack(side="left", padx=(0, 12))
        picture = ttk.Label(self.content)
        picture.pack(anchor="w")

        def show(revised):
            values = self.data["chart_after" if revised else "chart_before"]
            counts.configure(text="   ".join(f"{name} {count} 人" for name, count in values.items()))
            picture.configure(image=self.images["revision" if revised else "slide-4"])

        ttk.Button(row, text="原版", command=lambda: show(False)).pack(side="left")
        ttk.Button(row, text="已确认版本", command=lambda: show(True)).pack(side="left", padx=4)
        show(False)

    def _export(self):
        self._label("课程数据整理工具调研  ·  6 页  ·  已确认版本")
        self._label("导出预制成品后，可在 PowerPoint 中编辑正文和原生图表。", pady=(6, 12))
        status = ttk.Label(self.content, wraplength=600)

        def save():
            path = filedialog.asksaveasfilename(parent=self.window, defaultextension=".pptx",
                                                filetypes=[("PowerPoint 文稿", "*.pptx")],
                                                initialfile="课程数据整理工具调研_演示.pptx")
            if path:
                try:
                    exported = export_pptx(ASSETS / "survey-demo.pptx", Path(path))
                except (OSError, ValueError) as exc:
                    status.configure(text=str(exc))
                else:
                    status.configure(text=f"已导出 {exported}")

        ttk.Button(self.content, text="导出演示 PPTX…", style="Primary.TButton", command=save).pack(anchor="w")
        status.pack(anchor="w", pady=8)
