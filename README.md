# 纯 Python PPT Agent 0.6

从课程材料生成原生可编辑的 PowerPoint。在工作台选择风格和图片，逐页预览候选。改稿时先选定允许编辑的对象，检查修改差异，再确认版本或撤销。

## 更新与启动

解压新版到新目录。在项目根目录用同一个 Python 3.12 或更新版本安装并启动。使用 PyCharm 时，请在项目终端运行这些命令。

```sh
python -m pip install --only-binary=:all: -e .
python -m ppt_agent.app
```

安装命令会在 Windows Python 3.14 上选用兼容的 `lxml` 预编译包。如果现有镜像提示找不到二进制包，可改用官方 PyPI 安装。

```sh
python -m pip install --only-binary=:all: --index-url https://pypi.org/simple -e .
```

在 Windows 上也可在新目录创建独立环境。以下以 Python 3.14 为例。

```powershell
py -3.14 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --only-binary=:all: -e .
.\.venv\Scripts\python.exe -m ppt_agent.app
```

Tkinter 是桌面界面组件，可用 `python -m tkinter` 检查。Linux 通常通过系统的 `python3-tk` 软件包安装它。Windows 会优先查找系统字体中的微软雅黑、等线、黑体和宋体。macOS 和 Linux 也有常见字体的自动查找路径。字体不可用时仍可生成可编辑的 PPTX。工作台会显示背景、图片和逐页文字摘要。

原有项目保存在各自的项目文件夹，可直接用新版的「打开项目」打开。转移项目时复制整个项目目录，其中包括 SQLite 数据库和历史 PPTX。

## 保存、字体和模板

- 生成后点击「直接导出 PPTX…」即可保存候选文稿。「保存为项目…」还会保存版本历史。如果所选目录里已有一个项目，应用会自动创建独立子目录，并在状态栏显示新路径。
- 点击字体按钮，选择系统字体或直接输入字体名，再选「当前页面」「整份文稿」或「仅用于新生成」。已保存项目的字体更改会生成一个改稿候选，确认后可从版本历史撤销。也可选择本地字体文件用于预览。PowerPoint 使用本机可用的字体显示文稿。
- 点击「本地模板库…」并选择模板所在的工作区，程序会扫描其中及子目录内的 `.pptx` 和 `.potx`，按原位置索引。之后新增文件可点「扫描工作区」更新。也可从其他目录批量导入并添加标签，导入的副本保存在工作区的 `files` 目录。默认工作区为用户文档中的 `PPT Agent Templates`，也可用 `PPT_AGENT_TEMPLATE_DIR` 配置。
- 搜索后点击「采用所选模板」再生成。应用会复用母版、主题、页面背景、样例页的内嵌图片和装饰。合适的样例文字框会用于放置新标题和正文，排版过紧时会调整内容位置。复杂矢量、渐变和效果请以 PowerPoint 打开的结果为准。样例中的图表数据、旧文字、外链图片和动画不会复制到生成页。
- 关键词检索支持离线运行。启用在线模型后，可勾选「用在线模型优化排序」，用关键词、当前大纲标题和候选模板的名称、标签、版式优化排序。在线调用失败时继续显示本地结果。

## 六页离线体验

首次使用可点击上方「一键示例」，直接生成带第 4 页柱状图的六页候选。右侧会说明如何预览和导出。当前已有材料、候选或项目时，示例会在另一个工作台窗口打开。

1. 选择「离线回放」，点击「加载问卷演示材料」和「生成大纲」。
2. 在左侧点击「风格…」，选择蓝色科技、学术答辩、绿色低碳、商务汇报或简洁课程。「自动匹配」先看风格关键词，再看主题。输入“节能减排”可匹配绿色低碳。
3. 可在左侧「配图…」选择目标页，导入本地图片并预览，再点击「采用到所选页面」。
4. 点击「确认大纲并生成候选 PPT」。使用「上一页」「下一页」、页码下拉框，或点击「页面总览」查看全部 6 张缩略图。双击左侧生成大纲中的条目也能跳页。
5. 确认并保存为项目。选第 4 页，选中标题和图表，载入 `evals/fixtures/survey_v2.csv`，生成改稿候选。确认后导出 PPTX，也可通过「撤销」或「历史版本」切换。

内置离线回放使用固定的问卷演示，未接入 API 也可运行。样例故意触发初稿和改稿的文字溢出。「回放文件…」用于载入按步骤记录的 JSON，可参考 `evals/fixtures/agent_replay.json`。用回放生成时需提供其中引用的材料。导入外部 PPTX、本地配图、版本管理和导出在各模式中都可使用。

## 使用本地材料和改稿

- 用「选择材料」导入 DOCX、PDF、PPTX 等文件。如果生成页当前使用内置问卷回放，导入自己的材料后会切换到「本地生成」。点击「生成大纲」并确认即可生成 PPTX。该模式按材料原文摘录整理。篇幅不足时会标注待补充内容。
- 在「改稿与版本」中选中一张标有「图片」的对象，勾选「允许所选对象移动或缩放」，输入「将图片放大 20%」或「缩小到 80%」。输入「将图片放大」默认放大 20%。图片保持宽高比例，贴满边缘的模板图片允许适度出血并由幻灯片边界裁切。
- 本地文字替换示例为「将“初稿”改为“定稿”」。请选择包含该旧文字的文本对象。修改会先生成候选，确认后可撤销。复杂改稿可使用在线模型。

## 使用自己的材料和 DeepSeek

从「模型设置…」选择 **DeepSeek**，填入密钥并应用。工作台顶部会持续显示绿色「API 配置已应用」提示与模型名，首次生成时才联系服务。预设地址为 `https://api.deepseek.com`，模型为 `deepseek-flash`。也可选择「兼容 API」，填写支持 Chat Completions 和 JSON 输出的 HTTPS 地址、模型和密钥。程序仅在当前会话保留密钥。点击工具栏「清除 API」或设置窗口的「清除 API 配置」，会移除会话地址、模型、密钥和未提交的大纲，并切回离线。环境变量由操作系统或启动脚本管理，可在模型设置中主动载入。 [JSON 输出](https://api-docs.deepseek.com/guides/json_mode/) · [模型列表](https://api-docs.deepseek.com/quick_start/pricing/)

「选择材料」支持 Markdown、TXT、CSV、DOCX、带文本层的 PDF 和已有 PPTX，也可选择 PNG、JPEG、WebP、GIF、BMP、TIFF。PPTX 按页提取文本框、分组对象和表格中的文字。图片页可先导出为图片，再选择支持视觉输入的在线模型识别。GIF 取首帧，图片保留宽高比。

在线规划会向所选模型服务发送文字摘录和任务参数。勾选「在线识别所选图片内容」时，所选原始图片的缩小副本也会发给支持视觉的模型，识别描述会参与大纲规划。每次最多 6 张，模型识别出的文字和数据需人工核对。使用内置 DeepSeek Flash 或支持图像输入的兼容模型。 [DeepSeek 图片输入](https://api-docs.deepseek.com/guides/vision/)

联网配图使用 Wikimedia Commons。在线模式的「按大纲推荐并搜索」由模型为当前页推荐检索词，再实际搜索。预览结果附作者和许可证。仅采用图片后才写入文稿，PPT 页内保留出处，备注保存原图来源与许可链接。使用图片前可点开原始文件页核对。 [Wikimedia MediaWiki 图像信息接口](https://www.mediawiki.org/wiki/API:Imageinfo)

如需使用环境变量，可设置以下项目，再从「模型设置…」点击「从环境变量载入」。

| 变量 | 用途 |
| --- | --- |
| `PPT_AGENT_PROVIDER=deepseek` | 启用 DeepSeek 地址与默认模型 |
| `DEEPSEEK_API_KEY` | DeepSeek 密钥 |
| `PPT_AGENT_BASE_URL`、`PPT_AGENT_MODEL`、`PPT_AGENT_API_KEY` | 自定义兼容服务或覆盖预设 |
| `PPT_AGENT_FONT`、`PPT_AGENT_FONT_INDEX` | 可选，本地字体路径和集合索引 |

## Agent 框架与 MCP

```text
本地材料 → 文本与图片索引 → 关键词检索和来源定位 → 结构化大纲
大纲 + 用户选择的风格与配图 → 原生 PPTX → 读回检查 → 定点修订
改稿授权 + 补丁 → 候选与差异 → 用户确认 → SQLite 历史与撤销
```

| 部件 | 实现 |
| --- | --- |
| 知识库 | 本地材料索引。按词与中文字组检索文本，保留材料 ID、文件摘要和行号。CSV 数值由 Python 读取并核对 |
| 项目存储 | SQLite 记录活动版本、候选、补丁和差异。PPTX 版本文件保存在项目目录 |
| 规划 | 在线模型提议大纲、修改和关键词。离线回放提供录制响应。本地生成从材料摘录内容并支持指定的改稿指令 |
| 生成与检查 | python-pptx 写入原生文字、图表和图片，Pillow 做近似预览和字体测量，补丁执行器校验编辑范围 |
| MCP | Python SDK 的 stdio 客户端连接内置服务。大纲阶段调用主题建议和材料检索，配图阶段调用 Wikimedia 搜索 |

内置 MCP 服务可单独运行，命令为 `python -m ppt_agent.mcp_server`。其三个工具为 `recommend_ppt_theme`、`find_ppt_evidence` 和 `search_slide_images`。工作台的「Agent 能力」也会显示当前能力。 [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk)

## 验证

```sh
python -m pip install --only-binary=:all: -e ".[test]"
python -m pytest -q
python -m ppt_agent --help
python -m ppt_agent project --help
```

Linux 终端的离线生成与改稿样例：

```sh
python -m evals.agent_demo demo --font /usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc --font-index 2
```

桌面集成测试需要 Tk 显示及测试字体。Windows 办公字体识别使用模拟字体目录测试。在线模型适配器用模拟 HTTP 响应测试。请在 PowerPoint 中打开导出的文稿核对最终字体显示和图表数据。
