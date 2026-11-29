# 纯 Python PPT Agent

将 Markdown、TXT 和 CSV 整理成原生可编辑的 PowerPoint 文稿。改稿时选定对象和字段，Agent 提议补丁，应用检查候选文件并展示差异，确认后保存为新版本。

## 启动

需要 Python 3.12 或更新版本，以及 Tkinter。用 `python -m tkinter` 检查桌面组件。项目使用 Noto Sans CJK SC。演示电脑安装同款字体有助于减少 PowerPoint 与近似预览的显示差异。

在项目根目录运行：

```sh
python -m pip install -e .
python -m ppt_agent.app
```

## 五分钟离线体验

1. 选择「离线回放」，点击「加载问卷演示材料」，再点击「生成大纲」。
2. 如需设置字体，选择 Noto Sans CJK SC 的字体文件。独立 `.otf` 的索引用 0。Linux 常见的 `NotoSansCJK-Regular.ttc` 中 SC 索引用 2。工作台会自动识别常见 Linux 路径。
3. 确认大纲并生成候选。浏览 6 页，确认保存到一个新项目目录。
4. 在「改稿与版本」页签选择第 4 页，用 Ctrl 或 Cmd 同时选中标题和图表。添加材料 `evals/fixtures/survey_v2.csv`，输入「只更新第 4 页的标题和图表」，生成改稿候选。
5. 查看预览与差异，确认候选，导出当前 PPTX。可以用「撤销」切回父版本，也可以从历史列表切回已确认的改稿。

回放使用随包提供的固定模型响应。初次生成和初次改稿均包含一条已知会溢出的提案，应用会实际执行检查和局部修订。自定义回放可用「选择回放」加载同结构的 JSON。

## 用自己的材料

向支持 `/chat/completions` 和 JSON 响应模式的模型服务申请凭据。启动前在同一终端设置以下环境变量，再在界面切换「在线模型」。在线规划会将选定材料的文本摘录、任务参数与所选对象内容发送到配置的服务。

| 变量 | 值 |
| --- | --- |
| `PPT_AGENT_BASE_URL` | 服务提供方的 HTTPS API 根地址，通常以 `/v1` 结尾 |
| `PPT_AGENT_MODEL` | 服务提供方的模型 ID |
| `PPT_AGENT_API_KEY` | API 密钥 |
| `PPT_AGENT_FONT` | 可选，中文字体文件的路径 |
| `PPT_AGENT_FONT_INDEX` | 可选，字体集合索引 |

首版支持 4 至 10 页、一个主题、封面/要点/双栏/柱状图四类布局。CSV 图表使用一列类别和一列数值。已有外部 PPTX 可以导入并修改普通文本框中唯一匹配的单格式文字。应用生成的 PPTX 还支持移动、缩放和更新原生柱状图。

改稿项目目录包含 SQLite 记录以及当前和历史 PPTX。转移项目时复制整个项目目录。导出的独立 PPTX 可直接交给 PowerPoint。

## 验证

```sh
python -m pip install -e ".[test]"
python -m pytest -q
python -m ppt_agent --help
python -m ppt_agent project --help
```

在常见 Linux 字体路径下可以直接运行离线复现，输出生成前后的 PPTX 路径和结构差异：

```sh
python -m evals.agent_demo demo --font /usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc --font-index 2
```

将 CLI 示例中的字体路径和索引换成演示电脑上的值。桌面集成测试需要 Tk 显示及测试字体。模型适配器测试用模拟的 HTTP 响应验证协议。实际演示前，在 PowerPoint 打开导出的文件并编辑一个标题和原生图表数据，同时核对中文布局。
