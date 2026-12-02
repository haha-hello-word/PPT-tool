# Python PPT Agent 3.0 项目分享包

## 项目介绍

这是一个使用 Python 编写的 PowerPoint 桌面工具。它可以从课程或演示材料中整理大纲，生成可编辑的 PPTX；用户可以从本地模板库挑选模板，让新内容沿用模板的页面风格。桌面版还提供逐页预览、内容改稿、版本管理与导出。

在线工作流使用 DeepSeek 生成大纲和页面内容，并为模板选择提供分类建议。原生模板生成会检查实际渲染效果并按需返修。离线回放和预制示例无需配置 API。

## 本次分享包更新概要

- 纳入当前 3.0 Python 源码、项目安装配置、自动化测试和评估示例。
- 纳入 10 个本地 PPT 模板，按职业规划、校园竞选、中国风文化、求职竞聘、治愈系插画等主题供初步试用。
- 纳入“大学新生第一周适应指南”生成示例及其资料底稿。
- 整理了模板优先的桌面操作流程：先填写主题和受众，再选择/导入模板与材料，之后生成大纲、预览并导出。
- 分享包不含 API 密钥、本机配置、历史输出、数据库、缓存和开发交接记录。生成文件默认保存在运行者自己的工作区。

## 运行环境

- Python 版本须符合 `pyproject.toml` 中的 `requires-python`。Windows 原生模板生成与渲染审核需要安装桌面版 Microsoft PowerPoint。
- 在线生成需要 DeepSeek API Key。密钥请由接收者自行配置，不要把密钥写入源码或 README。
- Tkinter 随常见 Windows Python 安装提供。模板生成需要项目依赖中的 `pywin32`。

## Windows 安装与启动

在解压后的项目根目录打开 PowerShell：

```powershell
$requirement = Select-String -LiteralPath .\pyproject.toml -Pattern '^requires-python\s*=\s*">=([0-9]+)\.([0-9]+)"$'
if (!$requirement) { throw "无法读取项目的 Python 最低版本。" }
$minimumMajor = $requirement.Matches[0].Groups[1].Value
$minimumMinor = $requirement.Matches[0].Groups[2].Value
$probe = 'import sys; sys.exit(1) if sys.version_info[:2] < tuple(map(int, sys.argv[1:])) else print(sys.executable)'
$projectPython = foreach ($name in 'py', 'python', 'python3') {
    $detector = Get-Command $name -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (!$detector) { continue }
    $launcherArgs = if ($name -eq 'py') { @('-3') } else { @() }
    $detected = & $detector.Source @launcherArgs -c $probe $minimumMajor $minimumMinor 2>$null
    if ($LASTEXITCODE -eq 0 -and $detected) { $detected; break }
}
if (!$projectPython) { throw "未检测到满足项目版本要求的 Python。请安装兼容版本后重试。" }
& $projectPython -m venv .venv
if ($LASTEXITCODE -ne 0) { throw "创建虚拟环境失败。" }
.\.venv\Scripts\python.exe -m pip install --only-binary=:all: -e ".[test]"
if ($LASTEXITCODE -ne 0) { throw "安装项目依赖失败。" }
.\.venv\Scripts\python.exe -m ppt_agent.app
```

命令会检测系统中的 Python，用符合要求的解释器创建项目虚拟环境。在线模型可在应用的「模型设置」中填写 API 地址、模型名和密钥，也可通过环境变量 `DEEPSEEK_API_KEY` 配置。

运行测试：

```powershell
.\.venv\Scripts\python.exe -m pytest
```

## 产品流程演示

点击「流程演示」即可通过「下一步」或左侧步骤播放随包问卷样例。点击「生成示例」可直接打开基于「小庆资源库16」模板制作的六页《校园项目经历与岗位匹配》，浏览并导出 PPTX。

可用 `python -m evals.prepare_product_demo` 更新流程演示资源，用 `python -m evals.prepare_career_example` 更新预制岗位示例。

## 模板检索与大纲编辑

- 将 `.pptx` 或 `.potx` 放在 `PPT模板库/<分类>/`。第一层目录名就是应用内分类，更深层文件夹也会纳入扫描。打开「选择或导入模板」后，可按分类查看、输入关键词搜索，或选择结果直接采用。将新模板加入库后，可在对话框点击「扫描工作区」。目录中的原文件可原地使用，相同内容按文件指纹去重。
- 大纲生成前会核对 PPTX 材料的合计页数与输出目标。出现差异时，可以采用合计、修改目标或确认保留目标。大纲生成后自动打开「总览」，点选条目可调整本页文字、配图和页序。「AI 优化本页」会先展示建议，再由用户决定是否应用。重新生成编辑后的离线大纲需要在线模型。

## 联网搜索

- 在线模式下可开启「联网补充资料与演示参考」。DeepSeek 拟定检索词并筛选结果，境内检索 API 执行检索。「说明与来源」展示摘要、来源和检索状态。
- 搜索需要单独配置 `PPT_AGENT_SEARCH_API_KEY`，默认使用百度智能云千帆 AI 搜索。可通过 `PPT_AGENT_SEARCH_ENDPOINT` 指定兼容 HTTPS 接口，并用 `PPT_AGENT_SEARCH_DOMAINS` 添加逗号分隔的可信境内站点或媒体域名。网页来源、下载地址与跳转目标均受白名单约束。
- 兼容接口返回 `references` 或 `results` 列表。图片结果需包含来源页、图片 URL、许可名称和许可 URL。需署名的素材还要提供作者。
- 原生模板有空配图位或大纲明确要求配图时，可以检索补图。优先采用用户已选图片，自动检索仅使用具备明确复用依据的素材。无可用结果时可留空继续生成。

## 图片与截图

- 「生成 → 图片／截图」可以打开本地图片或粘贴剪贴板图片。Windows 可从这里打开系统截图，也可用 `Win + Shift + S` 框选区域，再点「粘贴图片／截图」查看预览。生成常规大纲后，可将图片分配给指定页面。
- 预览后可给图片命名并「存入素材库」。下次打开应用或切换项目时，可以从下拉列表复用。素材保存在本地 `output/image_library/`，也可以通过 `PPT_AGENT_IMAGE_DIR` 指定目录。在线模式可检索境内图片，并保留来源和许可信息。
- 已生成的草稿、模板生成结果和外部 PPTX 都可以在「改稿与版本」里为当前页插图。选择位置后先生成候选，再预览、拖动或确认。确认后的图片是 PPTX 中可移动和缩放的独立对象，插图版本可撤销。

## 目录说明

- `ppt_agent/`：桌面应用、生成、模板处理、审核和项目管理代码。
- `PPT模板库/`：内置测试模板和按目录组织的分类资源。
- `evals/`：工作流演示与评估样例。
- `tests/`：自动化测试。
- `新生适应指南PPT/`：已生成的示例演示及资料底稿。
- `项目介绍/`：含产品界面、问卷实例和讲者备注的 [项目介绍课件](项目介绍/PPT%20Agent%203.0%20项目介绍.pptx)。

## 使用提醒

模板文件随分享包提供，仅用于项目测试和演示。生成结果请在 PowerPoint 中检查后再用于正式场合。调用在线模型可能产生 API 费用，费用由使用者自己的服务账户承担。
